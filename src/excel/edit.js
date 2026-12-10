/**
 * Workbook editing.
 *
 * Every call is a single transaction: operations are applied in memory, only
 * dirty parts are serialized, the result is reopened and checked, the current
 * file is re-hashed to catch concurrent changes, a backup is written, and the
 * new bytes replace the old file atomically. A failure at any point leaves the
 * original file untouched.
 */

import { promises as fs } from 'node:fs'
import path from 'node:path'
import { createBackup, removeBackup } from './backup.js'
import { fail, asXlsxError } from './errors.js'
import { fileIdentity, readFileBounded, resolveFilePath, statRegularFile, versionOf, withFileLock, writeFileAtomic } from './fsutil.js'
import { openWorkbook, relsPathFor } from './workbook.js'
import {
  applyAutoFilter, applyColumns, applyFreeze, applyLayout, applyMerge, applyRows, applyUnmerge,
  readCellSnapshot, scanSheetCells, setCellContent, setCellStyle, clearCellContent,
  loadSheetRoot, ensureSheetData, updateDimension, SheetIndex,
  expandSharedFormulaGroup, assertNotInArrayFormula,
} from './sheet.js'
import { attr as xmlAttr, child as xmlChild } from './xml.js'
import { isDateFormatCode } from './styles.js'
import { parseCellRef, parseLineSelection, parseRange, formatRange, rangeCellCount, formatCellRef } from './refs.js'
import { isIsoDateString, isoToSerial } from './values.js'

const EDITABLE_EXTENSIONS = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm'])
const MAX_OPERATIONS = 200
const MAX_STYLE_CELLS = 20_000
const MAX_DIFF = 50

/**
 * Apply operations to an open workbook.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any[]} operations
 * @param {{recalc?: boolean, dryRun?: boolean}} [options]
 */
export function applyOperations(workbook, operations, options = {}) {
  if (!Array.isArray(operations) || operations.length === 0) fail('INVALID_OPERATION', 'operations must be a non-empty array')
  if (operations.length > MAX_OPERATIONS) fail('INVALID_OPERATION', `at most ${MAX_OPERATIONS} operations are allowed per call`)
  const context = {
    workbook,
    styles: workbook.getStyles(),
    changed: new Map(),
    dirtySheets: new Map(),
    warnings: [],
    structural: 0,
    formulasWritten: 0,
    formulaTouched: false,
    operations: operations.length,
  }
  operations.forEach((operation, index) => {
    if (operation === null || typeof operation !== 'object' || Array.isArray(operation)) {
      fail('INVALID_OPERATION', `operation ${index + 1} must be an object`)
    }
    const name = operation.op
    switch (name) {
      case 'set': applySet(context, operation, index); break
      case 'style': applyStyle(context, operation, index); break
      case 'clear': applyClear(context, operation, index); break
      case 'merge': applyMergeOperation(context, operation, index); break
      case 'unmerge': applyUnmergeOperation(context, operation, index); break
      case 'column': applyColumnOperation(context, operation, index); break
      case 'row': applyRowOperation(context, operation, index); break
      case 'freeze': applyFreezeOperation(context, operation, index); break
      case 'autofilter': applyAutoFilterOperation(context, operation, index); break
      case 'layout': applyLayoutOperation(context, operation, index); break
      case 'sheet': applySheetOperation(context, operation, index); break
      case 'defineName': applyDefineNameOperation(context, operation, index); break
      default:
        fail('INVALID_OPERATION', `operation ${index + 1} has unknown op ${JSON.stringify(name)}; expected set, style, clear, merge, unmerge, column, row, freeze, autofilter, layout, sheet or defineName`)
    }
  })

  for (const { sheet, root } of context.dirtySheets.values()) {
    if (!workbook.hasPart(sheet.partName)) continue
    updateDimension(root)
    workbook.markSheetDirty(sheet, workbook.getSheetDoc(sheet))
  }
  context.styles.save()
  if (options.recalc !== false && context.formulaTouched) workbook.ensureRecalculation(true)
  if (options.recalc === false && context.formulasWritten > 0) {
    context.warnings.push('Formulas were written without setting fullCalcOnLoad; their cached values are absent until the workbook recalculates.')
  }
  if (context.formulasWritten > 0) {
    context.warnings.push('Formula results are not calculated by DSH; the workbook is marked for full recalculation when opened in Excel/WPS.')
  }
  const changes = []
  for (const record of context.changed.values()) {
    if (sameSnapshot(record.before, record.after)) continue
    changes.push(record)
  }
  return {
    changes,
    warnings: context.warnings,
    structural: context.structural,
    formulasWritten: context.formulasWritten,
    stylesCreated: context.styles.created,
    formulaTouched: context.formulaTouched,
  }
}

function sheetFor(context, operation, index) {
  try {
    return context.workbook.requireWorksheet(operation.sheet)
  } catch (error) {
    throw new Error(`operation ${index + 1}: ${error instanceof Error ? error.message : String(error)}`, { cause: error })
  }
}

function sheetRange(operation, index) {
  if (operation.range === undefined || operation.range === null || String(operation.range).trim() === '') {
    fail('INVALID_OPERATION', `operation ${index + 1} requires a range`)
  }
  try {
    return parseRange(operation.range)
  } catch (error) {
    throw new Error(`operation ${index + 1}: ${error instanceof Error ? error.message : String(error)}`, { cause: error })
  }
}

function markDirty(context, sheet, root) {
  context.dirtySheets.set(sheet.partName, { sheet, root })
}

function recordChange(context, sheet, ref, before, after) {
  const key = `${sheet.name}\u0000${ref}`
  const existing = context.changed.get(key)
  if (existing !== undefined) existing.after = after
  else context.changed.set(key, { sheet: sheet.name, ref, before, after })
  if (after.formula !== undefined && before.formula !== after.formula) {
    context.formulaTouched = true
    context.formulasWritten++
  }
}

function sameSnapshot(a, b) {
  return a.value === b.value && a.formula === b.formula && a.style === b.style
}

function requireStyleObject(style) {
  if (style === null || typeof style !== 'object' || Array.isArray(style)) fail('INVALID_STYLE', 'style must be an object')
  return style
}

/* ------------------------------------------------------------------ */
/* set                                                                 */
/* ------------------------------------------------------------------ */

function applySet(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  const baseStyle = operation.style === undefined ? undefined : requireStyleObject(operation.style)
  let touched = 0

  const hasBlock = operation.values !== undefined || operation.formulas !== undefined || operation.styles !== undefined
  if (hasBlock) {
    const range = sheetRange(operation, index)
    const width = range.c2 - range.c1 + 1
    const height = range.r2 - range.r1 + 1
    const values = matrix(operation.values, height, width, 'values')
    const formulas = matrix(operation.formulas, height, width, 'formulas')
    const styles = operation.styles === undefined ? undefined : matrix(operation.styles, height, width, 'styles')
    for (let row = 0; row < height; row++) {
      for (let column = 0; column < width; column++) {
        const value = values?.[row]?.[column]
        const formula = formulas?.[row]?.[column]
        const cellStyle = styles?.[row]?.[column]
        const hasValue = value !== undefined && value !== null
        const hasFormula = formula !== undefined && formula !== null && formula !== ''
        const hasCellStyle = cellStyle !== undefined && cellStyle !== null
        if (!hasValue && !hasFormula && !hasCellStyle) continue
        if (hasValue && hasFormula) fail('INVALID_OPERATION', `operation ${index + 1}: cell at row ${row + 1}, column ${column + 1} has both value and formula`)
        const reference = formatCellRef(range.r1 + row, range.c1 + column)
        writeCell(context, sheet, root, indexer, reference, {
          ...(hasValue ? { value } : {}),
          ...(hasFormula ? { formula } : {}),
          ...(hasCellStyle ? { style: requireStyleObject(cellStyle) } : {}),
          baseStyle,
        })
        touched++
      }
    }
  }

  if (operation.cells !== undefined) {
    if (!Array.isArray(operation.cells) || operation.cells.length === 0) fail('INVALID_OPERATION', `operation ${index + 1}: cells must be a non-empty array`)
    if (operation.cells.length > MAX_STYLE_CELLS) fail('INVALID_OPERATION', `operation ${index + 1}: at most ${MAX_STYLE_CELLS} cells per call`)
    for (const entry of operation.cells) {
      if (entry === null || typeof entry !== 'object') fail('INVALID_OPERATION', `operation ${index + 1}: each cells entry must be an object`)
      if (typeof entry.ref !== 'string') fail('INVALID_OPERATION', `operation ${index + 1}: each cells entry needs a ref`)
      const parsed = parseCellRef(entry.ref)
      const reference = formatCellRef(parsed.row, parsed.col)
      const hasValue = Object.hasOwn(entry, 'value')
      const hasFormula = entry.formula !== undefined
      const hasStyle = entry.style !== undefined
      const hasClear = entry.clear !== undefined && entry.clear !== false
      if (!hasValue && !hasFormula && !hasStyle && !hasClear && baseStyle === undefined) {
        fail('INVALID_OPERATION', `operation ${index + 1}: cell ${reference} has no value, formula, style or clear flag`)
      }
      if (hasFormula && (hasValue || hasClear)) fail('INVALID_OPERATION', `operation ${index + 1}: cell ${reference} cannot combine formula with value/clear`)
      writeCell(context, sheet, root, indexer, reference, {
        ...(hasValue ? { value: entry.value } : {}),
        ...(hasFormula ? { formula: entry.formula } : {}),
        ...(hasStyle ? { style: requireStyleObject(entry.style) } : {}),
        ...(hasClear ? { clear: entry.clear } : {}),
        baseStyle,
      })
      touched++
    }
  }

  if (!hasBlock && operation.cells === undefined) {
    fail('INVALID_OPERATION', `operation ${index + 1}: set needs values, formulas, styles or cells`)
  }
  if (touched === 0 && baseStyle !== undefined) {
    context.warnings.push(`operation ${index + 1} had no cells to style`)
  }
}

function matrix(value, height, width, label) {
  if (value === undefined) return undefined
  if (!Array.isArray(value)) fail('INVALID_OPERATION', `${label} must be a two-dimensional array`)
  if (value.length > height) fail('INVALID_OPERATION', `${label} has ${value.length} rows but the range has ${height}`)
  value.forEach((row, index) => {
    if (!Array.isArray(row)) fail('INVALID_OPERATION', `${label} row ${index + 1} must be an array`)
    if (row.length > width) fail('INVALID_OPERATION', `${label} row ${index + 1} has ${row.length} columns but the range has ${width}`)
  })
  return value
}

function writeCell(context, sheet, root, indexer, reference, spec) {
  const parsed = parseCellRef(reference)
  const cell = indexer.cell(reference)
  const touchesContent = Object.hasOwn(spec, 'value') || Object.hasOwn(spec, 'formula')
    || spec.clear === 'all' || spec.clear === true || spec.clear === 'content'
  if (touchesContent) {
    assertNotInArrayFormula(root, reference)
    const formula = cell === undefined ? undefined : xmlChild(cell, 'f')
    if (formula !== undefined && (xmlAttr(formula, 't') === 'shared' || xmlAttr(formula, 'si') !== undefined)) {
      const count = expandSharedFormulaGroup(root, cell)
      context.warnings.push(`expanded a shared formula group (${count} cells) at ${sheet.name}!${reference} before editing`)
    }
  }
  const before = readCellSnapshot(context.workbook, cell)
  let targetXf = before.style
  let styleChanged = false

  if (spec.baseStyle !== undefined) {
    const resolved = context.styles.resolve(spec.baseStyle, targetXf, 'merge')
    if (resolved.index !== targetXf) { targetXf = resolved.index; styleChanged = true }
  }
  if (spec.style !== undefined) {
    const resolved = context.styles.resolve(spec.style, targetXf, 'merge')
    if (resolved.index !== targetXf) { targetXf = resolved.index; styleChanged = true }
  }

  const clear = spec.clear
  if (clear === 'all' || clear === true) {
    indexer.removeCell(parsed.row, parsed.col)
  } else {
    const target = indexer.ensureCell(parsed.row, parsed.col)
    if (clear === 'content' || clear === 'style') {
      if (clear === 'content') clearCellContent(target)
      else targetXf = 0
    }
    if (Object.hasOwn(spec, 'formula')) {
      if (typeof spec.formula !== 'string' || spec.formula.trim() === '') {
        fail('INVALID_VALUE', `formula for ${sheet.name}!${reference} must be a non-empty string`)
      }
      setCellContent(target, { formula: normalizeFormula(spec.formula) })
      styleChanged = true
    } else if (Object.hasOwn(spec, 'value')) {
      const value = coerceValue(context, spec.value, targetXf)
      setCellContent(target, { value })
      styleChanged = true
    }
    if (targetXf !== before.style) setCellStyle(target, targetXf)
  }
  const afterCell = indexer.cell(reference)
  const after = readCellSnapshot(context.workbook, afterCell)
  recordChange(context, sheet, reference, before, after)
}

function normalizeFormula(formula) {
  const text = String(formula).trim()
  return text.startsWith('=') ? text.slice(1) : text
}

function coerceValue(context, value, xfIndex) {
  if (typeof value === 'string' && isIsoDateString(value)) {
    const code = context.styles.numberFormatCode(xfIndex)
    if (isDateFormatCode(code)) {
      try {
        return isoToSerial(value, context.workbook.date1904)
      } catch (error) {
        throw new Error(`cannot convert "${value}" to an Excel date: ${error instanceof Error ? error.message : String(error)}`, { cause: error })
      }
    }
  }
  if (typeof value === 'string' && value.length > 32_767) {
    fail('INVALID_VALUE', `a cell string is limited to 32767 characters, got ${value.length}`)
  }
  if (value !== null && value !== undefined && typeof value === 'object') {
    fail('INVALID_VALUE', 'cell values must be strings, numbers, booleans or null')
  }
  return value
}

/* ------------------------------------------------------------------ */
/* style / clear                                                       */
/* ------------------------------------------------------------------ */

function applyStyle(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  if (rangeCellCount(range) > MAX_STYLE_CELLS) fail('INVALID_OPERATION', `operation ${index + 1}: at most ${MAX_STYLE_CELLS} cells can be styled at once`)
  const style = requireStyleObject(operation.style)
  const mode = operation.mode ?? 'merge'
  if (mode !== 'merge' && mode !== 'replace') fail('INVALID_OPERATION', `operation ${index + 1}: mode must be "merge" or "replace"`)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  for (let row = range.r1; row <= range.r2; row++) {
    for (let column = range.c1; column <= range.c2; column++) {
      const reference = formatCellRef(row, column)
      const cell = indexer.cell(reference)
      const before = readCellSnapshot(context.workbook, cell)
      const resolved = context.styles.resolve(style, before.style, mode)
      if (resolved.index === before.style) continue
      const target = indexer.ensureCell(row, column)
      setCellStyle(target, resolved.index)
      const after = readCellSnapshot(context.workbook, target)
      recordChange(context, sheet, reference, before, after)
    }
  }
}

function applyClear(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  if (rangeCellCount(range) > MAX_STYLE_CELLS) fail('INVALID_OPERATION', `operation ${index + 1}: at most ${MAX_STYLE_CELLS} cells can be cleared at once`)
  const what = operation.what ?? 'content'
  if (!['content', 'style', 'all'].includes(what)) fail('INVALID_OPERATION', `operation ${index + 1}: what must be "content", "style" or "all"`)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  for (let row = range.r1; row <= range.r2; row++) {
    for (let column = range.c1; column <= range.c2; column++) {
      const reference = formatCellRef(row, column)
      const cell = indexer.cell(reference)
      if (cell === undefined) continue
      const before = readCellSnapshot(context.workbook, cell)
      if (what === 'all') {
        indexer.removeCell(row, column)
      } else {
        if (what === 'content') clearCellContent(cell)
        else setCellStyle(cell, 0)
        const attributes = cell.attrs.filter(attribute => attribute.name !== 'r')
        const hasChildren = cell.children.some(node => node.type === 'element')
        if (attributes.length === 0 && !hasChildren) indexer.removeCell(row, column)
      }
      const after = readCellSnapshot(context.workbook, indexer.cell(reference))
      recordChange(context, sheet, reference, before, after)
    }
  }
}

/* ------------------------------------------------------------------ */
/* structure                                                           */
/* ------------------------------------------------------------------ */

function applyMergeOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  if (applyMerge(root, range)) {
    context.structural++
    context.warnings.push(`merged ${formatRange(range.r1, range.c1, range.r2, range.c2)} on "${sheet.name}"`)
  }
}

function applyUnmergeOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  applyUnmerge(root, range)
  context.structural++
}

function applyColumnOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const selections = parseLineSelection(operation.columns ?? fail('INVALID_OPERATION', `operation ${index + 1}: column needs columns`), 'column')
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const style = operation.style === undefined ? undefined : context.styles.resolve(requireStyleObject(operation.style), 0, 'merge').index
  applyColumns(root, selections, {
    width: operation.width,
    hidden: operation.hidden,
    style,
  })
  context.structural++
}

function applyRowOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const selections = parseLineSelection(operation.rows ?? fail('INVALID_OPERATION', `operation ${index + 1}: row needs rows`), 'row')
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const style = operation.style === undefined ? undefined : context.styles.resolve(requireStyleObject(operation.style), 0, 'merge').index
  applyRows(root, selections, {
    height: operation.height,
    hidden: operation.hidden,
    style,
  })
  context.structural++
}

function applyFreezeOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  applyFreeze(root, operation.cell === undefined || operation.cell === '' ? null : operation.cell)
  context.structural++
}

function applyAutoFilterOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const range = operation.range === undefined || operation.range === null || operation.range === '' ? null : sheetRange(operation, index)
  applyAutoFilter(root, range)
  context.structural++
}

function applyLayoutOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  applyLayout(root, {
    defaultRowHeight: operation.defaultRowHeight,
    defaultColWidth: operation.defaultColWidth,
    showGridLines: operation.showGridLines,
    tabColor: operation.tabColor === 'none' ? null : operation.tabColor,
  })
  context.structural++
}

function applySheetOperation(context, operation, index) {
  const action = operation.action
  const namedSheet = () => {
    if (typeof operation.name !== 'string' || operation.name.trim() === '') {
      fail('INVALID_OPERATION', `operation ${index + 1}: sheet ${action} needs name (the existing worksheet name)`)
    }
    return context.workbook.findSheet(operation.name)
  }
  if (action === 'add') {
    if (typeof operation.name !== 'string') fail('INVALID_OPERATION', `operation ${index + 1}: sheet add needs a name`)
    context.workbook.addSheet(operation.name, operation.index)
    context.structural++
    return
  }
  if (action === 'rename') {
    const sheet = namedSheet()
    if (typeof operation.newName !== 'string') fail('INVALID_OPERATION', `operation ${index + 1}: sheet rename needs newName`)
    context.warnings.push(...context.workbook.renameSheet(sheet, operation.newName))
    context.structural++
    return
  }
  if (action === 'delete') {
    context.workbook.deleteSheet(namedSheet())
    context.structural++
    return
  }
  if (action === 'move') {
    const sheet = namedSheet()
    if (!Number.isInteger(operation.index)) fail('INVALID_OPERATION', `operation ${index + 1}: sheet move needs an integer index`)
    context.workbook.moveSheet(sheet, operation.index)
    context.structural++
    return
  }
  if (action === 'duplicate') {
    const sheet = namedSheet()
    if (typeof operation.newName !== 'string') fail('INVALID_OPERATION', `operation ${index + 1}: sheet duplicate needs newName`)
    const result = context.workbook.duplicateSheet(sheet, operation.newName, operation.index ?? context.workbook.listSheets().length)
    context.warnings.push(...result.warnings)
    context.structural++
    return
  }
  fail('INVALID_OPERATION', `operation ${index + 1}: unknown sheet action ${JSON.stringify(action)}; expected add, rename, delete, move or duplicate`)
}

function applyDefineNameOperation(context, operation, index) {
  if (typeof operation.name !== 'string' || operation.name.trim() === '') fail('INVALID_OPERATION', `operation ${index + 1}: defineName needs a name`)
  if (typeof operation.refersTo !== 'string' || operation.refersTo.trim() === '') fail('INVALID_OPERATION', `operation ${index + 1}: defineName needs refersTo`)
  let localSheetId
  if (operation.localSheet !== undefined && operation.localSheet !== null) {
    const sheet = context.workbook.findSheet(operation.localSheet)
    localSheetId = sheet.index
  }
  context.workbook.addOrUpdateDefinedName(operation.name, operation.refersTo, localSheetId)
  context.structural++
}

/* ------------------------------------------------------------------ */
/* transaction                                                         */
/* ------------------------------------------------------------------ */

/**
 * Edit a workbook file on disk.
 * @param {{
 *   filePath: string, operations: any[], cwd?: string, dryRun?: boolean,
 *   backup?: boolean, expectVersion?: string, recalc?: boolean,
 *   maxFileBytes?: number, backupDir?: string, keepBackups?: number, backupMaxAgeDays?: number
 * }} request
 */
export async function performEdit(request) {
  const filePath = resolveFilePath(request.filePath, request.cwd)
  const extension = path.extname(filePath).toLowerCase()
  if (!EDITABLE_EXTENSIONS.has(extension)) {
    fail('UNSUPPORTED_FORMAT', `cannot edit "${filePath}": unsupported extension ${extension || '(none)'}`, 'Supported formats are .xlsx, .xlsm, .xltx and .xltm. Convert .xls, .xlsb or .ods to .xlsx first.')
  }
  const maxFileBytes = request.maxFileBytes ?? 64 * 1024 * 1024
  const identity = await fileIdentity(filePath)
  return withFileLock(identity, async () => {
    const { buffer, stat } = await readFileBounded(filePath, maxFileBytes)
    const version = versionOf(buffer)
    if (request.expectVersion !== undefined && String(request.expectVersion) !== version) {
      fail('VERSION_CONFLICT', `"${filePath}" changed since it was read (expected version ${request.expectVersion}, current ${version})`, 'Re-read the workbook and retry the edit.')
    }
    const workbook = openWorkbook(buffer, { filePath })
    if (workbook.signed) {
      fail('SIGNED_WORKBOOK', `refusing to edit "${filePath}": the workbook is digitally signed`, 'Remove the signature or edit a copy.')
    }
    const featuresBefore = workbook.featureCounts()
    const applied = applyOperations(workbook, request.operations, { recalc: request.recalc !== false })
    if (applied.changes.length === 0 && applied.structural === 0) {
      return {
        ok: true, dryRun: request.dryRun === true, path: filePath, version, bytes: buffer.length,
        backup: null, changes: { cells: 0, formulas: 0, styles: 0, structural: 0, operations: request.operations.length },
        diff: [], warnings: applied.warnings, featuresBefore, featuresAfter: featuresBefore,
        unchanged: true,
      }
    }
    const saved = workbook.save()
    const reopened = validatePackage(saved.buffer, [...applied.changes.map(change => change.sheet)])
    validateChanges(reopened, applied.changes)
    const featuresAfter = reopened.featureCounts()
    for (const key of ['charts', 'images', 'pivotTables', 'tables', 'comments', 'definedNames']) {
      if ((featuresAfter[key] ?? 0) < (featuresBefore[key] ?? 0)) {
        applied.warnings.push(`${key} decreased from ${featuresBefore[key]} to ${featuresAfter[key]} after this edit`)
      }
    }
    if (workbook.strict) applied.warnings.push('Strict Open XML workbook: structural edits may not be accepted by every editor.')
    if (workbook.hasMacros) applied.warnings.push('The VBA project was preserved byte for byte.')
    if (featuresBefore.charts > 0 || featuresBefore.pivotTables > 0) {
      applied.warnings.push('Charts and pivot tables are preserved but not recalculated; refresh them in Excel/WPS if the edited data feeds them.')
    }

    const newVersion = versionOf(saved.buffer)
    const diff = applied.changes.slice(0, MAX_DIFF).map(change => ({
      sheet: change.sheet,
      ref: change.ref,
      from: compactSnapshot(change.before),
      to: compactSnapshot(change.after),
    }))
    const result = {
      ok: true,
      dryRun: request.dryRun === true,
      path: filePath,
      version: newVersion,
      bytes: saved.buffer.length,
      backup: null,
      changes: {
        cells: applied.changes.length,
        formulas: applied.formulasWritten,
        styles: applied.stylesCreated.xfs,
        structural: applied.structural,
        operations: request.operations.length,
        truncatedDiff: Math.max(0, applied.changes.length - MAX_DIFF),
      },
      diff,
      warnings: applied.warnings,
      featuresBefore,
      featuresAfter,
    }
    if (request.dryRun === true) return result

    // Re-read immediately before the write to detect a concurrent external edit.
    const current = await fs.readFile(filePath)
    if (versionOf(current) !== version) {
      fail('VERSION_CONFLICT', `"${filePath}" changed while the edit was being prepared (expected ${version}, current ${versionOf(current)})`, 'Re-read the workbook and retry the edit.')
    }

    let backupRecord = null
    if (request.backup !== false) {
      try {
        backupRecord = await createBackup(filePath, buffer, {
          version,
          backupDir: request.backupDir,
          keep: request.keepBackups,
          maxAgeDays: request.backupMaxAgeDays,
        })
      } catch (error) {
        fail('BACKUP_FAILED', `cannot create a backup for "${filePath}": ${error instanceof Error ? error.message : String(error)}`, 'The workbook was not modified.')
      }
    }
    try {
      await writeFileAtomic(filePath, saved.buffer)
    } catch (error) {
      if (backupRecord !== null) await removeBackup(backupRecord.path)
      throw asXlsxError(error, 'WRITE_FAILED')
    }
    try {
      const committed = await fs.readFile(filePath)
      if (versionOf(committed) !== newVersion) {
        fail('WRITE_VERIFY_FAILED', `the written file hash does not match (expected ${newVersion}, got ${versionOf(committed)})`)
      }
      const reopenedCommitted = validatePackage(committed, [...applied.changes.map(change => change.sheet)])
      validateChanges(reopenedCommitted, applied.changes)
    } catch (error) {
      await writeFileAtomic(filePath, buffer)
      if (backupRecord !== null) await removeBackup(backupRecord.path)
      throw asXlsxError(error, 'WRITE_VERIFY_FAILED')
    }
    result.backup = backupRecord?.path ?? null
    result.fileStat = { bytes: saved.buffer.length, mode: stat.mode & 0o777 }
    return result
  })
}

function compactSnapshot(snapshot) {
  const output = {}
  if (snapshot.value !== null && snapshot.value !== undefined) output.v = snapshot.value
  else output.v = null
  if (snapshot.formula !== undefined) output.f = snapshot.formula
  if (snapshot.style !== 0) output.s = snapshot.style
  return output
}

/**
 * Reopen a serialized package and verify that relationships and edited cells
 * survived. Throws with a precise part name when something is inconsistent.
 * @param {Buffer} buffer
 * @param {string[]} [editedSheets]
 */
export function validatePackage(buffer, editedSheets = []) {
  const workbook = openWorkbook(buffer, { filePath: 'validated.xlsx' })
  for (const partName of workbook.entries.keys()) {
    if (!partName.endsWith('.rels')) continue
    const basePart = basePartOfRels(partName)
    const record = workbook.loadRels(basePart)
    for (const relation of record.map.values()) {
      if (relation.external) continue
      if (!workbook.hasPart(relation.partName)) {
        fail('VALIDATE_FAILED', `package validation failed: ${partName} points at missing part "${relation.partName}"`)
      }
    }
  }
  for (const sheet of workbook.listSheets()) {
    if (!workbook.hasPart(sheet.partName)) {
      fail('VALIDATE_FAILED', `package validation failed: worksheet part "${sheet.partName}" is missing`)
    }
  }
  for (const sheetName of new Set(editedSheets)) {
    const sheet = workbook.listSheets().find(item => item.name === sheetName)
    if (sheet === undefined) continue
    if (sheet.kind === 'worksheet') workbook.getSheetDoc(sheet)
  }
  workbook.getStyles()
  workbook.getSharedStrings()
  return workbook
}

function basePartOfRels(relsPath) {
  if (relsPath === '_rels/.rels') return ''
  const match = /^(.*)\/_rels\/([^/]+)\.rels$/u.exec(relsPath)
  return match === null ? '' : `${match[1]}/${match[2]}`
}

function validateChanges(workbook, changes) {
  const grouped = new Map()
  for (const change of changes) {
    if (!grouped.has(change.sheet)) grouped.set(change.sheet, [])
    grouped.get(change.sheet).push(change)
  }
  for (const [sheetName, records] of grouped) {
    const sheet = workbook.listSheets().find(item => item.name === sheetName)
    if (sheet === undefined || sheet.kind !== 'worksheet') continue
    const xml = workbook.sheetText(sheet)
    const sharedStrings = workbook.getSharedStrings()
    for (const record of records) {
      const range = parseRange(record.ref)
      const scan = scanSheetCells(xml, range, sharedStrings)
      const cell = scan.cells.get(record.ref)
      const actual = cell === undefined
        ? { value: null, formula: undefined, style: 0 }
        : { value: cell.value ?? null, formula: cell.formula, style: cell.style }
      const expected = record.after
      if (actual.value !== expected.value || actual.formula !== expected.formula || actual.style !== expected.style) {
        fail('VALIDATE_FAILED', `package validation failed for ${sheetName}!${record.ref}: expected ${JSON.stringify(expected)}, found ${JSON.stringify(actual)}`)
      }
    }
  }
}
