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
import { applyStructuralEdit } from './structure.js'
import {
  applyAutoFilter, applyColumns, applyFreeze, applyLayout, applyMerge, applyRows, applyUnmerge,
  readCellSnapshot, scanSheetCells, setCellContent, setCellStyle, clearCellContent,
  loadSheetRoot, ensureSheetData, updateDimension, SheetIndex, mergedRangeAt,
  expandSharedFormulaGroup, assertNotInArrayFormula,
} from './sheet.js'
import { attr as xmlAttr, child as xmlChild, children as xmlChildren, getText as xmlText, removeChild as xmlRemoveChild, setAttr as xmlSetAttr, text as xmlTextNode } from './xml.js'
import { isDateFormatCode } from './styles.js'
import { parseCellRef, parseLineSelection, parseRange, formatRange, rangeCellCount, formatCellRef, columnToIndex } from './refs.js'
import { isIsoDateString, isoToSerial } from './values.js'
import { findTable, saveTable, setTableRange } from './tables.js'
import { translateFormula } from './formula.js'
import { evaluateWorkbook } from './evaluate.js'
import { readWorkbookRange } from './read.js'
import os from 'node:os'

const EDITABLE_EXTENSIONS = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm'])
const MAX_OPERATIONS = 200
const MAX_STYLE_CELLS = 20_000
const MAX_SET_CELLS = 200_000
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
    structuralParts: new Set(),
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
      case 'insertRows': applyStructuralOperation(context, operation, index, 'row', 'insert'); break
      case 'deleteRows': applyStructuralOperation(context, operation, index, 'row', 'delete'); break
      case 'insertColumns': applyStructuralOperation(context, operation, index, 'col', 'insert'); break
      case 'deleteColumns': applyStructuralOperation(context, operation, index, 'col', 'delete'); break
      case 'append': applyAppendOperation(context, operation, index); break
      case 'sort': applySortOperation(context, operation, index); break
      case 'dedupe': applyDedupeOperation(context, operation, index); break
      case 'replace': applyReplaceOperation(context, operation, index); break
      case 'freeze': applyFreezeOperation(context, operation, index); break
      case 'autofilter': applyAutoFilterOperation(context, operation, index); break
      case 'layout': applyLayoutOperation(context, operation, index); break
      case 'sheet': applySheetOperation(context, operation, index); break
      case 'defineName': applyDefineNameOperation(context, operation, index); break
      default:
        fail('INVALID_OPERATION', `operation ${index + 1} has unknown op ${JSON.stringify(name)}; expected set, style, clear, merge, unmerge, column, row, insertRows, deleteRows, insertColumns, deleteColumns, append, sort, dedupe, replace, freeze, autofilter, layout, sheet or defineName`)
    }
  })

  const changes = []
  for (const record of context.changed.values()) {
    if (sameSnapshot(record.before, record.after)) continue
    changes.push(record)
  }
  const contentTouched = changes.some(record =>
    record.before.value !== record.after.value
    || record.before.formula !== record.after.formula)
  const formulaChanged = changes.some(record => record.before.formula !== record.after.formula)
  // Only serialize worksheets that really changed: a no-op operation must not
  // rewrite the file, change its version token, or touch its mtime.
  const partsToSave = new Set([
    ...changes.map(record => record.partName),
    ...context.structuralParts,
  ])
  for (const { sheet, root } of context.dirtySheets.values()) {
    if (!partsToSave.has(sheet.partName)) continue
    if (!workbook.hasPart(sheet.partName)) continue
    updateDimension(root)
    workbook.markSheetDirty(sheet, root)
  }
  context.styles.save()
  if (options.recalc !== false && (formulaChanged || contentTouched || context.structural > 0)) {
    workbook.ensureRecalculation(true)
  }
  if (options.recalc === false) {
    if (context.formulasWritten > 0) {
      context.warnings.push('Formulas were written without setting fullCalcOnLoad; their cached values are absent until the workbook recalculates.')
    } else if (contentTouched) {
      context.warnings.push('Values changed without marking the workbook for recalculation; dependent formula results may be stale until Excel/WPS recalculates.')
    }
  }
  if (context.formulasWritten > 0) {
    context.warnings.push('Formula results are not calculated by DSH; the workbook is marked for full recalculation when opened in Excel/WPS.')
  }
  return {
    changes,
    warnings: context.warnings,
    structural: context.structural,
    formulasWritten: context.formulasWritten,
    stylesCreated: context.styles.created,
    formulaTouched: formulaChanged,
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
  else context.changed.set(key, { sheet: sheet.name, partName: sheet.partName, ref, before, after })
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
    if (rangeCellCount(range) > MAX_SET_CELLS) {
      fail('INVALID_OPERATION', `operation ${index + 1}: at most ${MAX_SET_CELLS} cells can be written in one block; split the range into smaller writes`)
    }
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
  const clear = spec.clear
  const clearAll = clear === 'all' || clear === true
  const clearStyle = clear === 'style'
  const clearContent = clear === 'content'
  const writesContent = Object.hasOwn(spec, 'value') || Object.hasOwn(spec, 'formula')
  const writesStyle = spec.baseStyle !== undefined || spec.style !== undefined

  if (writesContent) {
    assertNotInArrayFormula(root, reference)
    const formula = cell === undefined ? undefined : xmlChild(cell, 'f')
    if (formula !== undefined && (xmlAttr(formula, 't') === 'shared' || xmlAttr(formula, 'si') !== undefined)) {
      const count = expandSharedFormulaGroup(root, cell)
      context.warnings.push(`expanded a shared formula group (${count} cells) at ${sheet.name}!${reference} before editing`)
    }
    // Excel only displays a merged range's anchor cell, so a value written to
    // any other member would look saved and stay invisible.
    const merged = mergedRangeAt(root, parsed.row, parsed.col)
    if (merged !== undefined && (merged.r1 !== parsed.row || merged.c1 !== parsed.col)) {
      fail(
        'MERGED_CELL',
        `cell ${reference} is a hidden member of the merged range ${formatRange(merged.r1, merged.c1, merged.r2, merged.c2)}`,
        `Write the value to ${formatCellRef(merged.r1, merged.c1)} instead, or unmerge the range first.`,
      )
    }
  }

  const before = readCellSnapshot(context.workbook, cell)
  if (clearAll) indexer.removeCell(parsed.row, parsed.col)

  let targetXf = clearAll || clearStyle ? 0 : before.style
  if (spec.baseStyle !== undefined) {
    targetXf = context.styles.resolve(spec.baseStyle, targetXf, 'merge').index
  }
  if (spec.style !== undefined) {
    targetXf = context.styles.resolve(spec.style, targetXf, 'merge').index
  }
  if (spec.exactStyle !== undefined) targetXf = spec.exactStyle

  if (!writesContent && !writesStyle) {
    const surviving = indexer.cell(reference)
    if (surviving !== undefined) {
      if (clearContent) clearCellContent(surviving)
      if (clearStyle) setCellStyle(surviving, 0)
    }
    recordChange(context, sheet, reference, before, readCellSnapshot(context.workbook, indexer.cell(reference)))
    return
  }

  const target = indexer.ensureCell(parsed.row, parsed.col)
  if (Object.hasOwn(spec, 'formula')) {
    if (typeof spec.formula !== 'string') fail('INVALID_VALUE', `formula for ${sheet.name}!${reference} must be a string`)
    const body = normalizeFormula(spec.formula)
    if (body === '') fail('INVALID_VALUE', `formula for ${sheet.name}!${reference} is empty after removing the leading "="`)
    setCellContent(target, { formula: body })
  } else if (Object.hasOwn(spec, 'value')) {
    const value = coerceValue(context, spec.value, targetXf)
    setCellContent(target, { value })
  } else if (clearContent) {
    clearCellContent(target)
  }
  if (targetXf !== Number(xmlAttr(target, 's') ?? 0)) setCellStyle(target, targetXf)
  recordChange(context, sheet, reference, before, readCellSnapshot(context.workbook, indexer.cell(reference)))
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
    context.structuralParts.add(sheet.partName)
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
  context.structuralParts.add(sheet.partName)
}

function applyColumnOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const selections = parseLineSelection(operation.columns ?? fail('INVALID_OPERATION', `operation ${index + 1}: column needs columns`), 'column')
  const { root } = loadSheetRoot(context.workbook, sheet)
  const style = operation.style === undefined ? undefined : context.styles.resolve(requireStyleObject(operation.style), 0, 'merge').index
  const changed = applyColumns(root, selections, {
    width: operation.width,
    hidden: operation.hidden,
    style,
  })
  if (changed > 0) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
  }
}

function applyRowOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const selections = parseLineSelection(operation.rows ?? fail('INVALID_OPERATION', `operation ${index + 1}: row needs rows`), 'row')
  const { root } = loadSheetRoot(context.workbook, sheet)
  const style = operation.style === undefined ? undefined : context.styles.resolve(requireStyleObject(operation.style), 0, 'merge').index
  const changed = applyRows(root, selections, {
    height: operation.height,
    hidden: operation.hidden,
    style,
  })
  if (changed > 0) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
  }
}

function applyStructuralOperation(context, operation, index, axis, mode) {
  const sheet = sheetFor(context, operation, index)
  const field = axis === 'row' ? operation.rows : operation.columns
  if (field === undefined || field === null || String(field).trim() === '') {
    fail('INVALID_OPERATION', `operation ${index + 1}: ${axis === 'row' ? 'insertRows/deleteRows need rows' : 'insertColumns/deleteColumns need columns'}`)
  }
  const selections = parseLineSelection(field, axis)
  if (selections.length !== 1) {
    fail('INVALID_OPERATION', `operation ${index + 1}: a structural edit takes one ${axis === 'row' ? 'row' : 'column'} range; use several operations for several ranges`)
  }
  const { start, end } = selections[0]
  const edit = { axis, mode, start, count: end - start + 1 }
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const stats = applyStructuralEdit(context.workbook, sheet, edit)
  context.warnings.push(...stats.warnings)
  context.structural++
  context.structuralParts.add(sheet.partName)
  if (stats.parts.length > 0) context.warnings.push(`structural edit touched ${stats.parts.length} package part(s)`)
}

function applyFreezeOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const cell = operation.cell === undefined || operation.cell === '' ? null : operation.cell
  if (applyFreeze(root, cell)) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
  }
}

function applyAutoFilterOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const range = operation.range === undefined || operation.range === null || operation.range === '' ? null : sheetRange(operation, index)
  if (applyAutoFilter(root, range)) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
  }
}

function applyLayoutOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const changed = applyLayout(root, {
    defaultRowHeight: operation.defaultRowHeight,
    defaultColWidth: operation.defaultColWidth,
    showGridLines: operation.showGridLines,
    tabColor: operation.tabColor === 'none' ? null : operation.tabColor,
  })
  if (changed) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
  }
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
    const previousName = sheet.name
    context.warnings.push(...context.workbook.renameSheet(sheet, operation.newName))
    if (sheet.name !== previousName) context.structural++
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
    if (context.workbook.moveSheet(sheet, operation.index)) context.structural++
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
  const outcome = context.workbook.addOrUpdateDefinedName(operation.name, operation.refersTo, localSheetId)
  if (outcome !== 'unchanged') context.structural++
}

/* ------------------------------------------------------------------ */
/* append / sort / dedupe / replace                                    */
/* ------------------------------------------------------------------ */

function applyAppendOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  const table = findTable(context.workbook, sheet, operation.table)
  const rows = matrix2D(operation.values, `operation ${index + 1}: values`)
  if (rows.length === 0) fail('INVALID_OPERATION', `operation ${index + 1}: append needs at least one row in values`)
  const formulas = operation.formulas === undefined ? undefined : matrix2D(operation.formulas, `operation ${index + 1}: formulas`)
  const styles = operation.styles === undefined ? undefined : matrix2D(operation.styles, `operation ${index + 1}: styles`)
  const width = Math.max(
    0,
    ...rows.map(row => row.length),
    ...(formulas ?? []).map(row => row.length),
    ...(styles ?? []).map(row => row.length),
  )
  if (width === 0) fail('INVALID_OPERATION', `operation ${index + 1}: append rows are empty`)
  const startColumn = table === undefined ? 1 : table.range.c1
  if (table !== undefined && width > table.columns.length) {
    fail('APPEND_WIDTH', `operation ${index + 1}: the table "${table.displayName}" has ${table.columns.length} column(s) but the row has ${width}`, 'Add the columns with insertColumns, or append without the table option.')
  }
  let lastRow = 0
  for (const [rowNumber, rowNode] of indexer.rows) {
    if (rowNumber > lastRow && rowHasContent(rowNode)) lastRow = rowNumber
  }
  const startRow = Math.max(lastRow + 1, table === undefined ? 1 : table.range.r2 + 1)
  if (startRow + rows.length - 1 > 1_048_576) fail('RANGE_LIMIT', 'the appended rows would exceed the worksheet limit')
  const inherited = []
  for (let offset = 0; offset < width; offset++) {
    const cell = lastRow === 0 ? undefined : indexer.cell(formatCellRef(lastRow, startColumn + offset))
    inherited.push(cell === undefined ? 0 : Number(xmlAttr(cell, 's') ?? 0))
  }
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
    for (let column = 0; column < width; column++) {
      const value = rows[rowIndex]?.[column]
      const formula = formulas?.[rowIndex]?.[column]
      const cellStyle = styles?.[rowIndex]?.[column]
      const hasValue = value !== undefined && value !== null
      const hasFormula = formula !== undefined && formula !== null && formula !== ''
      if (!hasValue && !hasFormula && cellStyle === undefined) continue
      if (hasValue && hasFormula) fail('INVALID_OPERATION', `operation ${index + 1}: appended row ${rowIndex + 1} has both value and formula in one column`)
      const reference = formatCellRef(startRow + rowIndex, startColumn + column)
      writeCell(context, sheet, root, indexer, reference, {
        ...(hasValue ? { value } : {}),
        ...(hasFormula ? { formula } : {}),
        ...(cellStyle === undefined ? {} : { style: requireStyleObject(cellStyle) }),
        ...(cellStyle === undefined ? { exactStyle: inherited[column] ?? 0 } : {}),
      })
    }
  }
  const bottom = startRow + rows.length - 1
  if (table !== undefined) {
    if (table.range.r2 >= lastRow) {
      setTableRange(table, { ...table.range, r2: bottom })
      saveTable(context.workbook, table)
      context.structural++
      context.structuralParts.add(sheet.partName)
    } else {
      context.warnings.push(`appended below the table "${table.displayName}" without extending it; the sheet already had data outside the table`)
    }
  }
  const filter = xmlChild(root, 'autoFilter')
  const filterRef = filter === undefined ? undefined : xmlAttr(filter, 'ref')
  if (filterRef !== undefined) {
    const parsed = parseRange(filterRef)
    if (parsed.r2 === lastRow) {
      xmlSetAttr(filter, 'ref', formatRange(parsed.r1, parsed.c1, bottom, parsed.c2))
      context.structural++
      context.structuralParts.add(sheet.partName)
    }
  }
  context.warnings.push(`appended ${rows.length} row(s) at row ${startRow}`)
  context.structural++
}

function matrix2D(value, label) {
  if (!Array.isArray(value)) fail('INVALID_OPERATION', `${label} must be a two-dimensional array`)
  for (const row of value) {
    if (!Array.isArray(row)) fail('INVALID_OPERATION', `${label} must be a two-dimensional array`)
  }
  return value
}

function rowHasContent(rowNode) {
  for (const cell of xmlChildren(rowNode, 'c')) {
    if (xmlChild(cell, 'f') !== undefined || xmlChild(cell, 'v') !== undefined || xmlChild(cell, 'is') !== undefined) return true
  }
  return false
}

function applySortOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  if (rangeCellCount(range) > 200_000) fail('INVALID_OPERATION', `operation ${index + 1}: at most 200000 cells can be sorted at once`)
  const { root } = loadSheetRoot(context.workbook, sheet)
  if (mergedRanges(root).some(merged => merged.r1 <= range.r2 && range.r1 <= merged.r2 && merged.c1 <= range.c2 && range.c1 <= merged.c2)) {
    fail('MERGED_RANGE', `operation ${index + 1}: the sort range ${formatRange(range.r1, range.c1, range.r2, range.c2)} contains merged cells`, 'Unmerge the range first; Excel refuses to sort merged cells for the same reason.')
  }
  markDirty(context, sheet, root)
  const headerRows = operation.hasHeader === true ? 1 : 0
  const firstRow = range.r1 + headerRows
  if (firstRow > range.r2) return
  const keys = parseKeyColumns(operation.keys, range, index)
  const indexer = new SheetIndex(root)
  const rows = []
  for (let rowNumber = firstRow; rowNumber <= range.r2; rowNumber++) {
    const cells = new Map()
    const rowNode = indexer.rows.get(rowNumber)
    if (rowNode !== undefined) {
      for (const cell of xmlChildren(rowNode, 'c')) {
        const reference = xmlAttr(cell, 'r')
        if (reference === undefined) continue
        const column = columnToIndex(/^([A-Za-z]{1,3})/u.exec(reference)?.[1] ?? 'A')
        if (column < range.c1 || column > range.c2) continue
        const snapshot = readCellSnapshot(context.workbook, cell)
        const formulaElement = xmlChild(cell, 'f')
        cells.set(column, {
          cell,
          value: snapshot.value,
          formula: formulaElement === undefined ? undefined : xmlText(formulaElement),
        })
      }
    }
    rows.push({ rowNumber, cells })
  }
  rows.sort((left, right) => {
    for (const key of keys) {
      const result = compareCellValues(left.cells.get(key.column)?.value, right.cells.get(key.column)?.value)
      if (result !== 0) return key.order === 'desc' ? -result : result
    }
    return 0
  })
  for (const item of rows) {
    const rowNode = indexer.rows.get(item.rowNumber)
    if (rowNode === undefined) continue
    for (const entry of item.cells.values()) xmlRemoveChild(rowNode, entry.cell)
  }
  for (let offset = 0; offset < rows.length; offset++) {
    const targetRow = firstRow + offset
    const source = rows[offset]
    const rowNode = indexer.ensureRow(targetRow)
    const entries = [...source.cells.entries()].sort((left, right) => left[0] - right[0])
    rowNode.children = entries.map(([column, entry]) => {
      xmlSetAttr(entry.cell, 'r', formatCellRef(targetRow, column))
      if (source.rowNumber !== targetRow && entry.formula !== undefined) {
        const translated = translateFormula(entry.formula, { row: source.rowNumber, col: column }, { row: targetRow, col: column })
        const formulaElement = xmlChild(entry.cell, 'f')
        if (formulaElement !== undefined) {
          formulaElement.children = [xmlTextNode(translated)]
          formulaElement.selfClosing = false
        }
      }
      return entry.cell
    })
    rowNode.selfClosing = rowNode.children.length === 0
  }
  context.structural++
  context.structuralParts.add(sheet.partName)
  context.warnings.push(`sorted ${formatRange(range.r1, range.c1, range.r2, range.c2)} by ${keys.length} key(s)`)
}

function parseKeyColumns(keys, range, index) {
  if (keys === undefined || keys === null) return [{ column: range.c1, order: 'asc' }]
  if (!Array.isArray(keys) || keys.length === 0) fail('INVALID_OPERATION', `operation ${index + 1}: keys must be a non-empty array`)
  return keys.map(key => {
    const entry = key !== null && typeof key === 'object' ? key : { column: key }
    let column
    if (typeof entry.column === 'number') {
      column = range.c1 + entry.column - 1
    } else if (typeof entry.column === 'string') {
      column = /^\d+$/u.test(entry.column) ? range.c1 + Number(entry.column) - 1 : columnToIndex(entry.column)
    } else {
      fail('INVALID_OPERATION', `operation ${index + 1}: each sort key needs a column (letter or 1-based offset)`)
    }
    if (column < range.c1 || column > range.c2) {
      fail('INVALID_OPERATION', `operation ${index + 1}: sort column lies outside the sorted range`)
    }
    const order = entry.order ?? 'asc'
    if (order !== 'asc' && order !== 'desc') fail('INVALID_OPERATION', `operation ${index + 1}: sort order must be "asc" or "desc"`)
    return { column, order }
  })
}

function compareCellValues(left, right) {
  const blank = value => value === null || value === undefined || value === ''
  const leftBlank = blank(left)
  const rightBlank = blank(right)
  if (leftBlank && rightBlank) return 0
  if (leftBlank) return 1
  if (rightBlank) return -1
  if (typeof left === 'number' && typeof right === 'number') return left === right ? 0 : left < right ? -1 : 1
  if (typeof left === 'number') return -1
  if (typeof right === 'number') return 1
  if (typeof left === 'boolean' && typeof right === 'boolean') return left === right ? 0 : left ? 1 : -1
  const leftText = String(left)
  const rightText = String(right)
  const result = leftText.localeCompare(rightText, 'en', { sensitivity: 'base', numeric: true })
  return result === 0 ? 0 : result < 0 ? -1 : 1
}

function mergedRanges(root) {
  const container = xmlChild(root, 'mergeCells')
  if (container === undefined) return []
  const ranges = []
  for (const element of xmlChildren(container, 'mergeCell')) {
    const reference = xmlAttr(element, 'ref')
    if (reference === undefined) continue
    try {
      ranges.push(parseRange(reference))
    } catch { /* ignore malformed merge */ }
  }
  return ranges
}

function applyDedupeOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  if (rangeCellCount(range) > 200_000) fail('INVALID_OPERATION', `operation ${index + 1}: at most 200000 cells can be checked at once`)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const headerRows = operation.hasHeader === true ? 1 : 0
  const firstRow = range.r1 + headerRows
  const keys = operation.keys === undefined
    ? Array.from({ length: range.c2 - range.c1 + 1 }, (_, offset) => ({ column: range.c1 + offset, order: 'asc' }))
    : parseKeyColumns(operation.keys, range, index)
  const keep = operation.keep ?? 'first'
  if (keep !== 'first' && keep !== 'last') fail('INVALID_OPERATION', `operation ${index + 1}: keep must be "first" or "last"`)
  const indexer = new SheetIndex(root)
  const seen = new Map()
  const duplicates = []
  for (let rowNumber = firstRow; rowNumber <= range.r2; rowNumber++) {
    const signature = keys.map(key => {
      const cell = indexer.cell(formatCellRef(rowNumber, key.column))
      const snapshot = readCellSnapshot(context.workbook, cell)
      return signatureOf(snapshot.value)
    }).join('\u0000')
    if (seen.has(signature)) {
      if (keep === 'last') {
        duplicates.push(seen.get(signature))
        seen.set(signature, rowNumber)
      } else {
        duplicates.push(rowNumber)
      }
    } else {
      seen.set(signature, rowNumber)
    }
  }
  if (duplicates.length === 0) return
  duplicates.sort((left, right) => right - left)
  let removed = 0
  let blockStart = duplicates[0]
  let blockEnd = duplicates[0]
  const blocks = []
  for (const rowNumber of duplicates.slice(1)) {
    if (rowNumber === blockStart - 1) blockStart = rowNumber
    else {
      blocks.push({ start: blockStart, end: blockEnd })
      blockStart = rowNumber
      blockEnd = rowNumber
    }
    blockEnd = Math.max(blockEnd, rowNumber)
  }
  blocks.push({ start: blockStart, end: blockEnd })
  for (const block of blocks) {
    const stats = applyStructuralEdit(context.workbook, sheet, {
      axis: 'row', mode: 'delete', start: block.start, count: block.end - block.start + 1,
    })
    removed += block.end - block.start + 1
    context.warnings.push(...stats.warnings)
  }
  context.structural++
  context.structuralParts.add(sheet.partName)
  context.warnings.push(`removed ${removed} duplicate row(s) from ${formatRange(range.r1, range.c1, range.r2, range.c2)}`)
}

function signatureOf(value) {
  if (value === null || value === undefined) return 'blank'
  if (typeof value === 'number') return `n:${value}`
  if (typeof value === 'boolean') return `b:${value}`
  return `s:${String(value)}`
}

function applyReplaceOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  const find = operation.find
  if (typeof find !== 'string' || find === '') fail('INVALID_OPERATION', `operation ${index + 1}: replace needs a non-empty find string`)
  const replacement = operation.replace === undefined || operation.replace === null ? '' : String(operation.replace)
  const target = operation.target ?? 'both'
  if (!['values', 'formulas', 'both'].includes(target)) fail('INVALID_OPERATION', `operation ${index + 1}: target must be "values", "formulas" or "both"`)
  const options = {
    matchCase: operation.matchCase === true,
    wholeCell: operation.wholeCell === true,
    regex: operation.regex === true,
  }
  let pattern
  if (options.regex) {
    try {
      pattern = new RegExp(find, options.matchCase ? 'gu' : 'giu')
    } catch (error) {
      fail('INVALID_OPERATION', `operation ${index + 1}: invalid regular expression: ${error instanceof Error ? error.message : String(error)}`)
    }
  }
  let range = null
  if (operation.range !== undefined && operation.range !== null && String(operation.range).trim() !== '') range = sheetRange(operation, index)
  if (range !== null && rangeCellCount(range) > 200_000) fail('INVALID_OPERATION', `operation ${index + 1}: at most 200000 cells can be replaced at once`)
  const numericFind = find.trim() !== '' && Number.isFinite(Number(find)) ? Number(find) : null
  let replaced = 0
  for (const [reference, cell] of indexer.cells) {
    const parsed = parseCellRef(reference)
    if (range !== null && (parsed.row < range.r1 || parsed.row > range.r2 || parsed.col < range.c1 || parsed.col > range.c2)) continue
    const snapshot = readCellSnapshot(context.workbook, cell)
    if (target !== 'values' && snapshot.formula !== undefined) {
      const next = substituteText(snapshot.formula, find, replacement, { ...options, pattern })
      if (next !== snapshot.formula) {
        if (next.trim() === '') fail('INVALID_VALUE', `replacing in the formula at ${reference} would leave it empty`)
        writeCell(context, sheet, root, indexer, reference, { formula: next })
        replaced++
      }
      continue
    }
    if (target === 'formulas') continue
    if (typeof snapshot.value === 'string') {
      const next = substituteText(snapshot.value, find, replacement, { ...options, pattern })
      if (next !== snapshot.value) {
        writeCell(context, sheet, root, indexer, reference, { value: next })
        replaced++
      }
    } else if (typeof snapshot.value === 'number' && numericFind !== null && snapshot.value === numericFind) {
      const numericReplacement = Number(replacement)
      writeCell(context, sheet, root, indexer, reference, { value: Number.isFinite(numericReplacement) && replacement.trim() !== '' ? numericReplacement : replacement })
      replaced++
    }
  }
  if (replaced === 0) {
    context.warnings.push(`no cell in ${range === null ? `"${sheet.name}"` : formatRange(range.r1, range.c1, range.r2, range.c2)} matched ${JSON.stringify(find)}`)
    return
  }
  context.structuralParts.add(sheet.partName)
  context.warnings.push(`replaced ${replaced} cell(s)`)
}

function substituteText(text, find, replacement, options) {
  if (options.regex) return text.replace(options.pattern, replacement)
  if (options.wholeCell) {
    if (options.matchCase) return text === find ? replacement : text
    return text.toLowerCase() === find.toLowerCase() ? replacement : text
  }
  if (options.matchCase) return text.split(find).join(replacement)
  const escaped = find.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&')
  return text.replace(new RegExp(escaped, 'giu'), () => replacement)
}

/* ------------------------------------------------------------------ */
/* transaction                                                         */
/* ------------------------------------------------------------------ */

/**
 * Apply operations to one in-memory package and validate the result, without
 * touching the disk. `performEdit` uses this for normal `.xlsx` edits; the
 * legacy `.xls` path uses it after the Office engine converted the source, so
 * both share exactly one implementation of the edit semantics.
 *
 * @param {{
 *   buffer: Buffer, filePath: string, operations: any[], version?: string,
 *   recalc?: boolean, calculate?: boolean
 * }} request
 * @returns {{unchanged: boolean, result: any, savedBuffer?: Buffer, reopened?: any, applied?: any}}
 */
export function planEdit(request) {
  const filePath = request.filePath
  const buffer = request.buffer
  const extension = path.extname(filePath).toLowerCase()
  if (!EDITABLE_EXTENSIONS.has(extension)) {
    fail('UNSUPPORTED_FORMAT', `cannot edit "${filePath}": unsupported extension ${extension || '(none)'}`, 'Supported formats are .xlsx, .xlsm, .xltx and .xltm. Convert .xls, .xlsb or .ods to .xlsx first.')
  }
  const version = request.version ?? versionOf(buffer)
  const workbook = openWorkbook(buffer, { filePath })
  if (workbook.signed) {
    fail('SIGNED_WORKBOOK', `refusing to edit "${filePath}": the workbook is digitally signed`, 'Remove the signature or edit a copy.')
  }
  const featuresBefore = workbook.featureCounts()
  const applied = applyOperations(workbook, request.operations, { recalc: request.recalc !== false })
  if (applied.changes.length === 0 && applied.structural === 0) {
    return {
      unchanged: true,
      result: {
        ok: true, dryRun: false, path: filePath, version, bytes: buffer.length,
        backup: null, changes: { cells: 0, formulas: 0, styles: 0, structural: 0, operations: request.operations.length },
        diff: [], warnings: applied.warnings, featuresBefore, featuresAfter: featuresBefore,
        unchanged: true,
      },
    }
  }
  const saved = workbook.save()
  const reopened = validatePackage(saved.buffer, applied.changes.map(change => change.partName))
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
  const nameOfPart = partName => workbook.listSheets().find(item => item.partName === partName)?.name ?? partName
  const diff = applied.changes.slice(0, MAX_DIFF).map(change => ({
    sheet: nameOfPart(change.partName),
    ref: change.ref,
    from: compactSnapshot(change.before),
    to: compactSnapshot(change.after),
  }))
  const result = {
    ok: true,
    dryRun: false,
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
  if (request.calculate === true || applied.formulasWritten > 0) {
    result.calculation = summarizeCalculation(reopened, applied.changes)
  }
  return { unchanged: false, result, savedBuffer: saved.buffer, reopened, applied }
}

/**
 * Edit a workbook file on disk.
 * @param {{
 *   filePath: string, operations: any[], cwd?: string, dryRun?: boolean,
 *   backup?: boolean, expectVersion?: string, recalc?: boolean, calculate?: boolean,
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
    const planned = planEdit({
      buffer,
      filePath,
      operations: request.operations,
      version,
      recalc: request.recalc,
      calculate: request.calculate,
    })
    const result = planned.result
    result.dryRun = request.dryRun === true
    result.previousVersion = version
    if (planned.unchanged) return result
    if (request.dryRun === true) {
      // A dry run changes nothing on disk, so it must report the current
      // version and size; the hypothetical result is clearly labelled.
      result.version = version
      result.bytes = buffer.length
      result.wouldBeVersion = versionOf(planned.savedBuffer)
      result.wouldBeBytes = planned.savedBuffer.length
      const preview = buildDryRunPreview(planned.reopened, planned.applied.changes)
      if (preview !== undefined) result.preview = preview
      if (request.previewFile === true) result.previewPath = await writePreviewFile(filePath, planned.savedBuffer)
      return result
    }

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
      await writeFileAtomic(filePath, planned.savedBuffer)
    } catch (error) {
      if (backupRecord !== null) await removeBackup(backupRecord.path)
      throw asXlsxError(error, 'WRITE_FAILED')
    }
    try {
      const committed = await fs.readFile(filePath)
      if (versionOf(committed) !== versionOf(planned.savedBuffer)) {
        fail('WRITE_VERIFY_FAILED', `the written file hash does not match (expected ${versionOf(planned.savedBuffer)}, got ${versionOf(committed)})`)
      }
      const reopenedCommitted = validatePackage(committed, [...planned.applied.changes.map(change => change.sheet)])
      validateChanges(reopenedCommitted, planned.applied.changes)
    } catch (error) {
      await writeFileAtomic(filePath, buffer)
      if (backupRecord !== null) await removeBackup(backupRecord.path)
      throw asXlsxError(error, 'WRITE_VERIFY_FAILED')
    }
    result.backup = backupRecord?.path ?? null
    result.fileStat = { bytes: planned.savedBuffer.length, mode: stat.mode & 0o777 }
    return result
  })
}

/**
 * Write an already planned edit to a new `.xlsx` destination. Used for legacy
 * `.xls` sources: the Office engine converted them, the OOXML engine edited the
 * conversion, and the result is saved beside the source (or at `saveAs`).
 *
 * @param {{
 *   sourcePath: string, destination: string, savedBuffer: Buffer, expectedVersion?: string,
 *   overwrite?: boolean, maxFileBytes?: number, backup?: boolean, backupDir?: string,
 *   keepBackups?: number, backupMaxAgeDays?: number, cwd?: string
 * }} request
 */
export async function writeConvertedResult(request) {
  const destination = resolveFilePath(request.destination, request.cwd)
  const maxBytes = request.maxFileBytes ?? 64 * 1024 * 1024
  const identity = await fileIdentity(destination)
  return withFileLock(identity, async () => {
    let previous = null
    let existed = false
    try {
      const stat = await fs.stat(destination)
      if (stat.isFile()) {
        if (request.overwrite !== true) {
          fail('OUTPUT_EXISTS', `"${destination}" already exists`, 'Pass overwrite:true to replace it, or choose another saveAs path.')
        }
        existed = true
        previous = await fs.readFile(destination)
        if (previous.length > maxBytes) fail('FILE_TOO_LARGE', `"${destination}" is ${previous.length} bytes; the configured limit is ${maxBytes} bytes`)
      }
    } catch (error) {
      if (error instanceof Error && /** @type {any} */ (error).code !== 'ENOENT') throw error
    }
    if (request.expectedVersion !== undefined && request.expectedVersion !== null) {
      const current = await fs.readFile(resolveFilePath(request.sourcePath, request.cwd))
      const currentVersion = versionOf(current)
      if (String(request.expectedVersion) !== currentVersion) {
        fail('VERSION_CONFLICT', `"${request.sourcePath}" changed while the edit was being prepared (expected ${request.expectedVersion}, current ${currentVersion})`, 'Re-read the workbook and retry the edit.')
      }
    }
    let backupRecord = null
    if (existed && request.backup !== false) {
      backupRecord = await createBackup(destination, previous, {
        version: versionOf(previous),
        backupDir: request.backupDir,
        keep: request.keepBackups,
        maxAgeDays: request.backupMaxAgeDays,
      })
    }
    try {
      await writeFileAtomic(destination, request.savedBuffer)
      const committed = await fs.readFile(destination)
      if (versionOf(committed) !== versionOf(request.savedBuffer)) {
        fail('WRITE_VERIFY_FAILED', `the written file hash does not match (expected ${versionOf(request.savedBuffer)}, got ${versionOf(committed)})`)
      }
      validatePackage(committed, [])
    } catch (error) {
      if (existed && previous !== null) {
        await writeFileAtomic(destination, previous).catch(() => {})
      } else {
        await fs.unlink(destination).catch(() => {})
      }
      throw asXlsxError(error, 'WRITE_FAILED')
    }
    return {
      path: destination,
      version: versionOf(request.savedBuffer),
      bytes: request.savedBuffer.length,
      backup: backupRecord?.path ?? null,
      replaced: existed,
    }
  })
}

/**
 * Evaluate the formulas that live on the edited sheets so the caller learns
 * whether the workbook still agrees with itself.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any[]} changes
 */
function summarizeCalculation(workbook, changes) {
  const names = [...new Set(changes.map(change => workbook.listSheets().find(item => item.partName === change.partName)?.name).filter(Boolean))]
  const sheetNames = names.length > 0 ? names : workbook.listSheets().map(sheet => sheet.name)
  const evaluated = evaluateWorkbook(workbook, { sheets: sheetNames })
  return {
    checked: evaluated.checked,
    calculated: evaluated.calculated.slice(0, 200).map(entry => ({ sheet: entry.sheet, ref: entry.ref, value: entry.value })),
    calculatedTruncated: Math.max(0, evaluated.calculated.length - 200),
    mismatch: evaluated.mismatch.slice(0, 100),
    mismatchTruncated: Math.max(0, evaluated.mismatch.length - 100),
    unsupported: evaluated.unsupported.slice(0, 20),
    unsupportedCount: evaluated.unsupported.length,
    truncated: evaluated.truncated,
  }
}

/**
 * Read the would-be result of a dry run straight out of the serialized package
 * so the model can check values before anything touches the disk.
 * @param {import('./workbook.js').Workbook} workbook a reopened would-be package
 * @param {any[]} changes
 */
function buildDryRunPreview(workbook, changes) {
  const grouped = new Map()
  for (const change of changes) {
    if (!grouped.has(change.partName)) grouped.set(change.partName, [])
    grouped.get(change.partName).push(change.ref)
  }
  const sheets = []
  for (const [partName, refs] of grouped) {
    const sheet = workbook.listSheets().find(item => item.partName === partName)
    if (sheet === undefined || sheet.kind !== 'worksheet') continue
    let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0
    for (const reference of refs) {
      const parsed = parseCellRef(reference)
      r1 = Math.min(r1, parsed.row)
      c1 = Math.min(c1, parsed.col)
      r2 = Math.max(r2, parsed.row)
      c2 = Math.max(c2, parsed.col)
    }
    if (!Number.isFinite(r1)) continue
    // A broad edit (a whole column, a big block) would produce a useless
    // matrix: preview at most 1200 cells starting at the first change.
    const range = formatRange(r1, c1, Math.min(r2, r1 + 199), Math.min(c2, c1 + 11))
    const read = readWorkbookRange(workbook, {
      sheet: sheet.name,
      range,
      maxCells: 1200,
      include: ['formulas'],
      styleDetail: 'none',
    }, { path: '', bytes: 0, version: '' })
    sheets.push({
      sheet: sheet.name,
      range: read.range,
      values: read.values,
      ...(read.formulas === undefined ? {} : { formulas: read.formulas }),
      ...(read.truncated === true ? { truncated: true } : {}),
      ...(read.empty === true ? { empty: true } : {}),
    })
  }
  if (sheets.length === 0) return undefined
  return {
    sheets,
    note: 'preview is read from the would-be package; nothing was written',
  }
}

/**
 * Write the would-be result next to the system temp directory so a rendering
 * tool can screenshot it before the real edit is committed.
 * @param {string} filePath
 * @param {Buffer} buffer
 */
async function writePreviewFile(filePath, buffer) {
  const directory = path.join(os.tmpdir(), 'dsh-xlsx', 'previews')
  await fs.mkdir(directory, { recursive: true })
  const extension = path.extname(filePath) || '.xlsx'
  const target = path.join(directory, `${path.basename(filePath, extension)}-${versionOf(buffer)}${extension}`)
  await fs.writeFile(target, buffer)
  return target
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
 * @param {string[]} [editedParts]
 */
export function validatePackage(buffer, editedParts = []) {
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
  for (const identifier of new Set(editedParts)) {
    const sheet = workbook.listSheets().find(item => item.partName === identifier || item.name === identifier)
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
    if (!grouped.has(change.partName)) grouped.set(change.partName, [])
    grouped.get(change.partName).push(change)
  }
  for (const [partName, records] of grouped) {
    const sheet = workbook.listSheets().find(item => item.partName === partName)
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
        fail('VALIDATE_FAILED', `package validation failed for ${sheet.name}!${record.ref}: expected ${JSON.stringify(expected)}, found ${JSON.stringify(actual)}`)
      }
    }
  }
}
