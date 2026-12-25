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
import { XlsxError, fail, asXlsxError } from './errors.js'
import { fileIdentity, readFileBounded, resolveFilePath, statRegularFile, versionOf, withFileLock, writeFileAtomic } from './fsutil.js'
import { openWorkbook, relsPathFor, insertWorksheetElement } from './workbook.js'
import { applyStructuralEdit } from './structure.js'
import {
  applyAutoFilter, applyColumns, applyFreeze, applyLayout, applyMerge, applyRows, applyUnmerge,
  readCellSnapshot, scanSheetCells, setCellContent, setCellStyle, clearCellContent,
  loadSheetRoot, ensureSheetData, updateDimension, SheetIndex, mergedRangeAt,
  expandSharedFormulaGroup, assertNotInArrayFormula, setCellCachedValue, usedRange,
} from './sheet.js'
import { attr as xmlAttr, child as xmlChild, children as xmlChildren, el as xmlElement, getText as xmlText, removeChild as xmlRemoveChild, setAttr as xmlSetAttr, text as xmlTextNode } from './xml.js'
import { colorAttributes, isDateFormatCode } from './styles.js'
import { parseCellRef, parseLineSelection, parseRange, formatRange, rangeCellCount, formatCellRef, columnToIndex, rangesOverlap } from './refs.js'
import { isIsoDateString, isoToSerial } from './values.js'
import { findTable, saveTable, setTableRange } from './tables.js'
import { translateFormula } from './formula.js'
import { evaluateWorkbook, supportedFunctions } from './evaluate.js'
import { readWorkbookRange } from './read.js'
import { applyComments } from './comments.js'
import { applyPageSetup } from './page.js'
import { applyChart, applySparkline } from './charts.js'
import { analyzeWorkbook } from './analyze.js'
import { profileWorkbook } from './profile.js'
import { buildFormatTableOperations } from './design.js'
import { normalizeConditionalFormat, normalizeDataValidation } from './rules.js'
import { applyTableOperation } from './table-ops.js'
import { recommendedColumnWidths, recommendedRowHeights } from './layout.js'
import os from 'node:os'

const EDITABLE_EXTENSIONS = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm'])
const MAX_SET_CELLS = 200_000
const MAX_DIFF = 50
const MAX_REFERENCE_CHANGES = 500
const SHEET_SCOPED_OPERATIONS = new Set([
  'set', 'style', 'styleFrom', 'formatTable', 'clear', 'merge', 'unmerge',
  'column', 'row', 'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns',
  'append', 'fillDown', 'fillRight', 'sort', 'dedupe', 'replace', 'freeze',
  'autofilter', 'layout', 'dataValidation', 'conditionalFormat', 'protect',
  'hyperlink', 'comment', 'pageSetup', 'table', 'chart', 'sparkline',
  'autoFitColumns', 'autoFitRows',
])
// Structural operations that can change cell addresses, formula meaning or
// structured references. Presentation-only structure (widths, freeze, filter,
// page setup, charts, protection, comments) must not discard valid caches.
const CACHE_STRUCTURAL_OPERATIONS = new Set([
  'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'sort', 'dedupe',
  'merge', 'unmerge', 'table', 'sheet', 'defineName', 'formatTable',
])

/**
 * Apply operations to an open workbook.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any[]} operations
 * @param {{recalc?: boolean, dryRun?: boolean}} [options]
 */
export function applyOperations(workbook, operations, options = {}) {
  if (!Array.isArray(operations) || operations.length === 0) fail('INVALID_OPERATION', 'operations must be a non-empty array')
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
    executedOperations: [],
    dateConversions: [],
    structuralImpact: [],
    referenceChanges: [],
    referenceChangeSummary: { references: 0, parts: new Set(), byKind: {} },
  }
  operations.forEach((operation, index) => {
    if (operation === null || typeof operation !== 'object' || Array.isArray(operation)) {
      fail('INVALID_OPERATION', `operation ${index + 1} must be an object`)
    }
    const name = operation.op
    try {
      if (name === 'formatTable') {
        const target = sheetFor(context, operation, index)
        const plan = buildFormatTableOperations(context.workbook, target, operation)
        for (const generated of plan.operations) executeSingleOperation(context, generated, index)
        for (const warning of plan.summary.warnings ?? []) context.warnings.push(warning)
      } else {
        executeSingleOperation(context, operation, index)
      }
      const resolvedSheet = SHEET_SCOPED_OPERATIONS.has(name)
        ? context.workbook.findSheet(operation.sheet)
        : undefined
      context.executedOperations.push({
        index: index + 1,
        op: name,
        ...(resolvedSheet === undefined ? {} : { sheet: resolvedSheet.name }),
        ...(resolvedSheet !== undefined && operation.sheet !== resolvedSheet.name ? { requestedSheet: operation.sheet } : {}),
        ...(typeof operation.range === 'string' ? { range: operation.range } : {}),
        ...(name === 'sheet' && typeof operation.name === 'string' ? { name: operation.name } : {}),
        ...(name === 'sheet' && typeof operation.newName === 'string' ? { newName: operation.newName } : {}),
        ...(name === 'sheet' && Array.isArray(operation.sheets) ? { sheets: [...operation.sheets] } : {}),
      })
    } catch (error) {
      const wrapped = withOperationContext(error, index)
      if (wrapped !== null && typeof wrapped === 'object') {
        const existing = wrapped.details !== null && typeof wrapped.details === 'object' ? wrapped.details : {}
        const stagedOperations = [...context.executedOperations]
        wrapped.details = {
          ...existing,
          applied: false,
          committed: false,
          rolledBack: stagedOperations.length > 0,
          phase: stagedOperations.length > 0 ? 'staged' : 'preflight',
          failedOperation: index + 1,
          totalOperations: operations.length,
          stagedOperations,
          executedOperations: [],
        }
      }
      throw wrapped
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
  const cacheStructural = context.structural > 0
    && operations.some(operation => CACHE_STRUCTURAL_OPERATIONS.has(operation.op))
  const invalidatedFormulaCaches = options.recalc === false || !(contentTouched || cacheStructural)
    ? 0
    : invalidateDependentCaches(workbook, {
        changes,
        structural: cacheStructural ? 1 : 0,
      })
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
  if (context.dateConversions.length > 0) {
    const samples = context.dateConversions.slice(0, 5).map(entry => `${entry.sheet}!${entry.ref}`).join(', ')
    context.warnings.push(`converted ${context.dateConversions.length} ISO date string(s) to Excel date serials (${samples}${context.dateConversions.length > 5 ? ', ...' : ''}); pass valueType:"text" to keep them as text`)
  }
  return {
    changes,
    warnings: context.warnings,
    structural: context.structural,
    formulasWritten: context.formulasWritten,
    stylesCreated: context.styles.created,
    formulaTouched: formulaChanged,
    executedOperations: context.executedOperations,
    dateConversions: context.dateConversions,
    structuralImpact: context.structuralImpact,
    invalidatedFormulaCaches,
    referenceChanges: context.referenceChanges.slice(0, MAX_REFERENCE_CHANGES),
    referenceChangesTruncated: context.referenceChanges.length > MAX_REFERENCE_CHANGES,
    referenceChangeSummary: {
      references: context.referenceChangeSummary.references,
      parts: [...context.referenceChangeSummary.parts],
      byKind: { ...context.referenceChangeSummary.byKind },
    },
  }
}

/**
 * Remove cached results from formulas that (transitively) depend on a changed
 * input. A stale cached value is worse than no cache: readers of the workbook
 * would otherwise keep seeing the pre-edit answer until Excel recalculates.
 * Structural edits use the conservative whole-workbook fallback.
 */
function invalidateDependentCaches(workbook, request) {
  if (request.structural > 0) return clearAllFormulaCaches(workbook)
  const dirty = new Map()
  const addDirty = (sheetName, ref) => {
    const key = sheetName.toLowerCase()
    let bucket = dirty.get(key)
    if (bucket === undefined) {
      bucket = new Map()
      dirty.set(key, bucket)
    }
    bucket.set(ref, parseCellRef(ref))
  }
  const currentNameOfPart = partName => workbook.listSheets().find(sheet => sheet.partName === partName)?.name
  for (const change of request.changes ?? []) {
    if (change.before.value === change.after.value && change.before.formula === change.after.formula) continue
    const sheetName = currentNameOfPart(change.partName)
    if (sheetName === undefined) return clearAllFormulaCaches(workbook)
    addDirty(sheetName, change.ref)
  }
  if (dirty.size === 0) return 0
  let analysis
  try {
    analysis = analyzeWorkbook(workbook, {
      include: ['dependencies'],
      maxEntries: 5000,
      maxCells: Number.MAX_SAFE_INTEGER,
      maxReferences: 500,
    })
  } catch {
    return clearAllFormulaCaches(workbook)
  }
  const dependencies = analysis.dependencies
  if (analysis.scope?.truncated || dependencies === undefined || dependencies.formulasTruncated === true
    || (dependencies.formulas?.length ?? 0) >= 5000) {
    return clearAllFormulaCaches(workbook)
  }
  const records = []
  let definedNames = []
  try { definedNames = workbook.getDefinedNames() ?? [] } catch { definedNames = [] }
  const structuredNames = new Set(definedNames
    .filter(entry => String(entry.text ?? '').includes('['))
    .map(entry => String(entry.name ?? '').toUpperCase()))
  for (const entry of dependencies.formulas ?? []) {
    if (entry.referencesTruncated === true) return clearAllFormulaCaches(workbook)
    // The static dependency report does not expand structured table references
    // or dynamic reference functions. If one appears, clear every cache rather
    // than risk leaving a dependent formula stale.
    if (String(entry.formula ?? '').includes('[')
      || (entry.functions ?? []).some(name => name === 'INDIRECT' || name === 'OFFSET')
      || (entry.names ?? []).some(name => structuredNames.has(String(name).toUpperCase()))) {
      return clearAllFormulaCaches(workbook)
    }
    const references = []
    for (const reference of entry.references ?? []) {
      if (reference.missingSheet === true) continue
      let range
      try { range = parseRange(reference.ref) } catch { return clearAllFormulaCaches(workbook) }
      references.push({ sheet: String(reference.sheet).toLowerCase(), range })
    }
    records.push({ sheet: entry.sheet, ref: entry.ref, key: `${entry.sheet}\u0000${entry.ref}`, references })
  }
  const intersectsDirty = references => {
    for (const reference of references) {
      const bucket = dirty.get(reference.sheet)
      if (bucket === undefined) continue
      for (const cell of bucket.values()) {
        if (cell.row >= reference.range.r1 && cell.row <= reference.range.r2
          && cell.col >= reference.range.c1 && cell.col <= reference.range.c2) return true
      }
    }
    return false
  }
  const affected = new Set()
  let changed = true
  while (changed) {
    changed = false
    for (const record of records) {
      if (affected.has(record.key) || !intersectsDirty(record.references)) continue
      affected.add(record.key)
      addDirty(record.sheet, record.ref)
      changed = true
    }
  }
  return clearFormulaCaches(workbook, records.filter(record => affected.has(record.key)))
}

function clearAllFormulaCaches(workbook) {
  const entries = []
  for (const sheet of workbook.listSheets()) {
    if (sheet.kind !== 'worksheet' || !workbook.hasPart(sheet.partName)) continue
    let root
    try { root = loadSheetRoot(workbook, sheet).root } catch { continue }
    const sheetData = xmlChild(root, 'sheetData')
    if (sheetData === undefined) continue
    for (const row of xmlChildren(sheetData, 'row')) {
      for (const cell of xmlChildren(row, 'c')) {
        if (xmlChild(cell, 'f') === undefined) continue
        const reference = xmlAttr(cell, 'r')
        if (reference === undefined) continue
        entries.push({ sheet: sheet.name, ref: reference })
      }
    }
  }
  return clearFormulaCaches(workbook, entries)
}

function clearFormulaCaches(workbook, entries) {
  if (entries.length === 0) return 0
  const grouped = new Map()
  for (const entry of entries) {
    if (!grouped.has(entry.sheet)) grouped.set(entry.sheet, [])
    grouped.get(entry.sheet).push(entry.ref)
  }
  let cleared = 0
  for (const [sheetName, references] of grouped) {
    const sheet = workbook.listSheets().find(item => item.name === sheetName && item.kind === 'worksheet')
    if (sheet === undefined) continue
    let root
    try { root = loadSheetRoot(workbook, sheet).root } catch { continue }
    const indexer = new SheetIndex(root)
    let touched = false
    for (const reference of references) {
      const cell = indexer.cell(reference)
      if (cell === undefined || xmlChild(cell, 'f') === undefined) continue
      if (xmlChild(cell, 'v') === undefined && xmlAttr(cell, 't') === undefined) continue
      if (setCellCachedValue(cell, null)) {
        cleared++
        touched = true
      }
    }
    if (touched) workbook.markSheetDirty(sheet, root)
  }
  return cleared
}

/** Execute one edit operation against the shared transaction context. */
function executeSingleOperation(context, operation, index) {
  const name = operation.op
  switch (name) {
    case 'set': applySet(context, operation, index); break
    case 'style': applyStyle(context, operation, index); break
    case 'styleFrom': applyStyleFromOperation(context, operation, index); break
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
    case 'fillDown': applyFillOperation(context, operation, index, 'down'); break
    case 'fillRight': applyFillOperation(context, operation, index, 'right'); break
    case 'sort': applySortOperation(context, operation, index); break
    case 'dedupe': applyDedupeOperation(context, operation, index); break
    case 'replace': applyReplaceOperation(context, operation, index); break
    case 'freeze': applyFreezeOperation(context, operation, index); break
    case 'autofilter': applyAutoFilterOperation(context, operation, index); break
    case 'layout': applyLayoutOperation(context, operation, index); break
    case 'sheet': applySheetOperation(context, operation, index); break
    case 'defineName': applyDefineNameOperation(context, operation, index); break
    case 'dataValidation': applyDataValidationOperation(context, operation, index); break
    case 'conditionalFormat': applyConditionalFormatOperation(context, operation, index); break
    case 'protect': applyProtectOperation(context, operation, index); break
    case 'hyperlink': applyHyperlinkOperation(context, operation, index); break
    case 'comment': applyCommentOperation(context, operation, index); break
    case 'pageSetup': applyPageSetupOperation(context, operation, index); break
    case 'table': applyTableOperationEdit(context, operation, index); break
    case 'chart': applyChartOperation(context, operation, index); break
    case 'sparkline': applySparklineOperation(context, operation, index); break
    case 'autoFitColumns': applyAutoFitColumnsOperation(context, operation, index); break
    case 'autoFitRows': applyAutoFitRowsOperation(context, operation, index); break
    default:
      fail('INVALID_OPERATION', `operation ${index + 1} has unknown op ${JSON.stringify(name)}; expected set, style, styleFrom, clear, merge, unmerge, column, row, insertRows, deleteRows, insertColumns, deleteColumns, append, fillDown, fillRight, sort, dedupe, replace, freeze, autofilter, layout, sheet, defineName, dataValidation, conditionalFormat, protect, hyperlink, comment, pageSetup, table, chart, sparkline, autoFitColumns, autoFitRows or formatTable`)
  }
}

/** Prefix an operation failure with its 1-based operation index once. */
function withOperationContext(error, index) {
  const prefix = `operation ${index + 1}:`
  if (error instanceof XlsxError) {
    if (error.message.startsWith(prefix)) return error
    return new XlsxError(error.code, `${prefix} ${error.message}`, {
      cause: error,
      hint: error.hint,
      retryable: error.retryable,
      details: error.details,
      zh: error.zh === undefined ? undefined : `${prefix} ${error.zh}`,
      zhHint: error.zhHint,
    })
  }
  const message = error instanceof Error ? error.message : String(error)
  if (message.startsWith(prefix)) return error
  return new Error(`${prefix} ${message}`, { cause: error })
}

function sheetFor(context, operation, index) {
  const target = operation.sheet
  if (target === undefined || target === null || (typeof target === 'string' && target.trim() === '')) {
    fail('INVALID_OPERATION', `${String(operation.op)} requires an explicit sheet; worksheet writes never fall back to the first visible sheet`)
  }
  try {
    return context.workbook.requireWorksheet(target)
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
  const formulaLikeValues = []

  const hasBlock = operation.values !== undefined || operation.formulas !== undefined || operation.styles !== undefined
  if (hasBlock) {
    const range = sheetRange(operation, index)
    if (rangeCellCount(range) > MAX_SET_CELLS) {
      fail('INVALID_OPERATION', `operation ${index + 1}: at most ${MAX_SET_CELLS} cells can be written in one block; split the range into smaller writes`)
    }
    const width = range.c2 - range.c1 + 1
    const height = range.r2 - range.r1 + 1
    const values = matrix(operation.values, height, width, `operation ${index + 1}: values`)
    const formulas = matrix(operation.formulas, height, width, `operation ${index + 1}: formulas`)
    const styles = operation.styles === undefined ? undefined : matrix(operation.styles, height, width, `operation ${index + 1}: styles`)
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
        if (hasValue && operation.valueType !== 'text' && typeof value === 'string' && value.trimStart().startsWith('=')) {
          formulaLikeValues.push(`${sheet.name}!${reference}`)
        }
        writeCell(context, sheet, root, indexer, reference, {
          ...(hasValue ? { value } : {}),
          ...(hasValue ? { valueType: operation.valueType } : {}),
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
      if (hasValue && (entry.valueType ?? operation.valueType) !== 'text' && typeof entry.value === 'string' && entry.value.trimStart().startsWith('=')) {
        formulaLikeValues.push(`${sheet.name}!${reference}`)
      }
      writeCell(context, sheet, root, indexer, reference, {
        ...(hasValue ? { value: entry.value } : {}),
        ...(hasValue && (entry.valueType !== undefined || operation.valueType !== undefined) ? { valueType: entry.valueType ?? operation.valueType } : {}),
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
  if (formulaLikeValues.length > 0) {
    const samples = formulaLikeValues.slice(0, 5).join(', ')
    context.warnings.push(`${formulaLikeValues.length} value(s) starting with "=" were stored as text (${samples}${formulaLikeValues.length > 5 ? ', ...' : ''}); use formulas/cell.formula for formulas or valueType:"text" if literal text is intentional`)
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
  const writesStyle = spec.baseStyle !== undefined || spec.style !== undefined || spec.exactStyle !== undefined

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
  try {
    if (spec.baseStyle !== undefined) {
      targetXf = context.styles.resolve(spec.baseStyle, targetXf, 'merge').index
    }
    if (spec.style !== undefined) {
      targetXf = context.styles.resolve(spec.style, targetXf, 'merge').index
    }
  } catch (error) {
    throw styleContextError(error, sheet.name, reference)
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
    const coerced = coerceValue(context, spec.value, targetXf, {
      valueType: spec.valueType,
      sheet: sheet.name,
      reference,
    })
    if (coerced.needsDateStyle) {
      try {
        targetXf = context.styles.resolve({ numFmt: 'yyyy-mm-dd' }, targetXf, 'merge').index
      } catch (error) {
        throw styleContextError(error, sheet.name, reference)
      }
    }
    if (coerced.date === true) {
      context.dateConversions.push({
        sheet: sheet.name,
        ref: reference,
        writtenType: 'date',
        source: typeof spec.value === 'string' ? spec.value : undefined,
        serial: coerced.value,
      })
    }
    setCellContent(target, { value: coerced.value })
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

const VALUE_TYPES = new Set(['auto', 'text', 'date', 'number', 'boolean'])

function coerceValue(context, value, xfIndex, options = {}) {
  const valueType = options.valueType === undefined || options.valueType === null ? 'auto' : options.valueType
  if (!VALUE_TYPES.has(valueType)) {
    fail('INVALID_VALUE', `operation valueType must be one of auto, text, date, number or boolean, got ${JSON.stringify(valueType)}`)
  }
  const where = options.sheet === undefined || options.reference === undefined ? '' : ` for ${options.sheet}!${options.reference}`
  const dateSerial = (text, label) => {
    try {
      return isoToSerial(text, context.workbook.date1904)
    } catch (error) {
      fail('INVALID_VALUE', `cannot convert "${text}" to an Excel date${where}: ${error instanceof Error ? error.message : String(error)}`, 'Use an ISO date such as 2024-01-31.', { cause: error })
    }
  }
  if (valueType === 'text') {
    return { value: value === null || value === undefined ? value : String(value), date: false, needsDateStyle: false }
  }
  if (valueType === 'date') {
    let serial
    if (typeof value === 'number' && Number.isFinite(value)) serial = value
    else if (typeof value === 'string' && isIsoDateString(value)) serial = dateSerial(value)
    else fail('INVALID_VALUE', `value${where} cannot be written as a date: expected an ISO date string such as "2024-01-31" or an Excel serial number`)
    return {
      value: serial,
      date: true,
      needsDateStyle: !context.styles.isDateStyle(xfIndex),
    }
  }
  if (valueType === 'number') {
    const number = typeof value === 'number' ? value : (typeof value === 'string' && value.trim() !== '' ? Number(value) : Number.NaN)
    if (!Number.isFinite(number)) fail('INVALID_VALUE', `value${where} is not a finite number: ${JSON.stringify(value)}`)
    return { value: number, date: false, needsDateStyle: false }
  }
  if (valueType === 'boolean') {
    if (typeof value === 'boolean') return { value, date: false, needsDateStyle: false }
    if (value === 1 || value === 0) return { value: value === 1, date: false, needsDateStyle: false }
    if (typeof value === 'string' && /^(true|false)$/iu.test(value.trim())) return { value: value.trim().toLowerCase() === 'true', date: false, needsDateStyle: false }
    fail('INVALID_VALUE', `value${where} is not a boolean: ${JSON.stringify(value)}`)
  }
  if (typeof value === 'string' && isIsoDateString(value)) {
    // Auto-detect ISO date strings and store them as Excel serial dates. The
    // caller can pass valueType:"text" to keep an ISO-looking string as text.
    let serial
    try {
      serial = isoToSerial(value, context.workbook.date1904)
    } catch {
      serial = undefined
    }
    if (serial !== undefined) {
      return {
        value: serial,
        date: true,
        needsDateStyle: !context.styles.isDateStyle(xfIndex),
      }
    }
  }
  if (typeof value === 'string' && value.length > 32_767) {
    fail('INVALID_VALUE', `a cell string is limited to 32767 characters, got ${value.length}`)
  }
  if (value !== null && value !== undefined && typeof value === 'object') {
    fail('INVALID_VALUE', 'cell values must be strings, numbers, booleans or null')
  }
  return { value, date: false, needsDateStyle: false }
}

/* ------------------------------------------------------------------ */
/* style / clear                                                       */
/* ------------------------------------------------------------------ */

function applyStyleFromOperation(context, operation, index) {
  if (typeof operation.from !== 'string' || operation.from.trim() === '') {
    fail('INVALID_OPERATION', `operation ${index + 1}: styleFrom needs a source cell such as "A1" or "Sales!A1"`)
  }
  let source
  try { source = parseRange(operation.from) }
  catch (error) {
    fail('INVALID_OPERATION', `operation ${index + 1}: styleFrom source "${operation.from}" is not a single cell reference`)
  }
  if (source.r1 !== source.r2 || source.c1 !== source.c2) {
    fail('INVALID_OPERATION', `operation ${index + 1}: styleFrom source "${operation.from}" must be a single cell`)
  }
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  const sourceSheet = source.sheet === undefined ? sheet : context.workbook.findSheet(source.sheet)
  if (sourceSheet.kind !== 'worksheet') {
    fail('SHEET_NOT_WORKSHEET', `styleFrom source sheet "${sourceSheet.name}" is a ${sourceSheet.kind}, not a cell worksheet`)
  }
  const { root } = loadSheetRoot(context.workbook, sheet)
  const sourceRoot = sourceSheet.partName === sheet.partName
    ? root
    : loadSheetRoot(context.workbook, sourceSheet).root
  const sourceCell = new SheetIndex(sourceRoot).cell(formatCellRef(source.r1, source.c1))
  const sourceXf = sourceCell === undefined ? 0 : Number(xmlAttr(sourceCell, 's') ?? 0)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  for (let row = range.r1; row <= range.r2; row++) {
    for (let column = range.c1; column <= range.c2; column++) {
      const reference = formatCellRef(row, column)
      const before = readCellSnapshot(context.workbook, indexer.cell(reference))
      if (before.style === sourceXf) continue
      const target = indexer.ensureCell(row, column)
      setCellStyle(target, sourceXf)
      recordChange(context, sheet, reference, before, readCellSnapshot(context.workbook, target))
    }
  }
}

function applyStyle(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const targets = []
  if (operation.ranges !== undefined) {
    if (!Array.isArray(operation.ranges) || operation.ranges.length === 0) {
      fail('INVALID_OPERATION', `operation ${index + 1}: style.ranges must be a non-empty array of {range, style, mode?}`)
    }
    for (const [position, target] of operation.ranges.entries()) {
      if (target === null || typeof target !== 'object' || Array.isArray(target)) {
        fail('INVALID_OPERATION', `operation ${index + 1}: style.ranges[${position}] must be an object like {"range":"A1:D4","style":{"border":"thin"}}`)
      }
      if (typeof target.range !== 'string' || target.range.trim() === '') {
        fail('INVALID_OPERATION', `operation ${index + 1}: style.ranges[${position}] needs a range`)
      }
      targets.push({
        range: parseOperationRange(target.range, index),
        style: requireStyleObject(target.style),
        mode: target.mode ?? 'merge',
      })
    }
  } else {
    targets.push({
      range: sheetRange(operation, index),
      style: requireStyleObject(operation.style),
      mode: operation.mode ?? 'merge',
    })
  }
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  for (const targetRange of targets) {
    const { range, style, mode } = targetRange
    if (mode !== 'merge' && mode !== 'replace') fail('INVALID_OPERATION', `operation ${index + 1}: mode must be "merge" or "replace"`)
    for (let row = range.r1; row <= range.r2; row++) {
      for (let column = range.c1; column <= range.c2; column++) {
        const reference = formatCellRef(row, column)
        const cell = indexer.cell(reference)
        const before = readCellSnapshot(context.workbook, cell)
        let resolved
        try {
          resolved = context.styles.resolve(style, before.style, mode)
        } catch (error) {
          throw styleContextError(error, sheet.name, reference)
        }
        if (resolved.index === before.style) continue
        const target = indexer.ensureCell(row, column)
        setCellStyle(target, resolved.index)
        const after = readCellSnapshot(context.workbook, target)
        recordChange(context, sheet, reference, before, after)
      }
    }
  }
}

/** Parse a range string, prefixing the operation index in the error. */
function parseOperationRange(text, index) {
  try {
    return parseRange(text)
  } catch (error) {
    throw new Error(`operation ${index + 1}: ${error instanceof Error ? error.message : String(error)}`, { cause: error })
  }
}

function styleContextError(error, sheetName, reference) {
  const message = `invalid style for ${sheetName}!${reference}: ${error instanceof Error ? error.message : String(error)}`
  if (error instanceof XlsxError) {
    return new XlsxError(error.code, message, {
      cause: error,
      hint: error.hint,
      retryable: error.retryable,
      details: error.details,
      zh: error.zh === undefined ? undefined : `样式 ${sheetName}!${reference} 不合法：${error.zh}`,
      zhHint: error.zhHint,
    })
  }
  return new Error(message, { cause: error })
}

function applyClear(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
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
  const { root } = loadSheetRoot(context.workbook, sheet)
  const mode = operation.mode ?? 'merge'
  if (mode !== 'merge' && mode !== 'replace') fail('INVALID_OPERATION', `operation ${index + 1}: mode must be "merge" or "replace"`)
  const rawStyle = operation.style === undefined ? undefined : requireStyleObject(operation.style)
  // Resolve against each column's own dimension style; resolving against xf 0
  // would silently drop a previous column-level bold/fill when a later call
  // only sets another field (for example color).
  const style = rawStyle === undefined ? undefined : (column, current) => context.styles.resolve(rawStyle, Number(current ?? 0), mode).index
  let changed = 0
  if (operation.columns !== undefined || operation.width !== undefined || operation.hidden !== undefined || operation.style !== undefined) {
    const selections = parseLineSelection(operation.columns ?? fail('INVALID_OPERATION', `operation ${index + 1}: column needs columns`), 'column')
    changed += applyColumns(root, selections, {
      width: operation.width,
      hidden: operation.hidden,
      style,
    })
  }
  if (operation.widths !== undefined) {
    if (operation.widths === null || typeof operation.widths !== 'object' || Array.isArray(operation.widths)) {
      fail('INVALID_OPERATION', `operation ${index + 1}: column.widths must be an object mapping a column selection to a width, such as {"A": 14, "B:C": 18}`)
    }
    const entries = Object.entries(operation.widths)
    if (entries.length === 0) fail('INVALID_OPERATION', `operation ${index + 1}: column.widths must contain at least one entry`)
    for (const [selectionText, width] of entries) {
      const selections = parseLineSelection(selectionText, 'column')
      if (typeof width !== 'number' || !Number.isFinite(width)) fail('INVALID_OPERATION', `operation ${index + 1}: column.widths["${selectionText}"] must be a finite number`)
      changed += applyColumns(root, selections, { width, hidden: operation.hidden, style })
    }
  }
  if (operation.columns === undefined && operation.widths === undefined) {
    fail('INVALID_OPERATION', `operation ${index + 1}: column needs columns or widths`)
  }
  if (changed > 0) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
  }
}

function applyRowOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const mode = operation.mode ?? 'merge'
  if (mode !== 'merge' && mode !== 'replace') fail('INVALID_OPERATION', `operation ${index + 1}: mode must be "merge" or "replace"`)
  const rawStyle = operation.style === undefined ? undefined : requireStyleObject(operation.style)
  const style = rawStyle === undefined ? undefined : (rowNumber, current) => context.styles.resolve(rawStyle, Number(current ?? 0), mode).index
  let changed = 0
  if (operation.rows !== undefined || operation.height !== undefined || operation.hidden !== undefined || operation.style !== undefined) {
    const selections = parseLineSelection(operation.rows ?? fail('INVALID_OPERATION', `operation ${index + 1}: row needs rows`), 'row')
    changed += applyRows(root, selections, {
      height: operation.height,
      hidden: operation.hidden,
      style,
    })
  }
  if (operation.heights !== undefined) {
    if (operation.heights === null || typeof operation.heights !== 'object' || Array.isArray(operation.heights)) {
      fail('INVALID_OPERATION', `operation ${index + 1}: row.heights must be an object mapping a row selection to a height, such as {"2": 24, "3:5": 18}`)
    }
    const entries = Object.entries(operation.heights)
    if (entries.length === 0) fail('INVALID_OPERATION', `operation ${index + 1}: row.heights must contain at least one entry`)
    for (const [selectionText, height] of entries) {
      const selections = parseLineSelection(selectionText, 'row')
      if (height !== null && height !== 'auto' && (typeof height !== 'number' || !Number.isFinite(height))) {
        fail('INVALID_OPERATION', `operation ${index + 1}: row.heights["${selectionText}"] must be a finite number or "auto"`)
      }
      changed += applyRows(root, selections, { height, hidden: operation.hidden, style })
    }
  }
  if (operation.rows === undefined && operation.heights === undefined) {
    fail('INVALID_OPERATION', `operation ${index + 1}: row needs rows or heights`)
  }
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
  context.structuralImpact.push({
    index: index + 1,
    sheet: sheet.name,
    axis,
    mode,
    start,
    count: edit.count,
    refs: stats.refs ?? 0,
    removed: stats.removed ?? 0,
    moved: stats.moved ?? 0,
    refErrors: stats.refErrors ?? 0,
    impact: stats.impact ?? {},
    warnings: stats.warnings ?? [],
  })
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
  const remove = operation.remove === true
  const range = remove || operation.range === undefined || operation.range === null || operation.range === ''
    ? null
    : sheetRange(operation, index)
  if (applyAutoFilter(root, range)) {
    markDirty(context, sheet, root)
    context.structural++
    context.structuralParts.add(sheet.partName)
    if (remove || range === null) context.warnings.push(`removed the auto filter on "${sheet.name}"`)
  }
}

/**
 * Auto-fit columns whose contents would be clipped (### or truncated text).
 * Widths come from the native layout heuristic. Wrapped text that is clipped
 * vertically and harmless overflow into empty cells are deliberately excluded;
 * use autoFitRows for the former.
 */
function applyAutoFitColumnsOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  let wanted = null
  if (operation.columns !== undefined) {
    const selections = parseLineSelection(operation.columns, 'column')
    wanted = new Set()
    for (const selection of selections) {
      for (let column = selection.start; column <= selection.end; column++) wanted.add(column)
    }
  }
  updateDimension(root)
  const recommendations = recommendedColumnWidths(context.workbook, sheet, {
    ...(operation.maxCells === undefined ? {} : { maxCells: operation.maxCells }),
  })
  const adjusted = []
  for (const recommendation of recommendations) {
    const column = columnToIndex(recommendation.column)
    if (wanted !== null && !wanted.has(column)) continue
    const width = Math.min(255, Math.max(0, Math.ceil(Number(recommendation.recommendedWidthChars) * 10) / 10))
    if (!Number.isFinite(width) || width <= recommendation.currentWidthChars) continue
    const changed = applyColumns(root, [{ start: column, end: column }], { width })
    if (changed > 0) {
      adjusted.push({ column: recommendation.column, from: recommendation.currentWidthChars, to: width })
    }
  }
  if (adjusted.length === 0) {
    context.warnings.push(`operation ${index + 1}: no columns on "${sheet.name}" needed a wider width`)
    return
  }
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
  context.warnings.push(`auto-fit ${adjusted.length} column(s) on "${sheet.name}": ${adjusted.map(entry => `${entry.column} ${entry.from}→${entry.to}`).join(', ')}`)
}

/**
 * Give wrapped text the row height it needs. Recommendations come from the
 * same native layout heuristic as xlsx_analyze; this never changes column
 * widths. For a vertically merged range the anchor row is raised by the span
 * deficit, so the merged area's total height can show every line.
 */
function applyAutoFitRowsOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  let wanted = null
  if (operation.rows !== undefined) {
    const selections = parseLineSelection(operation.rows, 'row')
    wanted = new Set()
    for (const selection of selections) {
      for (let row = selection.start; row <= selection.end; row++) wanted.add(row)
    }
  }
  let maxHeight = 409
  if (operation.maxHeight !== undefined) {
    maxHeight = Number(operation.maxHeight)
    if (!Number.isFinite(maxHeight) || maxHeight < 0 || maxHeight > 409) {
      fail('INVALID_OPERATION', `operation ${index + 1}: autoFitRows maxHeight must be a finite number between 0 and 409`)
    }
  }
  updateDimension(root)
  const recommendations = recommendedRowHeights(context.workbook, sheet, {
    ...(operation.maxCells === undefined ? {} : { maxCells: operation.maxCells }),
  })
  const adjusted = []
  let capped = 0
  for (const recommendation of recommendations) {
    if (wanted !== null && !wanted.has(recommendation.row)) continue
    const target = Math.min(maxHeight, Math.ceil(Number(recommendation.recommendedHeightPt) * 10) / 10)
    if (!Number.isFinite(target) || target <= recommendation.currentHeightPt) continue
    const changed = applyRows(root, [{ start: recommendation.row, end: recommendation.row }], { height: target })
    if (changed > 0) {
      adjusted.push({ row: recommendation.row, from: recommendation.currentHeightPt, to: target })
      if (target + 0.05 < recommendation.recommendedHeightPt) capped++
    }
  }
  if (adjusted.length === 0) {
    context.warnings.push(`operation ${index + 1}: no rows on "${sheet.name}" needed a taller height${capped > 0 ? ` (maxHeight ${maxHeight} prevented ${capped} change(s))` : ''}`)
    return
  }
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
  context.warnings.push(`auto-fit ${adjusted.length} row(s) on "${sheet.name}": ${adjusted.map(entry => `${entry.row} ${entry.from}→${entry.to}`).join(', ')}`)
  if (capped > 0) context.warnings.push(`maxHeight ${maxHeight} capped ${capped} auto-fitted row(s); those rows may still clip`)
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
    if (typeof operation.name !== 'string' || operation.name.trim() === '') {
      fail(
        'INVALID_OPERATION',
        `operation ${index + 1}: sheet add needs a "name" field (example: {"op":"sheet","action":"add","name":"Summary"})${operation.sheet !== undefined ? '; other operations target an existing sheet with "sheet", but sheet add uses "name" for the new sheet' : ''}`,
        'Use {"op":"sheet","action":"add","name":"NewSheet"}; do not use the "sheet" field for the new sheet name.',
      )
    }
    context.workbook.addSheet(operation.name, operation.index)
    context.structural++
    return
  }
  if (action === 'rename') {
    const sheet = namedSheet()
    if (typeof operation.newName !== 'string') fail('INVALID_OPERATION', `operation ${index + 1}: sheet rename needs newName`)
    const previousName = sheet.name
    const renamed = context.workbook.renameSheet(sheet, operation.newName)
    context.warnings.push(...renamed.warnings)
    recordReferenceChanges(context, {
      operation: index + 1,
      action: 'rename',
      from: previousName,
      to: sheet.name,
    }, renamed)
    if (sheet.name !== previousName) context.structural++
    return
  }
  if (action === 'swap') {
    if (!Array.isArray(operation.sheets) || operation.sheets.length !== 2) {
      fail('INVALID_OPERATION', `operation ${index + 1}: sheet swap needs sheets: ["ExistingA", "ExistingB"]`)
    }
    const first = context.workbook.requireWorksheet(operation.sheets[0])
    const second = context.workbook.requireWorksheet(operation.sheets[1])
    if (first === second) fail('INVALID_OPERATION', `operation ${index + 1}: sheet swap needs two different worksheets`)
    const oldFirst = first.name
    const oldSecond = second.name
    const swapped = context.workbook.swapSheets(first, second)
    context.warnings.push(...swapped.warnings)
    recordReferenceChanges(context, {
      operation: index + 1,
      action: 'swap',
      sheets: [oldFirst, oldSecond],
    }, swapped)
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
  fail('INVALID_OPERATION', `operation ${index + 1}: unknown sheet action ${JSON.stringify(action)}; expected add, rename, swap, delete, move or duplicate`)
}

/** Accumulate exact reference changes without letting the report grow unbounded. */
function recordReferenceChanges(context, meta, result) {
  const summary = result.referenceSummary
  if (summary === undefined || summary.references === 0) return
  context.referenceChangeSummary.references += summary.references
  for (const part of summary.parts) context.referenceChangeSummary.parts.add(part)
  for (const [kind, count] of Object.entries(summary.byKind)) {
    context.referenceChangeSummary.byKind[kind] = (context.referenceChangeSummary.byKind[kind] ?? 0) + count
  }
  for (const change of result.referenceChanges) {
    if (context.referenceChanges.length >= MAX_REFERENCE_CHANGES) break
    context.referenceChanges.push({
      operation: meta.operation,
      action: meta.action,
      ...(meta.from === undefined ? {} : { from: meta.from, to: meta.to }),
      ...(meta.sheets === undefined ? {} : { sheets: meta.sheets }),
      ...change,
    })
  }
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
/* data validation / conditional formatting / sheet protection         */
/* ------------------------------------------------------------------ */

const DATA_VALIDATION_TYPES = new Set(['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom', 'any'])
const DATA_VALIDATION_OPERATORS = new Set([
  'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual',
])
const DATA_VALIDATION_ERROR_STYLES = new Set(['stop', 'warning', 'information'])
const CF_TYPES = new Set([
  'expression', 'cellIs', 'colorScale', 'dataBar', 'iconSet',
  'duplicateValues', 'uniqueValues', 'containsBlanks', 'notContainsBlanks',
  'containsErrors', 'notContainsErrors', 'top10', 'aboveAverage', 'containsText',
])
const CF_CELL_OPERATORS = new Set([
  'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual',
])
const ICON_SETS = new Set([
  '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2',
  '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters',
])
const PROTECTION_FLAGS = [
  'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks',
  'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables',
  'selectLockedCells', 'selectUnlockedCells', 'objects', 'scenarios',
]
const DEFAULT_PROTECTION_ALLOW = new Set(['selectLockedCells', 'selectUnlockedCells', 'sort', 'autoFilter'])

function stripLeadingEquals(text) {
  const value = String(text).trim()
  return value.startsWith('=') ? value.slice(1) : value
}

function applyDataValidationOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  let spec
  try { spec = normalizeDataValidation(operation, range) }
  catch (error) {
    fail('INVALID_OPERATION', `operation ${index + 1}: ${error instanceof Error ? error.message : String(error)}`)
  }
  const sqref = formatRange(spec.range.r1, spec.range.c1, spec.range.r2, spec.range.c2)
  const type = spec.type
  if (!DATA_VALIDATION_TYPES.has(type)) {
    fail('INVALID_OPERATION', `operation ${index + 1}: unsupported dataValidation type ${JSON.stringify(type)}; expected list, whole, decimal, date, time, textLength, custom or any`)
  }
  const formula1 = spec.formula1
  const formula2 = spec.formula2
  const effectiveOperator = spec.operator
  if (effectiveOperator !== undefined && !DATA_VALIDATION_OPERATORS.has(effectiveOperator)) {
    fail('INVALID_OPERATION', `operation ${index + 1}: unsupported dataValidation operator ${JSON.stringify(effectiveOperator)}`)
  }
  if (spec.errorStyle !== undefined && !DATA_VALIDATION_ERROR_STYLES.has(spec.errorStyle)) {
    fail('INVALID_OPERATION', `operation ${index + 1}: errorStyle must be stop, warning or information`)
  }
  // `required` and other templates can provide bilingual suggested prompts.
  // Fill them only when the caller did not supply explicit text.
  const suggestedPrompt = spec.suggestedPrompt?.en
  const suggestedError = spec.suggestedError?.en
  const promptTitle = spec.promptTitle ?? suggestedPrompt?.title
  const prompt = spec.prompt ?? suggestedPrompt?.prompt
  const errorTitle = spec.errorTitle ?? suggestedError?.title
  const error = spec.error ?? suggestedError?.error
  const attrs = { type, sqref }
  if (effectiveOperator !== undefined) attrs.operator = effectiveOperator
  if (spec.allowBlank !== undefined) attrs.allowBlank = spec.allowBlank ? '1' : '0'
  const hasPrompt = prompt !== undefined || promptTitle !== undefined
  if (spec.showInputMessage !== undefined) attrs.showInputMessage = spec.showInputMessage ? '1' : '0'
  else if (hasPrompt) attrs.showInputMessage = '1'
  const hasError = error !== undefined || errorTitle !== undefined
  if (spec.showErrorMessage !== undefined) attrs.showErrorMessage = spec.showErrorMessage ? '1' : '0'
  else if (hasError) attrs.showErrorMessage = '1'
  if (promptTitle !== undefined) attrs.promptTitle = String(promptTitle)
  if (prompt !== undefined) attrs.prompt = String(prompt)
  if (errorTitle !== undefined) attrs.errorTitle = String(errorTitle)
  if (error !== undefined) attrs.error = String(error)
  if (spec.errorStyle !== undefined) attrs.errorStyle = spec.errorStyle
  const children = []
  if (typeof formula1 === 'string' && formula1 !== '') children.push(xmlElement('formula1', {}, [xmlTextNode(formula1)]))
  if (typeof formula2 === 'string' && formula2 !== '') children.push(xmlElement('formula2', {}, [xmlTextNode(formula2)]))
  const validation = xmlElement('dataValidation', attrs, children)

  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  let section = xmlChild(root, 'dataValidations')
  if (section === undefined) {
    section = xmlElement('dataValidations')
    insertWorksheetElement(root, section)
  }
  for (const existing of xmlChildren(section, 'dataValidation')) {
    if (xmlAttr(existing, 'sqref') === sqref) xmlRemoveChild(section, existing)
  }
  section.children.push(validation)
  section.selfClosing = false
  xmlSetAttr(section, 'count', String(xmlChildren(section, 'dataValidation').length))
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function nextConditionalPriority(root) {
  let highest = 0
  for (const group of xmlChildren(root, 'conditionalFormatting')) {
    for (const rule of xmlChildren(group, 'cfRule')) {
      const priority = Number(xmlAttr(rule, 'priority') ?? 0)
      if (Number.isFinite(priority) && priority > highest) highest = priority
    }
  }
  return highest + 1
}

function conditionalRangeTouches(sqref, range) {
  const tokens = String(sqref ?? '').trim().split(/\s+/u).filter(Boolean)
  for (const token of tokens) {
    try {
      if (rangesOverlap(parseRange(token), range)) return true
    } catch { /* leave malformed existing ranges untouched */ }
  }
  return false
}

function conditionalThresholdXml(threshold) {
  const attrs = { type: String(threshold.type) }
  if (threshold.type !== 'min' && threshold.type !== 'max' && threshold.value !== undefined) {
    attrs.val = String(threshold.value)
  }
  return xmlElement('cfvo', attrs)
}

function applyConditionalFormatOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  let spec
  try { spec = normalizeConditionalFormat(operation, range) }
  catch (error) {
    fail('INVALID_OPERATION', `operation ${index + 1}: ${error instanceof Error ? error.message : String(error)}`)
  }
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  if (spec.action === 'remove' || spec.action === 'replace') {
    let removed = 0
    for (const group of [...xmlChildren(root, 'conditionalFormatting')]) {
      if (conditionalRangeTouches(xmlAttr(group, 'sqref'), spec.range)) {
        xmlRemoveChild(root, group)
        removed++
      }
    }
    if (removed > 0) {
      context.structural++
      context.structuralParts.add(sheet.partName)
    }
  }
  if (spec.action === 'remove') return

  const sqref = formatRange(spec.range.r1, spec.range.c1, spec.range.r2, spec.range.c2)
  const type = spec.type
  if (!CF_TYPES.has(type)) {
    fail('INVALID_OPERATION', `operation ${index + 1}: unsupported conditionalFormat type ${JSON.stringify(type)}`)
  }
  const ruleAttrs = {
    type,
    priority: String(spec.priority ?? nextConditionalPriority(root)),
  }
  if (spec.stopIfTrue === true) ruleAttrs.stopIfTrue = '1'
  if (spec.style !== undefined) {
    ruleAttrs.dxfId = String(context.styles.resolveDxf(requireStyleObject(spec.style)))
  }
  if (spec.operator !== undefined) ruleAttrs.operator = String(spec.operator)
  if (spec.text !== undefined) ruleAttrs.text = String(spec.text)
  if (type === 'top10') {
    if (spec.rank !== undefined) ruleAttrs.rank = String(spec.rank)
    if (spec.bottom === true) ruleAttrs.bottom = '1'
    if (spec.percent === true) ruleAttrs.percent = '1'
  }
  if (type === 'aboveAverage' && spec.aboveAverage === false) ruleAttrs.aboveAverage = '0'

  const ruleChildren = []
  if (type === 'expression' || type === 'cellIs' || type === 'containsText') {
    if (typeof spec.formula1 === 'string' && spec.formula1 !== '') {
      ruleChildren.push(xmlElement('formula', {}, [xmlTextNode(spec.formula1)]))
    }
    if (type === 'cellIs' && typeof spec.formula2 === 'string' && spec.formula2 !== '') {
      ruleChildren.push(xmlElement('formula', {}, [xmlTextNode(spec.formula2)]))
    }
  } else if (type === 'colorScale') {
    const thresholds = (spec.thresholds ?? []).map(conditionalThresholdXml)
    const palette = (spec.colors ?? []).map(color => xmlElement('color', colorAttributes(String(color))))
    ruleChildren.push(xmlElement('colorScale', {}, [...thresholds, ...palette]))
  } else if (type === 'dataBar') {
    const attrs = {}
    if (spec.showValue === false) attrs.showValue = '0'
    if (spec.minLength !== undefined) attrs.minLength = String(spec.minLength)
    if (spec.maxLength !== undefined) attrs.maxLength = String(spec.maxLength)
    const thresholds = (spec.thresholds ?? []).map(conditionalThresholdXml)
    ruleChildren.push(xmlElement('dataBar', attrs, [
      ...thresholds,
      xmlElement('color', colorAttributes(String(spec.colors?.[0] ?? '#638EC6'))),
    ]))
  } else if (type === 'iconSet') {
    const iconSet = spec.iconSet ?? '3TrafficLights1'
    if (!ICON_SETS.has(iconSet)) {
      fail('INVALID_OPERATION', `operation ${index + 1}: unsupported iconSet ${JSON.stringify(iconSet)}`)
    }
    ruleChildren.push(xmlElement('iconSet', { iconSet }, (spec.thresholds ?? []).map(conditionalThresholdXml)))
  }
  const rule = xmlElement('cfRule', ruleAttrs, ruleChildren)
  let group
  for (const existing of xmlChildren(root, 'conditionalFormatting')) {
    if (xmlAttr(existing, 'sqref') === sqref) { group = existing; break }
  }
  if (group === undefined) {
    group = xmlElement('conditionalFormatting', { sqref }, [rule])
    insertWorksheetElement(root, group)
  } else {
    group.children.push(rule)
    group.selfClosing = false
  }
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function legacyProtectionHash(password) {
  const text = String(password).slice(0, 15)
  let hash = 0
  for (let position = text.length - 1; position >= 0; position--) {
    hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff)
    hash ^= text.charCodeAt(position)
  }
  hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff)
  hash ^= text.length
  hash ^= 0xCE4B
  return hash.toString(16).toUpperCase().padStart(4, '0')
}

function applyProtectOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const existing = xmlChild(root, 'sheetProtection')
  if (operation.enabled === false || operation.remove === true) {
    if (existing !== undefined) {
      xmlRemoveChild(root, existing)
      markDirty(context, sheet, root)
      context.structural++
      context.structuralParts.add(sheet.partName)
    }
    return
  }
  const allow = new Set(DEFAULT_PROTECTION_ALLOW)
  if (operation.allow !== undefined) {
    if (!Array.isArray(operation.allow)) fail('INVALID_OPERATION', `operation ${index + 1}: protect allow must be an array of permission names`)
    allow.clear()
    for (const flag of operation.allow) {
      if (!PROTECTION_FLAGS.includes(flag)) {
        fail('INVALID_OPERATION', `operation ${index + 1}: unknown protect permission ${JSON.stringify(flag)}; allowed: ${PROTECTION_FLAGS.join(', ')}`)
      }
      allow.add(flag)
    }
  }
  if (operation.password !== undefined && typeof operation.password !== 'string') {
    fail('INVALID_OPERATION', `operation ${index + 1}: protect password must be a string`)
  }
  const attrs = { sheet: '1' }
  for (const flag of PROTECTION_FLAGS) attrs[flag] = allow.has(flag) ? '0' : '1'
  if (typeof operation.password === 'string' && operation.password !== '') attrs.password = legacyProtectionHash(operation.password)
  if (existing !== undefined) xmlRemoveChild(root, existing)
  insertWorksheetElement(root, xmlElement('sheetProtection', attrs))
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function applyHyperlinkOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  if (typeof operation.ref !== 'string' || operation.ref.trim() === '') {
    fail('INVALID_OPERATION', `operation ${index + 1}: hyperlink needs ref (a cell reference such as A1)`)
  }
  const parsed = parseCellRef(operation.ref)
  const reference = formatCellRef(parsed.row, parsed.col)
  const url = operation.url === undefined ? undefined : String(operation.url)
  const location = operation.location === undefined ? undefined : String(operation.location)
  if ((url === undefined || url === '') && (location === undefined || location === '')) {
    fail('INVALID_OPERATION', `operation ${index + 1}: hyperlink needs url (external link) or location (internal reference such as '目录'!A1)`)
  }
  if (url !== undefined && url !== '' && location !== undefined && location !== '') {
    fail('INVALID_OPERATION', `operation ${index + 1}: hyperlink takes url or location, not both`)
  }
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  let section = xmlChild(root, 'hyperlinks')
  if (section === undefined) {
    section = xmlElement('hyperlinks')
    insertWorksheetElement(root, section)
  }
  for (const existing of xmlChildren(section, 'hyperlink')) {
    if (xmlAttr(existing, 'ref') !== reference) continue
    const relationAttribute = existing.attrs.find(attribute => attribute.name.endsWith(':id'))
    if (relationAttribute !== undefined) context.workbook.removeRelationship(sheet.partName, relationAttribute.value)
    xmlRemoveChild(section, existing)
  }
  const attrs = { ref: reference }
  if (url !== undefined && url !== '') {
    const relationId = context.workbook.nextRelationshipId(sheet.partName)
    context.workbook.addRelationship(
      sheet.partName, relationId,
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      url, true,
    )
    attrs['r:id'] = relationId
  } else if (location !== undefined) {
    attrs.location = location
  }
  if (operation.display !== undefined) attrs.display = String(operation.display)
  if (operation.tooltip !== undefined) attrs.tooltip = String(operation.tooltip)
  section.children.push(xmlElement('hyperlink', attrs))
  section.selfClosing = false
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function applyCommentOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const outcome = applyComments(context.workbook, sheet, root, operation)
  if (!outcome.changed) return
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function applyPageSetupOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const outcome = applyPageSetup(context.workbook, sheet, root, operation)
  if (!outcome.changed) return
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function applyChartOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const outcome = applyChart(context.workbook, sheet, root, operation)
  if (!outcome.changed) return
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function applyTableOperationEdit(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const outcome = applyTableOperation(context.workbook, sheet, root, operation)
  if (!outcome.changed) return
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
}

function applySparklineOperation(context, operation, index) {
  const sheet = sheetFor(context, operation, index)
  const { root } = loadSheetRoot(context.workbook, sheet)
  const outcome = applySparkline(context.workbook, sheet, root, operation)
  if (!outcome.changed) return
  markDirty(context, sheet, root)
  context.structural++
  context.structuralParts.add(sheet.partName)
}

/* ------------------------------------------------------------------ */
/* append / sort / dedupe / replace                                    */
/* ------------------------------------------------------------------ */

const TOTAL_ROW_PATTERN = /^(?:total|grand\s+total|subtotal|sum|合计|总计|小计|汇总)$/iu

function isTotalRow(workbook, indexer, row, c1, c2) {
  for (let column = c1; column <= c2; column++) {
    const cell = indexer.cell(formatCellRef(row, column))
    if (cell === undefined) continue
    const snapshot = readCellSnapshot(workbook, cell)
    if (snapshot.value === null || snapshot.value === undefined || snapshot.value === '') continue
    return typeof snapshot.value === 'string' && TOTAL_ROW_PATTERN.test(snapshot.value.trim())
  }
  return false
}

/**
 * Find the last row that belongs to the data body, excluding trailing summary
 * rows such as "Total", "Grand total" or "合计". Sorting/deduplication keeps
 * those rows fixed instead of mixing them into the data.
 */
function dataEndExcludingTotals(context, indexer, range, firstRow) {
  let end = range.r2
  while (end >= firstRow && isTotalRow(context.workbook, indexer, end, range.c1, range.c2)) end--
  return end
}

function inferHeaderForRange(context, sheet, range) {
  try {
    const width = range.c2 - range.c1 + 1
    const height = range.r2 - range.r1 + 1
    const profiled = profileWorkbook(context.workbook, {
      sheet: sheet.name,
      range: formatRange(range.r1, range.c1, range.r2, range.c2),
      maxRows: Math.max(1, Math.min(height, 50_000)),
      maxColumns: Math.max(1, Math.min(width, 500)),
    })
    const candidate = profiled.sheets[0]?.primary
    return candidate !== undefined && candidate.headerRow === range.r1 && candidate.confidence === 'high'
  } catch {
    return false
  }
}

function extendRangeList(referenceText, oldBottom, newBottom, appendedColumns) {
  let changed = false
  const parts = String(referenceText ?? '').trim().split(/\s+/u).filter(Boolean)
  const output = parts.map(part => {
    try {
      const parsed = parseRange(part)
      if (parsed.r2 === oldBottom && parsed.c1 <= appendedColumns.c2 && parsed.c2 >= appendedColumns.c1 && newBottom > oldBottom) {
        changed = true
        return formatRange(parsed.r1, parsed.c1, newBottom, parsed.c2)
      }
    } catch { /* preserve malformed or external references untouched */ }
    return part
  })
  return changed ? { text: output.join(' '), changed } : { changed }
}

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
  let width = Math.max(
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
  if (table !== undefined) width = Math.max(width, table.columns.length)
  let lastRow = 0
  for (const [rowNumber, rowNode] of indexer.rows) {
    if (rowNumber > lastRow && rowHasContent(rowNode)) lastRow = rowNumber
  }
  // Widen the implied appended row to the previous data row so calculated
  // columns to the right are filled even when the caller supplies only input
  // columns. For a real table the width stays capped at the table columns.
  if (lastRow > 0) {
    const previousRow = indexer.rows.get(lastRow)
    let previousWidth = 0
    if (previousRow !== undefined) {
      for (const cell of xmlChildren(previousRow, 'c')) {
        const reference = xmlAttr(cell, 'r')
        const match = reference === undefined ? null : /^([A-Za-z]{1,3})(\d+)$/u.exec(reference)
        if (match === null) continue
        const column = columnToIndex(match[1])
        if (column >= startColumn) previousWidth = Math.max(previousWidth, column - startColumn + 1)
      }
    }
    const allowedWidth = table === undefined ? previousWidth : Math.min(previousWidth, table.columns.length)
    if (allowedWidth > width) width = allowedWidth
  }
  const startRow = Math.max(lastRow + 1, table === undefined ? 1 : table.range.r2 + 1)
  if (startRow + rows.length - 1 > 1_048_576) fail('RANGE_LIMIT', 'the appended rows would exceed the worksheet limit')
  const inherited = []
  for (let offset = 0; offset < width; offset++) {
    const cell = lastRow === 0 ? undefined : indexer.cell(formatCellRef(lastRow, startColumn + offset))
    inherited.push(cell === undefined ? 0 : Number(xmlAttr(cell, 's') ?? 0))
  }
  // Fill formulas downward for appended rows when the caller did not supply a
  // value or formula for that column. This mirrors dragging the last data row
  // down and avoids leaving calculated columns blank after an append.
  const autoFormulas = operation.autoFormulas !== false
  const templateFormulas = new Array(width).fill(undefined)
  if (autoFormulas && startRow > 1 && !isTotalRow(context.workbook, indexer, startRow - 1, startColumn, startColumn + width - 1)) {
    for (let column = 0; column < width; column++) {
      const sourceCell = indexer.cell(formatCellRef(startRow - 1, startColumn + column))
      if (sourceCell === undefined) continue
      const source = readCellSnapshot(context.workbook, sourceCell)
      if (typeof source.formula === 'string' && source.formula !== '') templateFormulas[column] = source.formula
    }
  }
  let autoFormulaCount = 0
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
    for (let column = 0; column < width; column++) {
      const value = rows[rowIndex]?.[column]
      let formula = formulas?.[rowIndex]?.[column]
      const cellStyle = styles?.[rowIndex]?.[column]
      const hasValue = value !== undefined && value !== null
      const explicitFormula = formula !== undefined && formula !== null && formula !== ''
      if (hasValue && explicitFormula) fail('INVALID_OPERATION', `operation ${index + 1}: appended row ${rowIndex + 1} has both value and formula in one column`)
      let autoFormula = false
      if (!hasValue && !explicitFormula && templateFormulas[column] !== undefined) {
        formula = translateFormula(templateFormulas[column], { row: startRow - 1, col: startColumn + column }, { row: startRow + rowIndex, col: startColumn + column })
        autoFormula = true
      }
      const hasFormula = formula !== undefined && formula !== null && formula !== ''
      if (!hasValue && !hasFormula && cellStyle === undefined) continue
      const reference = formatCellRef(startRow + rowIndex, startColumn + column)
      writeCell(context, sheet, root, indexer, reference, {
        ...(hasValue ? { value } : {}),
        ...(hasFormula ? { formula } : {}),
        ...(cellStyle === undefined ? {} : { style: requireStyleObject(cellStyle) }),
        ...(cellStyle === undefined ? { exactStyle: inherited[column] ?? 0 } : {}),
      })
      if (autoFormula) autoFormulaCount++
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
  if (autoFormulaCount > 0) context.warnings.push(`copied ${autoFormulaCount} formula(s) down into appended rows`)

  // Keep existing validation and conditional-format rules covering the new
  // rows when they were anchored to the previous last row. The duplicated
  // relative formulas remain correct because sqref grows from its top-left.
  if (lastRow > 0) {
    const appendedColumns = { c1: startColumn, c2: startColumn + width - 1 }
    for (const validation of xmlChildren(root, 'dataValidations').flatMap(section => xmlChildren(section, 'dataValidation'))) {
      const current = xmlAttr(validation, 'sqref')
      const extended = extendRangeList(current, lastRow, bottom, appendedColumns)
      if (extended.changed) {
        xmlSetAttr(validation, 'sqref', extended.text)
        context.structural++
        context.structuralParts.add(sheet.partName)
      }
    }
    for (const group of xmlChildren(root, 'conditionalFormatting')) {
      const current = xmlAttr(group, 'sqref')
      const extended = extendRangeList(current, lastRow, bottom, appendedColumns)
      if (extended.changed) {
        xmlSetAttr(group, 'sqref', extended.text)
        context.structural++
        context.structuralParts.add(sheet.partName)
      }
    }
  }
  context.warnings.push(`appended ${rows.length} row(s) at row ${startRow}`)
  context.structural++
}

/**
 * Fill the first row (fillDown) or first column (fillRight) of a range across
 * the rest of the range. Formulas are translated with relative A1 references,
 * matching Excel's drag-fill semantics.
 */
function applyFillOperation(context, operation, index, direction) {
  const sheet = sheetFor(context, operation, index)
  const range = sheetRange(operation, index)
  if (direction === 'down' && range.r2 <= range.r1) {
    fail('INVALID_OPERATION', `operation ${index + 1}: fillDown needs a range spanning at least two rows`)
  }
  if (direction === 'right' && range.c2 <= range.c1) {
    fail('INVALID_OPERATION', `operation ${index + 1}: fillRight needs a range spanning at least two columns`)
  }
  const { root } = loadSheetRoot(context.workbook, sheet)
  markDirty(context, sheet, root)
  const indexer = new SheetIndex(root)
  const fillTarget = (sourceRef, sourceRow, sourceCol, targetRow, targetCol) => {
    const sourceCell = indexer.cell(sourceRef)
    if (sourceCell === undefined) return
    const snapshot = readCellSnapshot(context.workbook, sourceCell)
    const hasFormula = snapshot.formula !== undefined && snapshot.formula !== ''
    const hasValue = snapshot.value !== null && snapshot.value !== undefined
    if (!hasFormula && !hasValue && snapshot.style === 0) return
    const reference = formatCellRef(targetRow, targetCol)
    writeCell(context, sheet, root, indexer, reference, {
      ...(hasFormula
        ? { formula: translateFormula(snapshot.formula, { row: sourceRow, col: sourceCol }, { row: targetRow, col: targetCol }) }
        : hasValue ? { value: snapshot.value } : {}),
      exactStyle: snapshot.style,
    })
  }
  if (direction === 'down') {
    for (let column = range.c1; column <= range.c2; column++) {
      const sourceRef = formatCellRef(range.r1, column)
      for (let row = range.r1 + 1; row <= range.r2; row++) {
        fillTarget(sourceRef, range.r1, column, row, column)
      }
    }
  } else {
    for (let row = range.r1; row <= range.r2; row++) {
      const sourceRef = formatCellRef(row, range.c1)
      for (let column = range.c1 + 1; column <= range.c2; column++) {
        fillTarget(sourceRef, row, range.c1, row, column)
      }
    }
  }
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
  const autoHeader = operation.hasHeader === undefined
  const hasHeader = autoHeader ? inferHeaderForRange(context, sheet, range) : operation.hasHeader === true
  if (autoHeader && hasHeader) context.warnings.push(`auto-detected and preserved the header row ${range.r1}; pass hasHeader:true explicitly to make this intent clear`)
  const headerRows = hasHeader ? 1 : 0
  const firstRow = range.r1 + headerRows
  if (firstRow > range.r2) return
  const keys = parseKeyColumns(operation.keys, range, index)
  const indexer = new SheetIndex(root)
  const dataEnd = dataEndExcludingTotals(context, indexer, range, firstRow)
  if (dataEnd < firstRow) return
  if (dataEnd < range.r2) context.warnings.push(`preserved ${range.r2 - dataEnd} trailing total row(s) at the bottom of the sort range`)
  const rows = []
  for (let rowNumber = firstRow; rowNumber <= dataEnd; rowNumber++) {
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
  const autoHeader = operation.hasHeader === undefined
  const hasHeader = autoHeader ? inferHeaderForRange(context, sheet, range) : operation.hasHeader === true
  if (autoHeader && hasHeader) context.warnings.push(`auto-detected and preserved the header row ${range.r1}; pass hasHeader:true explicitly to make this intent clear`)
  const headerRows = hasHeader ? 1 : 0
  const firstRow = range.r1 + headerRows
  const keys = operation.keys === undefined
    ? Array.from({ length: range.c2 - range.c1 + 1 }, (_, offset) => ({ column: range.c1 + offset, order: 'asc' }))
    : parseKeyColumns(operation.keys, range, index)
  const keep = operation.keep ?? 'first'
  if (keep !== 'first' && keep !== 'last') fail('INVALID_OPERATION', `operation ${index + 1}: keep must be "first" or "last"`)
  const indexer = new SheetIndex(root)
  const dataEnd = dataEndExcludingTotals(context, indexer, range, firstRow)
  if (dataEnd < firstRow) return
  if (dataEnd < range.r2) context.warnings.push(`preserved ${range.r2 - dataEnd} trailing total row(s) while deduplicating`)
  const seen = new Map()
  const duplicates = []
  for (let rowNumber = firstRow; rowNumber <= dataEnd; rowNumber++) {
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
  const calcRequest = normalizeRecalculateSheets(workbook, request)
  const hasChanges = applied.changes.length > 0 || applied.structural > 0
  const checkRequested = request.formulaLint === true || (request.sampleCheck !== undefined && request.sampleCheck !== false) || request.dependencyCheck === true
  const shouldEvaluate = calcRequest.explicit || applied.formulasWritten > 0 || (hasChanges && checkRequested)
  const sharedOutput = {
    applied: false,
    executedOperations: applied.executedOperations,
    warnings: applied.warnings,
    ...(applied.invalidatedFormulaCaches > 0 ? { invalidatedFormulaCaches: applied.invalidatedFormulaCaches } : {}),
    ...(applied.referenceChanges.length > 0 ? {
      referenceChanges: applied.referenceChanges,
      referenceChangesTruncated: applied.referenceChangesTruncated,
      referenceChangeSummary: applied.referenceChangeSummary,
    } : {}),
    ...(applied.dateConversions.length > 0 ? { dateValues: applied.dateConversions.slice(0, 50), dateValueCount: applied.dateConversions.length } : {}),
    ...(applied.structuralImpact.length > 0 ? {
      structuralImpact: applied.structuralImpact,
      refErrors: applied.structuralImpact.reduce((total, entry) => total + (entry.refErrors ?? 0), 0),
    } : {}),
  }
  const changedNames = [...new Set(applied.changes
    .map(change => workbook.listSheets().find(item => item.partName === change.partName)?.name)
    .filter(Boolean))]
  const allSheetNames = workbook.listSheets().filter(sheet => sheet.kind === 'worksheet').map(sheet => sheet.name)
  const targetSheetNames = (() => {
    if (calcRequest.all) return allSheetNames
    const names = new Set(calcRequest.names)
    if (applied.formulasWritten > 0 || checkRequested) {
      for (const name of changedNames) names.add(name)
    }
    if (names.size > 0) return [...names]
    return changedNames.length > 0 ? changedNames : allSheetNames
  })()
  if (!hasChanges && !shouldEvaluate) {
    return {
      unchanged: true,
      result: {
        ok: true, dryRun: false, path: filePath, version, bytes: buffer.length,
        backup: null, changes: { cells: 0, formulas: 0, styles: 0, structural: 0, operations: request.operations.length },
        diff: [], warnings: applied.warnings, featuresBefore, featuresAfter: featuresBefore,
        unchanged: true,
        ...sharedOutput,
        ...(checkRequested ? { formulaLint: { ok: true, issues: [], issueCount: 0 }, dependencyCheck: { ok: true, formulas: [], unsupportedFunctions: [], parseErrors: [] } } : {}),
      },
    }
  }

  let saved
  let reopened
  if (hasChanges) {
    saved = workbook.save()
    reopened = validatePackage(saved.buffer, applied.changes.map(change => change.partName))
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
  } else {
    reopened = workbook
  }

  let evaluated
  if (shouldEvaluate) {
    // Explicit calculations never silently truncate at the default 200k-cell
    // scan guard: evaluate the whole requested scope so caches are reliable.
    evaluated = evaluateWorkbook(reopened, {
      sheets: targetSheetNames,
      maxCells: Number.MAX_SAFE_INTEGER,
    })
  }
  let cache = null
  if (calcRequest.explicit && evaluated !== undefined) {
    cache = persistCalculatedCaches(reopened, evaluated)
    if (cache.cached > 0) {
      // The cache write intentionally changes the edited cells again, so the
      // package is re-saved and re-opened without re-checking the old
      // "formula written, no cache yet" snapshots.
      const cachedSaved = reopened.save()
      saved = cachedSaved
      reopened = validatePackage(cachedSaved.buffer, hasChanges ? applied.changes.map(change => change.partName) : [])
    }
  }

  if (!hasChanges && (cache === null || cache.cached === 0)) {
    const result = {
      ok: true, dryRun: false, path: filePath, version, bytes: buffer.length,
      backup: null, changes: { cells: 0, formulas: 0, styles: 0, structural: 0, operations: request.operations.length },
      diff: [], warnings: applied.warnings, featuresBefore, featuresAfter: featuresBefore,
      unchanged: true,
      ...sharedOutput,
    }
    if (evaluated !== undefined) {
      result.calculation = summarizeEvaluation(reopened, evaluated, cache, targetSheetNames)
    }
    attachFormulaChecks(result, reopened, request, evaluated, applied, workbook)
    return { unchanged: true, result, reopened }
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
    featuresAfter: reusedFeaturesAfter(reopened, featuresBefore, hasChanges),
    ...sharedOutput,
  }
  if (evaluated !== undefined) {
    result.calculation = summarizeEvaluation(reopened, evaluated, cache, targetSheetNames)
  }
  attachFormulaChecks(result, reopened, request, evaluated, applied, workbook)
  return { unchanged: false, result, savedBuffer: saved.buffer, reopened, applied }
}

/** Resolve calculateAll / recalculateSheets / calculate into target sheets. */
function normalizeRecalculateSheets(workbook, request) {
  const allNames = workbook.listSheets().filter(sheet => sheet.kind === 'worksheet').map(sheet => sheet.name)
  const explicit = request.calculate === true || request.calculateAll === true || request.recalculateSheets !== undefined
  // calculate:true is the simple correct path: evaluate the whole workbook so
  // cross-sheet dependants cannot retain a stale cached value. Callers that
  // deliberately want only named sheets pass recalculateSheets explicitly.
  let all = request.calculateAll === true
    || (request.calculate === true && request.recalculateSheets === undefined)
  const wanted = []
  if (request.recalculateSheets !== undefined) {
    if (!Array.isArray(request.recalculateSheets) || request.recalculateSheets.length === 0) {
      fail('INVALID_ARGUMENT', 'recalculateSheets must be a non-empty array of worksheet names, or ["all"]')
    }
    for (const item of request.recalculateSheets) {
      if (typeof item !== 'string' || item.trim() === '') {
        fail('INVALID_ARGUMENT', 'recalculateSheets entries must be non-empty worksheet names or "all"')
      }
      if (item.trim().toLowerCase() === 'all') {
        all = true
        continue
      }
      const sheet = workbook.findSheet(item)
      if (sheet.kind !== 'worksheet') fail('SHEET_NOT_WORKSHEET', `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`)
      wanted.push(sheet.name)
    }
  }
  if (all) return { explicit, all: true, names: allNames }
  return { explicit, all: false, names: [...new Set(wanted)] }
}

function reusedFeaturesAfter(workbook, featuresBefore, hasChanges) {
  if (!hasChanges) return featuresBefore
  return workbook.featureCounts()
}

function countFormulaCells(workbook, sheet) {
  const xml = workbook.sheetText(sheet)
  const range = usedRange(xml)
  if (range === null || range === undefined || range.r2 < range.r1 || range.c2 < range.c1 || range.r2 === 0) return 0
  const scan = scanSheetCells(xml, range, workbook.getSharedStrings())
  let count = 0
  for (const cell of scan.cells.values()) {
    if (typeof cell.formula === 'string' && cell.formula !== '') count++
  }
  return count
}

/**
 * Optionally report formula compatibility / sampled recalculation / dependency
 * analysis for the edited formulas.
 */
function attachFormulaChecks(result, workbook, request, evaluated, applied, originalWorkbook) {
  const nameOfPart = partName => originalWorkbook.listSheets().find(item => item.partName === partName)?.name ?? partName
  const written = applied.changes
    .filter(change => change.after.formula !== undefined && change.after.formula !== change.before.formula)
    .map(change => ({ sheet: nameOfPart(change.partName), ref: change.ref, formula: `=${change.after.formula}` }))
  const writtenKey = new Set(written.map(entry => `${entry.sheet}\u0000${entry.ref}`))
  if (request.formulaLint === true) {
    const unsupported = evaluated?.unsupported ?? []
    const issues = unsupported
      .filter(entry => written.length === 0 || writtenKey.has(`${entry.sheet}\u0000${entry.ref}`))
      .map(entry => ({ sheet: entry.sheet, ref: entry.ref, formula: entry.formula, reason: entry.reason }))
    const unsupportedFunctions = [...new Set(issues
      .map(entry => /^unknown function (.+)$/u.exec(entry.reason)?.[1])
      .filter(Boolean))]
    result.formulaLint = {
      ok: issues.length === 0,
      checked: written.length,
      issueCount: issues.length,
      issues: issues.slice(0, 100),
      unsupportedFunctions,
      note: 'Static compatibility lint against the built-in evaluator; formulas using unsupported functions require engine:"office" or Excel/WPS.',
    }
  }
  if (request.sampleCheck !== undefined && request.sampleCheck !== false) {
    const raw = request.sampleCheck
    const limit = raw === true ? 20 : Math.max(1, Math.min(1000, Number.isFinite(Number(raw)) ? Math.trunc(Number(raw)) : 20))
    const calculated = evaluated?.calculated ?? []
    const unsupported = evaluated?.unsupported ?? []
    const scopedCalculated = written.length > 0
      ? calculated.filter(entry => writtenKey.has(`${entry.sheet}\u0000${entry.ref}`))
      : calculated
    const issues = []
    for (const entry of scopedCalculated) {
      if (entry.value !== null && typeof entry.value === 'object' && typeof entry.value.error === 'string') {
        issues.push({ sheet: entry.sheet, ref: entry.ref, formula: entry.formula, value: entry.value, reason: 'formula evaluated to an error' })
      }
    }
    for (const entry of unsupported) {
      if (written.length === 0 || writtenKey.has(`${entry.sheet}\u0000${entry.ref}`)) {
        issues.push({ sheet: entry.sheet, ref: entry.ref, formula: entry.formula, reason: entry.reason })
      }
    }
    result.sampleCheck = {
      ok: issues.length === 0,
      limit,
      checked: Math.min(limit, scopedCalculated.length),
      issues: issues.slice(0, limit),
      issueCount: issues.length,
      samples: scopedCalculated.slice(0, limit).map(entry => ({ sheet: entry.sheet, ref: entry.ref, formula: entry.formula, value: entry.value })),
    }
  }
  if (request.dependencyCheck === true) {
    const supported = new Set(supportedFunctions())
    const formulas = []
    const unsupportedFunctions = new Set()
    const parseErrors = []
    let truncated = false
    const sheets = [...new Set((written.length > 0 ? written.map(entry => entry.sheet) : (evaluated?.calculated ?? []).map(entry => entry.sheet)))]
    for (const sheetName of sheets) {
      try {
        const analysis = analyzeWorkbook(workbook, {
          sheet: sheetName,
          include: ['dependencies'],
          maxEntries: 5000,
          maxCells: 2_000_000,
        })
        const deps = analysis.dependencies ?? {}
        if (deps.formulasTruncated === true) truncated = true
        for (const entry of deps.formulas ?? []) {
          if (written.length > 0 && !writtenKey.has(`${entry.sheet}\u0000${entry.ref}`)) continue
          const badFunctions = (entry.functions ?? []).filter(name => !supported.has(name))
          for (const name of badFunctions) unsupportedFunctions.add(name)
          formulas.push({
            sheet: entry.sheet,
            ref: entry.ref,
            formula: entry.formula,
            references: entry.references ?? [],
            functions: entry.functions ?? [],
            ...(badFunctions.length > 0 ? { unsupportedFunctions: badFunctions } : {}),
          })
        }
        for (const error of deps.parseErrors ?? []) {
          if (written.length > 0 && !writtenKey.has(`${error.sheet}\u0000${error.ref}`)) continue
          parseErrors.push(error)
        }
      } catch (error) {
        parseErrors.push({ sheet: sheetName, reason: error instanceof Error ? error.message : String(error) })
      }
    }
    result.dependencyCheck = {
      ok: parseErrors.length === 0 && unsupportedFunctions.size === 0,
      formulas: formulas.slice(0, 200),
      formulaCount: formulas.length,
      truncated: truncated || formulas.length > 200,
      unsupportedFunctions: [...unsupportedFunctions].sort(),
      parseErrors: parseErrors.slice(0, 100),
    }
  }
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
      calculateAll: request.calculateAll,
      recalculateSheets: request.recalculateSheets,
      formulaLint: request.formulaLint,
      sampleCheck: request.sampleCheck,
      dependencyCheck: request.dependencyCheck,
    })
    const result = planned.result
    result.dryRun = request.dryRun === true
    result.applied = false
    result.committed = false
    result.rolledBack = false
    result.phase = 'preflight'
    result.previousVersion = version
    if (planned.unchanged) return result
    if (request.dryRun === true) {
      // A dry run changes nothing on disk, so it must report the current
      // version and size; the hypothetical result is clearly labelled.
      result.version = version
      result.bytes = buffer.length
      result.wouldBeVersion = versionOf(planned.savedBuffer)
      result.wouldBeBytes = planned.savedBuffer.length
      result.stagedOperations = result.executedOperations
      result.phase = 'staged'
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
      // When calculate:true persisted caches, the changed formula cells now
      // legitimately carry a <v> that the pre-calculation snapshots did not
      // expect. The un-cached package was already validated inside planEdit.
      if ((planned.result.calculation?.cached ?? 0) === 0) {
        validateChanges(reopenedCommitted, planned.applied.changes)
      }
    } catch (error) {
      let restored = false
      let restoreError
      try {
        await writeFileAtomic(filePath, buffer)
        restored = true
      } catch (caught) {
        restoreError = caught instanceof Error ? caught.message : String(caught)
      }
      if (backupRecord !== null) await removeBackup(backupRecord.path).catch(() => {})
      const wrapped = asXlsxError(error, 'WRITE_VERIFY_FAILED')
      const existing = wrapped.details !== null && typeof wrapped.details === 'object' ? wrapped.details : {}
      wrapped.details = {
        ...existing,
        applied: false,
        committed: false,
        rolledBack: restored,
        phase: restored ? 'rolled-back' : 'write',
        stagedOperations: [...result.executedOperations],
        executedOperations: [],
        ...(restoreError === undefined ? {} : { restoreError }),
      }
      throw wrapped
    }
    result.backup = backupRecord?.path ?? null
    result.fileStat = { bytes: planned.savedBuffer.length, mode: stat.mode & 0o777 }
    result.applied = true
    result.committed = true
    result.phase = 'committed'
    result.committedOperations = result.executedOperations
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

function summarizeEvaluation(workbook, evaluated, cache, targetSheetNames = []) {
  const buckets = new Map()
  const bucket = name => {
    let entry = buckets.get(name)
    if (entry === undefined) {
      entry = { calculated: 0, unsupported: 0, mismatch: 0, errors: 0 }
      buckets.set(name, entry)
    }
    return entry
  }
  for (const name of targetSheetNames) bucket(name)
  for (const entry of evaluated.calculated) {
    const target = bucket(entry.sheet)
    target.calculated++
    if (entry.value !== null && typeof entry.value === 'object' && typeof entry.value.error === 'string') target.errors++
  }
  for (const entry of evaluated.unsupported) bucket(entry.sheet).unsupported++
  for (const entry of evaluated.mismatch) bucket(entry.sheet).mismatch++
  const sheets = []
  for (const [name, stats] of buckets) {
    const sheet = workbook.listSheets().find(item => item.name === name && item.kind === 'worksheet')
    let total = 0
    if (sheet !== undefined) {
      try {
        total = countFormulaCells(workbook, sheet)
      } catch {
        total = stats.calculated + stats.unsupported
      }
    }
    const checked = stats.calculated + stats.unsupported
    const cacheInfo = cache?.sheets?.[name] ?? { cached: 0, skipped: 0 }
    const skipped = Math.max(0, total - checked) + (cacheInfo.skipped ?? 0)
    sheets.push({
      sheet: name,
      total,
      checked,
      calculated: stats.calculated,
      cached: cacheInfo.cached ?? 0,
      skipped,
      failed: stats.unsupported,
      unsupported: stats.unsupported,
      errors: stats.errors,
      mismatch: stats.mismatch,
    })
  }
  return {
    checked: evaluated.checked,
    calculated: evaluated.calculated.slice(0, 200).map(entry => ({ sheet: entry.sheet, ref: entry.ref, value: entry.value })),
    calculatedTruncated: Math.max(0, evaluated.calculated.length - 200),
    mismatch: evaluated.mismatch.slice(0, 100),
    mismatchTruncated: Math.max(0, evaluated.mismatch.length - 100),
    unsupported: evaluated.unsupported.slice(0, 20),
    unsupportedCount: evaluated.unsupported.length,
    truncated: evaluated.truncated,
    ...(cache === null ? {} : { cached: cache.cached, cacheSkipped: cache.skipped }),
    sheets,
  }
}

/**
 * Persist the computed value of evaluated formulas as OOXML cached results.
 * Only cells the built-in engine actually calculated are written; unsupported,
 * circular and uncomputed cells keep whatever cache they had.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {ReturnType<typeof evaluateWorkbook>} evaluated
 */
export function persistCalculatedCaches(workbook, evaluated) {
  const grouped = new Map()
  const sheetStats = {}
  const bucket = name => (sheetStats[name] ??= { cached: 0, skipped: 0 })
  for (const entry of evaluated.calculated) {
    bucket(entry.sheet)
    if (entry.value === null || entry.value === undefined) {
      sheetStats[entry.sheet].skipped += 1
      continue
    }
    if (!grouped.has(entry.sheet)) grouped.set(entry.sheet, [])
    grouped.get(entry.sheet).push(entry)
  }
  let cached = 0
  let skipped = 0
  for (const [sheetName, entries] of grouped) {
    const sheet = workbook.listSheets().find(item => item.name === sheetName && item.kind === 'worksheet')
    if (sheet === undefined) {
      skipped += entries.length
      bucket(sheetName).skipped += entries.length
      continue
    }
    let root
    try {
      ({ root } = loadSheetRoot(workbook, sheet))
    } catch {
      skipped += entries.length
      bucket(sheetName).skipped += entries.length
      continue
    }
    const indexer = new SheetIndex(root)
    let touched = false
    for (const entry of entries) {
      const cell = indexer.cell(entry.ref)
      if (cell === undefined || !setCellCachedValue(cell, entry.value)) {
        skipped++
        sheetStats[sheetName].skipped += 1
        continue
      }
      cached++
      sheetStats[sheetName].cached += 1
      touched = true
    }
    if (touched) workbook.markSheetDirty(sheet, root)
  }
  return { cached, skipped, sheets: sheetStats }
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
    // Re-open validation must be linear in the number of changed cells. Scan
    // the edited range once per sheet and check every changed cell against
    // that single scan instead of re-scanning the whole worksheet per cell.
    let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0
    for (const record of records) {
      const range = parseRange(record.ref)
      r1 = Math.min(r1, range.r1)
      c1 = Math.min(c1, range.c1)
      r2 = Math.max(r2, range.r2)
      c2 = Math.max(c2, range.c2)
    }
    if (!Number.isFinite(r1)) continue
    const scan = scanSheetCells(xml, { r1, c1, r2, c2 }, sharedStrings)
    for (const record of records) {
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
