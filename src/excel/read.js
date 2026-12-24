/**
 * Model-facing workbook inspection and range reading.
 *
 * Output shape is intentionally sparse: a 2D value matrix, a sparse formula
 * map, a deduplicated style library and only the layout/extras the caller
 * asked for. This keeps one "look at the sheet" call cheap in tokens.
 */

import { fail } from './errors.js'
import { evaluateWorkbook } from './evaluate.js'
import { parseRange, clampRangeToCells, formatRange, rangeCellCount, rangesOverlap } from './refs.js'
import { readComments, readConditionalFormats, readHyperlinks, readLayout, readMerged, readTables, readValidations, scanSheetCells, sheetMeta, usedRange } from './sheet.js'
import { readPageSetup } from './page.js'
import { readWorkbookTheme } from './design.js'
import { cleanNumber, serialToIso } from './values.js'

/**
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{sheet?: string|number, include?: string[], maxStyles?: number}} args
 * @param {{path: string, bytes: number, version: string, extension: string}} file
 */
export function inspectWorkbook(workbook, args, file) {
  const include = new Set(args.include ?? ['summary', 'sheets', 'warnings'])
  const maxStyles = Math.max(1, Math.min(Number(args.maxStyles ?? 40), 200))
  const selected = args.sheet === undefined ? undefined : workbook.findSheet(args.sheet)
  const sheets = (selected === undefined ? workbook.listSheets() : [selected]).map(sheet => {
    try {
      return sheetMeta(workbook, sheet)
    } catch (error) {
      return {
        name: sheet.name, index: sheet.index, kind: sheet.kind, state: sheet.state,
        error: error instanceof Error ? error.message : String(error),
      }
    }
  })
  const result = {
    file: {
      path: file.path,
      bytes: file.bytes,
      extension: file.extension,
      version: file.version,
      hasMacros: workbook.hasMacros,
      signed: workbook.signed,
      strict: workbook.strict,
      date1904: workbook.date1904,
      hasExternalLinks: workbook.hasExternalLinks,
    },
    sheets,
  }
  if (include.has('summary')) {
    result.summary = {
      sheets: workbook.listSheets().length,
      worksheets: workbook.listSheets().filter(sheet => sheet.kind === 'worksheet').length,
      visible: workbook.listSheets().filter(sheet => sheet.state === 'visible').length,
      charts: sheets.reduce((total, sheet) => total + (sheet.charts ?? 0), 0),
      images: sheets.reduce((total, sheet) => total + (sheet.images ?? 0), 0),
      tables: sheets.reduce((total, sheet) => total + (sheet.tables ?? 0), 0),
      comments: sheets.reduce((total, sheet) => total + (sheet.comments ?? 0), 0),
      sparklines: sheets.reduce((total, sheet) => total + (sheet.sparklines ?? 0), 0),
      pivotTables: sheets.reduce((total, sheet) => total + (sheet.pivotTables ?? 0), 0),
      definedNames: workbook.getDefinedNames().length,
    }
  }
  if (include.has('namedRanges')) {
    result.namedRanges = workbook.getDefinedNames().map(item => ({
      name: item.name,
      refersTo: item.text,
      ...(item.localSheetId === undefined ? {} : { localSheet: workbook.sheets[item.localSheetId]?.name }),
      ...(item.hidden ? { hidden: true } : {}),
    }))
  }
  if (include.has('features')) {
    result.features = workbook.featureCounts()
  }
  if (include.has('styles')) {
    try {
      const styles = workbook.getStyles()
      const samples = []
      const seen = new Set()
      for (let index = 0; index < styles.cellXfCount && samples.length < maxStyles; index++) {
        const description = styles.describe(index)
        if (description === undefined) continue
        const signature = JSON.stringify(description)
        if (seen.has(signature)) continue
        seen.add(signature)
        samples.push({ id: index, ...description })
      }
      result.styles = {
        counts: {
          fonts: styles.fonts.length,
          fills: styles.fills.length,
          borders: styles.borders.length,
          cellFormats: styles.cellXfs.length,
          numberFormats: styles.numFmts.size,
        },
        samples,
      }
    } catch (error) {
      result.styles = { error: error instanceof Error ? error.message : String(error) }
    }
  }
  if (include.has('theme')) {
    result.theme = readWorkbookTheme(workbook)
  }
  result.warnings = [...workbook.warnings]
  if (workbook.hasMacros) {
    result.warnings.push('This workbook contains a VBA project. Macros are preserved byte for byte and never executed.')
  }
  if (workbook.hasExternalLinks) {
    result.warnings.push('External links are preserved but not refreshed.')
  }
  const totalCharts = result.summary?.charts ?? sheets.reduce((total, sheet) => total + (sheet.charts ?? 0), 0)
  const totalPivots = result.summary?.pivotTables ?? sheets.reduce((total, sheet) => total + (sheet.pivotTables ?? 0), 0)
  if (totalCharts > 0 || totalPivots > 0) {
    result.warnings.push('Charts and pivot tables are preserved as package parts; they are not recalculated or re-rendered by this plugin.')
  }
  if (sheets.some(sheet => sheet.protected === true)) {
    result.warnings.push('One or more worksheets are protected. Protection flags are preserved; cell editing is not blocked by this plugin.')
  }
  result.hints = {
    read: 'Call xlsx_read with a sheet and range to see values, formulas and styles.',
    verify: 'Use xlsx_visual to render and inspect the workbook, and xlsx_analyze mode:"delivery" for a read-only readiness gate.',
  }
  return result
}

/**
 * Read one range of a worksheet.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{sheet?: string|number, range?: string, maxCells?: number, styleDetail?: string, include?: string[]}} args
 * @param {{path: string, bytes: number, version: string}} file
 */
export function readWorkbookRange(workbook, args, file) {
  let sheet = workbook.findSheet(args.sheet)
  const explicitRange = args.range !== undefined && args.range !== null && String(args.range).trim() !== ''
  let range
  if (explicitRange) {
    const parsed = parseRange(args.range)
    if (parsed.sheet !== undefined) {
      sheet = workbook.findSheet(parsed.sheet)
    }
    if (sheet.kind !== 'worksheet') fail('SHEET_NOT_WORKSHEET', `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`)
    range = { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
  } else if (sheet.kind !== 'worksheet') {
    fail('SHEET_NOT_WORKSHEET', `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`)
  }
  const xml = workbook.sheetText(sheet)
  const used = usedRange(xml)
  if (!explicitRange) range = used
  const notes = []
  if (args.range !== undefined && args.range !== null && String(args.range).trim() !== '') {
    const overlap = {
      r1: Math.max(range.r1, used.r1), c1: Math.max(range.c1, used.c1),
      r2: Math.min(range.r2, used.r2), c2: Math.min(range.c2, used.c2),
    }
    if (overlap.r1 > overlap.r2 || overlap.c1 > overlap.c2) {
      return emptyResult(file, sheet, range, 'the requested range is outside the used area of this worksheet')
    }
    if (overlap.r1 !== range.r1 || overlap.c1 !== range.c1 || overlap.r2 !== range.r2 || overlap.c2 !== range.c2) {
      notes.push(`range extends beyond the used area ${formatRange(used.r1, used.c1, used.r2, used.c2)}; blank cells are included`)
    }
  }

  const maxCells = Math.max(1, Math.min(Number(args.maxCells ?? 2000), 20_000))
  const clamped = clampRangeToCells(range, maxCells)
  if (clamped.truncated) {
    notes.push(`the range holds ${rangeCellCount(range)} cells; returned the first ${maxCells} cells. Continue with nextRange.`)
    range = { r1: clamped.r1, c1: clamped.c1, r2: clamped.r2, c2: clamped.c2 }
  }

  if (rangeCellCount(range) > maxCells) {
    fail('RANGE_TOO_LARGE', `range ${formatRange(range.r1, range.c1, range.r2, range.c2)} exceeds maxCells=${maxCells}`)
  }

  const sharedStrings = workbook.getSharedStrings()
  const styles = workbook.getStyles()
  const includeStyles = args.styleDetail !== 'none'
  const scan = scanSheetCells(xml, range, sharedStrings)
  const rowCount = range.r2 - range.r1 + 1
  const columnCount = range.c2 - range.c1 + 1
  const values = Array.from({ length: rowCount }, () => Array.from({ length: columnCount }, () => null))
  const formulas = {}
  const styleDefs = {}
  const cellStyles = {}
  const types = {}

  for (const cell of scan.cells.values()) {
    const rowIndex = cell.row - range.r1
    const columnIndex = cell.column - range.c1
    if (rowIndex < 0 || rowIndex >= rowCount || columnIndex < 0 || columnIndex >= columnCount) continue
    let value = cell.value
    if (cell.error) {
      types[cell.ref] = 'error'
    } else if (typeof value === 'number' && styles.isDateStyle(cell.style)) {
      value = serialToIso(value, workbook.date1904, { timeOnly: styles.isTimeOnlyStyle(cell.style) })
      types[cell.ref] = 'date'
    } else if (cell.type === 'd') {
      types[cell.ref] = 'date'
    } else if (typeof value === 'number') {
      value = cleanNumber(value)
    }
    values[rowIndex][columnIndex] = value ?? null
    if (cell.formula !== undefined) formulas[cell.ref] = `=${cell.formula}`
    if (includeStyles && cell.style !== 0) {
      const key = String(cell.style)
      if (styleDefs[key] === undefined) {
        const description = styles.describe(cell.style, args.styleDetail === 'full' ? 'full' : 'compact')
        styleDefs[key] = description ?? {}
      }
      cellStyles[cell.ref] = cell.style
    }
  }

  const include = new Set(args.include ?? ['formulas', 'merges', 'layout'])
  const result = {
    file: { path: file.path, bytes: file.bytes, version: file.version },
    sheet: sheet.name,
    range: formatRange(range.r1, range.c1, range.r2, range.c2),
    rows: rowCount,
    columns: columnCount,
    values,
  }
  if (Object.keys(formulas).length > 0) result.formulas = formulas
  if (Object.keys(styleDefs).length > 0) {
    result.styleDefs = styleDefs
    result.cellStyles = cellStyles
  }
  if (Object.keys(types).length > 0) result.types = types
  if (include.has('merges')) {
    const merged = readMerged(xml, range)
    if (merged.length > 0) result.merged = merged
  }
  if (include.has('layout')) {
    const layout = readLayout(xml, range)
    if (Object.keys(layout).length > 0) {
      result.layout = layout
      // Dimension-level styles are referenced by layout (columns[X].style /
      // rows[N].style) but not by any cell style id. Include their definitions
      // so clients can inspect a column/row style without guessing its index.
      const referencedStyles = new Set()
      for (const entry of Object.values(layout.columns ?? {})) {
        if (Number.isInteger(entry.style)) referencedStyles.add(entry.style)
      }
      for (const entry of Object.values(layout.rows ?? {})) {
        if (Number.isInteger(entry.style)) referencedStyles.add(entry.style)
      }
      for (const styleIndex of referencedStyles) {
        const key = String(styleIndex)
        if (styleDefs[key] !== undefined) continue
        const description = styles.describe(styleIndex, args.styleDetail === 'full' ? 'full' : 'compact')
        styleDefs[key] = description ?? {}
      }
      if (Object.keys(styleDefs).length > 0) result.styleDefs = styleDefs
    }
  }
  if (include.has('pageSetup')) {
    result.pageSetup = readPageSetup(workbook, sheet)
  }
  if (include.has('validation')) {
    const validations = readValidations(xml).filter(item => intersectsReference(item.ranges, range))
    if (validations.length > 0) result.validation = validations
  }
  if (include.has('comments')) {
    const comments = readComments(workbook, sheet)
    const filtered = Object.fromEntries(Object.entries(comments).filter(([reference]) => referenceInRange(reference, range)))
    if (Object.keys(filtered).length > 0) result.comments = filtered
  }
  if (include.has('hyperlinks')) {
    const hyperlinks = readHyperlinks(workbook, sheet).filter(item => item.ref === '' || referenceInRange(item.ref, range))
    if (hyperlinks.length > 0) result.hyperlinks = hyperlinks
  }
  if (include.has('tables')) {
    const tables = readTables(workbook, sheet).filter(item => {
      try { return rangesOverlap(parseRange(item.range), range) } catch { return false }
    })
    if (tables.length > 0) result.tables = tables
  }
  if (include.has('conditionalFormats')) {
    const formats = readConditionalFormats(xml).filter(item => intersectsReference(item.ranges, range))
    if (formats.length > 0) result.conditionalFormats = formats
  }
  if (include.has('calculation')) {
    const missing = []
    for (const [reference, cell] of scan.cells) {
      if (cell.formula === undefined || cell.formula === '') continue
      if (cell.value === null || cell.value === undefined) missing.push(reference)
    }
    const evaluated = evaluateWorkbook(workbook, {
      sheet: sheet.name,
      range: formatRange(range.r1, range.c1, range.r2, range.c2),
    })
    result.formulaCache = {
      checked: evaluated.checked,
      missing,
      stale: evaluated.mismatch.map(entry => ({
        ref: entry.ref,
        formula: entry.formula,
        cached: entry.cached,
        computed: entry.computed,
      })),
      unsupported: evaluated.unsupported,
      truncated: evaluated.truncated,
    }
  }
  if (Object.keys(styleDefs).length > 0 && args.styleDetail === 'full') {
    result.styleDetail = 'full'
  }
  if (clamped.truncated) {
    result.truncated = true
    const nextStart = range.r2 + 1
    result.nextRange = nextStart <= used.r2 ? formatRange(nextStart, range.c1, used.r2, range.c2) : undefined
  }
  if (notes.length > 0) result.notes = notes
  if (scan.cells.size === 0) result.empty = true
  return result
}

function emptyResult(file, sheet, range, note) {
  return {
    file: { path: file.path, bytes: file.bytes, version: file.version },
    sheet: sheet.name,
    range: formatRange(range.r1, range.c1, range.r2, range.c2),
    rows: 0,
    columns: 0,
    values: [],
    empty: true,
    notes: [note],
  }
}

function referenceInRange(reference, range) {
  try {
    const parsed = parseRange(reference)
    return rangesOverlap(parsed, range)
  } catch {
    return false
  }
}

function intersectsReference(references, range) {
  if (typeof references !== 'string') return false
  return references.split(/\s+/u).some(reference => referenceInRange(reference, range))
}
