/**
 * Native layout diagnostics.
 *
 * The Office renderer answers "what does this sheet look like"; this module
 * answers "which cells are likely to be clipped or shown as ###?" without any
 * Office engine. It is a deterministic heuristic:
 *
 *  - numbers/dates wider than their column are reported as `hash` (Excel shows
 *    `###` when a numeric cell is too narrow);
 *  - long text in a non-wrapping cell is `truncated` when the adjacent cell is
 *    occupied, and `overflow` when it spills into an empty adjacent cell;
 *  - wrapped text is `wrapClipped` when the row height cannot show its lines;
 *  - issues are aggregated per column as `narrowColumns`.
 *
 * Character widths are estimated (CJK/full-width characters count as two
 * columns, Latin as one), so the report is a design aid rather than a
 * pixel-exact layout engine.
 */

import { clampRangeToCells, formatCellRef, formatRange, parseRange } from './refs.js'
import { readMerged, readLayout, scanSheetCells, usedRange } from './sheet.js'
import { printPlanForSheet } from './page.js'

const DEFAULT_MAX_CELLS = 200_000
const DEFAULT_MAX_ISSUES = 100
const DEFAULT_COL_WIDTH = 8.43
const DEFAULT_ROW_HEIGHT_PT = 15
const COLUMN_CHAR_PX = 7
const COLUMN_PADDING_PX = 5

function isWideCodePoint(codePoint) {
  return (codePoint >= 0x1100 && codePoint <= 0x115f)
    || (codePoint >= 0x2e80 && codePoint <= 0xa4cf)
    || (codePoint >= 0xac00 && codePoint <= 0xd7a3)
    || (codePoint >= 0xf900 && codePoint <= 0xfaff)
    || (codePoint >= 0xfe30 && codePoint <= 0xfe4f)
    || (codePoint >= 0xff00 && codePoint <= 0xff60)
    || (codePoint >= 0xffe0 && codePoint <= 0xffe6)
}

/** Approximate display width in Excel character columns. */
export function displayWidth(text) {
  let width = 0
  for (const character of String(text)) {
    width += isWideCodePoint(character.codePointAt(0)) ? 2 : 1
  }
  return width
}

function decimalsOf(formatCode) {
  const match = /\.([0#]+)/u.exec(formatCode)
  return match === null ? 0 : match[1].length
}

function formatDisplayNumber(value, formatCode, styles, styleIndex) {
  const code = formatCode || 'General'
  if (styles.isDateStyle(styleIndex)) {
    return styles.isTimeOnlyStyle(styleIndex) ? 'hh:mm:ss' : 'yyyy-mm-dd'
  }
  if (code === '' || /^general$/iu.test(code)) {
    if (!Number.isFinite(value)) return String(value)
    return String(Number(value.toPrecision(11)))
  }
  if (code.includes('%')) {
    const decimals = decimalsOf(code)
    return `${(value * 100).toFixed(decimals)}%`
  }
  if (code.includes('E+') || code.includes('E-')) {
    return value.toExponential(decimalsOf(code))
  }
  const decimals = decimalsOf(code)
  const grouped = /[#0],[#0]/u.test(code) || code.includes('#,##')
  let text = value.toFixed(decimals)
  if (grouped) {
    const negative = text.startsWith('-')
    const absolute = negative ? text.slice(1) : text
    const [whole, fraction] = absolute.split('.')
    const groupedWhole = whole.replace(/\B(?=(\d{3})+(?!\d))/gu, ',')
    text = `${negative ? '-' : ''}${groupedWhole}${fraction === undefined ? '' : `.${fraction}`}`
  }
  const currency = /[$¥€£]/u.exec(code)
  if (currency !== null) text = `${currency[0]}${text}`
  return text
}

function cellDisplay(cell, styles) {
  if (cell === undefined) return { text: '', kind: 'empty', width: 0 }
  if (cell.error === true) {
    const text = String(cell.value ?? '#VALUE!')
    return { text, kind: 'error', width: displayWidth(text) }
  }
  const value = cell.value
  if (value === null || value === undefined || value === '') return { text: '', kind: 'empty', width: 0 }
  const style = safeDescribe(styles, cell.style)
  if (typeof value === 'number') {
    if (cell.type === 'd') {
      return { text: String(value), kind: 'date', width: displayWidth(String(value)) }
    }
    const isDate = styles.isDateStyle(cell.style)
    const formatCode = styles.numberFormatCode(cell.style)
    const text = isDate
      ? (styles.isTimeOnlyStyle(cell.style) ? 'hh:mm:ss' : formatDisplayNumber(value, formatCode, styles, cell.style))
      : formatDisplayNumber(value, formatCode, styles, cell.style)
    return { text, kind: isDate ? 'date' : 'number', width: displayWidth(text), style }
  }
  if (typeof value === 'boolean') {
    const text = value ? 'TRUE' : 'FALSE'
    return { text, kind: 'boolean', width: displayWidth(text), style }
  }
  const text = String(value)
  return { text, kind: 'text', width: displayWidth(text), style }
}

function safeDescribe(styles, styleIndex) {
  try {
    return styles.describe(styleIndex) ?? {}
  } catch {
    return {}
  }
}

function cellEmpty(cell) {
  if (cell === undefined) return true
  if (cell.error === true) return false
  return cell.value === null || cell.value === undefined || cell.value === ''
}

function parseMerges(xml, scanRange) {
  const output = new Map()
  for (const reference of readMerged(xml, scanRange)) {
    try {
      const parsed = parseRange(reference)
      output.set(`${parsed.r1},${parsed.c1}`, parsed)
      for (let row = parsed.r1; row <= parsed.r2; row++) {
        for (let column = parsed.c1; column <= parsed.c2; column++) {
          if (row === parsed.r1 && column === parsed.c1) continue
          output.set(`${row},${column}`, null)
        }
      }
    } catch { /* ignore malformed merge */ }
  }
  return output
}

/**
 * Analyze one worksheet for likely clipping/overflow/narrow-column issues and
 * return its print pagination estimate.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 * @param {{range?: string, maxIssues?: number, maxCells?: number, printPlan?: boolean, maxPages?: number}} [options]
 */
export function analyzeSheetLayout(workbook, sheet, options = {}) {
  if (sheet.kind !== 'worksheet') {
    return {
      sheet: sheet.name,
      skipped: true,
      reason: `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`,
    }
  }
  const xml = workbook.sheetText(sheet)
  const used = usedRange(xml)
  let requested = used
  if (typeof options.range === 'string' && options.range.trim() !== '') {
    const parsed = parseRange(options.range)
    requested = { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
  }
  const maxCells = Number.isFinite(Number(options.maxCells)) && Number(options.maxCells) > 0
    ? Math.floor(Number(options.maxCells))
    : DEFAULT_MAX_CELLS
  const maxIssues = Number.isFinite(Number(options.maxIssues)) && Number(options.maxIssues) >= 0
    ? Math.floor(Number(options.maxIssues))
    : DEFAULT_MAX_ISSUES
  const clamped = clampRangeToCells(requested, maxCells)
  const range = { r1: clamped.r1, c1: clamped.c1, r2: clamped.r2, c2: clamped.c2 }
  const scanRange = { r1: range.r1, c1: range.c1, r2: Math.min(range.r2 + 1, 1_048_576), c2: Math.min(range.c2 + 1, 16_384) }
  const sharedStrings = workbook.getSharedStrings()
  const styles = workbook.getStyles()
  const scan = scanSheetCells(xml, scanRange, sharedStrings)
  const layout = readLayout(xml, scanRange)
  const merges = parseMerges(xml, scanRange)
  const defaultColumnWidth = Number.isFinite(layout.defaultColWidth) ? layout.defaultColWidth : DEFAULT_COL_WIDTH
  const defaultRowHeight = Number.isFinite(layout.defaultRowHeight) ? layout.defaultRowHeight : DEFAULT_ROW_HEIGHT_PT

  const columnLabel = index => {
    let value = index
    let label = ''
    while (value > 0) {
      const remainder = (value - 1) % 26
      label = String.fromCharCode(65 + remainder) + label
      value = Math.floor((value - 1) / 26)
    }
    return label
  }
  const columnInfo = column => {
    const entry = layout.columns?.[columnLabel(column)]
    const hidden = entry?.hidden === true
    const widthChars = hidden ? 0 : Number.isFinite(entry?.width) ? entry.width : defaultColumnWidth
    return { hidden, widthChars, pixels: Math.max(0, widthChars * COLUMN_CHAR_PX + COLUMN_PADDING_PX) }
  }
  const rowInfo = row => {
    const entry = layout.rows?.[row]
    const hidden = entry?.hidden === true
    const heightPt = hidden ? 0 : Number.isFinite(entry?.height) ? entry.height : defaultRowHeight
    return { hidden, heightPt }
  }

  const issueCounts = {}
  const issues = []
  const narrow = new Map()
  let scanned = 0

  const addIssue = (type, reference, row, column, info, extra) => {
    const columnInfoValue = columnInfo(column)
    const issue = {
      type,
      severity: type === 'overflow' ? 'info' : 'warning',
      sheet: sheet.name,
      cell: reference,
      column: columnLabel(column),
      columnWidthChars: Math.round(columnInfoValue.widthChars * 100) / 100,
      ...extra,
    }
    issueCounts[type] = (issueCounts[type] ?? 0) + 1
    if (issues.length < maxIssues) issues.push(issue)
    const previous = narrow.get(column)
    const recommended = Number(issue.requiredWidthChars ?? columnInfoValue.widthChars)
    narrow.set(column, {
      column: columnLabel(column),
      widthChars: Math.round(columnInfoValue.widthChars * 100) / 100,
      recommendedWidthChars: Math.max(previous?.recommendedWidthChars ?? 0, Math.ceil(recommended * 10) / 10),
      issueCount: (previous?.issueCount ?? 0) + 1,
    })
  }

  for (let row = range.r1; row <= range.r2; row++) {
    const rowState = rowInfo(row)
    for (let column = range.c1; column <= range.c2; column++) {
      const reference = formatCellRef(row, column)
      const cell = scan.cells.get(reference)
      const mergeKey = `${row},${column}`
      if (merges.has(mergeKey)) {
        if (merges.get(mergeKey) === null) continue // hidden member of a merge
      }
      if (cell === undefined) continue
      const colState = columnInfo(column)
      if (colState.hidden || rowState.hidden) continue
      scanned++
      const display = cellDisplay(cell, styles)
      if (display.kind === 'empty' || display.width <= 0) continue
      const style = { ...safeDescribe(styles, cell.style), ...display.style }
      const wrap = style.wrap === true
      const shrink = style.shrink === true
      const merged = merges.get(mergeKey)
      let spanColumns = 1
      let spanPixels = colState.pixels
      let nextColumn = column + 1
      if (merged !== undefined) {
        spanColumns = merged.c2 - merged.c1 + 1
        spanPixels = 0
        for (let index = merged.c1; index <= merged.c2; index++) spanPixels += columnInfo(index).pixels
        nextColumn = merged.c2 + 1
        // Merged cells display in the anchor box, not the first column box.
      }
      const availableChars = Math.max(0.1, (spanPixels - COLUMN_PADDING_PX) / COLUMN_CHAR_PX)
      const textWidth = display.width
      const requiredWidthChars = textWidth + 0.5

      if (display.kind === 'number' || display.kind === 'date' || display.kind === 'boolean' || display.kind === 'error') {
        if (!shrink && !wrap && textWidth > availableChars + 0.25) {
          addIssue('hash', reference, row, column, cell, {
            value: display.text.length > 40 ? `${display.text.slice(0, 40)}...` : display.text,
            requiredWidthChars,
            columnsSpanned: spanColumns,
          })
        }
      } else if (display.kind === 'text') {
        const lines = display.text.split(/\r?\n/u)
        if (wrap) {
          let lineCount = 0
          for (const line of lines) lineCount += Math.max(1, Math.ceil(displayWidth(line) / availableChars))
          const neededHeightPt = lineCount * defaultRowHeight
          const availableHeightPt = rowState.heightPt
          if (!shrink && neededHeightPt > availableHeightPt + 0.5) {
            addIssue('wrapClipped', reference, row, column, cell, {
              value: display.text.length > 40 ? `${display.text.slice(0, 40)}...` : display.text,
              requiredWidthChars,
              lines: lineCount,
              rowHeightPt: Math.round(availableHeightPt * 100) / 100,
              requiredHeightPt: Math.round(neededHeightPt * 100) / 100,
            })
          }
        } else if (!shrink) {
          const longestLine = Math.max(...lines.map(line => displayWidth(line)))
          if (longestLine > availableChars + 0.25) {
            const adjacentColumn = style.align === 'right'
              ? (merged === undefined ? column - 1 : merged.c1 - 1)
              : nextColumn
            const adjacent = adjacentColumn >= 1 ? scan.cells.get(formatCellRef(row, adjacentColumn)) : undefined
            const adjacentReference = adjacentColumn >= 1 ? formatCellRef(row, adjacentColumn) : undefined
            const adjacentOccupied = adjacentColumn < 1
              ? true
              : adjacentColumn > 16_384
                ? true
                : !cellEmpty(adjacent) && !(merges.get(`${row},${adjacentColumn}`) === null)
            const type = adjacentOccupied ? 'truncated' : 'overflow'
            addIssue(type, reference, row, column, cell, {
              value: display.text.length > 40 ? `${display.text.slice(0, 40)}...` : display.text,
              requiredWidthChars: longestLine + 0.5,
              ...(adjacentReference === undefined ? {} : { adjacentCell: adjacentReference }),
              columnsSpanned: spanColumns,
            })
          }
        }
      }
    }
  }

  const result = {
    sheet: sheet.name,
    range: formatRange(requested.r1, requested.c1, requested.r2, requested.c2),
    cellsScanned: scanned,
    truncated: clamped.truncated,
    issueTotal: Object.values(issueCounts).reduce((total, count) => total + count, 0),
    issueCounts,
    issues,
    issuesTruncated: issues.length < Object.values(issueCounts).reduce((total, count) => total + count, 0),
    narrowColumns: [...narrow.values()].sort((a, b) => b.issueCount - a.issueCount || a.column.localeCompare(b.column)),
    estimated: true,
    note: 'Layout diagnostics are heuristic estimates based on cell text, column widths, row heights, wrap and shrink settings; verify with xlsx_visual before delivery.',
  }
  if (options.printPlan !== false) {
    result.printPlan = printPlanForSheet(workbook, sheet, { maxPages: options.maxPages })
  }
  return result
}

/**
 * Recommend wider column widths for a worksheet's clipped/truncated columns.
 * Derived from analyzeSheetLayout's narrowColumns: only columns whose
 * recommended width is strictly greater than their current width are returned,
 * so an auto-fit operation never shrinks columns. Returns [] when no column
 * needs widening (or for non-worksheet sheets).
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} [sheet] worksheet name, index or sheet object; defaults to the first visible worksheet
 * @param {{range?: string, maxIssues?: number, maxCells?: number, maxPages?: number}} [options]
 * @returns {{column: string, currentWidthChars: number, recommendedWidthChars: number, issueCount: number, deltaWidthChars: number}[]}
 */
export function recommendedColumnWidths(workbook, sheet, options = {}) {
  const target = sheet !== null && typeof sheet === 'object' && typeof sheet.kind === 'string'
    ? sheet
    : workbook.findSheet(sheet)
  if (target === undefined || target === null) return []
  const result = analyzeSheetLayout(workbook, target, { ...options, printPlan: false })
  if (result.skipped === true || !Array.isArray(result.narrowColumns)) return []
  const output = []
  for (const entry of result.narrowColumns) {
    const currentWidthChars = Number.isFinite(entry.widthChars) ? entry.widthChars : 0
    const recommendedWidthChars = Number.isFinite(entry.recommendedWidthChars) ? entry.recommendedWidthChars : currentWidthChars
    if (!(recommendedWidthChars > currentWidthChars)) continue
    output.push({
      column: entry.column,
      currentWidthChars,
      recommendedWidthChars,
      issueCount: entry.issueCount,
      deltaWidthChars: Math.round((recommendedWidthChars - currentWidthChars) * 100) / 100,
    })
  }
  return output
}

/**
 * Analyze every worksheet (or one selected sheet) in a workbook.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{sheet?: string|number, range?: string, maxIssues?: number, maxCells?: number, printPlan?: boolean, maxPages?: number}} [options]
 */
export function analyzeLayout(workbook, options = {}) {
  const sheets = options.sheet === undefined
    ? workbook.listSheets()
    : [workbook.findSheet(options.sheet)]
  const results = sheets.map(sheet => analyzeSheetLayout(workbook, sheet, options))
  if (results.length === 1) return results[0]
  const combined = {
    sheets: results,
    truncated: results.some(item => item.truncated === true),
    issueTotal: results.reduce((total, item) => total + (item.issueTotal ?? 0), 0),
    issueCounts: {},
  }
  for (const item of results) {
    for (const [type, count] of Object.entries(item.issueCounts ?? {})) {
      combined.issueCounts[type] = (combined.issueCounts[type] ?? 0) + count
    }
  }
  return combined
}
