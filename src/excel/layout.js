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
const DEFAULT_FONT_SIZE_PT = 11
const WIDEN_ISSUES = new Set(['hash', 'truncated'])

function roundLayout(value) {
  return Math.round(value * 100) / 100
}

function fontSizeOf(styles, styleIndex, compactStyle) {
  const fromCompact = Number(compactStyle?.font?.size)
  if (Number.isFinite(fromCompact) && fromCompact > 0) return fromCompact
  try {
    const fromFull = Number(styles.describeFull(styleIndex)?.font?.size)
    if (Number.isFinite(fromFull) && fromFull > 0) return fromFull
  } catch { /* fall back to the OOXML default */ }
  return DEFAULT_FONT_SIZE_PT
}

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

function cellDisplay(cell, styles, styleIndex = cell.style) {
  if (cell === undefined) return { text: '', kind: 'empty', width: 0 }
  if (cell.error === true) {
    const text = String(cell.value ?? '#VALUE!')
    return { text, kind: 'error', width: displayWidth(text) }
  }
  const value = cell.value
  if (value === null || value === undefined || value === '') return { text: '', kind: 'empty', width: 0 }
  const style = safeDescribe(styles, styleIndex)
  if (typeof value === 'number') {
    if (cell.type === 'd') {
      return { text: String(value), kind: 'date', width: displayWidth(String(value)) }
    }
    const isDate = styles.isDateStyle(styleIndex)
    const formatCode = styles.numberFormatCode(styleIndex)
    const text = isDate
      ? (styles.isTimeOnlyStyle(styleIndex) ? 'hh:mm:ss' : formatDisplayNumber(value, formatCode, styles, styleIndex))
      : formatDisplayNumber(value, formatCode, styles, styleIndex)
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
    return { hidden, widthChars, pixels: Math.max(0, widthChars * COLUMN_CHAR_PX + COLUMN_PADDING_PX), style: Number.isInteger(entry?.style) ? entry.style : undefined }
  }
  const rowInfo = row => {
    const entry = layout.rows?.[row]
    const hidden = entry?.hidden === true
    const heightPt = hidden ? 0 : Number.isFinite(entry?.height) ? entry.height : defaultRowHeight
    return { hidden, heightPt, style: Number.isInteger(entry?.style) ? entry.style : undefined }
  }

  const issueCounts = {}
  const issues = []
  const narrow = new Map()
  const widthSuggestions = new Map()
  const rowHeightSuggestions = new Map()
  let scanned = 0

  const addIssue = (type, reference, row, column, info, extra) => {
    const columnInfoValue = columnInfo(column)
    const suggestedAction = type === 'wrapClipped' ? 'increaseRowHeight' : type === 'hash' || type === 'truncated' ? 'widenColumn' : 'review'
    const issue = {
      type,
      severity: type === 'overflow' ? 'info' : 'warning',
      suggestedAction,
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
    if (WIDEN_ISSUES.has(type)) {
      const targetWidth = roundLayout(Math.ceil(Number(issue.requiredWidthChars ?? columnInfoValue.widthChars) * 10) / 10)
      const previousWidth = widthSuggestions.get(column)
      widthSuggestions.set(column, {
        column: columnLabel(column),
        widthChars: roundLayout(columnInfoValue.widthChars),
        recommendedWidthChars: Math.max(previousWidth?.recommendedWidthChars ?? 0, targetWidth),
        issueCount: (previousWidth?.issueCount ?? 0) + 1,
      })
    } else if (type === 'wrapClipped') {
      const target = Number(extra.suggestedHeightPt ?? extra.requiredHeightPt ?? rowInfo(row).heightPt)
      const previousHeight = rowHeightSuggestions.get(row)
      rowHeightSuggestions.set(row, {
        row,
        heightPt: roundLayout(rowInfo(row).heightPt),
        recommendedHeightPt: Math.max(previousHeight?.recommendedHeightPt ?? 0, roundLayout(target)),
        issueCount: (previousHeight?.issueCount ?? 0) + 1,
      })
    }
  }

  const cellAt = (row, column) => scan.cells.get(formatCellRef(row, column))
  const slotOccupied = (row, column) => {
    if (merges.has(`${row},${column}`)) return true
    return !cellEmpty(cellAt(row, column))
  }

  // Sum the empty slots a non-wrapping text can spill into before the first
  // occupied boundary. The result distinguishes true clipping (truncated)
  // from harmless overflow into empty cells.
  const spillCapacity = (row, startColumn, step, initialChars) => {
    let totalChars = initialChars
    let boundary
    let column = startColumn
    const lowest = scanRange.c1
    while (column >= lowest && column <= scanRange.c2 && column <= 16_384) {
      if (slotOccupied(row, column)) {
        boundary = formatCellRef(row, column)
        break
      }
      totalChars += columnInfo(column).pixels / COLUMN_CHAR_PX
      column += step
    }
    const blocked = boundary !== undefined || column < 1 || column > 16_384
    return { totalChars, boundary, blocked }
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
      const effectiveStyle = cell.style !== 0 ? cell.style : (rowState.style ?? colState.style ?? 0)
      const display = cellDisplay(cell, styles, effectiveStyle)
      if (display.kind === 'empty' || display.width <= 0) continue
      const style = { ...safeDescribe(styles, effectiveStyle), ...display.style }
      const wrap = style.wrap === true
      const shrink = style.shrink === true
      const merged = merges.get(mergeKey)
      let spanColumns = 1
      let spanPixels = colState.pixels
      let nextColumn = column + 1
      let spanRows = 1
      let availableHeightPt = rowState.heightPt
      if (merged !== undefined) {
        spanColumns = merged.c2 - merged.c1 + 1
        spanPixels = 0
        for (let index = merged.c1; index <= merged.c2; index++) spanPixels += columnInfo(index).pixels
        nextColumn = merged.c2 + 1
        spanRows = merged.r2 - merged.r1 + 1
        availableHeightPt = 0
        for (let index = merged.r1; index <= merged.r2; index++) {
          const slot = rowInfo(index)
          if (!slot.hidden) availableHeightPt += slot.heightPt
        }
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
          const fontSizePt = fontSizeOf(styles, effectiveStyle, style)
          const lineHeightPt = Math.max(defaultRowHeight, Math.ceil(fontSizePt * 1.35))
          const neededHeightPt = lineCount * lineHeightPt
          if (!shrink && neededHeightPt > availableHeightPt + 0.5) {
            const suggestedHeightPt = roundLayout(rowState.heightPt + Math.max(0, neededHeightPt - availableHeightPt))
            addIssue('wrapClipped', reference, row, column, cell, {
              value: display.text.length > 40 ? `${display.text.slice(0, 40)}...` : display.text,
              requiredWidthChars,
              lines: lineCount,
              rowHeightPt: roundLayout(availableHeightPt),
              requiredHeightPt: roundLayout(neededHeightPt),
              suggestedHeightPt,
              ...(spanRows > 1 ? { rowSpan: spanRows } : {}),
            })
          }
        } else if (!shrink) {
          const longestLine = Math.max(...lines.map(line => displayWidth(line)))
          if (longestLine > availableChars + 0.25) {
            const direction = style.align === 'right' ? -1 : 1
            const adjacentColumn = direction === -1
              ? (merged === undefined ? column - 1 : merged.c1 - 1)
              : nextColumn
            const capacity = spillCapacity(row, adjacentColumn, direction, availableChars)
            const clipped = capacity.blocked && longestLine > capacity.totalChars + 0.25
            const type = clipped ? 'truncated' : 'overflow'
            addIssue(type, reference, row, column, cell, {
              value: display.text.length > 40 ? `${display.text.slice(0, 40)}...` : display.text,
              requiredWidthChars: longestLine + 0.5,
              ...(capacity.boundary === undefined ? {} : { adjacentCell: capacity.boundary }),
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
    widthSuggestions: [...widthSuggestions.values()].sort((a, b) => b.issueCount - a.issueCount || a.column.localeCompare(b.column)),
    rowHeightSuggestions: [...rowHeightSuggestions.values()].sort((a, b) => a.row - b.row),
    estimated: true,
    note: 'Layout diagnostics are heuristic estimates based on cell text, column widths, row heights, font size, wrap and shrink settings; verify with xlsx_visual before delivery. widthSuggestions only covers hash/truncated issues; rowHeightSuggestions covers wrapClipped.',
  }
  if (options.printPlan !== false) {
    result.printPlan = printPlanForSheet(workbook, sheet, { maxPages: options.maxPages })
  }
  return result
}

/**
 * Recommend wider column widths for clipped/truncated columns (hash/truncated).
 * Uses analyzeSheetLayout's widthSuggestions, not overflow hints or wrapped
 * text: those are either harmless or need a row-height fix instead. Only
 * columns whose recommended width is strictly greater than their current width
 * are returned, so an auto-fit operation never shrinks columns. Returns [] when
 * no column needs widening (or for non-worksheet sheets).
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
  if (result.skipped === true || !Array.isArray(result.widthSuggestions)) return []
  const output = []
  for (const entry of result.widthSuggestions) {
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
 * Recommend row heights for wrapped text that is clipped by the current row
 * height. The returned height is the value to pass to the row operation: for a
 * vertically merged range it is the anchor row's new height (current anchor
 * height plus the span deficit), so the merged area's total height fits the
 * wrapped lines. Rows whose content is not clipped are omitted.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} [sheet] worksheet name, index or sheet object; defaults to the first visible worksheet
 * @param {{range?: string, maxIssues?: number, maxCells?: number}} [options]
 * @returns {{row: number, currentHeightPt: number, recommendedHeightPt: number, issueCount: number, deltaHeightPt: number}[]}
 */
export function recommendedRowHeights(workbook, sheet, options = {}) {
  const target = sheet !== null && typeof sheet === 'object' && typeof sheet.kind === 'string'
    ? sheet
    : workbook.findSheet(sheet)
  if (target === undefined || target === null) return []
  const result = analyzeSheetLayout(workbook, target, { ...options, printPlan: false })
  if (result.skipped === true || !Array.isArray(result.rowHeightSuggestions)) return []
  const output = []
  for (const entry of result.rowHeightSuggestions) {
    const currentHeightPt = Number.isFinite(entry.heightPt) ? entry.heightPt : 0
    const recommendedHeightPt = Number.isFinite(entry.recommendedHeightPt) ? entry.recommendedHeightPt : currentHeightPt
    if (!(recommendedHeightPt > currentHeightPt)) continue
    output.push({
      row: entry.row,
      currentHeightPt,
      recommendedHeightPt,
      issueCount: entry.issueCount,
      deltaHeightPt: roundLayout(recommendedHeightPt - currentHeightPt),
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
