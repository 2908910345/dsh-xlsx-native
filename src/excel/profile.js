/**
 * Read-only data profiling for AI-friendly workbook understanding.
 *
 * The inspector answers "what is in the package"; this module answers "what
 * does the data look like". It finds likely header rows and table regions,
 * classifies each column, and surfaces the data-quality signals an author
 * should know before writing formulas, charts or validation rules.
 *
 * All findings are deterministic estimates based on cell values and number
 * formats. They never mutate the workbook and are bounded by maxRows /
 * maxColumns / maxDistinct so a large sheet cannot flood a tool response.
 */

import { fail } from './errors.js'
import { parseRange, formatRange, formatCellRef, columnLabel } from './refs.js'
import { scanSheetCells, usedRange, readTables } from './sheet.js'
import { serialToIso } from './values.js'

const DEFAULT_MAX_ROWS = 50_000
const DEFAULT_MAX_COLUMNS = 80
const DEFAULT_MAX_DISTINCT = 25
const MAX_EXAMPLES = 4
const TOTAL_LABEL = /^(?:total|grand\s+total|subtotal|sum|合计|总计|小计|汇总)$/iu
const NUMBER_TEXT = /^[-+]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)\s*%?$/u
const ISO_DATE_TEXT = /^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T ]\d{2}:\d{2}(?::\d{2})?)?$/u
const PERCENT_HEADER = /(?:率|占比|比例|百分比|percent(?:age)?|rate|ratio|margin|growth)/iu
const DATE_HEADER = /(?:日期|时间|年月|月份|date|time|month|period)/iu
const CURRENCY_HEADER = /(?:金额|收入|成本|利润|销售额|销售|预算|价格|费用|支出|营收|工资|余额|amount|revenue|sales|cost|profit|price|budget|expense|salary|balance)/iu
const QUANTITY_HEADER = /(?:数量|人数|次数|件数|销量|库存|天数|qty|quantity|count|units|stock|days)/iu

function integerOption(value, fallback, min, max) {
  const numeric = Number(value)
  if (!Number.isFinite(numeric)) return fallback
  return Math.max(min, Math.min(Math.trunc(numeric), max))
}

function cellIsEmpty(cell) {
  if (cell === undefined) return true
  if (cell.error === true) return false
  if (typeof cell.formula === 'string' && cell.formula !== '') return false
  return cell.value === null || cell.value === undefined || (typeof cell.value === 'string' && cell.value.trim() === '')
}

function displayValue(value) {
  if (value === null || value === undefined) return null
  if (typeof value === 'number') return Number.isInteger(value) ? value : Number(value.toPrecision(15))
  return value
}

function rowCells(scan, row, c1, c2) {
  const output = []
  for (let column = c1; column <= c2; column++) {
    output.push(scan.cells.get(formatCellRef(row, column)))
  }
  return output
}

function rowNonEmptyCount(scan, row, c1, c2) {
  let count = 0
  for (let column = c1; column <= c2; column++) {
    if (!cellIsEmpty(scan.cells.get(formatCellRef(row, column)))) count++
  }
  return count
}

function rowLooksLikeTotal(scan, row, c1, c2) {
  for (let column = c1; column <= c2; column++) {
    const cell = scan.cells.get(formatCellRef(row, column))
    if (cellIsEmpty(cell)) continue
    return typeof cell.value === 'string' && TOTAL_LABEL.test(cell.value.trim())
  }
  return false
}

function headerText(scan, row, column, styles, date1904) {
  const cell = scan.cells.get(formatCellRef(row, column))
  if (cell === undefined || cell.value === null || cell.value === undefined) return ''
  let value = cell.value
  if (typeof value === 'number' && styles.isDateStyle(cell.style)) value = serialToIso(value, date1904)
  return String(value).trim()
}

function classifyCell(cell, styles, date1904) {
  if (cell === undefined) return { kind: 'empty', value: null }
  if (cell.error === true) return { kind: 'error', value: cell.value }
  const value = cell.value
  if (value === null || value === undefined || (typeof value === 'string' && value.trim() === '')) {
    return typeof cell.formula === 'string' && cell.formula !== ''
      ? { kind: 'formula', value: null }
      : { kind: 'empty', value: null }
  }
  if (typeof value === 'boolean') return { kind: 'boolean', value }
  if (typeof value === 'number') {
    if (styles.isDateStyle(cell.style)) {
      return { kind: 'date', value: serialToIso(value, date1904, { timeOnly: styles.isTimeOnlyStyle(cell.style) }) }
    }
    return { kind: 'number', value }
  }
  if (cell.type === 'd') return { kind: 'date', value }
  return { kind: 'text', value: String(value) }
}

function isNumericText(text) {
  return NUMBER_TEXT.test(text.trim())
}

function roundStat(value) {
  if (!Number.isFinite(value)) return value
  return Number(value.toPrecision(12))
}

/**
 * Infer a header row from cell density and types. Title rows with a single
 * merged caption are naturally skipped because they contain fewer than two
 * populated cells in the scanned column span.
 */
function findHeaderRow(scan, range) {
  let fallback
  for (let row = range.r1; row <= Math.min(range.r2, range.r1 + 500); row++) {
    const count = rowNonEmptyCount(scan, row, range.c1, range.c2)
    if (count === 0) continue
    if (fallback === undefined) fallback = row
    if (count < 2 || row >= range.r2) continue
    if (rowLooksLikeTotal(scan, row, range.c1, range.c2)) continue
    let strings = 0
    for (let column = range.c1; column <= range.c2; column++) {
      const cell = scan.cells.get(formatCellRef(row, column))
      if (cell !== undefined && typeof cell.value === 'string' && cell.value.trim() !== '') strings++
    }
    const nextCount = rowNonEmptyCount(scan, row + 1, range.c1, range.c2)
    const nextTotal = rowLooksLikeTotal(scan, row + 1, range.c1, range.c2)
    if (strings >= 1 && nextCount >= 1 && !nextTotal) return { row, fallback: false }
  }
  return fallback === undefined ? undefined : { row: fallback, fallback: true }
}

function trimColumns(scan, r1, r2, c1, c2) {
  let left = c2 + 1
  let right = c1 - 1
  for (let row = r1; row <= r2; row++) {
    for (let column = c1; column <= c2; column++) {
      if (cellIsEmpty(scan.cells.get(formatCellRef(row, column)))) continue
      if (column < left) left = column
      if (column > right) right = column
    }
  }
  return left > right ? { c1, c2: c1 } : { c1: left, c2: right }
}

function profileColumns(scan, range, headerRow, headerRowEnd, styles, date1904, options) {
  const columns = []
  const issues = []
  const headersSeen = new Map()
  for (let column = range.c1; column <= range.c2; column++) {
    const header = headerText(scan, headerRow, column, styles, date1904)
    const letter = columnLabel(column)
    const counts = { number: 0, date: 0, boolean: 0, text: 0, formulaOnly: 0, error: 0, empty: 0, numbersAsText: 0, dateAsText: 0, formula: 0 }
    const numbers = []
    const dates = []
    const distinct = new Set()
    let distinctCapped = false
    let firstDataRow = headerRowEnd + 1
    let numericStylePercent = 0
    let numericStyleCount = 0
    let lastDataRow = headerRowEnd
    for (let row = firstDataRow; row <= range.r2; row++) {
      const cell = scan.cells.get(formatCellRef(row, column))
      const classified = classifyCell(cell, styles, date1904)
      if (classified.kind === 'empty') {
        counts.empty++
        continue
      }
      lastDataRow = row
      if (classified.kind === 'formula') counts.formulaOnly++
      else counts[classified.kind]++
      if (cell?.formula !== undefined && cell.formula !== '') counts.formula++
      if (classified.kind === 'number') {
        numbers.push(classified.value)
        numericStyleCount++
        if (String(styles.numberFormatCode(cell?.style ?? 0)).includes('%')) numericStylePercent++
      } else if (classified.kind === 'date') {
        dates.push(classified.value)
      } else if (classified.kind === 'text') {
        const text = classified.value
        if (isNumericText(text)) counts.numbersAsText++
        else if (ISO_DATE_TEXT.test(text.trim())) counts.dateAsText++
      }
      if (classified.kind === 'number' || classified.kind === 'date') {
        const key = `${classified.kind}:${classified.value}`
        if (!distinct.has(key)) {
          if (distinct.size >= options.maxDistinct) distinctCapped = true
          else distinct.add(key)
        }
      } else if (classified.kind === 'text' || classified.kind === 'boolean') {
        const key = `${classified.kind}:${classified.value}`
        if (!distinct.has(key)) {
          if (distinct.size >= options.maxDistinct) distinctCapped = true
          else distinct.add(key)
        }
      }
    }
    const nonEmpty = counts.number + counts.date + counts.boolean + counts.text + counts.formulaOnly + counts.error
    const substantive = counts.number + counts.date + counts.boolean + counts.text + counts.formulaOnly
    const total = Math.max(0, lastDataRow - firstDataRow + 1)
    const nonNumeric = counts.date + counts.boolean + counts.text
    const headerPercent = PERCENT_HEADER.test(header)
    const isPercent = headerPercent || (numericStyleCount > 0 && numericStylePercent / numericStyleCount >= 0.6)
    let inferredType = 'empty'
    if (counts.error > 0 && nonEmpty === counts.error) inferredType = 'error'
    else if (nonEmpty > 0) {
      const parts = []
      if (counts.number > 0) parts.push(isPercent ? 'percentage' : numbers.every(Number.isInteger) ? 'integer' : 'number')
      if (counts.date > 0) parts.push('date')
      if (counts.boolean > 0) parts.push('boolean')
      if (counts.text > 0) parts.push('text')
      if (counts.formulaOnly > 0 && counts.number + counts.date + counts.boolean + counts.text === 0) parts.push('formula')
      const mixed = parts.length > 1 && parts.some(part => {
        if (part === 'text') return counts.text / substantive >= 0.1
        if (part === 'date') return counts.date / substantive >= 0.1
        if (part === 'boolean') return counts.boolean / substantive >= 0.1
        return counts.number / substantive >= 0.1
      })
      inferredType = mixed ? 'mixed' : parts[0]
    }
    let role = 'unknown'
    if (inferredType === 'date') role = 'date'
    else if (inferredType === 'percentage' || inferredType === 'number' || inferredType === 'integer') role = 'measure'
    else if (inferredType === 'boolean') role = 'flag'
    else if (inferredType === 'formula') role = 'calculated'
    else if (inferredType === 'text') {
      if (!distinctCapped && nonEmpty >= 2 && distinct.size === nonEmpty) role = 'identifier'
      else if (distinct.size <= Math.max(12, Math.ceil(nonEmpty * 0.05))) role = 'dimension'
      else role = 'text'
    } else if (inferredType === 'mixed') role = 'mixed'
    else if (inferredType === 'error') role = 'error'

    const normalizedHeader = header.toLocaleLowerCase()
    if (header !== '') {
      if (headersSeen.has(normalizedHeader)) {
        issues.push({
          code: 'DUPLICATE_HEADER', severity: 'warn', column: letter, header,
          message: `column ${letter} repeats the header "${header}" already used by column ${headersSeen.get(normalizedHeader)}`,
          hint: 'Give every column a unique header before using it as an Excel table or in lookup formulas.',
        })
      } else headersSeen.set(normalizedHeader, letter)
    } else if (nonEmpty > 0) {
      issues.push({
        code: 'BLANK_HEADER', severity: 'warn', column: letter, header: '',
        message: `column ${letter} has data but no header in row ${headerRow}`,
        hint: 'Fill the header cell so tables, charts and structured references can name the column.',
      })
    }
    if (counts.numbersAsText > 0) {
      issues.push({
        code: 'NUMBERS_AS_TEXT', severity: 'warn', sheet: undefined, column: letter, header,
        message: `${counts.numbersAsText} value(s) in column ${letter}${header === '' ? '' : ` (${header})`} look numeric but are stored as text`,
        hint: 'Write these cells as numbers (valueType:"number") or use a numeric formula so SUM/AVERAGE include them.',
      })
    }
    if (counts.dateAsText > 0) {
      issues.push({
        code: 'DATES_AS_TEXT', severity: 'warn', column: letter, header,
        message: `${counts.dateAsText} date-like value(s) in column ${letter}${header === '' ? '' : ` (${header})`} are stored as text`,
        hint: 'Write dates with valueType:"date" so date arithmetic, sorting and charts use real dates.',
      })
    }
    if (inferredType === 'mixed') {
      issues.push({
        code: 'MIXED_TYPES', severity: 'warn', column: letter, header,
        message: `column ${letter}${header === '' ? '' : ` (${header})`} mixes more than one data type`,
        hint: 'Normalize the column to one type before summing, charting or sorting it.',
      })
    }
    if (counts.error > 0) {
      issues.push({
        code: 'ERROR_VALUES', severity: 'block', column: letter, header,
        message: `${counts.error} error value(s) appear in column ${letter}${header === '' ? '' : ` (${header})`}`,
        hint: 'Inspect the failing formulas and fix their inputs before delivery.',
      })
    }

    const examples = [...distinct].slice(0, MAX_EXAMPLES).map(item => {
      const index = item.indexOf(':')
      return item.slice(index + 1)
    })
    const numericStats = numbers.length === 0 ? undefined : {
      count: numbers.length,
      min: roundStat(Math.min(...numbers)),
      max: roundStat(Math.max(...numbers)),
      sum: roundStat(numbers.reduce((totalValue, value) => totalValue + value, 0)),
      mean: roundStat(numbers.reduce((totalValue, value) => totalValue + value, 0) / numbers.length),
    }
    const dateStats = dates.length === 0 ? undefined : {
      count: dates.length,
      min: [...dates].sort()[0],
      max: [...dates].sort().at(-1),
    }
    columns.push({
      column: letter,
      header,
      inferredType,
      role,
      rows: total,
      nonEmpty,
      blank: counts.empty,
      blankRatio: total === 0 ? 0 : roundStat(counts.empty / total),
      uniqueSample: distinct.size,
      uniqueCapped: distinctCapped,
      formulaCount: counts.formula,
      formulaShare: nonEmpty === 0 ? 0 : roundStat(counts.formula / nonEmpty),
      counts,
      ...(numericStats === undefined ? {} : { numeric: numericStats }),
      ...(dateStats === undefined ? {} : { dates: dateStats }),
      examples,
      suggestedFormat: suggestFormat({ header, inferredType, isPercent, numbers, dates, counts }),
    })
  }
  return { columns, issues }
}

function suggestFormat({ header, inferredType, isPercent, numbers, dates, counts }) {
  if (inferredType === 'date') return counts.date > 0 && dates.some(value => String(value).includes('T')) ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd'
  if (inferredType === 'percentage' || isPercent) return '0.00%'
  if (inferredType === 'integer') return '#,##0'
  if (inferredType === 'number') {
    if (CURRENCY_HEADER.test(header)) return '#,##0.00'
    if (QUANTITY_HEADER.test(header)) return '#,##0'
    if (numbers.length > 0 && numbers.every(Number.isInteger)) return '#,##0'
    return '#,##0.00'
  }
  return undefined
}

function candidateFromRange(scan, range, headerRow, headerRowEnd, source, confidence, reason, styles, date1904, options) {
  const { columns, issues } = profileColumns(scan, range, headerRow, headerRowEnd, styles, date1904, options)
  return {
    range: formatRange(range.r1, range.c1, range.r2, range.c2),
    headerRow,
    headerRowEnd,
    ...(source === undefined ? {} : { source }),
    confidence,
    reason,
    columns,
    issues,
  }
}

function profileWorksheet(workbook, sheet, explicitRange, options) {
  const xml = workbook.sheetText(sheet)
  const used = usedRange(xml)
  let range = explicitRange ?? { r1: used.r1, c1: used.c1, r2: used.r2, c2: used.c2 }
  range = { r1: range.r1, c1: range.c1, r2: range.r2, c2: range.c2 }
  if (range.r2 > range.r1 + options.maxRows - 1) range.r2 = range.r1 + options.maxRows - 1
  if (range.c2 > range.c1 + options.maxColumns - 1) range.c2 = range.c1 + options.maxColumns - 1
  const sharedStrings = workbook.getSharedStrings()
  const styles = workbook.getStyles()
  const scan = scanSheetCells(xml, range, sharedStrings)
  if (scan.cells.size === 0) {
    return {
      name: sheet.name, usedRange: formatRange(used.r1, used.c1, used.r2, used.c2),
      scannedRange: formatRange(range.r1, range.c1, range.r2, range.c2),
      empty: true, candidates: [], issues: [], notes: ['no populated cells were found in the scanned range'],
    }
  }

  const candidates = []
  const issues = []
  const declared = readTables(workbook, sheet).map(item => {
    try {
      const parsed = parseRange(item.range)
      if (parsed.r2 < range.r1 || parsed.r1 > range.r2 || parsed.c2 < range.c1 || parsed.c1 > range.c2) return null
      return { ...item, parsed }
    } catch { return null }
  }).filter(Boolean)

  const trimmed = trimColumns(scan, range.r1, range.r2, range.c1, range.c2)
  const detected = findHeaderRow(scan, { ...range, c1: trimmed.c1, c2: trimmed.c2 })

  for (const table of declared) {
    const tableRange = {
      r1: Math.max(range.r1, table.parsed.r1),
      c1: Math.max(range.c1, table.parsed.c1),
      r2: Math.min(range.r2, table.parsed.r2),
      c2: Math.min(range.c2, table.parsed.c2),
    }
    const candidate = candidateFromRange(scan, tableRange, tableRange.r1, tableRange.r1, 'declared table', 'declared', `existing Excel table "${table.name}"`, styles, workbook.date1904, options)
    candidate.name = table.name
    candidate.style = table.style
    candidates.push(candidate)
  }

  let heuristic
  if (detected !== undefined) {
    let endRow = range.r1
    for (let row = range.r2; row >= detected.row; row--) {
      let populated = false
      for (let column = trimmed.c1; column <= trimmed.c2; column++) {
        if (!cellIsEmpty(scan.cells.get(formatCellRef(row, column)))) { populated = true; break }
      }
      if (populated) { endRow = row; break }
    }
    const headerCount = rowNonEmptyCount(scan, detected.row, trimmed.c1, trimmed.c2)
    let textCount = 0
    for (let column = trimmed.c1; column <= trimmed.c2; column++) {
      const cell = scan.cells.get(formatCellRef(detected.row, column))
      if (cell !== undefined && typeof cell.value === 'string' && cell.value.trim() !== '') textCount++
    }
    const dataRows = Math.max(0, endRow - detected.row)
    const overlapDeclared = declared.some(table => table.parsed.r1 === detected.row)
    if (!overlapDeclared) {
      const headerRatio = headerCount === 0 ? 0 : textCount / headerCount
      const confidence = detected.fallback || dataRows === 0
        ? 'low'
        : headerCount >= 2 && headerRatio >= 0.5 && dataRows >= 2 ? 'high' : 'medium'
      const candidate = candidateFromRange(scan, { r1: detected.row, c1: trimmed.c1, r2: endRow, c2: trimmed.c2 }, detected.row, detected.row, undefined, confidence, `${headerCount} populated header cell(s), ${dataRows} data row(s), header text ratio ${roundStat(headerRatio)}`, styles, workbook.date1904, options)
      heuristic = candidate
      candidates.push(candidate)
    } else if (candidates.length > 0) {
      heuristic = candidates[0]
    }
  }
  if (declared.length > 0 && heuristic === undefined) heuristic = candidates[0]

  const totalsRows = []
  if (heuristic !== undefined) {
    for (let row = heuristic.headerRowEnd + 1; row <= scan.maxRow; row++) {
      if (rowLooksLikeTotal(scan, row, trimmed.c1, trimmed.c2)) totalsRows.push(row)
    }
    for (const issue of heuristic.issues) {
      if (issue.code === 'DUPLICATE_HEADER' || issue.code === 'BLANK_HEADER') {
        if (!issues.some(item => item.code === issue.code && item.column === issue.column)) issues.push(issue)
      }
    }
  }
  // Data-quality findings are deduplicated across declared and heuristic
  // candidates because both views often describe the same cells.
  const seenIssues = new Set()
  for (const candidate of candidates) {
    for (const issue of candidate.issues) {
      if (issue.code === 'DUPLICATE_HEADER' || issue.code === 'BLANK_HEADER') continue
      const key = `${issue.code}\u0000${issue.column}`
      if (seenIssues.has(key)) continue
      seenIssues.add(key)
      issues.push(issue)
    }
  }
  const truncated = used.r2 > range.r2 || used.c2 > range.c2 || range.r1 > used.r1 || range.c1 > used.c1
  const notes = []
  if (used.r2 > range.r2) notes.push(`scan limited to ${options.maxRows} row(s); heuristics consider rows ${range.r1}..${range.r2}`)
  if (used.c2 > range.c2) notes.push(`scan limited to ${options.maxColumns} column(s); increase maxColumns to inspect more`)
  return {
    name: sheet.name,
    usedRange: formatRange(used.r1, used.c1, used.r2, used.c2),
    scannedRange: formatRange(range.r1, range.c1, range.r2, range.c2),
    truncated,
    headerRow: heuristic?.headerRow,
    headerRowEnd: heuristic?.headerRowEnd,
    titleRows: heuristic === undefined || heuristic.headerRow <= used.r1 ? [] : Array.from({ length: heuristic.headerRow - used.r1 }, (_, index) => used.r1 + index),
    totalsRows,
    primary: heuristic === undefined ? null : {
      range: heuristic.range,
      headerRow: heuristic.headerRow,
      confidence: heuristic.confidence,
      reason: heuristic.reason,
      ...(heuristic.name === undefined ? {} : { table: heuristic.name }),
      columnCount: heuristic.columns.length,
      headers: heuristic.columns.map(column => column.header),
    },
    candidates: candidates.map(candidate => ({
      range: candidate.range,
      headerRow: candidate.headerRow,
      ...(candidate.name === undefined ? {} : { name: candidate.name, source: 'declared table' }),
      confidence: candidate.confidence,
      reason: candidate.reason,
      columns: candidate.columns,
    })),
    issues,
    notes,
  }
}

/**
 * Profile one or all worksheets.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{sheet?: string|number, range?: string, maxRows?: number, maxColumns?: number, maxDistinct?: number}} [options]
 */
export function profileWorkbook(workbook, options = {}) {
  const maxRows = integerOption(options.maxRows, DEFAULT_MAX_ROWS, 1, 200_000)
  const maxColumns = integerOption(options.maxColumns, DEFAULT_MAX_COLUMNS, 1, 500)
  const maxDistinct = integerOption(options.maxDistinct, DEFAULT_MAX_DISTINCT, 2, 200)
  const config = { maxRows, maxColumns, maxDistinct }
  let sheet
  let explicitRange
  if (options.range !== undefined && options.range !== null && String(options.range).trim() !== '') {
    const parsed = parseRange(options.range)
    if (parsed.sheet !== undefined) sheet = workbook.findSheet(parsed.sheet)
    else if (options.sheet !== undefined) sheet = workbook.findSheet(options.sheet)
    else fail('INVALID_ARGUMENT', 'profile range requires sheet (a range only applies to one worksheet)')
    explicitRange = { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
  } else if (options.sheet !== undefined) {
    sheet = workbook.findSheet(options.sheet)
  }
  const selected = sheet === undefined
    ? workbook.listSheets().filter(item => item.kind === 'worksheet')
    : [sheet]
  if (selected.some(item => item.kind !== 'worksheet')) {
    fail('SHEET_NOT_WORKSHEET', `profile only supports cell worksheets, got ${selected.find(item => item.kind !== 'worksheet').kind}`)
  }
  return {
    sheets: selected.map(item => profileWorksheet(workbook, item, explicitRange, config)),
    options: config,
  }
}
