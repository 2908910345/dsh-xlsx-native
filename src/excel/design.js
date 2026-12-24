/**
 * Design helpers that are independent of the Office engine:
 *
 *  - `readWorkbookTheme` reads the DrawingML theme part referenced by the
 *    workbook, with an Office-default fallback when a package carries no theme;
 *  - `STYLE_PRESETS` / `presetStyle` provide reusable flat style objects that
 *    `Styles.resolve` can expand with caller overrides;
 *  - `buildFormatTableOperations` plans a one-call table makeover as ordinary
 *    edit operations (`style`, `column`, `freeze`, `autofilter`,
 *    `autoFitColumns`, `autoFitRows`, `pageSetup`) without mutating anything.
 */

import { fail } from './errors.js'
import { attr, child, localName, parseXml } from './xml.js'
import { formatCellRef, formatRange, columnLabel, columnToIndex, parseRange, MAX_ROW } from './refs.js'
import { readLayout, scanSheetCells, usedRange } from './sheet.js'

/* ------------------------------------------------------------------ */
/* theme                                                               */
/* ------------------------------------------------------------------ */

const THEME_COLOR_KEYS = [
  'dk1', 'lt1', 'dk2', 'lt2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
  'hlink', 'folHlink',
]

const SYSTEM_THEME_COLORS = {
  windowText: '#000000',
  window: '#FFFFFF',
  btnText: '#000000',
  btnFace: '#F0F0F0',
  btnHighlight: '#FFFFFF',
  btnShadow: '#808080',
  captionText: '#000000',
  grayText: '#808080',
  highlight: '#0078D7',
  highlightText: '#FFFFFF',
  menuText: '#000000',
  windowFrame: '#646464',
}

/** Office 2013+ default theme. Every color is normalized to #RRGGBB. */
export function defaultTheme() {
  return {
    name: 'Office',
    colors: {
      dk1: '#000000',
      lt1: '#FFFFFF',
      dk2: '#44546A',
      lt2: '#E7E6E6',
      accent1: '#4472C4',
      accent2: '#ED7D31',
      accent3: '#A5A5A5',
      accent4: '#FFC000',
      accent5: '#5B9BD5',
      accent6: '#70AD47',
      hlink: '#0563C1',
      folHlink: '#954F72',
    },
    fonts: {
      major: { latin: 'Calibri Light', ea: '', cs: '' },
      minor: { latin: 'Calibri', ea: '', cs: '' },
    },
    defaults: true,
  }
}

function themeHex(value) {
  if (typeof value !== 'string') return undefined
  const hex = value.trim().replace(/^#/u, '')
  if (/^[0-9A-Fa-f]{6}$/u.test(hex)) return `#${hex.toUpperCase()}`
  if (/^[0-9A-Fa-f]{8}$/u.test(hex)) return `#${hex.slice(-6).toUpperCase()}`
  return undefined
}

function schemeColor(entry, fallback) {
  if (entry === undefined) return fallback
  for (const candidate of entry.children) {
    if (candidate.type !== 'element') continue
    const kind = localName(candidate.name)
    if (kind === 'srgbClr') {
      const value = themeHex(attr(candidate, 'val'))
      if (value !== undefined) return value
    } else if (kind === 'sysClr') {
      const value = themeHex(attr(candidate, 'lastClr'))
        ?? themeHex(SYSTEM_THEME_COLORS[attr(candidate, 'val')])
      if (value !== undefined) return value
    }
  }
  return fallback
}

function findThemePart(workbook) {
  try {
    if (typeof workbook.relationshipPart === 'function' && typeof workbook.workbookPath === 'string') {
      const relation = workbook.relationshipPart(workbook.workbookPath, item => /(?:^|\/)theme$/u.test(String(item.type ?? '')))
      if (relation !== undefined && typeof relation.partName === 'string' && relation.partName !== '') {
        return relation.partName
      }
    }
  } catch { /* fall through to conventional locations */ }
  const candidates = ['xl/theme/theme1.xml']
  if (typeof workbook.workbookPath === 'string') {
    const slash = workbook.workbookPath.lastIndexOf('/')
    const directory = slash === -1 ? '' : workbook.workbookPath.slice(0, slash)
    const candidate = directory === '' ? 'theme/theme1.xml' : `${directory}/theme/theme1.xml`
    if (!candidates.includes(candidate)) candidates.unshift(candidate)
  }
  for (const candidate of candidates) {
    try {
      if (typeof workbook.hasPart === 'function' && workbook.hasPart(candidate)) return candidate
      if (workbook.entries instanceof Map && workbook.entries.has(candidate)) return candidate
    } catch { /* ignore and try the next candidate */ }
  }
  return undefined
}

function readPartText(workbook, partName) {
  try {
    if (typeof workbook.textPart === 'function') {
      const text = workbook.textPart(partName)
      if (typeof text === 'string') return text
    }
    if (typeof workbook.getPart === 'function') {
      const data = workbook.getPart(partName)
      if (data !== undefined && data !== null) return Buffer.from(data).toString('utf8')
    }
  } catch { /* treated as a missing theme */ }
  return undefined
}

function schemeFont(element, fallback) {
  const typeface = (name, defaultValue) => {
    const value = attr(child(element, name), 'typeface')
    return value === undefined || (value === '' && defaultValue !== '') ? defaultValue : value
  }
  return {
    latin: typeface('latin', fallback.latin),
    ea: typeface('ea', fallback.ea),
    cs: typeface('cs', fallback.cs),
  }
}

/**
 * Read the workbook theme (`xl/theme/theme1.xml` or the part reached through
 * the workbook relationships). Missing or unreadable themes return
 * `defaultTheme()` with `defaults: true`.
 *
 * @param {import('./workbook.js').Workbook} workbook
 * @returns {{name: string, colors: Record<string, string>, fonts: {major: {latin: string, ea: string, cs: string}, minor: {latin: string, ea: string, cs: string}}, defaults: boolean, raw?: object}}
 */
export function readWorkbookTheme(workbook) {
  const fallback = defaultTheme()
  if (workbook === null || typeof workbook !== 'object') return fallback
  const partName = findThemePart(workbook)
  if (partName === undefined) return fallback
  const text = readPartText(workbook, partName)
  if (text === undefined || text.trim() === '') return fallback

  let doc
  try {
    doc = parseXml(text)
  } catch {
    return fallback
  }
  const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'theme')
  if (root === undefined) return fallback
  const elements = child(root, 'themeElements')
  const clrScheme = child(elements, 'clrScheme')
  const fontScheme = child(elements, 'fontScheme')
  const colorEntries = (clrScheme?.children ?? []).filter(node => node.type === 'element')
  const schemeEntries = new Map(colorEntries.map(entry => [localName(entry.name), entry]))
  const colors = {}
  for (const key of THEME_COLOR_KEYS) {
    colors[key] = schemeColor(schemeEntries.get(key), fallback.colors[key])
  }
  const majorFont = child(fontScheme, 'majorFont')
  const minorFont = child(fontScheme, 'minorFont')
  return {
    name: attr(root, 'name') || fallback.name,
    colors,
    fonts: {
      major: schemeFont(majorFont, fallback.fonts.major),
      minor: schemeFont(minorFont, fallback.fonts.minor),
    },
    defaults: false,
    raw: {
      partName,
      colorScheme: attr(clrScheme, 'name') ?? null,
      fontScheme: attr(fontScheme, 'name') ?? null,
    },
  }
}

/* ------------------------------------------------------------------ */
/* style presets                                                       */
/* ------------------------------------------------------------------ */

function cloneValue(value) {
  if (Array.isArray(value)) return value.map(cloneValue)
  if (value !== null && typeof value === 'object') {
    return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, cloneValue(entry)]))
  }
  return value
}

function deepFreeze(value) {
  if (value !== null && typeof value === 'object') {
    for (const entry of Object.values(value)) deepFreeze(entry)
    Object.freeze(value)
  }
  return value
}

const PRESET_DEFINITIONS = {
  title: { bold: true, size: 16, color: '#1F3864', align: 'left', valign: 'center' },
  subtitle: { italic: true, size: 10, color: '#64748B', align: 'left', valign: 'center' },
  header: {
    bold: true, color: '#FFFFFF', bgColor: '#1F4E79',
    align: 'center', valign: 'center', wrap: true,
    border: 'thin', borderColor: '#8EA9DB',
  },
  subheader: {
    bold: true, color: '#1F3864', bgColor: '#DCE6F1',
    align: 'center', valign: 'center', wrap: true,
    border: 'thin', borderColor: '#B4C6E7',
  },
  body: { color: '#1F2937', valign: 'center' },
  input: {
    color: '#1F3864', bgColor: '#F8FAFC', align: 'left',
    border: 'thin', borderColor: '#94A3B8',
  },
  formula: { italic: true, color: '#1F4E79', bgColor: '#EEF2F7' },
  total: {
    bold: true, color: '#1F3864', bgColor: '#D9E2F3',
    border: { top: 'thin', bottom: 'double' }, borderColor: '#1F4E79',
  },
  note: { italic: true, size: 9, color: '#64748B', valign: 'center' },
  warning: {
    color: '#92400E', bgColor: '#FEF3C7',
    border: 'thin', borderColor: '#D97706', valign: 'center',
  },
  success: {
    color: '#166534', bgColor: '#DCFCE7',
    border: 'thin', borderColor: '#86C89B', valign: 'center',
  },
  error: {
    bold: true, color: '#991B1B', bgColor: '#FEE2E2',
    border: 'thin', borderColor: '#FCA5A5', valign: 'center',
  },
  kpi: {
    bold: true, size: 20, color: '#1F3864', bgColor: '#F1F5F9',
    align: 'center', valign: 'center', border: 'thin', borderColor: '#CBD5E1',
  },
  zebra: { bgColor: '#F3F6FB', color: '#1F2937' },
}

/** Reusable flat style presets. Treat this table as read-only; use `presetStyle(name)` for a mutable copy. */
export const STYLE_PRESETS = deepFreeze(cloneValue(PRESET_DEFINITIONS))

const PRESET_NAMES = Object.keys(STYLE_PRESETS)

/**
 * Return a deep copy of a named preset style object.
 * Unknown names throw a clear `INVALID_STYLE` error.
 * @param {string} name
 * @returns {object}
 */
export function presetStyle(name) {
  if (typeof name !== 'string' || name.trim() === '') {
    fail('INVALID_STYLE', `unknown style preset ${JSON.stringify(name)}; available presets: ${PRESET_NAMES.join(', ')}`)
  }
  const key = name.trim().toLowerCase()
  if (!Object.hasOwn(STYLE_PRESETS, key)) {
    fail('INVALID_STYLE', `unknown style preset "${name}"; available presets: ${PRESET_NAMES.join(', ')}`)
  }
  return cloneValue(STYLE_PRESETS[key])
}

/* ------------------------------------------------------------------ */
/* formatTable planner                                                 */
/* ------------------------------------------------------------------ */

const TABLE_PRESETS = ['business', 'finance', 'minimal']

function tablePalette(name) {
  if (name === 'finance') {
    return {
      header: {
        bold: true, color: '#FFFFFF', bgColor: '#203864',
        align: 'center', valign: 'center', wrap: true,
        border: 'thin', borderColor: '#8497B0',
      },
      body: { color: '#1F2937', valign: 'center', border: 'thin', borderColor: '#C6CEDA' },
      zebra: { bgColor: '#EEF2F8', color: '#1F2937' },
      total: {
        bold: true, color: '#203864', bgColor: '#D9E2F3',
        border: { top: 'thin', bottom: 'double' }, borderColor: '#203864',
      },
    }
  }
  if (name === 'minimal') {
    return {
      header: {
        bold: true, color: '#1F2937', bgColor: '#F8FAFC',
        align: 'center', valign: 'center', wrap: true,
        border: { bottom: 'medium' }, borderColor: '#64748B',
      },
      body: { color: '#1F2937', valign: 'center' },
      zebra: { bgColor: '#F8FAFC' },
      total: {
        bold: true, color: '#1F2937', bgColor: '#F1F5F9',
        border: { top: 'thin', bottom: 'double' }, borderColor: '#64748B',
      },
    }
  }
  return {
    header: presetStyle('header'),
    body: { ...presetStyle('body'), border: 'thin', borderColor: '#D9E2F3' },
    zebra: presetStyle('zebra'),
    total: presetStyle('total'),
  }
}

function booleanOption(operation, key, fallback) {
  const value = operation[key]
  if (value === undefined) return fallback
  if (typeof value !== 'boolean') {
    fail('INVALID_OPERATION', `formatTable ${key} must be a boolean, got ${JSON.stringify(value)}`)
  }
  return value
}

function errorMessage(error) {
  return error instanceof Error ? error.message : String(error)
}

function planRange(workbook, sheet, operation) {
  const raw = operation.range
  if (raw !== undefined && raw !== null && raw !== '') {
    if (typeof raw !== 'string') {
      fail('INVALID_OPERATION', `formatTable range must be an A1 range string such as "A1:F20", got ${JSON.stringify(raw)}`)
    }
    let parsed
    try {
      parsed = parseRange(raw)
    } catch (error) {
      fail('INVALID_OPERATION', `formatTable range is not a valid A1 range: ${errorMessage(error)}`)
    }
    if (parsed.sheet !== undefined && parsed.sheet.toLowerCase() !== sheet.name.toLowerCase()) {
      fail('INVALID_OPERATION', `formatTable range refers to sheet "${parsed.sheet}" but targets "${sheet.name}"`)
    }
    return { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2, source: 'operation' }
  }
  const xml = workbook.sheetText(sheet)
  const used = usedRange(xml)
  return { r1: used.r1, c1: used.c1, r2: used.r2, c2: used.c2, source: 'usedRange' }
}

function displayWidth(text) {
  let width = 0
  for (const character of String(text)) {
    const codePoint = character.codePointAt(0)
    width += (codePoint >= 0x1100 && codePoint <= 0x115f)
      || (codePoint >= 0x2e80 && codePoint <= 0xa4cf)
      || (codePoint >= 0xac00 && codePoint <= 0xd7a3)
      || (codePoint >= 0xf900 && codePoint <= 0xfaff)
      || (codePoint >= 0xfe30 && codePoint <= 0xfe4f)
      || (codePoint >= 0xff00 && codePoint <= 0xff60)
      || (codePoint >= 0xffe0 && codePoint <= 0xffe6) ? 2 : 1
  }
  return width
}

function baseWidthFor(cells, range, column) {
  let widest = 0
  for (let row = range.r1; row <= range.r2; row++) {
    const cell = cells.get(formatCellRef(row, column))
    if (cell === undefined || cell.value === null || cell.value === undefined) continue
    let width
    if (typeof cell.value === 'string') width = displayWidth(cell.value)
    else if (typeof cell.value === 'number') width = String(cell.value).length
    else if (typeof cell.value === 'boolean') width = 5
    else width = displayWidth(String(cell.value))
    if (width > widest) widest = width
  }
  const base = Math.round((widest * 1.1 + 2) * 10) / 10
  return Math.min(30, Math.max(10, base))
}

const PERCENT_HEADER = /(率|占比|比例|百分比|percent|pct|ratio|rate)/iu
const MONEY_HEADER = /(金额|收入|成本|利润|销售额|预算|价格|费用|营收|支出|工资|单价|总价|amount|revenue|income|profit|cost|price|budget|expense|sales)/iu
const COUNT_HEADER = /(数量|人数|次数|件数|个数|单量|订单数|qty|quantity|count)/iu
const DATE_HEADER = /(日期|date|生日|到期日|截止日)/iu

function inferNumberFormat(headerText) {
  if (typeof headerText !== 'string' || headerText.trim() === '') return undefined
  const text = headerText.trim()
  if (PERCENT_HEADER.test(text)) return '0.00%'
  if (MONEY_HEADER.test(text)) return '#,##0.00'
  if (COUNT_HEADER.test(text)) return '#,##0'
  if (DATE_HEADER.test(text)) return 'yyyy-mm-dd'
  return undefined
}

function validateNumberFormat(value, key) {
  if (typeof value === 'string') {
    if (value.trim() === '') {
      fail('INVALID_OPERATION', `formatTable numberFormats[${JSON.stringify(key)}] must be a non-empty format code such as "0.00%"`)
    }
    return value
  }
  if (typeof value === 'number' && Number.isInteger(value) && value >= 0) return value
  fail('INVALID_OPERATION', `formatTable numberFormats[${JSON.stringify(key)}] must be an Excel format code string or built-in format id`)
}

function explicitFormats(operation, sheet, range, cells, hasHeader) {
  const raw = operation.numberFormats
  if (raw === undefined || raw === null) return new Map()
  if (typeof raw !== 'object' || Array.isArray(raw)) {
    fail('INVALID_OPERATION', 'formatTable numberFormats must be an object mapping a column letter or header name to an Excel format code')
  }
  const headerColumns = new Map()
  if (hasHeader) {
    for (let column = range.c1; column <= range.c2; column++) {
      const cell = cells.get(formatCellRef(range.r1, column))
      if (cell === undefined || cell.value === null || cell.value === undefined) continue
      const name = String(cell.value).trim().toLowerCase()
      if (name === '') continue
      if (!headerColumns.has(name)) headerColumns.set(name, [])
      headerColumns.get(name).push(column)
    }
  }
  const assignments = new Map()
  for (const [rawKey, rawFormat] of Object.entries(raw)) {
    const key = String(rawKey).trim()
    if (key === '') fail('INVALID_OPERATION', 'formatTable numberFormats keys must be column letters or header names')
    const format = validateNumberFormat(rawFormat, rawKey)
    const folded = key.toLowerCase()
    let columns
    if (hasHeader && headerColumns.has(folded)) {
      columns = headerColumns.get(folded)
    } else if (/^[A-Za-z]{1,3}$/u.test(key)) {
      let column
      try {
        column = columnToIndex(key)
      } catch (error) {
        fail('INVALID_OPERATION', `formatTable numberFormats key ${JSON.stringify(rawKey)} is not a valid column: ${errorMessage(error)}`)
      }
      if (column < range.c1 || column > range.c2) {
        fail('INVALID_OPERATION', `formatTable numberFormats column ${JSON.stringify(key)} is outside the table columns ${columnLabel(range.c1)}:${columnLabel(range.c2)} on "${sheet.name}"`)
      }
      columns = [column]
    } else {
      fail('INVALID_OPERATION', `formatTable numberFormats key ${JSON.stringify(rawKey)} matches neither a header row label nor a column letter in the table range`)
    }
    for (const column of columns) assignments.set(column, format)
  }
  return assignments
}

function inferFormats(range, cells, hasHeader, explicit, styles) {
  const formats = new Map()
  const inferred = new Map()
  const dataStart = range.r1 + (hasHeader ? 1 : 0)
  if (dataStart > range.r2) return { formats, inferred }
  for (let column = range.c1; column <= range.c2; column++) {
    if (explicit.has(column)) {
      formats.set(column, explicit.get(column))
      continue
    }
    if (!hasHeader) continue
    const headerCell = cells.get(formatCellRef(range.r1, column))
    if (headerCell === undefined || headerCell.value === null || headerCell.value === undefined) continue
    const candidate = inferNumberFormat(String(headerCell.value))
    if (candidate === undefined) continue
    let hasTarget = false
    let existingFormat = false
    for (let row = dataStart; row <= range.r2; row++) {
      const cell = cells.get(formatCellRef(row, column))
      if (cell === undefined) continue
      if (typeof cell.value === 'number' || cell.type === 'd' || (typeof cell.formula === 'string' && cell.formula !== '')) hasTarget = true
      try {
        if (styles !== null && styles.numberFormatCode(Number(cell.style ?? 0)) !== 'General') existingFormat = true
      } catch { /* an unreadable style index keeps the conservative default */ }
    }
    if (!hasTarget || existingFormat) continue
    formats.set(column, candidate)
    inferred.set(column, candidate)
  }
  return { formats, inferred }
}

function labelMap(map) {
  const output = {}
  for (const [column, value] of [...map.entries()].sort((a, b) => a[0] - b[0])) {
    output[columnLabel(column)] = value
  }
  return output
}

/**
 * Plan a "one-click format table" edit without modifying the workbook.
 *
 * @param {import('./workbook.js').Workbook} workbook
 * @param {string|number|object|undefined} sheet Sheet name, index or object; falls back to `operation.sheet`, then the first visible worksheet.
 * @param {{
 *   op?: 'formatTable', sheet?: string|number, range?: string, hasHeader?: boolean,
 *   preset?: 'business'|'finance'|'minimal', zebra?: boolean, totalsRow?: boolean,
 *   autoFilter?: boolean, freezeHeader?: boolean, fitColumns?: boolean,
 *   fitRows?: boolean, print?: boolean,
 *   numberFormats?: Record<string, string|number>
 * }} operation
 * @returns {{operations: object[], summary: object}}
 */
export function buildFormatTableOperations(workbook, sheet, operation = {}) {
  if (workbook === null || typeof workbook !== 'object'
    || typeof workbook.requireWorksheet !== 'function' || typeof workbook.sheetText !== 'function'
    || typeof workbook.getSharedStrings !== 'function') {
    fail('INVALID_ARGUMENT', 'buildFormatTableOperations(workbook, sheet, operation) needs an open Workbook')
  }
  if (operation === null || typeof operation !== 'object' || Array.isArray(operation)) {
    fail('INVALID_OPERATION', 'formatTable operation must be an object')
  }
  if (operation.op !== undefined && operation.op !== 'formatTable') {
    fail('INVALID_OPERATION', `formatTable planner only handles op "formatTable", got ${JSON.stringify(operation.op)}`)
  }
  let sheetTarget = sheet
  if (sheetTarget === undefined || sheetTarget === null || sheetTarget === '') sheetTarget = operation.sheet
  if (sheetTarget !== null && typeof sheetTarget === 'object') {
    sheetTarget = sheetTarget.name ?? sheetTarget.partName
  }
  const target = workbook.requireWorksheet(sheetTarget)

  const rawPreset = operation.preset ?? 'business'
  if (typeof rawPreset !== 'string' || !TABLE_PRESETS.includes(rawPreset.trim().toLowerCase())) {
    fail('INVALID_OPERATION', `unknown formatTable preset ${JSON.stringify(rawPreset)}; expected business, finance or minimal`)
  }
  const presetName = rawPreset.trim().toLowerCase()
  const hasHeader = booleanOption(operation, 'hasHeader', true)
  const zebra = booleanOption(operation, 'zebra', true)
  const totalsRow = booleanOption(operation, 'totalsRow', false)
  const autoFilter = booleanOption(operation, 'autoFilter', true)
  const freezeHeader = booleanOption(operation, 'freezeHeader', true)
  const fitColumns = booleanOption(operation, 'fitColumns', true)
  const fitRows = booleanOption(operation, 'fitRows', true)
  const print = booleanOption(operation, 'print', false)

  const range = planRange(workbook, target, operation)
  if (range.r2 < range.r1 || range.c2 < range.c1) {
    fail('INVALID_OPERATION', `formatTable range is empty on "${target.name}"`)
  }
  if (totalsRow && hasHeader && range.r2 === range.r1) {
    fail('INVALID_OPERATION', `formatTable totalsRow needs at least one data row below the header on "${target.name}"`)
  }

  const xml = workbook.sheetText(target)
  const sharedStrings = workbook.getSharedStrings()
  const scan = scanSheetCells(xml, range, sharedStrings)
  const explicit = explicitFormats(operation, target, range, scan.cells, hasHeader)
  const styles = scan.cells.size === 0 ? null : workbook.getStyles()
  const { formats, inferred } = inferFormats(range, scan.cells, hasHeader, explicit, styles)
  const notes = []

  if (range.source === 'usedRange' && scan.cells.size === 0) {
    return {
      operations: [],
      summary: {
        sheet: target.name,
        range: formatRange(range.r1, range.c1, range.r2, range.c2),
        rangeSource: range.source,
        empty: true,
        hasHeader,
        preset: presetName,
        zebra,
        totalsRow,
        headerRange: null,
        bodyRange: null,
        totalRange: null,
        zebraRows: [],
        numberFormats: {},
        inferredNumberFormats: {},
        operationTypes: [],
        operationCount: 0,
        warnings: ['worksheet has no cell data inside the used range; pass an explicit range to format an empty area'],
      },
    }
  }

  const palette = tablePalette(presetName)
  const ranges = []
  const zebraRows = []
  const headerRange = hasHeader ? formatRange(range.r1, range.c1, range.r1, range.c2) : null
  const bodyStart = range.r1 + (hasHeader ? 1 : 0)
  const bodyEnd = range.r2 - (totalsRow ? 1 : 0)
  const hasBody = bodyStart <= bodyEnd
  const bodyRange = hasBody ? formatRange(bodyStart, range.c1, bodyEnd, range.c2) : null
  const totalRange = totalsRow ? formatRange(range.r2, range.c1, range.r2, range.c2) : null

  if (hasBody) {
    ranges.push({ range: bodyRange, style: palette.body, mode: 'merge' })
    if (zebra) {
      for (let row = bodyStart + 1; row <= bodyEnd; row += 2) {
        ranges.push({ range: formatRange(row, range.c1, row, range.c2), style: palette.zebra, mode: 'merge' })
        zebraRows.push(row)
      }
    }
  }
  if (hasHeader) ranges.push({ range: headerRange, style: palette.header, mode: 'merge' })
  if (totalsRow) ranges.push({ range: totalRange, style: palette.total, mode: 'merge' })

  const dataStart = range.r1 + (hasHeader ? 1 : 0)
  if (dataStart <= range.r2) {
    for (const [column, format] of [...formats.entries()].sort((a, b) => a[0] - b[0])) {
      ranges.push({
        range: formatRange(dataStart, column, range.r2, column),
        style: { numFmt: format },
        mode: 'merge',
      })
    }
  }

  const operations = []
  if (ranges.length > 0) {
    operations.push({ op: 'style', sheet: target.name, ranges })
  }

  const layout = readLayout(xml, range)
  const widths = {}
  for (let column = range.c1; column <= range.c2; column++) {
    const label = columnLabel(column)
    if (layout.columns?.[label]?.width !== undefined) continue
    widths[label] = baseWidthFor(scan.cells, range, column)
  }
  if (Object.keys(widths).length > 0) {
    operations.push({ op: 'column', sheet: target.name, widths })
  }

  if (hasHeader && freezeHeader) {
    if (range.r1 < MAX_ROW) operations.push({ op: 'freeze', sheet: target.name, cell: formatCellRef(range.r1 + 1, range.c1) })
    else notes.push('freezeHeader skipped: the header is on the last worksheet row')
  }

  if (hasHeader && autoFilter) {
    const filterEnd = range.r2 - (totalsRow ? 1 : 0)
    if (filterEnd > range.r1) {
      operations.push({ op: 'autofilter', sheet: target.name, range: formatRange(range.r1, range.c1, filterEnd, range.c2) })
    } else {
      notes.push('autoFilter skipped: there are no data rows below the header')
    }
  } else if (!hasHeader && operation.autoFilter === true) {
    notes.push('autoFilter skipped: hasHeader is false')
  }

  if (fitColumns) {
    const selection = range.c1 === range.c2 ? columnLabel(range.c1) : `${columnLabel(range.c1)}:${columnLabel(range.c2)}`
    operations.push({ op: 'autoFitColumns', sheet: target.name, columns: selection })
  }
  if (fitRows) {
    const selection = range.r1 === range.r2 ? String(range.r1) : `${range.r1}:${range.r2}`
    operations.push({ op: 'autoFitRows', sheet: target.name, rows: selection })
  }

  if (print) {
    const page = {
      op: 'pageSetup',
      sheet: target.name,
      orientation: 'landscape',
      fitToWidth: 1,
      fitToHeight: 0,
      printArea: formatRange(range.r1, range.c1, range.r2, range.c2),
    }
    if (hasHeader) page.printTitlesRows = `${range.r1}:${range.r1}`
    operations.push(page)
  }

  return {
    operations,
    summary: {
      sheet: target.name,
      range: formatRange(range.r1, range.c1, range.r2, range.c2),
      rangeSource: range.source,
      empty: false,
      hasHeader,
      preset: presetName,
      zebra,
      totalsRow,
      headerRange,
      bodyRange,
      totalRange,
      zebraRows,
      numberFormats: labelMap(formats),
      inferredNumberFormats: labelMap(inferred),
      operationTypes: operations.map(item => item.op),
      operationCount: operations.length,
      warnings: notes,
    },
  }
}
