/**
 * Worksheet-level reading and writing.
 *
 * Reading uses a streaming scanner over sheet XML so large used ranges do not
 * require a full DOM. Writing parses the target sheet into the small XML DOM,
 * mutates only the requested cells/rows/columns, and leaves every unrelated
 * element (drawings, tables, conditional formatting, extensions) in place.
 */

import { XlsxError, fail } from './errors.js'
import { parseXml, serializeXml, attr, child, children, cloneNode, el, getText, localName, removeAttr, removeChild, setAttr, text } from './xml.js'
import { formatCellRef, formatRange, parseCellRef, parseRange, rangesOverlap, MAX_ROW } from './refs.js'
import { colorAttributes, normalizeColor } from './styles.js'
import { insertWorksheetElement } from './workbook.js'
import { translateFormula } from './formula.js'

const NAME = '(?:[A-Za-z0-9_.-]+:)?'

/* ------------------------------------------------------------------ */
/* reading                                                             */
/* ------------------------------------------------------------------ */

/** Attribute text -> object with entity decoding. */
function parseAttributes(source) {
  const output = {}
  const pattern = /([A-Za-z_:][A-Za-z0-9_.:-]*)\s*=\s*("([^"]*)"|'([^']*)')/gu
  let match
  while ((match = pattern.exec(source)) !== null) {
    output[match[1]] = decodeEntities(match[3] ?? match[4] ?? '')
  }
  return output
}

function decodeEntities(text) {
  if (!text.includes('&')) return text
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z][a-zA-Z0-9]*);/gu, (whole, body) => {
    if (body.startsWith('#x')) {
      const code = Number.parseInt(body.slice(2), 16)
      return Number.isFinite(code) ? String.fromCodePoint(code) : whole
    }
    if (body.startsWith('#')) {
      const code = Number.parseInt(body.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : whole
    }
    const named = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: '\u00A0' }[body]
    return named ?? whole
  })
}

function stripTags(inner) {
  const parts = []
  const pattern = new RegExp(`<${NAME}t\\b[^>]*>([\\s\\S]*?)</${NAME}t>`, 'gu')
  let match
  while ((match = pattern.exec(inner)) !== null) parts.push(decodeEntities(match[1]))
  return parts.join('')
}

/**
 * Scan cells inside a range without building a DOM.
 * @param {string} xml
 * @param {{r1:number,c1:number,r2:number,c2:number}} range
 * @param {string[]} sharedStrings
 * @returns {{cells: Map<string, any>, minRow: number, minCol: number, maxRow: number, maxCol: number}}
 */
export function scanSheetCells(xml, range, sharedStrings) {
  const cells = new Map()
  /** @type {{cell: any, si: string, row: number, column: number}[]} */
  const pendingShared = []
  /** @type {Map<string, {text: string, row: number, column: number}>} */
  const sharedMasters = new Map()
  let minRow = Infinity
  let minCol = Infinity
  let maxRow = 0
  let maxCol = 0
  const dataMatch = new RegExp(`<${NAME}sheetData\\b[^>]*?(?:/>|>([\\s\\S]*?)</${NAME}sheetData>)`, 'u').exec(xml)
  if (dataMatch === null) return { cells, minRow: 0, minCol: 0, maxRow: 0, maxCol: 0 }
  const inner = dataMatch[1] ?? ''
  if (inner.length === 0) return { cells, minRow: 0, minCol: 0, maxRow: 0, maxCol: 0 }

  const rowPattern = new RegExp(`<${NAME}row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NAME}row>)`, 'gu')
  let rowMatch
  let inferredRow = 0
  while ((rowMatch = rowPattern.exec(inner)) !== null) {
    const rowAttrs = parseAttributes(rowMatch[1] ?? '')
    const rowNumber = rowAttrs.r === undefined ? inferredRow + 1 : Number(rowAttrs.r)
    inferredRow = rowNumber
    if (!Number.isFinite(rowNumber) || rowNumber < 1) continue
    if (rowNumber < range.r1 || rowNumber > range.r2) continue
    const rowInner = rowMatch[2] ?? ''
    const cellPattern = new RegExp(`<${NAME}c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NAME}c>)`, 'gu')
    let cellMatch
    let inferredColumn = 0
    while ((cellMatch = cellPattern.exec(rowInner)) !== null) {
      const cellAttrs = parseAttributes(cellMatch[1] ?? '')
      let column
      if (cellAttrs.r !== undefined) {
        const reference = /^([A-Za-z]{1,3})(\d+)$/u.exec(cellAttrs.r)
        if (reference === null) continue
        column = columnIndex(reference[1])
        if (Number(reference[2]) !== rowNumber) continue
      } else {
        column = inferredColumn + 1
      }
      inferredColumn = column
      if (column < range.c1 || column > range.c2) continue
      const cellInner = cellMatch[2] ?? ''
      const raw = parseCellInner(cellInner, cellAttrs)
      const ref = formatCellRef(rowNumber, column)
      const value = decodeCellValue(cellAttrs, raw, sharedStrings)
      const formula = raw.formula
      const cell = {
        ref, row: rowNumber, column, style: Number(cellAttrs.s ?? 0),
        type: cellAttrs.t, value: value.value, formula,
        error: value.error, inline: value.inline,
        sharedFormula: raw.formulaAttrs?.t === 'shared' || raw.formulaAttrs?.si !== undefined,
      }
      if (raw.formulaAttrs?.t === 'shared' && raw.formulaAttrs.si !== undefined) {
        if (formula !== undefined && formula !== '') {
          sharedMasters.set(raw.formulaAttrs.si, { text: formula, row: rowNumber, column })
        } else {
          pendingShared.push({ cell, si: raw.formulaAttrs.si, row: rowNumber, column })
        }
      }
      cells.set(ref, cell)
      minRow = Math.min(minRow, rowNumber)
      minCol = Math.min(minCol, column)
      maxRow = Math.max(maxRow, rowNumber)
      maxCol = Math.max(maxCol, column)
    }
  }
  for (const pending of pendingShared) {
    const master = sharedMasters.get(pending.si)
    if (master === undefined) continue
    pending.cell.formula = translateFormula(
      master.text,
      { row: master.row, col: master.column },
      { row: pending.row, col: pending.column },
    )
    pending.cell.sharedFormula = true
  }
  return {
    cells,
    minRow: minRow === Infinity ? 0 : minRow,
    minCol: minCol === Infinity ? 0 : minCol,
    maxRow, maxCol,
  }
}

function parseCellInner(inner, attrs) {
  const formulaMatch = new RegExp(`<${NAME}f\\b([^>]*)>([\\s\\S]*?)</${NAME}f>`, 'u').exec(inner)
  const formulaSelf = formulaMatch === null
    ? new RegExp(`<${NAME}f\\b([^>]*?)/>`, 'u').exec(inner)
    : null
  const valueMatch = new RegExp(`<${NAME}v\\b[^>]*>([\\s\\S]*?)</${NAME}v>`, 'u').exec(inner)
  const inlineMatch = new RegExp(`<${NAME}is\\b[^>]*>([\\s\\S]*?)</${NAME}is>`, 'u').exec(inner)
  return {
    formula: formulaMatch === null ? undefined : decodeEntities(formulaMatch[2]),
    formulaAttrs: formulaMatch === null
      ? (formulaSelf === null ? undefined : parseAttributes(formulaSelf[1]))
      : parseAttributes(formulaMatch[1]),
    rawValue: valueMatch === null ? undefined : decodeEntities(valueMatch[1]),
    inline: inlineMatch === null ? undefined : stripTags(inlineMatch[1]),
    type: attrs.t,
  }
}

function decodeCellValue(attrs, raw, sharedStrings) {
  const type = attrs.t
  if (type === 'inlineStr') return { value: raw.inline ?? '', inline: true }
  if (raw.rawValue === undefined) {
    if (type === 's') return { value: '' }
    return { value: null }
  }
  const valueText = raw.rawValue
  if (type === 's') {
    const index = Number(valueText)
    return { value: Number.isInteger(index) ? (sharedStrings[index] ?? '') : '' }
  }
  if (type === 'str') return { value: valueText }
  if (type === 'b') return { value: valueText === '1' || valueText.toLowerCase() === 'true' }
  if (type === 'e') return { value: valueText, error: true }
  if (type === 'd') return { value: valueText }
  if (valueText === '') return { value: null }
  const number = Number(valueText)
  return { value: Number.isFinite(number) ? number : valueText }
}

function columnIndex(label) {
  let value = 0
  for (const character of label.toUpperCase()) value = value * 26 + character.charCodeAt(0) - 64
  return value
}

/** Extract the declared dimension, or compute bounds by scanning cell references. */
export function usedRange(xml) {
  const dimension = new RegExp(`<${NAME}dimension\\b[^>]*\\bref="([^"]+)"`, 'u').exec(xml)
  if (dimension !== null) {
    try {
      const range = parseRange(dimension[1])
      return { r1: range.r1, c1: range.c1, r2: range.r2, c2: range.c2, declared: true }
    } catch { /* fall through to scanning */ }
  }
  let minRow = Infinity
  let minCol = Infinity
  let maxRow = 0
  let maxCol = 0
  const pattern = new RegExp(`<${NAME}c\\b[^>]*?\\br="([A-Za-z]{1,3})(\\d+)"`, 'gu')
  let match
  while ((match = pattern.exec(xml)) !== null) {
    const row = Number(match[2])
    const column = columnIndex(match[1])
    minRow = Math.min(minRow, row)
    minCol = Math.min(minCol, column)
    maxRow = Math.max(maxRow, row)
    maxCol = Math.max(maxCol, column)
  }
  if (maxRow === 0) return { r1: 1, c1: 1, r2: 1, c2: 1, declared: false }
  return { r1: minRow, c1: minCol, r2: maxRow, c2: maxCol, declared: false }
}

/** Read merged ranges that intersect a range. */
export function readMerged(xml, range) {
  const merged = []
  const pattern = new RegExp(`<${NAME}mergeCell\\b[^>]*\\bref="([^"]+)"`, 'gu')
  let match
  while ((match = pattern.exec(xml)) !== null) {
    try {
      const item = parseRange(match[1])
      if (rangesOverlap(item, range)) merged.push(match[1])
    } catch { /* ignore a malformed merge */ }
  }
  return merged
}

const mergedRangeCache = new WeakMap()

/** Parsed merged ranges of a worksheet root, cached for the transaction. */
function mergedRangesOf(root) {
  const cached = mergedRangeCache.get(root)
  if (cached !== undefined) return cached
  const ranges = []
  const mergeCells = firstChild(root, 'mergeCells')
  if (mergeCells !== undefined) {
    for (const element of children(mergeCells, 'mergeCell')) {
      const reference = attr(element, 'ref')
      if (reference === undefined) continue
      try {
        ranges.push(parseRange(reference))
      } catch { /* ignore a malformed merge */ }
    }
  }
  mergedRangeCache.set(root, ranges)
  return ranges
}

/**
 * The merged range that covers one cell, if any. Used to refuse a write that
 * Excel would silently discard (a value on a non-anchor merged cell).
 * @param {any} root worksheet root element
 */
export function mergedRangeAt(root, row, column) {
  for (const range of mergedRangesOf(root)) {
    if (row >= range.r1 && row <= range.r2 && column >= range.c1 && column <= range.c2) return range
  }
  return undefined
}

/** Compare two attribute maps ignoring insertion order. */
function sameAttributes(a, b) {
  const aKeys = Object.keys(a)
  const bKeys = Object.keys(b)
  if (aKeys.length !== bKeys.length) return false
  return aKeys.every(key => a[key] === b[key])
}

/** Read layout details for a range: freeze, widths, hidden columns, row heights, filter. */
export function readLayout(xml, range) {
  const layout = {}
  const paneMatch = new RegExp(`<${NAME}pane\\b([^>]*?)/?>`, 'u').exec(xml)
  if (paneMatch !== null) {
    const attrs = parseAttributes(paneMatch[1])
    if ((attrs.state ?? 'frozen') === 'frozen') {
      layout.freeze = {
        cell: attrs.topLeftCell ?? 'A1',
        rows: Number(attrs.ySplit ?? 0),
        cols: Number(attrs.xSplit ?? 0),
      }
    }
  }
  const viewMatch = new RegExp(`<${NAME}sheetView\\b([^>]*?)>`, 'u').exec(xml)
  if (viewMatch !== null) {
    const attrs = parseAttributes(viewMatch[1])
    if (attrs.showGridLines === '0' || attrs.showGridLines === 'false') layout.showGridLines = false
  }
  const formatMatch = new RegExp(`<${NAME}sheetFormatPr\\b([^>]*?)/?>`, 'u').exec(xml)
  if (formatMatch !== null) {
    const attrs = parseAttributes(formatMatch[1])
    if (attrs.defaultRowHeight !== undefined) layout.defaultRowHeight = Number(attrs.defaultRowHeight)
    if (attrs.defaultColWidth !== undefined) layout.defaultColWidth = Number(attrs.defaultColWidth)
  }
  const filterMatch = new RegExp(`<${NAME}autoFilter\\b[^>]*\\bref="([^"]+)"`, 'u').exec(xml)
  if (filterMatch !== null) layout.autoFilter = filterMatch[1]
  const tabMatch = new RegExp(`<${NAME}tabColor\\b([^>]*?)/?>`, 'u').exec(xml)
  if (tabMatch !== null) {
    const attrs = parseAttributes(tabMatch[1])
    layout.tabColor = attrs.rgb !== undefined ? `#${attrs.rgb.slice(-6)}` : attrs.theme !== undefined ? `theme:${attrs.theme}` : attrs.indexed !== undefined ? `indexed:${attrs.indexed}` : undefined
  }

  const columns = {}
  const colsMatch = new RegExp(`<${NAME}cols\\b[^>]*>([\\s\\S]*?)</${NAME}cols>`, 'u').exec(xml)
  if (colsMatch !== null) {
    const pattern = new RegExp(`<${NAME}col\\b([^>]*?)/?>`, 'gu')
    let match
    while ((match = pattern.exec(colsMatch[1])) !== null) {
      const attrs = parseAttributes(match[1])
      const min = Number(attrs.min)
      const max = Number(attrs.max)
      if (!Number.isFinite(min) || !Number.isFinite(max)) continue
      if (max < range.c1 || min > range.c2) continue
      for (let column = Math.max(min, range.c1); column <= Math.min(max, range.c2); column++) {
        const entry = {}
        if (attrs.width !== undefined && (attrs.customWidth === '1' || attrs.customWidth === 'true')) entry.width = Number(attrs.width)
        if (attrs.hidden === '1' || attrs.hidden === 'true') entry.hidden = true
        if (attrs.style !== undefined && attrs.style !== '0') entry.style = Number(attrs.style)
        if (Object.keys(entry).length > 0) columns[columnLabel(column)] = entry
      }
    }
  }
  if (Object.keys(columns).length > 0) layout.columns = columns

  const rows = {}
  const rowPattern = new RegExp(`<${NAME}row\\b([^>]*?)>`, 'gu')
  let rowMatch
  while ((rowMatch = rowPattern.exec(xml)) !== null) {
    const attrs = parseAttributes(rowMatch[1])
    const row = Number(attrs.r)
    if (!Number.isFinite(row) || row < range.r1 || row > range.r2) continue
    const entry = {}
    if (attrs.ht !== undefined && (attrs.customHeight === '1' || attrs.customHeight === 'true')) entry.height = Number(attrs.ht)
    if (attrs.hidden === '1' || attrs.hidden === 'true') entry.hidden = true
    if (attrs.s !== undefined && attrs.s !== '0') entry.style = Number(attrs.s)
    if (Object.keys(entry).length > 0) rows[row] = entry
  }
  if (Object.keys(rows).length > 0) layout.rows = rows
  return layout
}

function columnLabel(index) {
  let value = index
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return label
}

/** Read data validation rules. */
export function readValidations(xml, limit = 100) {
  const section = new RegExp(`<${NAME}dataValidations\\b[^>]*>([\\s\\S]*?)</${NAME}dataValidations>`, 'u').exec(xml)
  if (section === null) return []
  const doc = parseXml(`<root>${section[1]}</root>`)
  const root = doc.children.find(node => node.type === 'element')
  const output = []
  for (const element of children(root, 'dataValidation')) {
    if (output.length >= limit) break
    const formula1 = child(element, 'formula1')
    const formula2 = child(element, 'formula2')
    output.push({
      ranges: attr(element, 'sqref') ?? '',
      type: attr(element, 'type') ?? 'any',
      operator: attr(element, 'operator'),
      formula1: formula1 === undefined ? undefined : getText(formula1),
      formula2: formula2 === undefined ? undefined : getText(formula2),
      allowBlank: attr(element, 'allowBlank') === '1',
      prompt: attr(element, 'prompt'),
    })
  }
  return output
}

/** Read conditional formatting ranges and rule types. */
export function readConditionalFormats(xml, limit = 50) {
  const output = []
  const pattern = new RegExp(`<${NAME}conditionalFormatting\\b([^>]*)>([\\s\\S]*?)</${NAME}conditionalFormatting>`, 'gu')
  let match
  while ((match = pattern.exec(xml)) !== null && output.length < limit) {
    const attrs = parseAttributes(match[1])
    const rules = []
    const rulePattern = new RegExp(`<${NAME}cfRule\\b([^>]*?)/?>`, 'gu')
    let ruleMatch
    while ((ruleMatch = rulePattern.exec(match[2])) !== null && rules.length < 10) {
      const ruleAttrs = parseAttributes(ruleMatch[1])
      rules.push({ type: ruleAttrs.type, operator: ruleAttrs.operator, priority: Number(ruleAttrs.priority ?? 0) })
    }
    output.push({ ranges: attrs.sqref ?? '', rules })
  }
  return output
}

/** Read table definitions referenced by a worksheet. */
export function readTables(workbook, sheet, limit = 20) {
  const rels = workbook.loadRels(sheet.partName)
  const output = []
  for (const relation of rels.map.values()) {
    if (output.length >= limit) break
    if (relation.external || !relation.type.endsWith('/table')) continue
    if (!workbook.hasPart(relation.partName)) continue
    const doc = workbook.parsePart(relation.partName)
    const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'table')
    if (root === undefined) continue
    const columns = children(child(root, 'tableColumns'), 'tableColumn').map(column => attr(column, 'name') ?? '')
    output.push({
      name: attr(root, 'displayName') ?? attr(root, 'name') ?? '',
      range: attr(root, 'ref') ?? '',
      columns,
      style: attr(child(root, 'tableStyleInfo'), 'name'),
    })
  }
  return output
}

/** Read legacy cell comments for a worksheet. */
export function readComments(workbook, sheet, limit = 100) {
  const relation = workbook.relationshipPart(sheet.partName, item => item.type.endsWith('/comments'))
  if (relation === undefined || !workbook.hasPart(relation.partName)) return {}
  const doc = workbook.parsePart(relation.partName)
  const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'comments')
  if (root === undefined) return {}
  const authors = children(child(root, 'authors'), 'author').map(element => getText(element))
  const output = {}
  let count = 0
  for (const comment of children(child(root, 'commentList'), 'comment')) {
    if (count >= limit) break
    const reference = attr(comment, 'ref') ?? ''
    const author = authors[Number(attr(comment, 'authorId') ?? 0)] ?? ''
    output[reference] = { author, text: getText(child(comment, 'text')) }
    count++
  }
  return output
}

/** Read worksheet hyperlinks with their relationship targets. */
export function readHyperlinks(workbook, sheet, limit = 100) {
  const rels = workbook.loadRels(sheet.partName)
  const xml = workbook.sheetText(sheet)
  const section = new RegExp(`<${NAME}hyperlinks\\b[^>]*>([\\s\\S]*?)</${NAME}hyperlinks>`, 'u').exec(xml)
  if (section === null) return []
  const doc = parseXml(`<root>${section[1]}</root>`)
  const root = doc.children.find(node => node.type === 'element')
  const output = []
  for (const element of children(root, 'hyperlink')) {
    if (output.length >= limit) break
    const relationId = [...element.attrs].find(attribute => localName(attribute.name) === 'id')?.value
    const relation = relationId === undefined ? undefined : rels.map.get(relationId)
    output.push({
      ref: attr(element, 'ref') ?? '',
      target: relation?.target ?? attr(element, 'location'),
      tooltip: attr(element, 'tooltip'),
    })
  }
  return output
}

/**
 * Inspect worksheet features without parsing the whole sheet into a DOM.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 */
export function sheetMeta(workbook, sheet) {
  const xml = workbook.sheetText(sheet)
  const range = usedRange(xml)
  const rels = workbook.loadRels(sheet.partName)
  let tables = 0
  let pivotTables = 0
  let charts = 0
  let images = 0
  let drawings = 0
  let comments = 0
  for (const relation of rels.map.values()) {
    if (relation.external) continue
    if (relation.type.endsWith('/table') && workbook.hasPart(relation.partName)) tables++
    else if (relation.type.endsWith('/pivotTable') && workbook.hasPart(relation.partName)) pivotTables++
    else if (relation.type.endsWith('/comments') && workbook.hasPart(relation.partName)) {
      try { comments += Object.keys(readComments(workbook, sheet, 100_000)).length } catch { comments++ }
    } else if (relation.type.endsWith('/drawing') && workbook.hasPart(relation.partName)) {
      drawings++
      const drawingXml = workbook.textPart(relation.partName) ?? ''
      charts += countMatches(drawingXml, new RegExp(`<${NAME}chart\\b`, 'gu'))
      images += countMatches(drawingXml, new RegExp(`<${NAME}pic\\b`, 'gu'))
    }
  }
  if (sheet.kind === 'chartsheet' && charts === 0) charts = 1
  const layout = readLayout(xml, range)
  return {
    name: sheet.name,
    index: sheet.index,
    kind: sheet.kind,
    state: sheet.state,
    partName: sheet.partName,
    dimension: range.declared ? formatRange(range.r1, range.c1, range.r2, range.c2) : formatRange(range.r1, range.c1, range.r2, range.c2),
    usedRange: formatRange(range.r1, range.c1, range.r2, range.c2),
    dimensionDeclared: range.declared,
    merges: readMerged(xml, range).length,
    conditionalFormats: readConditionalFormats(xml, 1000).length,
    validations: readValidations(xml, 1000).length,
    hyperlinks: countMatches(xml, new RegExp(`<${NAME}hyperlink\\b`, 'gu')),
    tables,
    comments,
    charts,
    images,
    drawings,
    pivotTables,
    freeze: layout.freeze,
    autoFilter: layout.autoFilter,
    tabColor: layout.tabColor,
    showGridLines: layout.showGridLines,
    defaultRowHeight: layout.defaultRowHeight,
    defaultColWidth: layout.defaultColWidth,
    protected: new RegExp(`<${NAME}sheetProtection\\b`, 'u').test(xml),
    sparklines: countMatches(xml, new RegExp(`<${NAME}sparkline\\b`, 'gu')),
  }
}

function countMatches(text, pattern) {
  let count = 0
  while (pattern.exec(text) !== null) count++
  return count
}

/* ------------------------------------------------------------------ */
/* writing                                                             */
/* ------------------------------------------------------------------ */

/** Load a worksheet document and its root element. */
export function loadSheetRoot(workbook, sheet) {
  const entry = workbook.entries.get(sheet.partName)
  if (entry !== undefined && entry.data.length > 96 * 1024 * 1024) {
    fail('SHEET_TOO_LARGE', `worksheet "${sheet.name}" is too large to edit in memory (${entry.data.length} bytes)`, 'Split the worksheet into smaller sheets first.')
  }
  const doc = workbook.getSheetDoc(sheet)
  const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'worksheet')
  if (root === undefined) fail('INVALID_SHEET', `worksheet "${sheet.name}" has no worksheet root element`)
  return { doc, root }
}

function firstChild(root, name) {
  return root.children.find(node => node.type === 'element' && localName(node.name) === name)
}

/** Ensure <sheetData> exists; create it in schema order. */
export function ensureSheetData(root) {
  let sheetData = firstChild(root, 'sheetData')
  if (sheetData === undefined) {
    sheetData = el('sheetData')
    insertWorksheetElement(root, sheetData)
  }
  return sheetData
}

export class SheetIndex {
  constructor(root) {
    this.root = root
    this.rows = new Map()
    this.cells = new Map()
    this.sheetData = ensureSheetData(root)
    let lastRow = 0
    let highestRow = 0
    for (const element of children(this.sheetData, 'row')) {
      const rowNumber = Number(attr(element, 'r') ?? ++lastRow)
      lastRow = rowNumber
      if (rowNumber > highestRow) highestRow = rowNumber
      this.rows.set(rowNumber, element)
      let lastColumn = 0
      for (const cellElement of children(element, 'c')) {
        let reference = attr(cellElement, 'r')
        if (reference === undefined) {
          reference = formatCellRef(rowNumber, lastColumn + 1)
          setAttr(cellElement, 'r', reference)
        }
        const parsed = /^([A-Za-z]{1,3})(\d+)$/u.exec(reference)
        if (parsed === null) continue
        const column = columnIndex(parsed[1])
        lastColumn = column
        this.cells.set(formatCellRef(rowNumber, column), cellElement)
      }
    }
    this.highestRow = highestRow
  }

  ensureRow(rowNumber) {
    let row = this.rows.get(rowNumber)
    if (row !== undefined) return row
    row = el('row', { r: String(rowNumber) })
    if (rowNumber > this.highestRow) {
      // Rows are normally appended in increasing order; appending directly
      // keeps a row-by-row fill linear instead of scanning every existing row
      // for each new one.
      this.sheetData.children.push(row)
      this.sheetData.selfClosing = false
      this.rows.set(rowNumber, row)
      this.highestRow = rowNumber
      return row
    }
    let insertAt = this.sheetData.children.length
    for (let index = 0; index < this.sheetData.children.length; index++) {
      const node = this.sheetData.children[index]
      if (node.type !== 'element' || localName(node.name) !== 'row') continue
      const value = Number(attr(node, 'r') ?? 0)
      if (value > rowNumber) { insertAt = index; break }
    }
    this.sheetData.children.splice(insertAt, 0, row)
    this.sheetData.selfClosing = false
    this.rows.set(rowNumber, row)
    if (rowNumber > this.highestRow) this.highestRow = rowNumber
    return row
  }

  ensureCell(rowNumber, column) {
    const reference = formatCellRef(rowNumber, column)
    const existing = this.cells.get(reference)
    if (existing !== undefined) return existing
    const row = this.ensureRow(rowNumber)
    const cell = el('c', { r: reference })
    let insertAt = row.children.length
    for (let index = 0; index < row.children.length; index++) {
      const node = row.children[index]
      if (node.type !== 'element' || localName(node.name) !== 'c') continue
      const nodeRef = attr(node, 'r')
      if (nodeRef === undefined) continue
      const parsed = /^([A-Za-z]{1,3})(\d+)$/u.exec(nodeRef)
      if (parsed !== null && columnIndex(parsed[1]) > column) { insertAt = index; break }
    }
    row.children.splice(insertAt, 0, cell)
    row.selfClosing = false
    this.cells.set(reference, cell)
    return cell
  }

  cell(reference) {
    return this.cells.get(reference)
  }

  removeCell(rowNumber, column) {
    const reference = formatCellRef(rowNumber, column)
    const cell = this.cells.get(reference)
    if (cell === undefined) return false
    const row = this.rows.get(rowNumber)
    if (row !== undefined) {
      removeChild(row, cell)
      if (row.children.every(node => node.type !== 'element') && row.attrs.length <= 1) {
        removeChild(this.sheetData, row)
        this.rows.delete(rowNumber)
      }
    }
    this.cells.delete(reference)
    return true
  }
}

/** Cell value snapshot for diffing. */
export function readCellSnapshot(workbook, cell) {
  if (cell === undefined) return { value: null, formula: undefined, style: 0 }
  const sharedStrings = workbook.getSharedStrings()
  const inner = serializeInner(cell)
  const raw = parseCellInner(inner, parseCellAttributes(cell))
  const decoded = decodeCellValue(parseCellAttributes(cell), raw, sharedStrings)
  return {
    value: decoded.value,
    formula: raw.formula,
    style: Number(attr(cell, 's') ?? 0),
  }
}

function parseCellAttributes(cell) {
  const output = {}
  for (const attribute of cell.attrs) output[attribute.name] = attribute.value
  return output
}

function serializeInner(cell) {
  const holder = { type: 'element', name: 'c', attrs: [], children: cell.children, selfClosing: false }
  return cell.children.map(serializeXml).join('')
}

function sanitizeString(value) {
  return String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/gu, '')
}

/**
 * Write a cell value or formula in place. `value` and `formula` are mutually
 * exclusive; a formula cell never keeps a stale cached `<v>`.
 */
export function setCellContent(cell, options) {
  const { value, formula } = options
  for (const name of ['f', 'v', 'is']) {
    const element = child(cell, name)
    if (element !== undefined) removeChild(cell, element)
  }
  if (formula !== undefined) {
    removeAttr(cell, 't')
    const formulaElement = el('f')
    formulaElement.children.push(text(sanitizeString(formula)))
    formulaElement.selfClosing = false
    cell.children.unshift(formulaElement)
    cell.selfClosing = false
    return
  }
  if (value === null || value === undefined) {
    removeAttr(cell, 't')
    return
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) fail('INVALID_VALUE', `cell value must be a finite number, got ${value}`)
    removeAttr(cell, 't')
    const valueElement = el('v', {}, [text(String(value))])
    cell.children.push(valueElement)
    cell.selfClosing = false
    return
  }
  if (typeof value === 'boolean') {
    setAttr(cell, 't', 'b')
    cell.children.push(el('v', {}, [text(value ? '1' : '0')]))
    cell.selfClosing = false
    return
  }
  if (typeof value === 'string') {
    const sanitized = sanitizeString(value)
    if (sanitized.length > 32_767) fail('INVALID_VALUE', `cell text is ${sanitized.length} characters; Excel allows at most 32767`)
    setAttr(cell, 't', 'inlineStr')
    const textElement = el('t', sanitized.length === 0 || /^\s|\s$/u.test(sanitized) ? { 'xml:space': 'preserve' } : {})
    if (sanitized.length > 0) textElement.children.push(text(sanitized))
    else textElement.selfClosing = true
    cell.children.push(el('is', {}, [textElement]))
    cell.selfClosing = false
    return
  }
  fail('INVALID_VALUE', `unsupported cell value type "${typeof value}"`)
}

/**
 * Attach a cached formula result to a formula cell. The cell keeps its `<f>`
 * element and only gains the `<v>` Excel would show before recalculating.
 * Returns false when the cell is not a formula cell or the value cannot be
 * represented as an OOXML cache.
 */
export function setCellCachedValue(cell, value) {
  if (cell === undefined) return false
  const formula = child(cell, 'f')
  if (formula === undefined) return false
  const existing = child(cell, 'v')
  if (existing !== undefined) removeChild(cell, existing)
  if (value === null || value === undefined) {
    removeAttr(cell, 't')
    return true
  }
  const cache = el('v')
  let type
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return false
    cache.children.push(text(String(value)))
  } else if (typeof value === 'boolean') {
    type = 'b'
    cache.children.push(text(value ? '1' : '0'))
  } else if (typeof value === 'string') {
    type = 'str'
    cache.children.push(text(sanitizeString(value)))
  } else if (typeof value === 'object' && typeof value.error === 'string') {
    type = 'e'
    cache.children.push(text(value.error))
  } else {
    return false
  }
  if (type === undefined) removeAttr(cell, 't')
  else setAttr(cell, 't', type)
  cache.selfClosing = false
  const position = cell.children.indexOf(formula)
  if (position === -1) return false
  cell.children.splice(position + 1, 0, cache)
  cell.selfClosing = false
  return true
}

/** Set or clear a cell's style index. */
export function setCellStyle(cell, xfIndex) {
  if (xfIndex === 0) removeAttr(cell, 's')
  else setAttr(cell, 's', String(xfIndex))
}

const arrayFormulaCache = new WeakMap()

/**
 * Ranges occupied by array/data-table formulas on a worksheet.
 * @param {any} root worksheet root element
 */
export function arrayFormulaRangesOf(root) {
  return arrayFormulaRanges(root)
}

/**
 * Drop the cached merged/array ranges after the worksheet structure changed.
 * @param {any} root worksheet root element
 */
export function invalidateSheetCaches(root) {
  mergedRangeCache.delete(root)
  arrayFormulaCache.delete(root)
}

/** Ranges occupied by array/data-table formulas on a worksheet. */
function arrayFormulaRanges(root) {
  const cached = arrayFormulaCache.get(root)
  if (cached !== undefined) return cached
  const ranges = []
  const sheetData = firstChild(root, 'sheetData')
  if (sheetData !== undefined) {
    for (const row of children(sheetData, 'row')) {
      for (const cell of children(row, 'c')) {
        const formula = child(cell, 'f')
        if (formula === undefined) continue
        const type = attr(formula, 't')
        if (type !== 'array' && type !== 'dataTable') continue
        const reference = attr(formula, 'ref') ?? attr(cell, 'r')
        if (reference === undefined) continue
        try {
          ranges.push(parseRange(reference))
        } catch { /* ignore a malformed array ref */ }
      }
    }
  }
  arrayFormulaCache.set(root, ranges)
  return ranges
}

/**
 * Refuse to edit a cell covered by an array or data-table formula. Excel does
 * not allow a single member of an array formula to be changed independently.
 */
export function assertNotInArrayFormula(root, reference) {
  const target = parseCellRef(reference)
  for (const range of arrayFormulaRanges(root)) {
    if (target.row >= range.r1 && target.row <= range.r2 && target.col >= range.c1 && target.col <= range.c2) {
      fail('ARRAY_FORMULA', `cell ${reference} belongs to the array formula range ${formatRange(range.r1, range.c1, range.r2, range.c2)}`, 'Edit the whole array formula in Excel/WPS first, then retry.')
    }
  }
}

/**
 * Expand one shared-formula group into ordinary formulas so a member can be
 * edited without breaking the remaining cells. Excel stores the body once on
 * the master cell and relative references on dependent cells; each dependent
 * receives the translated formula and the `t`/`si`/`ref` attributes are
 * removed.
 * @param {any} root worksheet root element
 * @param {any} cell a cell that carries a shared formula
 * @returns {number} number of formula cells expanded
 */
export function expandSharedFormulaGroup(root, cell) {
  const formula = child(cell, 'f')
  if (formula === undefined) return 0
  const si = attr(formula, 'si')
  if (si === undefined) return 0
  const sheetData = firstChild(root, 'sheetData')
  if (sheetData === undefined) return 0
  const members = []
  let master
  for (const row of children(sheetData, 'row')) {
    for (const memberCell of children(row, 'c')) {
      const memberFormula = child(memberCell, 'f')
      if (memberFormula === undefined || attr(memberFormula, 'si') !== si) continue
      const reference = attr(memberCell, 'r')
      if (reference === undefined) continue
      const body = getText(memberFormula)
      const entry = { cell: memberCell, formula: memberFormula, reference, body }
      members.push(entry)
      if (master === undefined && body !== '') master = entry
    }
  }
  if (master === undefined) fail('SHARED_FORMULA', 'cannot expand a shared formula group without its master formula')
  const from = parseCellRef(master.reference)
  for (const member of members) {
    const body = member.body !== '' ? member.body : translateFormula(master.body, from, parseCellRef(member.reference))
    member.formula.children = [text(body)]
    member.formula.selfClosing = false
    removeAttr(member.formula, 't')
    removeAttr(member.formula, 'si')
    removeAttr(member.formula, 'ref')
  }
  return members.length
}

/** Clear only the content of a cell, keeping its style and attributes. */
export function clearCellContent(cell) {
  for (const name of ['f', 'v', 'is']) {
    const element = child(cell, name)
    if (element !== undefined) removeChild(cell, element)
  }
  removeAttr(cell, 't')
}

/** Apply a merged range, rejecting overlaps and exact duplicates as a no-op. */
export function applyMerge(root, range) {
  if (range.r1 === range.r2 && range.c1 === range.c2) fail('INVALID_RANGE', 'a merge needs at least two cells')
  let mergeCells = firstChild(root, 'mergeCells')
  const existing = mergeCells === undefined ? [] : children(mergeCells, 'mergeCell')
  const reference = formatRange(range.r1, range.c1, range.r2, range.c2)
  for (const element of existing) {
    const value = attr(element, 'ref') ?? ''
    if (value === reference) return false
    try {
      if (rangesOverlap(parseRange(value), range)) {
        fail('MERGE_OVERLAP', `merge ${reference} overlaps the existing merge ${value}`)
      }
    } catch (error) {
      if (error instanceof XlsxError && error.code === 'MERGE_OVERLAP') throw error
    }
  }
  if (mergeCells === undefined) {
    mergeCells = el('mergeCells', { count: '0' })
    insertWorksheetElement(root, mergeCells)
  }
  mergeCells.children.push(el('mergeCell', { ref: reference }))
  mergeCells.selfClosing = false
  setAttr(mergeCells, 'count', String(children(mergeCells, 'mergeCell').length))
  mergedRangeCache.delete(root)
  return true
}

/** Remove one exact merged range. */
export function applyUnmerge(root, range) {
  const mergeCells = firstChild(root, 'mergeCells')
  if (mergeCells === undefined) fail('MERGE_NOT_FOUND', 'this worksheet has no merged ranges')
  const reference = formatRange(range.r1, range.c1, range.r2, range.c2)
  const target = children(mergeCells, 'mergeCell').find(element => attr(element, 'ref') === reference)
  if (target === undefined) fail('MERGE_NOT_FOUND', `no merged range ${reference} exists on this worksheet`)
  removeChild(mergeCells, target)
  const remaining = children(mergeCells, 'mergeCell').length
  if (remaining === 0) removeChild(root, mergeCells)
  else setAttr(mergeCells, 'count', String(remaining))
  mergedRangeCache.delete(root)
  return true
}

/** Apply width/hidden/style to one or more column ranges. Returns changed columns. */
export function applyColumns(root, selections, options) {
  if (options.width === undefined && options.hidden === undefined && options.style === undefined) return 0
  const sheetData = ensureSheetData(root)
  let colsElement = firstChild(root, 'cols')
  if (colsElement === undefined) {
    colsElement = el('cols')
    insertWorksheetElement(root, colsElement)
  }
  const map = new Map()
  for (const columnElement of children(colsElement, 'col')) {
    const min = Number(attr(columnElement, 'min') ?? 0)
    const max = Number(attr(columnElement, 'max') ?? 0)
    if (!Number.isFinite(min) || !Number.isFinite(max)) continue
    const attrs = Object.fromEntries(columnElement.attrs.map(attribute => [attribute.name, attribute.value]))
    delete attrs.min
    delete attrs.max
    for (let column = min; column <= max; column++) map.set(column, { ...attrs })
  }
  let changed = 0
  for (const selection of selections) {
    for (let column = selection.start; column <= selection.end; column++) {
      const previous = map.get(column)
      const attrs = { ...(previous ?? {}) }
      if (options.width !== undefined) {
        const width = Number(options.width)
        if (!Number.isFinite(width) || width < 0 || width > 255) fail('INVALID_COLUMN', 'column width must be between 0 and 255')
        attrs.width = String(width)
        attrs.customWidth = '1'
      }
      if (options.hidden !== undefined) {
        if (options.hidden) attrs.hidden = '1'
        else delete attrs.hidden
      }
      if (options.style !== undefined) {
        const nextStyle = typeof options.style === 'function' ? options.style(column, previous?.style) : options.style
        if (nextStyle === undefined || nextStyle === null) fail('INVALID_COLUMN', `column style resolver returned no style for column ${column}`)
        attrs.style = String(nextStyle)
        attrs.customFormat = '1'
      }
      if (attrs.width === undefined && attrs.hidden === undefined && attrs.style === undefined) {
        // Every attribute was cleared: drop the entry so the column returns to
        // defaults instead of being rebuilt with its stale `hidden` flag.
        if (previous === undefined) continue
        map.delete(column)
        changed++
        continue
      }
      if (previous !== undefined && sameAttributes(previous, attrs)) continue
      map.set(column, attrs)
      changed++
    }
  }
  const sorted = [...map.entries()].sort((a, b) => a[0] - b[0])
  const rebuilt = []
  let group = null
  for (const [column, attrs] of sorted) {
    const signature = JSON.stringify(attrs)
    if (group !== null && group.signature === signature && group.max + 1 === column) {
      group.max = column
      continue
    }
    group = { min: column, max: column, attrs, signature }
    rebuilt.push(group)
  }
  colsElement.children = []
  for (const group of rebuilt) {
    colsElement.children.push(el('col', { ...group.attrs, min: String(group.min), max: String(group.max) }))
  }
  if (rebuilt.length === 0) removeChild(root, colsElement)
  else colsElement.selfClosing = false
  void sheetData
  return changed
}

/** Apply height/hidden/style to row ranges. Returns changed rows. */
export function applyRows(root, selections, options) {
  if (options.height === undefined && options.hidden === undefined && options.style === undefined) return 0
  const index = new SheetIndex(root)
  let total = 0
  for (const selection of selections) {
    total += selection.end - selection.start + 1
  }
  if (total > 50_000) fail('TOO_MANY_ROWS', `this operation would touch ${total} rows; select at most 50000 rows at once`)
  let changed = 0
  for (const selection of selections) {
    for (let rowNumber = selection.start; rowNumber <= selection.end; rowNumber++) {
      const row = index.ensureRow(rowNumber)
      const snapshot = () => [attr(row, 'ht'), attr(row, 'customHeight'), attr(row, 'hidden'), attr(row, 's'), attr(row, 'customFormat')].join('\u0000')
      const before = snapshot()
      if (options.height !== undefined) {
        if (options.height === null || options.height === 'auto') {
          removeAttr(row, 'ht')
          removeAttr(row, 'customHeight')
        } else {
          const height = Number(options.height)
          if (!Number.isFinite(height) || height < 0 || height > 409) fail('INVALID_ROW', 'row height must be between 0 and 409, or "auto"')
          setAttr(row, 'ht', String(height))
          setAttr(row, 'customHeight', '1')
        }
      }
      if (options.hidden !== undefined) {
        if (options.hidden) setAttr(row, 'hidden', '1')
        else removeAttr(row, 'hidden')
      }
      if (options.style !== undefined) {
        const nextStyle = typeof options.style === 'function' ? options.style(rowNumber, attr(row, 's')) : options.style
        if (nextStyle === undefined || nextStyle === null) fail('INVALID_ROW', `row style resolver returned no style for row ${rowNumber}`)
        setAttr(row, 's', String(nextStyle))
        setAttr(row, 'customFormat', '1')
      }
      if (snapshot() !== before) changed++
    }
  }
  return changed
}

/** Set or clear the frozen pane. Returns whether anything changed. */
export function applyFreeze(root, cellReference) {
  const parsed = cellReference === null || cellReference === undefined ? null : parseRange(cellReference)
  if (parsed !== null && (parsed.r1 !== parsed.r2 || parsed.c1 !== parsed.c2)) {
    fail('INVALID_RANGE', 'freeze expects one cell reference such as B2')
  }
  const rows = parsed === null ? 0 : parsed.r1 - 1
  const cols = parsed === null ? 0 : parsed.c1 - 1
  const desired = rows === 0 && cols === 0 ? undefined : {
    ...(cols > 0 ? { xSplit: String(cols) } : {}),
    ...(rows > 0 ? { ySplit: String(rows) } : {}),
    topLeftCell: formatCellRef(parsed.r1, parsed.c1),
    activePane: rows > 0 && cols > 0 ? 'bottomRight' : rows > 0 ? 'bottomLeft' : 'topRight',
    state: 'frozen',
  }
  let sheetViews = firstChild(root, 'sheetViews')
  const currentView = sheetViews === undefined ? undefined : firstChild(sheetViews, 'sheetView')
  const currentPane = currentView === undefined ? undefined : firstChild(currentView, 'pane')
  const currentAttrs = currentPane === undefined
    ? undefined
    : Object.fromEntries(currentPane.attrs.map(attribute => [attribute.name, attribute.value]))
  if (desired === undefined) {
    if (currentPane === undefined) return false
  } else if (currentAttrs !== undefined && sameAttributes(currentAttrs, desired)) {
    return false
  }
  if (sheetViews === undefined) {
    sheetViews = el('sheetViews', {}, [el('sheetView', { workbookViewId: '0' })])
    insertWorksheetElement(root, sheetViews)
  }
  let sheetView = firstChild(sheetViews, 'sheetView')
  if (sheetView === undefined) {
    sheetView = el('sheetView', { workbookViewId: '0' })
    sheetViews.children.push(sheetView)
  }
  for (const pane of children(sheetView, 'pane')) removeChild(sheetView, pane)
  for (const selection of children(sheetView, 'selection')) {
    if (attr(selection, 'pane') !== undefined) removeChild(sheetView, selection)
  }
  if (desired === undefined) return true
  sheetView.children.unshift(el('pane', desired))
  sheetView.selfClosing = false
  return true
}

/** Set or clear the worksheet auto filter. Returns whether anything changed. */
export function applyAutoFilter(root, range) {
  const existing = firstChild(root, 'autoFilter')
  if (range === null || range === undefined) {
    if (existing === undefined) return false
    removeChild(root, existing)
    return true
  }
  const parsed = typeof range === 'string' ? parseRange(range) : range
  const reference = formatRange(parsed.r1, parsed.c1, parsed.r2, parsed.c2)
  if (existing !== undefined) {
    if (attr(existing, 'ref') === reference) return false
    setAttr(existing, 'ref', reference)
  } else {
    insertWorksheetElement(root, el('autoFilter', { ref: reference }))
  }
  return true
}

/** Apply worksheet-level layout flags. Returns whether anything changed. */
export function applyLayout(root, options) {
  let changed = false
  if (options.defaultRowHeight !== undefined || options.defaultColWidth !== undefined) {
    let format = firstChild(root, 'sheetFormatPr')
    if (format === undefined) {
      format = el('sheetFormatPr')
      insertWorksheetElement(root, format)
    }
    if (options.defaultRowHeight !== undefined) {
      const value = Number(options.defaultRowHeight)
      if (!Number.isFinite(value) || value < 0 || value > 409) fail('INVALID_LAYOUT', 'defaultRowHeight must be a finite number between 0 and 409')
      if (attr(format, 'defaultRowHeight') !== String(value)) {
        setAttr(format, 'defaultRowHeight', String(value))
        changed = true
      }
    }
    if (options.defaultColWidth !== undefined) {
      const value = Number(options.defaultColWidth)
      if (!Number.isFinite(value) || value < 0 || value > 255) fail('INVALID_LAYOUT', 'defaultColWidth must be a finite number between 0 and 255')
      if (attr(format, 'defaultColWidth') !== String(value)) {
        setAttr(format, 'defaultColWidth', String(value))
        changed = true
      }
    }
  }
  if (options.showGridLines !== undefined) {
    let sheetViews = firstChild(root, 'sheetViews')
    if (sheetViews === undefined) {
      if (options.showGridLines === false) {
        sheetViews = el('sheetViews', {}, [el('sheetView', { workbookViewId: '0' })])
        insertWorksheetElement(root, sheetViews)
      }
    }
    if (sheetViews !== undefined) {
      let sheetView = firstChild(sheetViews, 'sheetView')
      if (sheetView === undefined) {
        sheetView = el('sheetView', { workbookViewId: '0' })
        sheetViews.children.push(sheetView)
      }
      if (options.showGridLines) {
        if (attr(sheetView, 'showGridLines') !== undefined) {
          removeAttr(sheetView, 'showGridLines')
          changed = true
        }
      } else if (attr(sheetView, 'showGridLines') !== '0') {
        setAttr(sheetView, 'showGridLines', '0')
        changed = true
      }
    }
  }
  if (options.tabColor !== undefined) {
    let sheetPr = firstChild(root, 'sheetPr')
    if (options.tabColor === null) {
      if (sheetPr !== undefined) {
        const tab = firstChild(sheetPr, 'tabColor')
        if (tab !== undefined) {
          removeChild(sheetPr, tab)
          changed = true
        }
      }
    } else {
      const color = colorAttributes(options.tabColor)
      const currentTab = sheetPr === undefined ? undefined : firstChild(sheetPr, 'tabColor')
      const currentAttrs = currentTab === undefined
        ? undefined
        : Object.fromEntries(currentTab.attrs.map(attribute => [attribute.name, attribute.value]))
      if (currentAttrs === undefined || !sameAttributes(currentAttrs, color)) {
        if (sheetPr === undefined) {
          sheetPr = el('sheetPr')
          insertWorksheetElement(root, sheetPr)
        }
        let tab = firstChild(sheetPr, 'tabColor')
        if (tab === undefined) {
          tab = el('tabColor')
          sheetPr.children.unshift(tab)
        }
        tab.attrs = []
        for (const [name, value] of Object.entries(color)) setAttr(tab, name, value)
        changed = true
      }
    }
  }
  return changed
}

/** Recompute and write the used dimension. */
export function updateDimension(root) {
  let minRow = Infinity
  let minCol = Infinity
  let maxRow = 0
  let maxCol = 0
  let hasCells = false
  const sheetData = firstChild(root, 'sheetData')
  if (sheetData !== undefined) {
    for (const row of children(sheetData, 'row')) {
      for (const cell of children(row, 'c')) {
        const reference = attr(cell, 'r')
        if (reference === undefined) continue
        const match = /^([A-Za-z]{1,3})(\d+)$/u.exec(reference)
        if (match === null) continue
        const rowNumber = Number(match[2])
        const column = columnIndex(match[1])
        hasCells = true
        minRow = Math.min(minRow, rowNumber)
        minCol = Math.min(minCol, column)
        maxRow = Math.max(maxRow, rowNumber)
        maxCol = Math.max(maxCol, column)
      }
    }
  }
  const reference = hasCells ? formatRange(minRow, minCol, maxRow, maxCol) : 'A1'
  let dimension = firstChild(root, 'dimension')
  if (dimension === undefined) {
    dimension = el('dimension', { ref: reference })
    insertWorksheetElement(root, dimension)
  } else {
    setAttr(dimension, 'ref', reference)
  }
  return reference
}

/** Create a worksheet root with an empty sheetData section. */
export function emptyWorksheetXml(mainNamespace, relationshipNamespace) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${mainNamespace}" xmlns:r="${relationshipNamespace}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>`
}

export { columnIndex, columnLabel as columnName, firstChild }
