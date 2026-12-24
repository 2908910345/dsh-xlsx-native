/**
 * Native chart and sparkline creation.
 *
 * `applyChart` writes a DrawingML chart part plus a one-cell anchor in the
 * worksheet's drawing. `applySparkline` writes an `x14` sparkline group into the
 * worksheet extension list.
 *
 * Chart operations support `action: 'add'` (the default), `'update'` and
 * `'delete'`. Add is additive; update mutates the chart part selected by its
 * 1-based position in the worksheet drawing while preserving unknown markup;
 * delete removes the anchor and relationship and drops the chart part when no
 * other relationship references it.
 *
 * Supported chart families are column, bar, line, area and pie. Add and update
 * support combo plots and a secondary value axis through `series[].type` and
 * `series[].axis`. Scatter, 3D, doughnut and other families are preserved
 * untouched by unrelated updates and rejected clearly when their plot markup
 * would need to be rewritten.
 */

import { posix } from 'node:path'
import { fail } from './errors.js'
import { escapeText, attr, attrLoose, child, children, deepChild, el, getText, localName, parseXml, removeChild, setAttr, text, serializeXml } from './xml.js'
import { formatRange, parseCellRef, parseRange, quoteSheetName } from './refs.js'
import { scanSheetCells, usedRange } from './sheet.js'
import { normalizeColor } from './styles.js'
import { insertWorksheetElement } from './workbook.js'

const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml'
const SPARKLINE_EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}'
const CHART_TYPES = new Set(['column', 'bar', 'line', 'area', 'pie'])
const SERIES_TYPES = new Set(['column', 'bar', 'line', 'area'])
const SPARKLINE_TYPES = new Set(['line', 'column', 'winLoss'])
const PLOT_NAMES = new Set(['barChart', 'lineChart', 'areaChart', 'pieChart'])
const AXIS_IDS = {
  cat: '111111111',
  val: '222222222',
  secondaryVal: '333333333',
}
const LEGEND_TOKENS = { right: 'r', left: 'l', top: 't', bottom: 'b' }
const GROUPING_VALUES = new Set(['clustered', 'stacked', 'percentStacked', 'standard'])
const DLBL_POSITIONS = new Map([
  ['center', 'ctr'], ['ctr', 'ctr'],
  ['top', 't'], ['t', 't'],
  ['bottom', 'b'], ['b', 'b'],
  ['left', 'l'], ['l', 'l'],
  ['right', 'r'], ['r', 'r'],
  ['insideEnd', 'inEnd'], ['inEnd', 'inEnd'],
  ['insideBase', 'inBase'], ['inBase', 'inBase'],
  ['outsideEnd', 'outEnd'], ['outEnd', 'outEnd'],
  ['bestFit', 'bestFit'],
])
const DLBL_BOOLS = ['showValue', 'showSeriesName', 'showCategoryName', 'showLegendKey']
const SER_ORDER = ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'pictureOptions', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'shape', 'extLst']
const BAR_PLOT_ORDER = ['barDir', 'grouping', 'varyColors', 'ser', 'dLbls', 'gapWidth', 'overlap', 'serLines', 'axId', 'extLst']
const LINE_PLOT_ORDER = ['grouping', 'varyColors', 'ser', 'dLbls', 'dropLines', 'hiLowLines', 'upDownBars', 'marker', 'smooth', 'axId', 'extLst']
const AREA_PLOT_ORDER = ['grouping', 'varyColors', 'ser', 'dLbls', 'dropLines', 'gapWidth', 'overlap', 'axId', 'extLst']
const CAT_ORDER = ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'auto', 'lblAlgn', 'lblOffset', 'tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl', 'extLst']
const VAL_ORDER = ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'crossBetween', 'majorUnit', 'minorUnit', 'dispUnits', 'extLst']
const SCALING_ORDER = ['logBase', 'orientation', 'max', 'min']
const PLOT_AREA_ORDER = ['layout', 'barChart', 'lineChart', 'areaChart', 'pieChart', 'doughnutChart', 'radarChart', 'scatterChart', 'bubbleChart', 'stockChart', 'surfaceChart', 'surface3DChart', 'ofPieChart', 'catAx', 'dateAx', 'serAx', 'valAx', 'dTable', 'spPr', 'extLst']
const MAX_CHART_SERIES = 50
const MAX_SERIES_CELLS = 100_000

function nextNumberedPart(workbook, prefix, suffix) {
  const escape = value => value.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&')
  const pattern = new RegExp(`^${escape(prefix)}(\\d+)${escape(suffix)}$`, 'u')
  let maximum = 0
  for (const name of workbook.entries.keys()) {
    const match = pattern.exec(name)
    if (match !== null) maximum = Math.max(maximum, Number(match[1]))
  }
  let candidate = maximum + 1
  while (workbook.hasPart(`${prefix}${candidate}${suffix}`)) candidate++
  return `${prefix}${candidate}${suffix}`
}

function nextShapeId(drawingRoot) {
  let maximum = 1
  const visit = node => {
    if (node === undefined || !Array.isArray(node.children)) return
    for (const item of node.children) {
      if (item.type !== 'element') continue
      const tag = localName(item.name)
      if (tag === 'cNvPr') {
        const id = Number(attr(item, 'id'))
        if (Number.isFinite(id) && id > maximum) maximum = id
      }
      visit(item)
    }
  }
  visit(drawingRoot)
  return maximum + 1
}

function absoluteRange(sheetName, range) {
  const column = index => {
    let value = index
    let label = ''
    while (value > 0) {
      const remainder = (value - 1) % 26
      label = String.fromCharCode(65 + remainder) + label
      value = Math.floor((value - 1) / 26)
    }
    return label
  }
  return `${quoteSheetName(sheetName)}!$${column(range.c1)}$${range.r1}:$${column(range.c2)}$${range.r2}`
}

function resolveRange(workbook, targetSheet, value, label) {
  if (typeof value !== 'string' || value.trim() === '') {
    fail('INVALID_OPERATION', `chart ${label} must be a range string such as "A2:A10" or "'Sheet'!$B$2:$B$10"`)
  }
  let parsed
  try {
    parsed = parseRange(value)
  } catch (error) {
    fail('INVALID_OPERATION', `chart ${label} is not a valid A1 range: ${error instanceof Error ? error.message : String(error)}`)
  }
  const sheet = parsed.sheet === undefined ? targetSheet : workbook.findSheet(parsed.sheet)
  if (sheet.kind !== 'worksheet') fail('SHEET_NOT_WORKSHEET', `chart ${label} refers to "${sheet.name}", which is a ${sheet.kind}`)
  const cells = (parsed.r2 - parsed.r1 + 1) * (parsed.c2 - parsed.c1 + 1)
  if (cells > MAX_SERIES_CELLS) {
    fail('INVALID_OPERATION', `chart ${label} covers ${cells} cells; the cache limit is ${MAX_SERIES_CELLS}`)
  }
  return { sheet, range: { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 } }
}

function pointsOfRange(workbook, sheet, range) {
  const xml = workbook.sheetText(sheet)
  const scan = scanSheetCells(xml, range, workbook.getSharedStrings())
  const points = []
  let index = 0
  for (let row = range.r1; row <= range.r2; row++) {
    for (let column = range.c1; column <= range.c2; column++, index++) {
      const cell = scan.cells.get(`${formatCellRef(row, column)}`)
      let value = cell === undefined ? null : cell.value
      if (cell?.error === true) value = null
      if (typeof value === 'number' && !Number.isFinite(value)) value = null
      points.push({ index, value })
    }
  }
  return { points, count: index, rows: range.r2 - range.r1 + 1, columns: range.c2 - range.c1 + 1 }
}

function cellRefLabel(row, column) {
  let value = column
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return `${label}${row}`
}

function formatCellRef(row, column) {
  return cellRefLabel(row, column)
}

/* ------------------------------------------------------------------ */
/* XML strings for the add path                                        */
/* ------------------------------------------------------------------ */

function numRefXml(sheetName, range, points) {
  const formula = escapeText(absoluteRange(sheetName, range))
  const pts = points
    .filter(point => typeof point.value === 'number' && Number.isFinite(point.value))
    .map(point => `<c:pt idx="${point.index}"><c:v>${point.value}</c:v></c:pt>`)
    .join('')
  return `<c:numRef><c:f>${formula}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${points.length}"/>${pts}</c:numCache></c:numRef>`
}

function strRefXml(sheetName, range, points) {
  const formula = escapeText(absoluteRange(sheetName, range))
  const pts = points
    .filter(point => point.value !== null && point.value !== undefined && String(point.value) !== '')
    .map(point => `<c:pt idx="${point.index}"><c:v>${escapeText(String(point.value))}</c:v></c:pt>`)
    .join('')
  return `<c:strRef><c:f>${formula}</c:f><c:strCache><c:ptCount val="${points.length}"/>${pts}</c:strCache></c:strRef>`
}

function categoryXml(categories) {
  const hasStrings = categories.points.some(point => typeof point.value === 'string')
  if (hasStrings) return strRefXml(categories.sheetName, categories.range, categories.points)
  const nums = categories.points.map(point => ({
    index: point.index,
    value: typeof point.value === 'number' ? point.value : typeof point.value === 'boolean' ? (point.value ? 1 : 0) : null,
  }))
  return numRefXml(categories.sheetName, categories.range, nums)
}

/* ------------------------------------------------------------------ */
/* DOM helpers                                                         */
/* ------------------------------------------------------------------ */

function qname(prefix, name) {
  return prefix === '' ? name : `${prefix}:${name}`
}

function make(prefix, name, attrs = {}, kids = []) {
  return el(qname(prefix, name), attrs, kids)
}

function elementChildren(node) {
  return node === undefined ? [] : node.children.filter(entry => entry.type === 'element')
}

function firstElementNode(doc) {
  return doc.children.find(entry => entry.type === 'element')
}

function findDescendant(node, predicate) {
  if (node === undefined || !Array.isArray(node.children)) return undefined
  for (const item of node.children) {
    if (item.type !== 'element') continue
    if (predicate(item)) return item
    const nested = findDescendant(item, predicate)
    if (nested !== undefined) return nested
  }
  return undefined
}

function prefixOf(root) {
  const colon = root.name.indexOf(':')
  return colon === -1 ? '' : root.name.slice(0, colon)
}

function upsertOrdered(parent, node, order) {
  const name = localName(node.name)
  const existing = child(parent, name)
  if (existing !== undefined) {
    existing.name = node.name
    existing.attrs = node.attrs
    existing.children = node.children
    existing.selfClosing = node.selfClosing
    return existing
  }
  insertOrderedChild(parent, node, order)
  return node
}

function insertOrderedChild(parent, node, order) {
  const rank = order.indexOf(localName(node.name))
  let index = parent.children.length
  if (rank !== -1) {
    for (let i = 0; i < parent.children.length; i++) {
      const item = parent.children[i]
      if (item.type !== 'element') continue
      const other = order.indexOf(localName(item.name))
      if (other !== -1 && other > rank) { index = i; break }
    }
  }
  parent.children.splice(index, 0, node)
  parent.selfClosing = false
  return node
}

/* ------------------------------------------------------------------ */
/* Chart feature builders                                              */
/* ------------------------------------------------------------------ */

function richTitleElement(prefix, value) {
  const run = make('a', 'r', {}, [
    make('a', 'rPr', { lang: 'en-US' }),
    make('a', 't', {}, [text(String(value))]),
  ])
  return make(prefix, 'title', {}, [
    make(prefix, 'tx', {}, [
      make('a', 'rich', {}, [
        make('a', 'bodyPr'),
        make('a', 'lstStyle'),
        make('a', 'p', {}, [run]),
      ]),
    ]),
    make(prefix, 'overlay', { val: '0' }),
  ])
}

function legendToken(value) {
  if (typeof value !== 'string' || (value !== 'none' && LEGEND_TOKENS[value] === undefined)) {
    fail('INVALID_OPERATION', `chart legend must be one of none, right, left, top or bottom, got ${JSON.stringify(value)}`)
  }
  return value === 'none' ? 'none' : LEGEND_TOKENS[value]
}

function legendElement(prefix, token) {
  return make(prefix, 'legend', {}, [
    make(prefix, 'legendPos', { val: token }),
    make(prefix, 'layout'),
    make(prefix, 'overlay', { val: '0' }),
  ])
}

function mapGrouping(value, type) {
  if (!GROUPING_VALUES.has(value)) {
    fail('INVALID_OPERATION', `chart grouping must be one of clustered, stacked, percentStacked or standard, got ${JSON.stringify(value)}`)
  }
  if (type === 'pie') {
    fail('INVALID_OPERATION', 'chart grouping applies only to column, bar, line and area charts, not pie')
  }
  if (type === 'line' || type === 'area') return value === 'clustered' ? 'standard' : value
  return value
}

function normalizeDataLabels(value, label) {
  if (value === undefined) return undefined
  if (value === true) return { showValue: true, showSeriesName: false, showCategoryName: false, showLegendKey: false }
  if (value === false) return null
  if (value === null || typeof value !== 'object' || Array.isArray(value)) {
    fail('INVALID_OPERATION', `${label} must be a boolean or an object {showValue, showSeriesName, showCategoryName, showLegendKey, position?, numFmt?}`)
  }
  const allowed = new Set([...DLBL_BOOLS, 'position', 'numFmt'])
  for (const key of Object.keys(value)) {
    if (!allowed.has(key)) fail('INVALID_OPERATION', `${label} has unknown field ${JSON.stringify(key)}`)
  }
  for (const key of DLBL_BOOLS) {
    if (value[key] !== undefined && typeof value[key] !== 'boolean') {
      fail('INVALID_OPERATION', `${label}.${key} must be true or false`)
    }
  }
  let position
  if (value.position !== undefined) {
    if (typeof value.position !== 'string' || !DLBL_POSITIONS.has(value.position)) {
      fail('INVALID_OPERATION', `${label}.position must be one of center, top, bottom, left, right, insideEnd, outsideEnd, insideBase or bestFit`)
    }
    position = DLBL_POSITIONS.get(value.position)
  }
  let numFmt
  if (value.numFmt !== undefined) {
    if (typeof value.numFmt !== 'string' || value.numFmt.trim() === '') {
      fail('INVALID_OPERATION', `${label}.numFmt must be a non-empty number format string`)
    }
    numFmt = value.numFmt
  }
  return {
    showValue: value.showValue ?? true,
    showSeriesName: value.showSeriesName ?? false,
    showCategoryName: value.showCategoryName ?? false,
    showLegendKey: value.showLegendKey ?? false,
    ...(position === undefined ? {} : { position }),
    ...(numFmt === undefined ? {} : { numFmt }),
  }
}

function dataLabelsElement(prefix, labels) {
  const kids = []
  if (labels.numFmt !== undefined) kids.push(make(prefix, 'numFmt', { formatCode: labels.numFmt, sourceLinked: '0' }))
  if (labels.position !== undefined) kids.push(make(prefix, 'dLblPos', { val: labels.position }))
  kids.push(make(prefix, 'showLegendKey', { val: labels.showLegendKey ? '1' : '0' }))
  kids.push(make(prefix, 'showVal', { val: labels.showValue ? '1' : '0' }))
  kids.push(make(prefix, 'showCatName', { val: labels.showCategoryName ? '1' : '0' }))
  kids.push(make(prefix, 'showSerName', { val: labels.showSeriesName ? '1' : '0' }))
  return make(prefix, 'dLbls', {}, kids)
}

function resolveColor(value, label) {
  let normalized
  try {
    normalized = normalizeColor(String(value))
  } catch {
    fail('INVALID_OPERATION', `${label} "${value}" is not a valid color (#RRGGBB or named color)`)
  }
  if (!/^[0-9A-Fa-f]{6,8}$/u.test(normalized)) {
    fail('INVALID_OPERATION', `${label} "${value}" must be an #RRGGBB color or named color`)
  }
  const hex = normalized.length === 8 ? normalized : `FF${normalized}`
  return { alpha: hex.slice(0, 2).toUpperCase(), rgb: hex.slice(2).toUpperCase() }
}

function solidFillNode(value, label) {
  const { alpha, rgb } = resolveColor(value, label)
  const srgb = make('a', 'srgbClr', { val: rgb })
  if (alpha !== 'FF') {
    const percent = Math.round((Number.parseInt(alpha, 16) / 255) * 100_000)
    srgb.children.push(make('a', 'alpha', { val: String(percent) }))
    srgb.selfClosing = false
  }
  return make('a', 'solidFill', {}, [srgb])
}

function catAxisNode(prefix, options = {}, catId = AXIS_IDS.cat, crossValId = AXIS_IDS.val) {
  const kids = [
    make(prefix, 'axId', { val: catId }),
    make(prefix, 'scaling', {}, [make(prefix, 'orientation', { val: 'minMax' })]),
    make(prefix, 'delete', { val: '0' }),
    make(prefix, 'axPos', { val: 'b' }),
  ]
  if (options.showGridlines === true) kids.push(make(prefix, 'majorGridlines'))
  if (options.xAxisTitle !== undefined && options.xAxisTitle !== '') kids.push(richTitleElement(prefix, options.xAxisTitle))
  if (options.xAxisNumFmt !== undefined) kids.push(make(prefix, 'numFmt', { formatCode: options.xAxisNumFmt, sourceLinked: '0' }))
  kids.push(
    make(prefix, 'majorTickMark', { val: 'out' }),
    make(prefix, 'minorTickMark', { val: 'none' }),
    make(prefix, 'tickLblPos', { val: 'nextTo' }),
    make(prefix, 'crossAx', { val: crossValId }),
    make(prefix, 'crosses', { val: 'autoZero' }),
    make(prefix, 'auto', { val: '1' }),
    make(prefix, 'lblAlgn', { val: 'ctr' }),
    make(prefix, 'lblOffset', { val: '100' }),
    make(prefix, 'noMultiLvlLbl', { val: '0' }),
  )
  return make(prefix, 'catAx', {}, kids)
}

function valAxisNode(prefix, options = {}, secondary = false, catId = AXIS_IDS.cat) {
  const scalingKids = [make(prefix, 'orientation', { val: 'minMax' })]
  if (options.yAxisMax !== undefined) scalingKids.push(make(prefix, 'max', { val: String(options.yAxisMax) }))
  if (options.yAxisMin !== undefined) scalingKids.push(make(prefix, 'min', { val: String(options.yAxisMin) }))
  const numFmt = options.yAxisNumFmt !== undefined
    ? make(prefix, 'numFmt', { formatCode: options.yAxisNumFmt, sourceLinked: '0' })
    : make(prefix, 'numFmt', { formatCode: 'General', sourceLinked: '1' })
  const kids = [
    make(prefix, 'axId', { val: secondary ? AXIS_IDS.secondaryVal : AXIS_IDS.val }),
    make(prefix, 'scaling', {}, scalingKids),
    make(prefix, 'delete', { val: '0' }),
    make(prefix, 'axPos', { val: secondary ? 'r' : 'l' }),
  ]
  if (!secondary && options.showGridlines !== false) kids.push(make(prefix, 'majorGridlines'))
  if (!secondary && options.yAxisTitle !== undefined && options.yAxisTitle !== '') kids.push(richTitleElement(prefix, options.yAxisTitle))
  kids.push(
    numFmt,
    make(prefix, 'majorTickMark', { val: 'out' }),
    make(prefix, 'minorTickMark', { val: 'none' }),
    make(prefix, 'tickLblPos', { val: 'nextTo' }),
    make(prefix, 'crossAx', { val: secondary ? catId : AXIS_IDS.cat }),
    make(prefix, 'crosses', { val: 'autoZero' }),
    make(prefix, 'crossBetween', { val: 'between' }),
  )
  return make(prefix, 'valAx', {}, kids)
}

function seriesXml(record, categoriesXml) {
  const spPr = record.fillXml === undefined ? '' : `<c:spPr>${record.fillXml}</c:spPr>`
  const dLbls = record.dataLabels === null || record.dataLabels === undefined
    ? ''
    : serializeXml(dataLabelsElement('c', record.dataLabels))
  const cat = categoriesXml === undefined ? '' : `<c:cat>${categoriesXml}</c:cat>`
  const smooth = record.type === 'line' && record.smooth !== undefined
    ? `<c:smooth val="${record.smooth ? '1' : '0'}"/>`
    : ''
  return `<c:ser><c:idx val="${record.index}"/><c:order val="${record.index}"/><c:tx><c:v>${escapeText(record.name)}</c:v></c:tx>${spPr}${dLbls}${cat}<c:val>${record.valXml}</c:val>${smooth}</c:ser>`
}

function plotXml(type, axis, records, options) {
  const axIds = axis === 'secondary' ? [AXIS_IDS.cat, AXIS_IDS.secondaryVal] : [AXIS_IDS.cat, AXIS_IDS.val]
  const series = records.map(record => seriesXml(record, record.categoriesXml)).join('')
  if (type === 'pie') return `<c:pieChart><c:varyColors val="1"/>${series}</c:pieChart>`
  const grouping = options.grouping === undefined
    ? (type === 'column' || type === 'bar' ? 'clustered' : 'standard')
    : mapGrouping(options.grouping, type)
  const gapWidth = options.gapWidth === undefined ? '' : `<c:gapWidth val="${options.gapWidth}"/>`
  const overlap = options.overlap === undefined ? '' : `<c:overlap val="${options.overlap}"/>`
  const axes = axIds.map(id => `<c:axId val="${id}"/>`).join('')
  if (type === 'column' || type === 'bar') {
    return `<c:barChart><c:barDir val="${type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${gapWidth}${overlap}${axes}</c:barChart>`
  }
  if (type === 'line') {
    return `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${axes}</c:lineChart>`
  }
  return `<c:areaChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${gapWidth}${overlap}${axes}</c:areaChart>`
}

function buildChartXml(records, options) {
  const groups = []
  const byKey = new Map()
  for (const record of records) {
    const key = `${record.type}|${record.axis}`
    if (!byKey.has(key)) {
      const group = { type: record.type, axis: record.axis, records: [] }
      byKey.set(key, group)
      groups.push(group)
    }
    byKey.get(key).records.push(record)
  }
  const plots = groups.map(group => plotXml(group.type, group.axis, group.records, options)).join('')
  const isPie = records.every(record => record.type === 'pie')
  let axes = ''
  if (!isPie) {
    const hasPrimary = groups.some(group => group.axis === 'primary')
    const hasSecondary = groups.some(group => group.axis === 'secondary')
    const crossValId = hasPrimary ? AXIS_IDS.val : AXIS_IDS.secondaryVal
    axes = serializeXml(catAxisNode('c', options, AXIS_IDS.cat, crossValId))
    if (hasPrimary) axes += serializeXml(valAxisNode('c', options, false, AXIS_IDS.cat))
    if (hasSecondary) axes += serializeXml(valAxisNode('c', { ...options, showGridlines: false, yAxisTitle: undefined }, true, AXIS_IDS.cat))
  }
  const titleXml = options.title === undefined || options.title === null || options.title === ''
    ? '<c:autoTitleDeleted val="1"/>'
    : `${serializeXml(richTitleElement('c', options.title))}<c:autoTitleDeleted val="0"/>`
  const legend = options.legend === 'none' ? '' : serializeXml(legendElement('c', options.legend ?? 'r'))
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>${titleXml}<c:plotArea><c:layout/>${plots}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
}

/* ------------------------------------------------------------------ */
/* Option validation                                                   */
/* ------------------------------------------------------------------ */

function requireBoolean(value, label) {
  if (typeof value !== 'boolean') fail('INVALID_OPERATION', `${label} must be true or false`)
}

function normalizeChartOptions(operation) {
  const options = {}
  if (operation.title !== undefined) {
    if (typeof operation.title !== 'string') fail('INVALID_OPERATION', 'chart title must be a string')
    options.title = operation.title
  }
  if (operation.legend !== undefined) options.legend = legendToken(operation.legend)
  if (operation.grouping !== undefined) {
    if (!GROUPING_VALUES.has(operation.grouping)) {
      fail('INVALID_OPERATION', `chart grouping must be one of clustered, stacked, percentStacked or standard, got ${JSON.stringify(operation.grouping)}`)
    }
    options.grouping = operation.grouping
  }
  if (operation.showGridlines !== undefined) {
    requireBoolean(operation.showGridlines, 'chart showGridlines')
    options.showGridlines = operation.showGridlines
  }
  for (const key of ['xAxisTitle', 'yAxisTitle']) {
    if (operation[key] !== undefined) {
      if (typeof operation[key] !== 'string') fail('INVALID_OPERATION', `chart ${key} must be a string`)
      options[key] = operation[key]
    }
  }
  for (const key of ['yAxisMin', 'yAxisMax']) {
    if (operation[key] !== undefined) {
      if (typeof operation[key] !== 'number' || !Number.isFinite(operation[key])) {
        fail('INVALID_OPERATION', `chart ${key} must be a finite number`)
      }
      options[key] = operation[key]
    }
  }
  if (options.yAxisMin !== undefined && options.yAxisMax !== undefined && options.yAxisMin >= options.yAxisMax) {
    fail('INVALID_OPERATION', 'chart yAxisMin must be smaller than chart yAxisMax')
  }
  for (const key of ['yAxisNumFmt', 'xAxisNumFmt']) {
    if (operation[key] !== undefined) {
      if (typeof operation[key] !== 'string' || operation[key].trim() === '') {
        fail('INVALID_OPERATION', `chart ${key} must be a non-empty number format string`)
      }
      options[key] = operation[key]
    }
  }
  if (operation.gapWidth !== undefined) {
    if (!Number.isInteger(operation.gapWidth) || operation.gapWidth < 0 || operation.gapWidth > 500) {
      fail('INVALID_OPERATION', 'chart gapWidth must be an integer from 0 to 500')
    }
    options.gapWidth = operation.gapWidth
  }
  if (operation.overlap !== undefined) {
    if (!Number.isInteger(operation.overlap) || operation.overlap < -100 || operation.overlap > 100) {
      fail('INVALID_OPERATION', 'chart overlap must be an integer from -100 to 100')
    }
    options.overlap = operation.overlap
  }
  if (operation.smooth !== undefined) {
    requireBoolean(operation.smooth, 'chart smooth')
    options.smooth = operation.smooth
  }
  if (operation.dataLabels !== undefined) {
    options.dataLabels = normalizeDataLabels(operation.dataLabels, 'chart dataLabels')
  }
  return options
}

function validateAxisOptionsCompatible(options, records, label) {
  const types = new Set(records.map(record => record.type))
  const pieOnly = types.size === 1 && types.has('pie')
  if (options.grouping !== undefined) {
    for (const type of types) mapGrouping(options.grouping, type)
  }
  if ((options.gapWidth !== undefined || options.overlap !== undefined)
    && !records.some(record => record.type === 'column' || record.type === 'bar' || record.type === 'area')) {
    fail('INVALID_OPERATION', `${label} gapWidth/overlap apply only to column, bar and area charts`)
  }
  if (pieOnly) {
    for (const key of ['showGridlines', 'xAxisTitle', 'yAxisTitle', 'yAxisMin', 'yAxisMax', 'yAxisNumFmt', 'xAxisNumFmt']) {
      if (options[key] !== undefined) fail('INVALID_OPERATION', `${label} ${key} applies only to charts with axes, not pie`)
    }
  }
  if (options.smooth !== undefined && !records.some(record => record.type === 'line')) {
    fail('INVALID_OPERATION', `${label} smooth applies only to line series`)
  }
}

/* ------------------------------------------------------------------ */
/* Update / delete helpers                                             */
/* ------------------------------------------------------------------ */

function drawingContext(workbook, sheet) {
  const relation = workbook.relationshipPart(sheet.partName, entry => entry.type.endsWith('/drawing'))
  if (relation === undefined) return undefined
  if (!workbook.hasPart(relation.partName)) {
    fail('INVALID_PACKAGE', `worksheet "${sheet.name}" references missing drawing part "${relation.partName}"`)
  }
  const doc = workbook.xmlDirty.get(relation.partName) ?? workbook.parsePart(relation.partName)
  const root = firstElementNode(doc)
  if (root === undefined || localName(root.name) !== 'wsDr') {
    fail('INVALID_PACKAGE', `drawing part "${relation.partName}" has no wsDr root element`)
  }
  return { drawingPart: relation.partName, doc, root }
}

function locateChart(workbook, sheet, index) {
  const context = drawingContext(workbook, sheet)
  if (context === undefined) {
    fail('INVALID_OPERATION', `chart ${index} was not found on worksheet "${sheet.name}"; the worksheet has no drawing or charts`)
  }
  const anchors = []
  for (const node of context.root.children) {
    if (node.type !== 'element' || !/Anchor$/u.test(localName(node.name))) continue
    const ref = findDescendant(node, item => localName(item.name) === 'chart' && attrLoose(item, 'id') !== undefined)
    if (ref !== undefined) anchors.push({ anchor: node, ref, relId: attrLoose(ref, 'id') })
  }
  if (index > anchors.length) {
    fail('INVALID_OPERATION', `chart ${index} was not found on worksheet "${sheet.name}"; the worksheet has ${anchors.length} chart(s)`)
  }
  const target = anchors[index - 1]
  const rels = workbook.loadRels(context.drawingPart)
  const relation = rels.map.get(target.relId)
  if (relation === undefined) {
    fail('INVALID_PACKAGE', `chart anchor ${index} on "${sheet.name}" references missing relationship "${target.relId}"`)
  }
  if (!relation.type.endsWith('/chart')) {
    fail('INVALID_OPERATION', `drawing relationship "${target.relId}" for chart ${index} is not a chart reference`)
  }
  if (!workbook.hasPart(relation.partName)) {
    fail('INVALID_PACKAGE', `chart part "${relation.partName}" is missing`)
  }
  return { ...context, ...target, chartPart: relation.partName }
}

function anchorCellRef(anchor) {
  const from = child(anchor, 'from')
  if (from === undefined) return undefined
  const colNode = child(from, 'col')
  const rowNode = child(from, 'row')
  if (colNode === undefined || rowNode === undefined) return undefined
  const col = Number(getText(colNode).trim())
  const row = Number(getText(rowNode).trim())
  if (!Number.isFinite(col) || !Number.isFinite(row)) return undefined
  return formatCellRef(row + 1, col + 1)
}

function relsBasePart(relsPath) {
  if (relsPath === '_rels/.rels') return ''
  const marker = '/_rels/'
  const index = relsPath.lastIndexOf(marker)
  if (index === -1 || !relsPath.endsWith('.rels')) return undefined
  return `${relsPath.slice(0, index)}/${relsPath.slice(index + marker.length, relsPath.length - '.rels'.length)}`
}

function isPartReferenced(workbook, partName) {
  const seen = new Set()
  const scan = record => {
    if (seen.has(record.path)) return false
    seen.add(record.path)
    for (const relation of record.map.values()) {
      if (!relation.external && relation.partName === partName) return true
    }
    return false
  }
  for (const record of workbook.relsCache.values()) {
    if (scan(record)) return true
  }
  for (const name of workbook.entries.keys()) {
    if (!name.endsWith('.rels') || seen.has(name)) continue
    const base = relsBasePart(name)
    if (base === undefined) continue
    if (scan(workbook.loadRels(base))) return true
  }
  return false
}

function deleteChart(workbook, sheet, index) {
  const found = locateChart(workbook, sheet, index)
  const anchor = anchorCellRef(found.anchor)
  removeChild(found.root, found.anchor)
  workbook.markXmlDirty(found.drawingPart, found.doc)
  workbook.removeRelationship(found.drawingPart, found.relId)
  let deletedPart = false
  if (!isPartReferenced(workbook, found.chartPart)) {
    workbook.deletePart(found.chartPart)
    workbook.removeContentType(found.chartPart)
    deletedPart = true
  }
  return {
    changed: true,
    action: 'delete',
    chartPart: found.chartPart,
    drawingPart: found.drawingPart,
    ...(anchor === undefined ? {} : { anchor }),
    deletedPart,
  }
}

function plotType(plot) {
  const tag = localName(plot.name)
  if (tag === 'barChart') return attr(child(plot, 'barDir'), 'val') === 'bar' ? 'bar' : 'column'
  if (tag === 'lineChart') return 'line'
  if (tag === 'areaChart') return 'area'
  if (tag === 'pieChart') return 'pie'
  return undefined
}

function findPrimaryValId(plotArea, plots) {
  const valIds = new Set()
  for (const axis of elementChildren(plotArea)) {
    if (localName(axis.name) !== 'valAx') continue
    const id = attr(child(axis, 'axId'), 'val')
    if (id !== undefined) valIds.add(id)
  }
  for (const plot of plots) {
    for (const ref of children(plot, 'axId')) {
      const id = attr(ref, 'val')
      if (valIds.has(id)) return id
    }
  }
  return valIds.values().next().value
}

function findPrimaryCatId(plotArea, plots) {
  const catIds = new Set()
  for (const axis of elementChildren(plotArea)) {
    if (!['catAx', 'dateAx'].includes(localName(axis.name))) continue
    const id = attr(child(axis, 'axId'), 'val')
    if (id !== undefined) catIds.add(id)
  }
  for (const plot of plots) {
    for (const ref of children(plot, 'axId')) {
      const id = attr(ref, 'val')
      if (catIds.has(id)) return id
    }
  }
  return catIds.values().next().value ?? AXIS_IDS.cat
}

function plotAxis(plot, primaryValId) {
  const ids = children(plot, 'axId').map(ref => attr(ref, 'val'))
  if (ids.length === 0) return 'primary'
  if (primaryValId !== undefined && ids.includes(primaryValId)) return 'primary'
  return 'secondary'
}

function existingValueCount(ser) {
  const val = child(ser, 'val')
  if (val === undefined) return 0
  const holder = child(val, 'numRef') ?? child(val, 'numLit') ?? child(val, 'strRef') ?? child(val, 'strLit')
  if (holder === undefined) return 0
  const cache = child(holder, 'numCache') ?? child(holder, 'numLit') ?? child(holder, 'strCache') ?? child(holder, 'strLit')
  if (cache === undefined) return 0
  const declared = Number(attr(child(cache, 'ptCount'), 'val'))
  let max = -1
  for (const point of children(cache, 'pt')) {
    const idx = Number(attr(point, 'idx'))
    if (Number.isFinite(idx) && idx > max) max = idx
  }
  const counted = max + 1
  return Number.isFinite(declared) && declared > counted ? declared : counted
}

function numRefNode(prefix, sheetName, range, points) {
  const pts = points
    .filter(point => typeof point.value === 'number' && Number.isFinite(point.value))
    .map(point => make(prefix, 'pt', { idx: String(point.index) }, [make(prefix, 'v', {}, [text(String(point.value))])]))
  return make(prefix, 'numRef', {}, [
    make(prefix, 'f', {}, [text(absoluteRange(sheetName, range))]),
    make(prefix, 'numCache', {}, [
      make(prefix, 'formatCode', {}, [text('General')]),
      make(prefix, 'ptCount', { val: String(points.length) }),
      ...pts,
    ]),
  ])
}

function strRefNode(prefix, sheetName, range, points) {
  const pts = points
    .filter(point => point.value !== null && point.value !== undefined && String(point.value) !== '')
    .map(point => make(prefix, 'pt', { idx: String(point.index) }, [make(prefix, 'v', {}, [text(String(point.value))])]))
  return make(prefix, 'strRef', {}, [
    make(prefix, 'f', {}, [text(absoluteRange(sheetName, range))]),
    make(prefix, 'strCache', {}, [
      make(prefix, 'ptCount', { val: String(points.length) }),
      ...pts,
    ]),
  ])
}

function categoryNode(prefix, categories) {
  if (categories.points.some(point => typeof point.value === 'string')) {
    return strRefNode(prefix, categories.sheetName, categories.range, categories.points)
  }
  const nums = categories.points.map(point => ({
    index: point.index,
    value: typeof point.value === 'number' ? point.value : typeof point.value === 'boolean' ? (point.value ? 1 : 0) : null,
  }))
  return numRefNode(prefix, categories.sheetName, categories.range, nums)
}

function replaceSeriesChild(ser, prefix, name, node, order) {
  const existing = child(ser, name)
  if (existing !== undefined) {
    existing.attrs = node.attrs
    existing.children = node.children
    existing.selfClosing = node.selfClosing
    existing.name = node.name
  } else {
    insertOrderedChild(ser, node, order ?? SER_ORDER)
  }
}

function setSeriesName(ser, prefix, name) {
  const tx = child(ser, 'tx')
  const v = make(prefix, 'v', {}, [text(name)])
  if (tx === undefined) {
    insertOrderedChild(ser, make(prefix, 'tx', {}, [v]), SER_ORDER)
  } else if (child(tx, 'v') !== undefined) {
    const existing = child(tx, 'v')
    existing.children = [text(name)]
    existing.selfClosing = false
  } else {
    tx.children = [v]
    tx.selfClosing = false
  }
}

function setSeriesValues(ser, prefix, sheetName, range, points) {
  const node = make(prefix, 'val', {}, [numRefNode(prefix, sheetName, range, points)])
  replaceSeriesChild(ser, prefix, 'val', node)
}

function setSeriesCategories(ser, prefix, categories) {
  const node = make(prefix, 'cat', {}, [categoryNode(prefix, categories)])
  replaceSeriesChild(ser, prefix, 'cat', node)
}

function setSeriesColor(ser, prefix, value, label) {
  const fill = solidFillNode(value, label)
  let spPr = child(ser, 'spPr')
  if (spPr === undefined) {
    spPr = make(prefix, 'spPr')
    insertOrderedChild(ser, spPr, SER_ORDER)
  }
  const fillNames = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'])
  let replaced = false
  for (let i = spPr.children.length - 1; i >= 0; i--) {
    const item = spPr.children[i]
    if (item.type !== 'element' || !fillNames.has(localName(item.name))) continue
    if (!replaced) { spPr.children[i] = fill; replaced = true }
    else spPr.children.splice(i, 1)
  }
  if (!replaced) {
    let index = spPr.children.length
    for (let i = 0; i < spPr.children.length; i++) {
      const item = spPr.children[i]
      if (item.type !== 'element') continue
      if (['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(localName(item.name))) { index = i; break }
    }
    spPr.children.splice(index, 0, fill)
  }
  spPr.selfClosing = false
}

function setSeriesDataLabels(ser, prefix, labels) {
  if (labels === null || labels === undefined) {
    for (const node of [...children(ser, 'dLbls')]) removeChild(ser, node)
    return
  }
  upsertOrdered(ser, dataLabelsElement(prefix, labels), SER_ORDER)
}

function setSeriesSmooth(ser, prefix, value) {
  const node = make(prefix, 'smooth', { val: value ? '1' : '0' })
  upsertOrdered(ser, node, SER_ORDER)
}

function setChartTitle(chartNode, prefix, title) {
  for (const node of [...children(chartNode, 'title')]) removeChild(chartNode, node)
  for (const node of [...children(chartNode, 'autoTitleDeleted')]) removeChild(chartNode, node)
  if (title === '') {
    insertOrderedChild(chartNode, make(prefix, 'autoTitleDeleted', { val: '1' }), ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst'])
    return
  }
  const titleNode = richTitleElement(prefix, title)
  const order = ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst']
  insertOrderedChild(chartNode, titleNode, order)
  insertOrderedChild(chartNode, make(prefix, 'autoTitleDeleted', { val: '0' }), order)
}

function setChartLegend(chartNode, prefix, token) {
  const existing = child(chartNode, 'legend')
  if (token === 'none') {
    if (existing !== undefined) removeChild(chartNode, existing)
    return
  }
  const order = ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst']
  if (existing === undefined) {
    insertOrderedChild(chartNode, legendElement(prefix, token), order)
    return
  }
  const pos = child(existing, 'legendPos')
  if (pos === undefined) insertOrderedChild(existing, make(prefix, 'legendPos', { val: token }), ['legendPos', 'legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'])
  else setAttr(pos, 'val', token)
}

function axisOrderFor(axis) {
  return localName(axis.name) === 'valAx' || localName(axis.name) === 'serAx' ? VAL_ORDER : CAT_ORDER
}

function updateAxes(plotArea, prefix, options) {
  const axes = elementChildren(plotArea)
  const catAxes = axes.filter(axis => localName(axis.name) === 'catAx' || localName(axis.name) === 'dateAx')
  const valAxes = axes.filter(axis => localName(axis.name) === 'valAx')
  if (options.showGridlines !== undefined) {
    if (valAxes.length === 0) fail('INVALID_OPERATION', 'chart has no value axis for showGridlines')
    for (const axis of valAxes) {
      if (options.showGridlines) {
        if (child(axis, 'majorGridlines') === undefined) upsertOrdered(axis, make(prefix, 'majorGridlines'), VAL_ORDER)
      } else {
        for (const gridlines of [...children(axis, 'majorGridlines')]) removeChild(axis, gridlines)
      }
    }
  }
  if (options.xAxisTitle !== undefined || options.xAxisNumFmt !== undefined) {
    if (catAxes.length === 0) fail('INVALID_OPERATION', 'chart has no category axis for xAxisTitle/xAxisNumFmt')
    for (const axis of catAxes) {
      if (options.xAxisTitle !== undefined) {
        if (options.xAxisTitle === '') {
          for (const node of [...children(axis, 'title')]) removeChild(axis, node)
        } else {
          upsertOrdered(axis, richTitleElement(prefix, options.xAxisTitle), axisOrderFor(axis))
        }
      }
      if (options.xAxisNumFmt !== undefined) {
        upsertOrdered(axis, make(prefix, 'numFmt', { formatCode: options.xAxisNumFmt, sourceLinked: '0' }), axisOrderFor(axis))
      }
    }
  }
  if (options.yAxisTitle !== undefined || options.yAxisNumFmt !== undefined || options.yAxisMin !== undefined || options.yAxisMax !== undefined) {
    if (valAxes.length === 0) fail('INVALID_OPERATION', 'chart has no value axis for y-axis options')
    for (const axis of valAxes) {
      if (options.yAxisTitle !== undefined) {
        if (options.yAxisTitle === '') {
          for (const node of [...children(axis, 'title')]) removeChild(axis, node)
        } else {
          upsertOrdered(axis, richTitleElement(prefix, options.yAxisTitle), VAL_ORDER)
        }
      }
      if (options.yAxisNumFmt !== undefined) {
        upsertOrdered(axis, make(prefix, 'numFmt', { formatCode: options.yAxisNumFmt, sourceLinked: '0' }), VAL_ORDER)
      }
      if (options.yAxisMin !== undefined || options.yAxisMax !== undefined) {
        let scaling = child(axis, 'scaling')
        if (scaling === undefined) {
          scaling = make(prefix, 'scaling')
          upsertOrdered(axis, scaling, VAL_ORDER)
        }
        if (options.yAxisMax !== undefined) upsertOrdered(scaling, make(prefix, 'max', { val: String(options.yAxisMax) }), SCALING_ORDER)
        if (options.yAxisMin !== undefined) upsertOrdered(scaling, make(prefix, 'min', { val: String(options.yAxisMin) }), SCALING_ORDER)
      }
    }
  }
}

function setPlotAxes(plot, prefix, axis, catId) {
  for (const ref of [...children(plot, 'axId')]) removeChild(plot, ref)
  insertOrderedChild(plot, make(prefix, 'axId', { val: catId }), plotOrderFor(plotType(plot)))
  insertOrderedChild(plot, make(prefix, 'axId', { val: axis === 'secondary' ? AXIS_IDS.secondaryVal : AXIS_IDS.val }), plotOrderFor(plotType(plot)))
}

function plotOrderFor(type) {
  if (type === 'column' || type === 'bar') return BAR_PLOT_ORDER
  if (type === 'line') return LINE_PLOT_ORDER
  if (type === 'area') return AREA_PLOT_ORDER
  return ['ser']
}

function makePlotShell(prefix, type, axis, options, catId) {
  const valId = axis === 'secondary' ? AXIS_IDS.secondaryVal : AXIS_IDS.val
  const grouping = options.grouping === undefined
    ? (type === 'column' || type === 'bar' ? 'clustered' : 'standard')
    : mapGrouping(options.grouping, type)
  const kids = []
  if (type === 'column' || type === 'bar') {
    kids.push(make(prefix, 'barDir', { val: type === 'bar' ? 'bar' : 'col' }))
    kids.push(make(prefix, 'grouping', { val: grouping }))
    kids.push(make(prefix, 'varyColors', { val: '0' }))
    if (options.gapWidth !== undefined) kids.push(make(prefix, 'gapWidth', { val: String(options.gapWidth) }))
    if (options.overlap !== undefined) kids.push(make(prefix, 'overlap', { val: String(options.overlap) }))
    kids.push(make(prefix, 'axId', { val: catId }), make(prefix, 'axId', { val: valId }))
    return make(prefix, 'barChart', {}, kids)
  }
  if (type === 'line') {
    return make(prefix, 'lineChart', {}, [
      make(prefix, 'grouping', { val: grouping }),
      make(prefix, 'varyColors', { val: '0' }),
      make(prefix, 'axId', { val: catId }),
      make(prefix, 'axId', { val: valId }),
    ])
  }
  kids.push(make(prefix, 'grouping', { val: grouping }), make(prefix, 'varyColors', { val: '0' }))
  if (options.gapWidth !== undefined) kids.push(make(prefix, 'gapWidth', { val: String(options.gapWidth) }))
  if (options.overlap !== undefined) kids.push(make(prefix, 'overlap', { val: String(options.overlap) }))
  kids.push(make(prefix, 'axId', { val: catId }), make(prefix, 'axId', { val: valId }))
  return make(prefix, 'areaChart', {}, kids)
}

function insertPlotAreaChild(plotArea, node) {
  let index = plotArea.children.length
  for (let i = 0; i < plotArea.children.length; i++) {
    const item = plotArea.children[i]
    if (item.type !== 'element') continue
    if (['dTable', 'spPr', 'extLst'].includes(localName(item.name))) { index = i; break }
  }
  plotArea.children.splice(index, 0, node)
  plotArea.selfClosing = false
}

function ensureSecondaryAxis(plotArea, prefix, groups, options, catId) {
  if (!groups.some(group => group.axis === 'secondary')) return
  const axes = elementChildren(plotArea)
  const hasCategory = axes.some(axis => localName(axis.name) === 'catAx' || localName(axis.name) === 'dateAx')
  if (!hasCategory) {
    insertPlotAreaChild(plotArea, catAxisNode(prefix, options, catId, AXIS_IDS.secondaryVal))
  }
  const exists = axes.some(axis => localName(axis.name) === 'valAx' && attr(child(axis, 'axId'), 'val') === AXIS_IDS.secondaryVal)
  if (!exists) {
    insertPlotAreaChild(plotArea, valAxisNode(prefix, { ...options, showGridlines: false, yAxisTitle: undefined }, true, catId))
  }
}

function pruneUnreferencedValAxes(plotArea) {
  const valAxes = elementChildren(plotArea).filter(axis => localName(axis.name) === 'valAx')
  if (valAxes.length === 0) return
  const referenced = new Set()
  for (const plot of elementChildren(plotArea)) {
    if (!PLOT_NAMES.has(localName(plot.name))) continue
    for (const ref of children(plot, 'axId')) {
      const id = attr(ref, 'val')
      if (id !== undefined) referenced.add(id)
    }
  }
  for (const axis of valAxes) {
    const id = attr(child(axis, 'axId'), 'val')
    if (id !== undefined && !referenced.has(id)) removeChild(plotArea, axis)
  }
}

function rebuildPlots(plotArea, prefix, records, options, catId) {
  const oldPlots = elementChildren(plotArea).filter(node => PLOT_NAMES.has(localName(node.name)))
  if (oldPlots.length === 0) fail('INVALID_OPERATION', 'chart has no supported plot to regroup series into')
  if (oldPlots.some(plot => localName(plot.name) === 'pieChart')) {
    fail('INVALID_OPERATION', 'pie charts cannot be converted into combo or secondary-axis charts')
  }
  const primaryValId = findPrimaryValId(plotArea, oldPlots)
  const oldInfo = oldPlots.map(plot => ({
    plot,
    type: plotType(plot),
    axis: plotAxis(plot, primaryValId),
  }))
  const firstIndex = plotArea.children.indexOf(oldPlots[0])
  const groups = []
  const byKey = new Map()
  for (const record of records) {
    const key = `${record.type}|${record.axis}`
    if (!byKey.has(key)) {
      const group = { type: record.type, axis: record.axis, sers: [], plot: undefined }
      byKey.set(key, group)
      groups.push(group)
    }
    byKey.get(key).sers.push(record.ser)
  }
  const used = new Set()
  for (const group of groups) {
    const match = oldInfo.find(info => !used.has(info.plot) && info.type === group.type && info.axis === group.axis)
    if (match !== undefined) {
      used.add(match.plot)
      group.plot = match.plot
    }
  }
  for (const info of oldInfo) {
    for (const ser of [...children(info.plot, 'ser')]) removeChild(info.plot, ser)
  }
  for (const group of groups) {
    if (group.plot === undefined) group.plot = makePlotShell(prefix, group.type, group.axis, options, catId)
    setPlotAxes(group.plot, prefix, group.axis, catId)
    if (group.type === 'column' || group.type === 'bar') {
      const dir = child(group.plot, 'barDir')
      const expected = group.type === 'bar' ? 'bar' : 'col'
      if (dir === undefined) upsertOrdered(group.plot, make(prefix, 'barDir', { val: expected }), BAR_PLOT_ORDER)
      else setAttr(dir, 'val', expected)
    }
    for (const ser of group.sers) insertOrderedChild(group.plot, ser, plotOrderFor(group.type))
  }
  for (const info of oldInfo) removeChild(plotArea, info.plot)
  let insertAt = Math.min(firstIndex, plotArea.children.length)
  for (const group of groups) {
    plotArea.children.splice(insertAt++, 0, group.plot)
  }
  plotArea.selfClosing = false
  ensureSecondaryAxis(plotArea, prefix, groups, options, catId)
  pruneUnreferencedValAxes(plotArea)
}

function updateChart(workbook, sheet, operation, chartIndex, options) {
  const found = locateChart(workbook, sheet, chartIndex)
  const chartDoc = workbook.xmlDirty.get(found.chartPart) ?? workbook.parsePart(found.chartPart)
  const root = firstElementNode(chartDoc)
  if (root === undefined || localName(root.name) !== 'chartSpace') {
    fail('INVALID_PACKAGE', `chart part "${found.chartPart}" has no chartSpace root element`)
  }
  const chartNode = child(root, 'chart')
  const plotArea = child(chartNode, 'plotArea')
  if (chartNode === undefined || plotArea === undefined) {
    fail('INVALID_PACKAGE', `chart part "${found.chartPart}" has no chart/plotArea`)
  }
  const prefix = prefixOf(root)
  const anchor = anchorCellRef(found.anchor)

  if (options.title !== undefined) setChartTitle(chartNode, prefix, options.title)
  if (options.legend !== undefined) setChartLegend(chartNode, prefix, options.legend)

  const plots = elementChildren(plotArea).filter(node => PLOT_NAMES.has(localName(node.name)))
  const unsupportedPlots = elementChildren(plotArea).filter(node => /Chart$/u.test(localName(node.name)) && !PLOT_NAMES.has(localName(node.name)))
  const axesRequested = ['showGridlines', 'xAxisTitle', 'yAxisTitle', 'yAxisMin', 'yAxisMax', 'yAxisNumFmt', 'xAxisNumFmt']
    .some(key => options[key] !== undefined)
  const plotRequested = operation.series !== undefined || options.grouping !== undefined
    || options.gapWidth !== undefined || options.overlap !== undefined
    || options.dataLabels !== undefined || options.smooth !== undefined
  if (unsupportedPlots.length > 0 && plotRequested) {
    fail('INVALID_OPERATION', `chart ${chartIndex} uses unsupported plot type "${localName(unsupportedPlots[0].name)}"; only title, legend and axis updates are supported for it`)
  }
  if (axesRequested) updateAxes(plotArea, prefix, options)
  if (options.title === undefined && options.legend === undefined && !axesRequested && !plotRequested) {
    // Nothing requested: keep the package untouched while still reporting a no-op success.
    return {
      changed: true,
      action: 'update',
      chartPart: found.chartPart,
      drawingPart: found.drawingPart,
      ...(anchor === undefined ? {} : { anchor }),
      chart: chartIndex,
    }
  }

  const primaryValId = findPrimaryValId(plotArea, plots)
  const catId = findPrimaryCatId(plotArea, plots)
  const seriesInfo = []
  for (const plot of plots) {
    for (const ser of children(plot, 'ser')) {
      seriesInfo.push({ ser, plot, oldType: plotType(plot), oldAxis: plotAxis(plot, primaryValId) })
    }
  }

  let updates = []
  if (operation.series !== undefined) {
    if (!Array.isArray(operation.series) || operation.series.length === 0) {
      fail('INVALID_OPERATION', 'chart update series must be a non-empty array')
    }
    if (operation.series.length > MAX_CHART_SERIES) {
      fail('INVALID_OPERATION', `chart supports at most ${MAX_CHART_SERIES} series`)
    }
    if (operation.series.length > seriesInfo.length) {
      fail('INVALID_OPERATION', `chart ${chartIndex} has ${seriesInfo.length} series but update supplied ${operation.series.length}`)
    }
    updates = operation.series.map((entry, index) => {
      if (entry === null || typeof entry !== 'object' || Array.isArray(entry)) {
        fail('INVALID_OPERATION', `chart series ${index + 1} update must be an object`)
      }
      const update = { raw: entry }
      if (entry.name !== undefined) {
        if (typeof entry.name !== 'string') fail('INVALID_OPERATION', `chart series ${index + 1} name must be a string`)
        update.name = entry.name
      }
      if (entry.color !== undefined) {
        resolveColor(entry.color, `chart series ${index + 1} color`)
        update.color = entry.color
      }
      if (entry.dataLabels !== undefined) {
        update.dataLabels = normalizeDataLabels(entry.dataLabels, `chart series ${index + 1} dataLabels`)
      }
      if (entry.smooth !== undefined) {
        requireBoolean(entry.smooth, `chart series ${index + 1} smooth`)
        update.smooth = entry.smooth
      }
      if (entry.type !== undefined) {
        if (!SERIES_TYPES.has(entry.type)) {
          fail('INVALID_OPERATION', `chart series ${index + 1} type must be one of column, bar, line or area`)
        }
        update.type = entry.type
      }
      if (entry.axis !== undefined) {
        if (entry.axis !== 'primary' && entry.axis !== 'secondary') {
          fail('INVALID_OPERATION', `chart series ${index + 1} axis must be primary or secondary`)
        }
        update.axis = entry.axis
      }
      return update
    })
    for (let i = 0; i < updates.length; i++) {
      if ((updates[i].type !== undefined || updates[i].axis !== undefined) && seriesInfo[i].oldType === 'pie') {
        fail('INVALID_OPERATION', 'pie charts cannot be converted into combo or secondary-axis charts')
      }
    }
  }

  let sharedCategories
  if (operation.categories !== undefined) {
    const resolved = resolveRange(workbook, sheet, operation.categories, 'categories')
    const scan = pointsOfRange(workbook, resolved.sheet, resolved.range)
    sharedCategories = { ...scan, sheetName: resolved.sheet.name, range: resolved.range }
  }

  const desired = seriesInfo.map(info => ({ type: info.oldType, axis: info.oldAxis }))
  for (let i = 0; i < seriesInfo.length; i++) {
    const info = seriesInfo[i]
    const update = updates[i]
    const raw = update?.raw
    let valueCount = existingValueCount(info.ser)
    let newValues
    if (raw?.values !== undefined) {
      const values = resolveRange(workbook, sheet, raw.values, `series ${i + 1} values`)
      const points = pointsOfRange(workbook, values.sheet, values.range)
      if (points.rows !== 1 && points.columns !== 1) {
        fail('INVALID_OPERATION', `chart series ${i + 1} values range ${formatRange(values.range.r1, values.range.c1, values.range.r2, values.range.c2)} must be a single row or a single column`)
      }
      newValues = { values, points }
      valueCount = points.count
    }
    let categories
    if (raw?.categories !== undefined) {
      const resolved = resolveRange(workbook, sheet, raw.categories, `series ${i + 1} categories`)
      const scan = pointsOfRange(workbook, resolved.sheet, resolved.range)
      categories = { ...scan, sheetName: resolved.sheet.name, range: resolved.range }
    } else if (sharedCategories !== undefined) {
      categories = sharedCategories
    }
    if (categories !== undefined) {
      if (categories.count !== valueCount) {
        fail('INVALID_OPERATION', `chart series ${i + 1} has ${valueCount} value cell(s) but ${categories.count} categor${categories.count === 1 ? 'y' : 'ies'}; they must be the same length`)
      }
      setSeriesCategories(info.ser, prefix, categories)
    }
    if (newValues !== undefined) {
      setSeriesValues(info.ser, prefix, newValues.values.sheet.name, newValues.values.range, newValues.points.points)
    }
    if (update === undefined) continue
    if (update.name !== undefined) setSeriesName(info.ser, prefix, update.name === '' ? `Series ${i + 1}` : update.name)
    if (update.color !== undefined) setSeriesColor(info.ser, prefix, update.color, `chart series ${i + 1} color`)
    if (update.type !== undefined) desired[i].type = update.type
    if (update.axis !== undefined) desired[i].axis = update.axis
    if (update.smooth !== undefined && desired[i].type !== 'line') {
      fail('INVALID_OPERATION', `chart series ${i + 1} smooth applies only to line series`)
    }
  }

  const needsRegroup = desired.some((target, index) =>
    target.type !== seriesInfo[index].oldType || target.axis !== seriesInfo[index].oldAxis)
  if (needsRegroup) {
    if (seriesInfo.length === 0) fail('INVALID_OPERATION', 'chart has no supported series to update')
    if (desired.some(target => target.type === 'pie')) {
      fail('INVALID_OPERATION', 'pie charts cannot be combined with other series types')
    }
    rebuildPlots(plotArea, prefix, seriesInfo.map((info, index) => ({
      ser: info.ser,
      type: desired[index].type,
      axis: desired[index].axis,
    })), { ...options, title: undefined }, catId)
  }

  const finalPlots = elementChildren(plotArea).filter(node => PLOT_NAMES.has(localName(node.name)))
  if (plots.length === 0 && plotRequested) {
    fail('INVALID_OPERATION', `chart ${chartIndex} has no supported column, bar, line, area or pie plot`)
  }
  if (options.grouping !== undefined) {
    if (finalPlots.length === 0) fail('INVALID_OPERATION', 'chart has no plot that supports grouping')
    for (const plot of finalPlots) {
      const type = plotType(plot)
      if (type === 'pie') fail('INVALID_OPERATION', 'chart grouping applies only to column, bar, line and area charts, not pie')
      const value = mapGrouping(options.grouping, type)
      const existing = child(plot, 'grouping')
      if (existing !== undefined) setAttr(existing, 'val', value)
      else upsertOrdered(plot, make(prefix, 'grouping', { val: value }), plotOrderFor(type))
    }
  }
  if (options.gapWidth !== undefined || options.overlap !== undefined) {
    let applied = false
    for (const plot of finalPlots) {
      const tag = localName(plot.name)
      if (tag !== 'barChart' && tag !== 'areaChart') continue
      const order = tag === 'barChart' ? BAR_PLOT_ORDER : AREA_PLOT_ORDER
      if (options.gapWidth !== undefined) upsertOrdered(plot, make(prefix, 'gapWidth', { val: String(options.gapWidth) }), order)
      if (options.overlap !== undefined) upsertOrdered(plot, make(prefix, 'overlap', { val: String(options.overlap) }), order)
      applied = true
    }
    if (!applied) fail('INVALID_OPERATION', 'chart gapWidth/overlap apply only to column, bar and area charts')
  }

  const finalSeries = []
  for (const plot of finalPlots) {
    for (const ser of children(plot, 'ser')) finalSeries.push({ ser, type: plotType(plot) })
  }
  const finalBySer = new Map(finalSeries.map(entry => [entry.ser, entry]))

  if (options.dataLabels !== undefined) {
    for (const entry of finalSeries) setSeriesDataLabels(entry.ser, prefix, options.dataLabels)
  }
  for (let i = 0; i < updates.length; i++) {
    if (updates[i].dataLabels !== undefined) {
      setSeriesDataLabels(seriesInfo[i].ser, prefix, updates[i].dataLabels)
    }
  }
  if (options.smooth !== undefined) {
    let applied = false
    for (const entry of finalSeries) {
      if (entry.type !== 'line') continue
      setSeriesSmooth(entry.ser, prefix, options.smooth)
      applied = true
    }
    if (!applied) fail('INVALID_OPERATION', 'chart smooth applies only to line series')
  }
  for (let i = 0; i < updates.length; i++) {
    if (updates[i].smooth === undefined) continue
    const finalEntry = finalBySer.get(seriesInfo[i].ser)
    if (finalEntry === undefined || finalEntry.type !== 'line') {
      fail('INVALID_OPERATION', `chart series ${i + 1} smooth applies only to line series`)
    }
    setSeriesSmooth(seriesInfo[i].ser, prefix, updates[i].smooth)
  }

  workbook.markXmlDirty(found.chartPart, chartDoc)
  return {
    changed: true,
    action: 'update',
    chartPart: found.chartPart,
    drawingPart: found.drawingPart,
    ...(anchor === undefined ? {} : { anchor }),
    chart: chartIndex,
  }
}

function anchorClassNameFor(sheet, range) {
  if (range.anchor !== undefined) return parseCellRef(range.anchor)
  const column = Math.min(range.used.c2 + 2, 16_384)
  return { row: Math.max(1, range.used.r1), col: column }
}

/**
 * Apply one `chart` operation. Returns diagnostic info used by tests and the
 * tool layer.
 * @param {any} workbook
 * @param {any} sheet target worksheet (where the chart floats)
 * @param {any} root worksheet root element
 * @param {any} operation
 */
export function applyChart(workbook, sheet, root, operation) {
  if (operation === null || typeof operation !== 'object' || Array.isArray(operation)) {
    fail('INVALID_OPERATION', 'chart operation must be an object')
  }
  const action = operation.action ?? 'add'
  if (action !== 'add' && action !== 'update' && action !== 'delete') {
    fail('INVALID_OPERATION', `chart action must be add, update or delete, got ${JSON.stringify(action)}`)
  }
  if (action !== 'add') {
    const chartIndex = operation.chart ?? 1
    if (!Number.isInteger(chartIndex) || chartIndex < 1) {
      fail('INVALID_OPERATION', 'chart must be a 1-based positive integer chart index')
    }
    if (operation.width !== undefined || operation.height !== undefined) {
      fail('INVALID_OPERATION', 'chart width/height can only be set when adding a chart')
    }
    if (operation.title !== undefined && typeof operation.title !== 'string') {
      fail('INVALID_OPERATION', 'chart title must be a string')
    }
    if (action === 'delete') return deleteChart(workbook, sheet, chartIndex)
    const options = normalizeChartOptions(operation)
    return updateChart(workbook, sheet, operation, chartIndex, options)
  }

  const chartType = operation.chartType
  if (!CHART_TYPES.has(chartType)) {
    fail('INVALID_OPERATION', `chart chartType must be one of column, bar, line, area or pie, got ${JSON.stringify(chartType)}`)
  }
  if (!Array.isArray(operation.series) || operation.series.length === 0) {
    fail('INVALID_OPERATION', 'chart needs series, an array such as [{"name":"Sales","values":"B2:B10"}]')
  }
  if (operation.series.length > MAX_CHART_SERIES) {
    fail('INVALID_OPERATION', `chart supports at most ${MAX_CHART_SERIES} series`)
  }
  if (chartType === 'pie' && operation.series.length !== 1) {
    fail('INVALID_OPERATION', 'a pie chart takes exactly one series; use column/bar/line for multiple series')
  }
  let width = 640
  let height = 360
  if (operation.width !== undefined) {
    if (!Number.isInteger(operation.width) || operation.width < 50 || operation.width > 4000) {
      fail('INVALID_OPERATION', 'chart width must be an integer number of pixels from 50 to 4000')
    }
    width = operation.width
  }
  if (operation.height !== undefined) {
    if (!Number.isInteger(operation.height) || operation.height < 50 || operation.height > 4000) {
      fail('INVALID_OPERATION', 'chart height must be an integer number of pixels from 50 to 4000')
    }
    height = operation.height
  }
  if (operation.title !== undefined && typeof operation.title !== 'string') {
    fail('INVALID_OPERATION', 'chart title must be a string')
  }
  const options = normalizeChartOptions(operation)

  const sharedCategories = operation.categories === undefined
    ? undefined
    : resolveRange(workbook, sheet, operation.categories, 'categories')
  let sharedCategoryPoints
  if (sharedCategories !== undefined) {
    const scan = pointsOfRange(workbook, sharedCategories.sheet, sharedCategories.range)
    sharedCategoryPoints = { ...scan, sheetName: sharedCategories.sheet.name, range: sharedCategories.range }
  }

  const records = []
  for (const [index, entry] of operation.series.entries()) {
    if (entry === null || typeof entry !== 'object' || Array.isArray(entry)) {
      fail('INVALID_OPERATION', `chart series ${index + 1} must be an object with values (and optional name/categories)`)
    }
    const values = resolveRange(workbook, sheet, entry.values, `series ${index + 1} values`)
    const valuePoints = pointsOfRange(workbook, values.sheet, values.range)
    if (valuePoints.rows !== 1 && valuePoints.columns !== 1) {
      fail('INVALID_OPERATION', `chart series ${index + 1} values range ${formatRange(values.range.r1, values.range.c1, values.range.r2, values.range.c2)} must be a single row or a single column`)
    }
    let categories
    let categoriesXml
    if (entry.categories !== undefined || sharedCategories !== undefined) {
      if (entry.categories !== undefined) {
        const resolved = resolveRange(workbook, sheet, entry.categories, `series ${index + 1} categories`)
        const scan = pointsOfRange(workbook, resolved.sheet, resolved.range)
        categories = { ...scan, sheetName: resolved.sheet.name, range: resolved.range }
      } else {
        categories = sharedCategoryPoints
      }
      if (categories.count !== valuePoints.count) {
        fail('INVALID_OPERATION', `chart series ${index + 1} has ${valuePoints.count} value cell(s) but ${categories.count} categor${categories.count === 1 ? 'y' : 'ies'}; they must be the same length`)
      }
      categoriesXml = categoryXml(categories)
    }
    if (entry.name !== undefined && typeof entry.name !== 'string') {
      fail('INVALID_OPERATION', `chart series ${index + 1} name must be a string`)
    }
    const name = entry.name === undefined || entry.name === '' ? `Series ${index + 1}` : entry.name
    let type = chartType
    if (chartType === 'pie') {
      if (entry.type !== undefined) {
        fail('INVALID_OPERATION', 'pie charts do not support series type; use a separate chart for combo charts')
      }
    } else if (entry.type !== undefined) {
      if (!SERIES_TYPES.has(entry.type)) {
        fail('INVALID_OPERATION', `chart series ${index + 1} type must be one of column, bar, line or area`)
      }
      type = entry.type
    }
    let axis = 'primary'
    if (entry.axis !== undefined) {
      if (entry.axis !== 'primary' && entry.axis !== 'secondary') {
        fail('INVALID_OPERATION', `chart series ${index + 1} axis must be primary or secondary`)
      }
      if (chartType === 'pie' && entry.axis === 'secondary') {
        fail('INVALID_OPERATION', 'pie charts do not support a secondary axis')
      }
      axis = entry.axis
    }
    let fillXml
    if (entry.color !== undefined) {
      fillXml = serializeXml(solidFillNode(entry.color, `chart series ${index + 1} color`))
    }
    let dataLabels
    if (entry.dataLabels !== undefined) {
      dataLabels = normalizeDataLabels(entry.dataLabels, `chart series ${index + 1} dataLabels`)
    } else {
      dataLabels = options.dataLabels
    }
    let smooth
    if (entry.smooth !== undefined) {
      requireBoolean(entry.smooth, `chart series ${index + 1} smooth`)
      if (type !== 'line') fail('INVALID_OPERATION', `chart series ${index + 1} smooth applies only to line series`)
      smooth = entry.smooth
    } else if (type === 'line' && options.smooth !== undefined) {
      smooth = options.smooth
    }
    records.push({
      index,
      type,
      axis,
      name,
      valXml: numRefXml(values.sheet.name, values.range, valuePoints.points),
      categoriesXml,
      fillXml,
      dataLabels,
      smooth,
    })
  }
  if (records.some(record => record.type === 'pie') && records.some(record => record.type !== 'pie')) {
    fail('INVALID_OPERATION', 'pie charts cannot be combined with other chart types')
  }
  validateAxisOptionsCompatible(options, records, 'chart')
  const chartXml = buildChartXml(records, options)

  const chartPart = nextNumberedPart(workbook, 'xl/charts/chart', '.xml')
  workbook.addRawPart(chartPart, Buffer.from(chartXml, 'utf8'))
  workbook.setContentType(chartPart, CT_CHART)

  // Find or create the worksheet drawing part.
  const drawingRelation = workbook.relationshipPart(sheet.partName, relation => relation.type.endsWith('/drawing'))
  let drawingPart
  let drawingRoot
  let drawingDoc
  let isNewDrawing = false
  if (drawingRelation !== undefined && workbook.hasPart(drawingRelation.partName)) {
    drawingPart = drawingRelation.partName
    // A previous chart operation in the same transaction may already have an
    // updated document waiting to be serialized; never re-parse the stale
    // package bytes in that case or earlier anchors would be dropped.
    drawingDoc = workbook.xmlDirty.get(drawingPart) ?? workbook.parsePart(drawingPart)
    drawingRoot = drawingDoc.children.find(node => node.type === 'element' && localName(node.name) === 'wsDr')
    if (drawingRoot === undefined) fail('INVALID_PACKAGE', `drawing part "${drawingPart}" has no wsDr root element`)
    if (child(root, 'drawing') === undefined) {
      if (attr(root, 'xmlns:r') === undefined) setAttr(root, 'xmlns:r', workbook.rNs)
      insertWorksheetElement(root, el('drawing', { 'r:id': drawingRelation.id }))
    }
  } else {
    if (drawingRelation !== undefined) {
      fail('INVALID_PACKAGE', `worksheet "${sheet.name}" references missing drawing part "${drawingRelation.partName}"`)
    }
    isNewDrawing = true
    drawingPart = nextNumberedPart(workbook, 'xl/drawings/drawing', '.xml')
    drawingRoot = el('xdr:wsDr', { 'xmlns:xdr': NS_XDR, 'xmlns:a': NS_A, 'xmlns:r': workbook.rNs })
    drawingDoc = { type: 'doc', children: [drawingRoot] }
    const relationId = workbook.nextRelationshipId(sheet.partName)
    workbook.addRelationship(sheet.partName, relationId, `${workbook.rNs}/drawing`, posix.relative(posix.dirname(sheet.partName), drawingPart))
    workbook.setContentType(drawingPart, CT_DRAWING)
    if (attr(root, 'xmlns:r') === undefined) setAttr(root, 'xmlns:r', workbook.rNs)
    if (child(root, 'drawing') === undefined) insertWorksheetElement(root, el('drawing', { 'r:id': relationId }))
  }
  for (const [name, value] of [['xmlns:xdr', NS_XDR], ['xmlns:a', NS_A], ['xmlns:r', workbook.rNs]]) {
    if (attr(drawingRoot, name) === undefined) setAttr(drawingRoot, name, value)
  }

  const chartRelationId = workbook.nextRelationshipId(drawingPart)
  workbook.addRelationship(drawingPart, chartRelationId, `${workbook.rNs}/chart`, posix.relative(posix.dirname(drawingPart), chartPart))
  const shapeId = nextShapeId(drawingRoot)
  const chartNumber = /chart(\d+)\.xml$/u.exec(chartPart)?.[1] ?? String(shapeId)
  const used = usedRange(workbook.sheetText(sheet))
  const anchorCell = anchorClassNameFor(sheet, { anchor: operation.anchor, used })
  const from = el('xdr:from', {}, [
    el('xdr:col', {}, [text(String(anchorCell.col - 1))]),
    el('xdr:colOff', {}, [text('0')]),
    el('xdr:row', {}, [text(String(anchorCell.row - 1))]),
    el('xdr:rowOff', {}, [text('0')]),
  ])
  const ext = el('xdr:ext', { cx: String(width * 9525), cy: String(height * 9525) })
  const chartReference = el('c:chart', {
    'xmlns:c': NS_C,
    'xmlns:r': workbook.rNs,
    'r:id': chartRelationId,
  })
  const graphicFrame = el('xdr:graphicFrame', { macro: '' }, [
    el('xdr:nvGraphicFramePr', {}, [
      el('xdr:cNvPr', { id: String(shapeId), name: `Chart ${chartNumber}` }),
      el('xdr:cNvGraphicFramePr'),
    ]),
    el('xdr:xfrm', {}, [
      el('a:off', { x: '0', y: '0' }),
      el('a:ext', { cx: '0', cy: '0' }),
    ]),
    el('a:graphic', {}, [
      el('a:graphicData', { uri: NS_C }, [chartReference]),
    ]),
  ])
  const anchor = el('xdr:oneCellAnchor', {}, [from, ext, graphicFrame, el('xdr:clientData')])
  drawingRoot.children.push(anchor)
  drawingRoot.selfClosing = false
  if (isNewDrawing) {
    workbook.addXmlPart(drawingPart, drawingDoc)
    workbook.setContentType(drawingPart, CT_DRAWING)
  } else {
    workbook.setContentType(drawingPart, CT_DRAWING)
    workbook.markXmlDirty(drawingPart, drawingDoc)
  }
  return { changed: true, chartPart, drawingPart, anchor: formatCellRef(anchorCell.row, anchorCell.col) }
}

/* ------------------------------------------------------------------ */
/* sparklines                                                          */
/* ------------------------------------------------------------------ */

function removeSparklineAt(groupsRoot, targetRef) {
  let removed = false
  const visit = node => {
    if (node === undefined || !Array.isArray(node.children)) return
    for (const item of [...node.children]) {
      if (item.type !== 'element') continue
      const tag = localName(item.name)
      if (tag === 'sparkline') {
        const sqref = child(item, 'sqref')
        if (sqref !== undefined && getText(sqref).trim() === targetRef) {
          removeChild(node, item)
          removed = true
        }
        continue
      }
      visit(item)
    }
  }
  visit(groupsRoot)
  // Drop sparkline containers and groups left empty underneath.
  const prune = node => {
    if (node === undefined || !Array.isArray(node.children)) return false
    for (const item of [...node.children]) {
      if (item.type !== 'element') continue
      if (prune(item)) removeChild(node, item)
    }
    const tag = localName(node.name)
    if (tag === 'sparklines') return children(node, 'sparkline').length === 0
    if (tag === 'sparklineGroup') return children(node, 'sparklines').length === 0
    return false
  }
  prune(groupsRoot)
  return removed
}

function colorOrDefault(value, fallback) {
  if (value === undefined || value === null || value === '') return fallback
  try {
    return normalizeColor(String(value))
  } catch {
    fail('INVALID_OPERATION', `sparkline color "${value}" is not a valid color (#RRGGBB or named color)`)
  }
}

function sparklineGroupXml(prefix, operation, targetRef, formula) {
  const type = operation.type ?? 'line'
  const p = prefix
  const attrs = [
    `type="${type}"`,
    'displayEmptyCellsAs="gap"',
    `minAxisType="individual"`,
    `maxAxisType="individual"`,
    ...(operation.displayXAxis !== undefined ? [`displayXAxis="${operation.displayXAxis ? '1' : '0'}"`] : []),
    ...(operation.displayHidden !== undefined ? [`displayHidden="${operation.displayHidden ? '1' : '0'}"`] : []),
    ...(operation.markers !== undefined ? [`markers="${operation.markers ? '1' : '0'}"`] : []),
    ...(operation.highPoint !== undefined ? [`high="${operation.highPoint ? '1' : '0'}"`] : []),
    ...(operation.lowPoint !== undefined ? [`low="${operation.lowPoint ? '1' : '0'}"`] : []),
    ...(operation.negative !== undefined ? [`negative="${operation.negative ? '1' : '0'}"`] : []),
    ...(operation.firstPoint !== undefined ? [`first="${operation.firstPoint ? '1' : '0'}"`] : []),
    ...(operation.lastPoint !== undefined ? [`last="${operation.lastPoint ? '1' : '0'}"`] : []),
  ].filter(Boolean).join(' ')
  const colors = [
    ['colorSeries', colorOrDefault(operation.seriesColor, 'FF376092')],
    ['colorNegative', colorOrDefault(operation.negativeColor, 'FFD00000')],
    ['colorAxis', colorOrDefault(operation.axisColor, 'FF000000')],
    ['colorMarkers', colorOrDefault(operation.markersColor, 'FFD00000')],
    ['colorFirst', colorOrDefault(operation.firstColor, 'FFD00000')],
    ['colorLast', colorOrDefault(operation.lastColor, 'FFD00000')],
    ['colorHigh', colorOrDefault(operation.highColor, 'FFD00000')],
    ['colorLow', colorOrDefault(operation.lowColor, 'FFD00000')],
  ].map(([tag, rgb]) => `<${p}:${tag} rgb="${rgb}"/>`).join('')
  return `<${p}:sparklineGroup ${attrs}>${colors}<${p}:sparklines><${p}:sparkline><xm:f>${escapeText(formula)}</xm:f><xm:sqref>${escapeText(targetRef)}</xm:sqref></${p}:sparkline></${p}:sparklines></${p}:sparklineGroup>`
}

/**
 * Apply one `sparkline` operation. The target sheet is the sheet holding the
 * sparkline cell; `dataRange` may point at the same sheet or another sheet.
 * @param {any} workbook
 * @param {any} sheet
 * @param {any} root
 * @param {any} operation
 */
export function applySparkline(workbook, sheet, root, operation) {
  if (typeof operation.cell !== 'string' || operation.cell.trim() === '') {
    fail('INVALID_OPERATION', 'sparkline needs cell (the single target cell such as B2)')
  }
  let target
  try {
    target = parseCellRef(operation.cell)
  } catch (error) {
    fail('INVALID_OPERATION', `sparkline cell "${operation.cell}" is invalid: ${error instanceof Error ? error.message : String(error)}`)
  }
  const targetRef = formatCellRef(target.row, target.col)
  const type = operation.type ?? 'line'
  if (!SPARKLINE_TYPES.has(type)) {
    fail('INVALID_OPERATION', 'sparkline type must be line, column or winLoss')
  }
  if (typeof operation.dataRange !== 'string' || operation.dataRange.trim() === '') {
    fail('INVALID_OPERATION', 'sparkline needs dataRange (a single-row or single-column range such as "A2:A10")')
  }
  let parsed
  try {
    parsed = parseRange(operation.dataRange)
  } catch (error) {
    fail('INVALID_OPERATION', `sparkline dataRange is not a valid A1 range: ${error instanceof Error ? error.message : String(error)}`)
  }
  const dataSheet = parsed.sheet === undefined ? sheet : workbook.findSheet(parsed.sheet)
  if (dataSheet.kind !== 'worksheet') fail('SHEET_NOT_WORKSHEET', `sparkline dataRange refers to "${dataSheet.name}", which is a ${dataSheet.kind}`)
  if (!(parsed.r1 === parsed.r2 || parsed.c1 === parsed.c2)) {
    fail('INVALID_OPERATION', 'sparkline dataRange must be a single row or a single column')
  }
  if ((parsed.r2 - parsed.r1 + 1) * (parsed.c2 - parsed.c1 + 1) > 10_000) {
    fail('INVALID_OPERATION', 'sparkline dataRange may cover at most 10000 cells')
  }
  const formula = absoluteRange(dataSheet.name, { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 })

  let extList = child(root, 'extLst')
  if (extList === undefined) {
    extList = el('extLst')
    insertWorksheetElement(root, extList)
  }
  let ext
  for (const candidate of children(extList, 'ext')) {
    if (attr(candidate, 'uri') === SPARKLINE_EXT_URI) { ext = candidate; break }
  }
  if (ext === undefined) {
    ext = el('ext', { uri: SPARKLINE_EXT_URI })
    extList.children.push(ext)
    extList.selfClosing = false
  }
  let groups = deepChild(ext, 'sparklineGroups')
  let prefix = 'x14'
  if (groups === undefined) {
    groups = el('x14:sparklineGroups', { 'xmlns:x14': NS_X14, 'xmlns:xm': NS_XM })
    ext.children.push(groups)
    ext.selfClosing = false
  } else {
    const colon = groups.name.indexOf(':')
    if (colon > 0) prefix = groups.name.slice(0, colon)
  }
  removeSparklineAt(groups, targetRef)
  const groupXml = sparklineGroupXml(prefix, { ...operation, type }, targetRef, formula)
  // Parse the generated group and append it to the DOM; this keeps namespace
  // prefixes intact and validates the generated markup.
  const parsedGroup = parseXml(`<root xmlns:x14="${NS_X14}" xmlns:xm="${NS_XM}">${groupXml}</root>`)
  const groupRoot = parsedGroup.children.find(node => node.type === 'element')
  const groupElement = groupRoot?.children.find(node => node.type === 'element')
  if (groupElement === undefined) fail('INVALID_PACKAGE', 'failed to build sparkline group XML')
  groups.children.push(groupElement)
  groups.selfClosing = false
  ext.selfClosing = false
  extList.selfClosing = false
  return { changed: true, target: targetRef }
}
