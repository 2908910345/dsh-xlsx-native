/**
 * Native chart and sparkline creation.
 *
 * `applyChart` writes a DrawingML chart part plus a one-cell anchor in the
 * worksheet's drawing. `applySparkline` writes an `x14` sparkline group into the
 * worksheet extension list. Both operations are additive: existing drawings,
 * chart parts and unrelated worksheet extensions are left alone.
 *
 * Supported chart families are column, bar, line, area and pie. Scatter, 3D,
 * combo and secondary-axis charts are out of scope for this module.
 */

import { posix } from 'node:path'
import { fail } from './errors.js'
import { escapeText, attr, child, children, deepChild, el, getText, localName, parseXml, removeChild, setAttr, text } from './xml.js'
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
const SPARKLINE_TYPES = new Set(['line', 'column', 'winLoss'])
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

function chartTitleXml(title) {
  if (title === undefined || title === null || title === '') return '<c:autoTitleDeleted val="1"/>'
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${escapeText(String(title))}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
}

function seriesXml(index, series, categoriesXml) {
  const tx = `<c:tx><c:v>${escapeText(series.name)}</c:v></c:tx>`
  const cat = categoriesXml === undefined ? '' : `<c:cat>${categoriesXml}</c:cat>`
  return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${tx}${cat}<c:val>${series.valXml}</c:val></c:ser>`
}

const CAT_AXIS = '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
const VAL_AXIS = '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorGridlines/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'

function buildChartXml(chartType, title, seriesList) {
  const series = seriesList.map((item, index) => seriesXml(index, item, item.categoriesXml)).join('')
  let plot
  if (chartType === 'pie') {
    plot = `<c:pieChart><c:varyColors val="1"/>${series}</c:pieChart>`
  } else if (chartType === 'column' || chartType === 'bar') {
    const direction = chartType === 'bar' ? 'bar' : 'col'
    plot = `<c:barChart><c:barDir val="${direction}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>`
  } else if (chartType === 'line') {
    plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:axId val="111111111"/><c:axId val="222222222"/></c:lineChart>`
  } else {
    plot = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:axId val="111111111"/><c:axId val="222222222"/></c:areaChart>`
  }
  const axes = chartType === 'pie' ? '' : `${CAT_AXIS}${VAL_AXIS}`
  const legend = '<c:legend><c:legendPos val="r"/><c:layout/><c:overlay val="0"/></c:legend>'
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>${chartTitleXml(title)}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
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
  const sharedCategories = operation.categories === undefined
    ? undefined
    : resolveRange(workbook, sheet, operation.categories, 'categories')
  let sharedCategoryPoints
  if (sharedCategories !== undefined) {
    const scan = pointsOfRange(workbook, sharedCategories.sheet, sharedCategories.range)
    sharedCategoryPoints = { ...scan, sheetName: sharedCategories.sheet.name, range: sharedCategories.range }
  }
  const seriesList = []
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
    seriesList.push({
      name,
      valXml: numRefXml(values.sheet.name, values.range, valuePoints.points),
      categoriesXml,
    })
  }
  const chartXml = buildChartXml(chartType, operation.title, seriesList)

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
