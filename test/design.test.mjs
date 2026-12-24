import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { emptyWorkbookBuffer } from '../src/excel/create.js'
import { applyOperations } from '../src/excel/edit.js'
import { readLayout, scanSheetCells, usedRange } from '../src/excel/sheet.js'
import { readPageSetup } from '../src/excel/page.js'
import {
  STYLE_PRESETS, buildFormatTableOperations, defaultTheme, presetStyle, readWorkbookTheme,
} from '../src/excel/design.js'

/* 1. theme reading ------------------------------------------------------- */
const themeColorKeys = [
  'dk1', 'lt1', 'dk2', 'lt2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
  'hlink', 'folHlink',
]
const defaultOne = defaultTheme()
const defaultTwo = defaultTheme()
assert.equal(defaultOne.defaults, true)
assert.deepEqual(Object.keys(defaultOne.colors).sort(), [...themeColorKeys].sort())
for (const value of Object.values(defaultOne.colors)) assert.match(value, /^#[0-9A-F]{6}$/u)
assert.deepEqual(defaultOne.fonts, {
  major: { latin: 'Calibri Light', ea: '', cs: '' },
  minor: { latin: 'Calibri', ea: '', cs: '' },
})
defaultOne.colors.accent1 = '#000000'
assert.equal(defaultTwo.colors.accent1, '#4472C4', 'defaultTheme returns an independent object')

const emptyBook = openWorkbook(emptyWorkbookBuffer('Blank'))
assert.deepEqual(readWorkbookTheme(emptyBook), defaultTheme(), 'workbook without a theme uses Office defaults')

const fixtureBytes = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const richBook = openWorkbook(fixtureBytes, { filePath: 'rich.xlsx' })
const richTheme = readWorkbookTheme(richBook)
assert.equal(richTheme.name, 'Office Theme')
assert.equal(richTheme.defaults, false)
assert.equal(richTheme.colors.dk1, '#000000', 'sysClr lastClr is normalized')
assert.equal(richTheme.colors.lt1, '#FFFFFF')
assert.equal(richTheme.colors.dk2, '#1F497D')
assert.equal(richTheme.colors.lt2, '#EEECE1')
assert.equal(richTheme.colors.accent1, '#4F81BD')
assert.equal(richTheme.colors.accent6, '#F79646')
assert.equal(richTheme.colors.hlink, '#0000FF')
assert.equal(richTheme.colors.folHlink, '#800080')
assert.deepEqual(richTheme.fonts.major, { latin: 'Cambria', ea: '', cs: '' })
assert.deepEqual(richTheme.fonts.minor, { latin: 'Calibri', ea: '', cs: '' })
assert.equal(richTheme.raw.partName, 'xl/theme/theme1.xml')

// A prefixed theme with mixed sysClr/srgbClr entries and explicit East Asian / complex-script fonts.
const customThemeBook = openWorkbook(emptyWorkbookBuffer('Custom'))
customThemeBook.addRawPart('xl/theme/theme1.xml', Buffer.from(`<?xml version="1.0" encoding="UTF-8"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom Theme">
  <a:themeElements>
    <a:clrScheme name="Custom">
      <a:dk1><a:sysClr val="windowText"/></a:dk1>
      <a:lt1><a:srgbClr val="abcdef"/></a:lt1>
      <a:dk2><a:srgbClr val="102030"/></a:dk2>
      <a:lt2><a:sysClr val="window" lastClr="F0F0F0"/></a:lt2>
      <a:accent1><a:srgbClr val="010203"/></a:accent1>
      <a:accent2><a:srgbClr val="111213"/></a:accent2>
      <a:accent3><a:srgbClr val="212223"/></a:accent3>
      <a:accent4><a:srgbClr val="313233"/></a:accent4>
      <a:accent5><a:srgbClr val="414243"/></a:accent5>
      <a:accent6><a:srgbClr val="515253"/></a:accent6>
      <a:hlink><a:srgbClr val="616263"/></a:hlink>
      <a:folHlink><a:srgbClr val="717273"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="CustomFonts">
      <a:majorFont>
        <a:latin typeface="Arial"/>
        <a:ea typeface="Microsoft YaHei"/>
        <a:cs typeface="Arial"/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Segoe UI"/>
        <a:ea typeface="SimSun"/>
        <a:cs typeface="Tahoma"/>
      </a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>`, 'utf8'))
const customTheme = readWorkbookTheme(customThemeBook)
assert.equal(customTheme.name, 'Custom Theme')
assert.equal(customTheme.defaults, false)
assert.equal(customTheme.colors.dk1, '#000000', 'sysClr without lastClr maps the system color val')
assert.equal(customTheme.colors.lt1, '#ABCDEF', 'srgbClr val is uppercased')
assert.equal(customTheme.colors.lt2, '#F0F0F0')
assert.equal(customTheme.colors.accent1, '#010203')
assert.equal(customTheme.colors.folHlink, '#717273')
assert.deepEqual(customTheme.fonts.major, { latin: 'Arial', ea: 'Microsoft YaHei', cs: 'Arial' })
assert.deepEqual(customTheme.fonts.minor, { latin: 'Segoe UI', ea: 'SimSun', cs: 'Tahoma' })
assert.equal(customTheme.raw.partName, 'xl/theme/theme1.xml')

/* 2. presets and Styles.resolve expansion ------------------------------- */
const presetNames = [
  'title', 'subtitle', 'header', 'subheader', 'body', 'input', 'formula',
  'total', 'note', 'warning', 'success', 'error', 'kpi', 'zebra',
]
const allowedStyleKeys = new Set([
  'bold', 'italic', 'size', 'color', 'bgColor', 'border', 'borderColor',
  'align', 'valign', 'wrap', 'numFmt',
])
for (const name of presetNames) {
  assert.ok(Object.hasOwn(STYLE_PRESETS, name), `${name} preset is exported`)
  const preset = presetStyle(name)
  assert.equal(typeof preset, 'object')
  assert.notStrictEqual(preset, STYLE_PRESETS[name])
  for (const [key, value] of Object.entries(preset)) {
    assert.ok(allowedStyleKeys.has(key), `${name}.${key} stays inside the flat style surface`)
    if (key === 'color' || key === 'bgColor' || key === 'borderColor') assert.match(value, /^#[0-9A-F]{6}$/u)
  }
}
const headerCopy = presetStyle('header')
headerCopy.bold = false
headerCopy.borderColor = '#000000'
assert.equal(presetStyle('header').bold, true, 'presetStyle returns a deep copy')
assert.equal(presetStyle('header').borderColor, '#8EA9DB')
assert.throws(() => presetStyle('neon'), error => error instanceof Error && /unknown style preset/u.test(error.message))
assert.throws(() => presetStyle(''), /unknown style preset/u)
assert.throws(() => presetStyle(null), /unknown style preset/u)

const styleBook = openWorkbook(emptyWorkbookBuffer('Styles'))
const setupResult = applyOperations(styleBook, [
  { op: 'set', sheet: 'Styles', range: 'A1:B2', values: [['Name', 'Value'], ['Alpha', 12.5]] },
], { recalc: false })
assert.ok(setupResult.changes.length > 0)
const styles = styleBook.getStyles()
const headerXf = styles.resolve({ preset: 'header' })
const headerDescription = styles.describe(headerXf.index)
assert.equal(headerDescription.font.bold, true)
assert.equal(headerDescription.font.color, '#FFFFFF')
assert.equal(headerDescription.fill, '#1F4E79')
assert.equal(headerDescription.border, 'thin #8EA9DB')
assert.equal(headerDescription.align, 'center')
assert.equal(headerDescription.valign, 'center')
assert.equal(headerDescription.wrap, true)
assert.equal(headerXf.created, true)
const headerAgain = styles.resolve({ preset: 'header' })
assert.equal(headerAgain.index, headerXf.index)
assert.equal(headerAgain.created, false)
const headerExpanded = styles.resolve({ ...presetStyle('header') })
assert.equal(headerExpanded.index, headerXf.index, 'preset and its expanded form reuse the same xf')
assert.equal(headerExpanded.created, false)

const overrideXf = styles.resolve({
  preset: 'header', bgColor: '#0F172A', size: 12, b: false, borderColor: '#000000',
})
const overrideDescription = styles.describeFull(overrideXf.index)
assert.equal(overrideDescription.fill.fgColor, '#0F172A', 'override bgColor wins over the preset')
assert.equal(overrideDescription.font.size, 12)
assert.equal(overrideDescription.font.bold, false, 'alias b:false overrides preset bold:true')
assert.equal(overrideDescription.font.color, '#FFFFFF', 'non-overridden preset fields remain')
assert.equal(overrideDescription.border.left, 'thin #000000', 'override borderColor keeps the preset border')
assert.equal(overrideDescription.align, 'center')
const overrideAgain = styles.resolve({
  preset: 'header', borderColor: '#000000', b: false, size: 12, bgColor: '#0F172A',
})
assert.equal(overrideAgain.index, overrideXf.index)
assert.equal(overrideAgain.created, false)
assert.throws(() => styles.resolve({ preset: 'not-a-preset' }), /unknown style preset/u)
assert.throws(() => styles.resolve({ preset: 'body', borderColor: '#000000' }), /borderColor needs border/u)
const noBorder = styles.describeFull(styles.resolve({ preset: 'header', border: false }).index)
assert.deepEqual(noBorder.border, {}, 'border:false removes the preset border and its color')
assert.equal(noBorder.fill.fgColor, '#1F4E79')

const presetStyleRanges = [
  { range: 'A1:B1', style: { preset: 'header' }, mode: 'merge' },
  { range: 'A2:B2', style: { preset: 'input' }, mode: 'merge' },
  { range: 'B2', style: { preset: 'formula', bgColor: '#FFFFFF', numFmt: '0.00' }, mode: 'merge' },
]
const styleOperations = [{ op: 'style', sheet: 'Styles', ranges: presetStyleRanges }]
const firstStyled = applyOperations(styleBook, styleOperations, { recalc: false })
assert.equal(firstStyled.changes.length, 4)
const secondStyled = applyOperations(styleBook, styleOperations, { recalc: false })
assert.equal(secondStyled.changes.length, 0, 'applying the same preset styles again is idempotent')
const styledBuffer = styleBook.save().buffer
const styledReopen = openWorkbook(styledBuffer, { filePath: 'styled.xlsx' })
const styledSheet = styledReopen.findSheet('Styles')
const styledScan = scanSheetCells(
  styledReopen.sheetText(styledSheet),
  usedRange(styledReopen.sheetText(styledSheet)),
  styledReopen.getSharedStrings(),
)
const reopenedStyles = styledReopen.getStyles()
const reopenedA1 = reopenedStyles.describe(styledScan.cells.get('A1').style)
assert.equal(reopenedA1.font.bold, true)
assert.equal(reopenedA1.font.color, '#FFFFFF')
assert.equal(reopenedA1.fill, '#1F4E79')
assert.equal(reopenedA1.border, 'thin #8EA9DB')
assert.equal(reopenedA1.align, 'center')
assert.equal(reopenedA1.wrap, true)
const reopenedA2 = reopenedStyles.describe(styledScan.cells.get('A2').style)
assert.equal(reopenedA2.fill, '#F8FAFC')
assert.equal(reopenedA2.border, 'thin #94A3B8')
const reopenedB2 = reopenedStyles.describeFull(styledScan.cells.get('B2').style)
assert.equal(reopenedB2.fill.fgColor, '#FFFFFF')
assert.equal(reopenedB2.font.italic, true)
assert.equal(reopenedB2.font.color, '#1F4E79')
assert.equal(reopenedB2.numFmt, '0.00')

/* 3. formatTable pure planner ------------------------------------------- */
function makeTableBook() {
  const workbook = openWorkbook(emptyWorkbookBuffer('Data'))
  const setup = applyOperations(workbook, [
    {
      op: 'set', sheet: 'Data', range: 'B2:G6', values: [
        ['部门', '姓名', '销售额', '完成率', '人数', '日期'],
        ['销售', '张三', 12000.5, 0.35, 12, 45292],
        ['研发', '李四', 18000, 0.42, 8, 45293],
        ['市场', '王五', 9000.25, 0.28, 5, 45294],
        ['合计', null, null, 0.35, 25, null],
      ],
    },
    { op: 'set', sheet: 'Data', range: 'D6', formulas: [['=SUM(D3:D5)']] },
  ], { recalc: false })
  assert.ok(setup.changes.length > 0)
  return workbook
}

const tableBook = makeTableBook()
const tableSheet = tableBook.findSheet('Data')
const tableStyles = tableBook.getStyles()
const sheetXmlBefore = tableBook.sheetText(tableSheet)
const xfCountBefore = tableStyles.cellXfCount
const dirtyBefore = tableBook.xmlDirty.size
const tablePlan = buildFormatTableOperations(tableBook, tableSheet, {
  op: 'formatTable', totalsRow: true, print: true,
})
assert.equal(tableBook.sheetText(tableSheet), sheetXmlBefore, 'planning does not mutate the worksheet XML')
assert.equal(tableStyles.cellXfCount, xfCountBefore, 'planning does not create styles')
assert.equal(tableBook.xmlDirty.size, dirtyBefore, 'planning does not dirty the workbook')
assert.equal(tablePlan.summary.sheet, 'Data')
assert.equal(tablePlan.summary.range, 'B2:G6', 'omitted range uses usedRange')
assert.equal(tablePlan.summary.rangeSource, 'usedRange')
assert.equal(tablePlan.summary.empty, false)
assert.equal(tablePlan.summary.hasHeader, true)
assert.equal(tablePlan.summary.preset, 'business')
assert.equal(tablePlan.summary.headerRange, 'B2:G2')
assert.equal(tablePlan.summary.bodyRange, 'B3:G5')
assert.equal(tablePlan.summary.totalRange, 'B6:G6')
assert.deepEqual(tablePlan.summary.zebraRows, [4])
assert.deepEqual(tablePlan.summary.numberFormats, {
  D: '#,##0.00', E: '0.00%', F: '#,##0', G: 'yyyy-mm-dd',
})
assert.deepEqual(tablePlan.summary.inferredNumberFormats, tablePlan.summary.numberFormats)
assert.deepEqual(tablePlan.operations.map(operation => operation.op), [
  'style', 'column', 'freeze', 'autofilter', 'autoFitColumns', 'autoFitRows', 'pageSetup',
])
assert.deepEqual(tablePlan.summary.operationTypes, tablePlan.operations.map(operation => operation.op))
assert.equal(tablePlan.summary.operationCount, tablePlan.operations.length)

const tableStyleOp = tablePlan.operations[0]
assert.equal(tableStyleOp.op, 'style')
assert.equal(tableStyleOp.sheet, 'Data')
assert.ok(Array.isArray(tableStyleOp.ranges) && tableStyleOp.ranges.length >= 8)
for (const target of tableStyleOp.ranges) {
  assert.equal(target.mode, 'merge', 'all generated style targets use merge mode')
  assert.ok(target.style !== null && typeof target.style === 'object')
}
assert.ok(tableStyleOp.ranges.some(target => target.range === 'B2:G2' && target.style.bold === true && target.style.bgColor === '#1F4E79'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'B3:G5' && target.style.border === 'thin' && target.style.borderColor === '#D9E2F3'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'B4:G4' && target.style.bgColor === '#F3F6FB'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'B6:G6' && target.style.bold === true && target.style.bgColor === '#D9E2F3'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'D3:D6' && target.style.numFmt === '#,##0.00'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'E3:E6' && target.style.numFmt === '0.00%'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'F3:F6' && target.style.numFmt === '#,##0'))
assert.ok(tableStyleOp.ranges.some(target => target.range === 'G3:G6' && target.style.numFmt === 'yyyy-mm-dd'))
assert.equal(
  tableStyleOp.ranges.some(target => target.style.numFmt !== undefined && /^[BC]\d/.test(target.range)),
  false,
  'text columns receive no number format',
)

const columnOp = tablePlan.operations.find(operation => operation.op === 'column')
assert.ok(columnOp)
assert.deepEqual(Object.keys(columnOp.widths), ['B', 'C', 'D', 'E', 'F', 'G'])
for (const width of Object.values(columnOp.widths)) assert.ok(width >= 10 && width <= 30)
assert.deepEqual(tablePlan.operations.find(operation => operation.op === 'freeze'), {
  op: 'freeze', sheet: 'Data', cell: 'B3',
})
assert.deepEqual(tablePlan.operations.find(operation => operation.op === 'autofilter'), {
  op: 'autofilter', sheet: 'Data', range: 'B2:G5',
})
assert.deepEqual(tablePlan.operations.find(operation => operation.op === 'autoFitColumns'), {
  op: 'autoFitColumns', sheet: 'Data', columns: 'B:G',
})
assert.deepEqual(tablePlan.operations.find(operation => operation.op === 'autoFitRows'), {
  op: 'autoFitRows', sheet: 'Data', rows: '2:6',
})
const pageOp = tablePlan.operations.find(operation => operation.op === 'pageSetup')
assert.equal(pageOp.orientation, 'landscape')
assert.equal(pageOp.fitToWidth, 1)
assert.equal(pageOp.printTitlesRows, '2:2')
assert.equal(pageOp.printArea, 'B2:G6')

const tableApplied = applyOperations(tableBook, tablePlan.operations, { recalc: false })
assert.ok(tableApplied.changes.length > 0)
const tableBuffer = tableBook.save().buffer
const tableReopen = openWorkbook(tableBuffer, { filePath: 'table.xlsx' })
const reopenedTableSheet = tableReopen.findSheet('Data')
const reopenedTableXml = tableReopen.sheetText(reopenedTableSheet)
const reopenedTableScan = scanSheetCells(
  reopenedTableXml,
  usedRange(reopenedTableXml),
  tableReopen.getSharedStrings(),
)
const reopenedTableStyles = tableReopen.getStyles()
const tableHeader = reopenedTableStyles.describe(reopenedTableScan.cells.get('B2').style)
assert.equal(tableHeader.font.bold, true)
assert.equal(tableHeader.font.color, '#FFFFFF')
assert.equal(tableHeader.fill, '#1F4E79')
assert.equal(tableHeader.align, 'center')
assert.equal(tableHeader.valign, 'center')
assert.equal(tableHeader.wrap, true)
const tableBody = reopenedTableStyles.describe(reopenedTableScan.cells.get('B3').style)
assert.equal(tableBody.font.color, '#1F2937')
assert.equal(tableBody.border, 'thin #D9E2F3')
assert.equal(tableBody.fill, undefined)
const tableZebra = reopenedTableStyles.describe(reopenedTableScan.cells.get('B4').style)
assert.equal(tableZebra.fill, '#F3F6FB')
const tableTotal = reopenedTableStyles.describe(reopenedTableScan.cells.get('B6').style)
assert.equal(tableTotal.font.bold, true)
assert.equal(tableTotal.fill, '#D9E2F3')
const tableTotalD = reopenedTableStyles.describeFull(reopenedTableScan.cells.get('D6').style)
assert.equal(tableTotalD.fill.fgColor, '#D9E2F3')
assert.equal(tableTotalD.font.bold, true)
assert.equal(tableTotalD.border.top, 'thin #1F4E79')
assert.equal(tableTotalD.border.bottom, 'double #1F4E79')
assert.equal(tableTotalD.numFmt, '#,##0.00')
assert.equal(reopenedTableStyles.describe(reopenedTableScan.cells.get('E3').style).numFmt, '0.00%')
assert.equal(reopenedTableStyles.describe(reopenedTableScan.cells.get('F3').style).numFmt, '#,##0')
assert.equal(reopenedTableStyles.describe(reopenedTableScan.cells.get('G3').style).numFmt, 'yyyy-mm-dd')
const tableLayout = readLayout(reopenedTableXml, { r1: 1, c1: 1, r2: 20, c2: 12 })
assert.equal(tableLayout.freeze.cell, 'B3')
assert.equal(tableLayout.autoFilter, 'B2:G5')
for (const label of ['B', 'C', 'D', 'E', 'F', 'G']) assert.ok(tableLayout.columns[label].width >= 10)
const tablePage = readPageSetup(tableReopen, reopenedTableSheet)
assert.equal(tablePage.orientation, 'landscape')
assert.equal(tablePage.fitToPage, true)
assert.equal(tablePage.fitToWidth, 1)
assert.equal(tablePage.fitToHeight, 0)
assert.equal(tablePage.printArea, 'B2:G6')
assert.equal(tablePage.printTitles.rows, '2:2')

// Planning + applying again should leave the styled cells untouched.
const secondPlan = buildFormatTableOperations(tableReopen, 'Data', { op: 'formatTable', totalsRow: true, print: true })
const secondApply = applyOperations(tableReopen, secondPlan.operations, { recalc: false })
assert.equal(secondApply.changes.length, 0, 're-applying formatTable operations is idempotent')

// Other regions of the same sheet keep their styles when the table range is explicit.
const preserveBook = makeTableBook()
applyOperations(preserveBook, [
  { op: 'set', sheet: 'Data', range: 'A1', values: [['Keep']] },
  { op: 'style', sheet: 'Data', range: 'A1', style: { bgColor: '#FF00FF', bold: true }, mode: 'replace' },
], { recalc: false })
const preservePlan = buildFormatTableOperations(preserveBook, 'Data', {
  range: 'B2:G6', totalsRow: true, preset: 'finance',
})
const preserveStyleOp = preservePlan.operations.find(operation => operation.op === 'style')
assert.equal(preserveStyleOp.ranges.some(target => target.range.startsWith('A')), false)
assert.ok(preserveStyleOp.ranges.some(target => target.range === 'B2:G2' && target.style.bgColor === '#203864'))
assert.ok(preserveStyleOp.ranges.some(target => target.range === 'B4:G4' && target.style.bgColor === '#EEF2F8'))
assert.ok(preserveStyleOp.ranges.some(target => target.range === 'B6:G6' && target.style.bgColor === '#D9E2F3'))
applyOperations(preserveBook, preservePlan.operations, { recalc: false })
const preserveReopen = openWorkbook(preserveBook.save().buffer)
const preserveSheet = preserveReopen.findSheet('Data')
const preserveScan = scanSheetCells(
  preserveReopen.sheetText(preserveSheet),
  usedRange(preserveReopen.sheetText(preserveSheet)),
  preserveReopen.getSharedStrings(),
)
const keptA1 = preserveReopen.getStyles().describe(preserveScan.cells.get('A1').style)
assert.equal(keptA1.fill, '#FF00FF')
assert.equal(keptA1.font.bold, true)
assert.equal(preserveReopen.getStyles().describe(preserveScan.cells.get('B2').style).fill, '#203864')

// Existing non-General number formats are left alone; explicit numberFormats win over inference.
const existingFormatBook = makeTableBook()
applyOperations(existingFormatBook, [
  { op: 'style', sheet: 'Data', range: 'E3', style: { numFmt: '0.0%' }, mode: 'merge' },
], { recalc: false })
const existingPlan1 = buildFormatTableOperations(existingFormatBook, 'Data', { range: 'B2:G6', totalsRow: true })
assert.deepEqual(existingPlan1.summary.numberFormats, {
  D: '#,##0.00', F: '#,##0', G: 'yyyy-mm-dd',
}, 'a column that already has a custom number format keeps it')
const existingStyleOp = existingPlan1.operations.find(operation => operation.op === 'style')
assert.equal(existingStyleOp.ranges.some(target => target.range.startsWith('E')), false)
const existingPlan2 = buildFormatTableOperations(existingFormatBook, 'Data', {
  range: 'B2:G6', totalsRow: true, numberFormats: { 完成率: '0%', d: '$#,##0.00' },
})
assert.deepEqual(existingPlan2.summary.numberFormats, {
  D: '$#,##0.00', E: '0%', F: '#,##0', G: 'yyyy-mm-dd',
})
assert.deepEqual(existingPlan2.summary.inferredNumberFormats, { F: '#,##0', G: 'yyyy-mm-dd' })
const explicitStyleOp = existingPlan2.operations.find(operation => operation.op === 'style')
assert.ok(explicitStyleOp.ranges.some(target => target.range === 'D3:D6' && target.style.numFmt === '$#,##0.00'))
assert.ok(explicitStyleOp.ranges.some(target => target.range === 'E3:E6' && target.style.numFmt === '0%'))
assert.throws(
  () => buildFormatTableOperations(existingFormatBook, 'Data', { range: 'B2:G6', numberFormats: { H: '0.00' } }),
  /outside the table columns/u,
)
assert.throws(
  () => buildFormatTableOperations(existingFormatBook, 'Data', { range: 'B2:G6', numberFormats: { 不存在: '0.00' } }),
  /matches neither a header row label nor a column letter/u,
)
assert.throws(
  () => buildFormatTableOperations(existingFormatBook, 'Data', { range: 'B2:G6', numberFormats: { D: '' } }),
  /non-empty format code/u,
)
assert.throws(
  () => buildFormatTableOperations(existingFormatBook, 'Data', { range: 'B2:G6', preset: 'fancy' }),
  /unknown formatTable preset/u,
)
assert.throws(
  () => buildFormatTableOperations(existingFormatBook, 'Data', { range: 'B2:G6', op: 'style' }),
  /only handles op "formatTable"/u,
)

// hasHeader:false, minimal preset and all optional switches off.
const noHeaderBook = openWorkbook(emptyWorkbookBuffer('NoHeader'))
applyOperations(noHeaderBook, [
  { op: 'set', sheet: 'NoHeader', range: 'A1:C3', values: [[0.25, 10, 'x'], [0.5, 20, 'y'], [0.75, 30, 'z']] },
], { recalc: false })
const minimalPlan = buildFormatTableOperations(noHeaderBook, 'NoHeader', {
  range: 'A1:C3', hasHeader: false, preset: 'minimal', zebra: false, totalsRow: true,
  autoFilter: true, freezeHeader: true, fitColumns: false, fitRows: false, print: true,
  numberFormats: { B: '0.00' },
})
assert.equal(minimalPlan.summary.hasHeader, false)
assert.equal(minimalPlan.summary.preset, 'minimal')
assert.equal(minimalPlan.summary.headerRange, null)
assert.equal(minimalPlan.summary.bodyRange, 'A1:C2')
assert.equal(minimalPlan.summary.totalRange, 'A3:C3')
assert.deepEqual(minimalPlan.summary.zebraRows, [])
assert.deepEqual(minimalPlan.summary.numberFormats, { B: '0.00' })
assert.deepEqual(minimalPlan.operations.map(operation => operation.op), ['style', 'column', 'pageSetup'])
const minimalStyleOp = minimalPlan.operations[0]
assert.equal(minimalStyleOp.ranges.some(target => target.style.bold === true && target.style.bgColor === '#F8FAFC' && target.range === 'A1:C1'), false, 'no header preset is applied when hasHeader is false')
assert.ok(minimalStyleOp.ranges.some(target => target.range === 'A1:C2' && target.style.color === '#1F2937' && target.style.border === undefined))
assert.ok(minimalStyleOp.ranges.some(target => target.range === 'A3:C3' && target.style.bgColor === '#F1F5F9' && target.style.border.top === 'thin'))
assert.ok(minimalStyleOp.ranges.some(target => target.range === 'B1:B3' && target.style.numFmt === '0.00'))
const minimalPage = minimalPlan.operations.find(operation => operation.op === 'pageSetup')
assert.equal(minimalPage.orientation, 'landscape')
assert.equal(minimalPage.fitToWidth, 1)
assert.equal(Object.hasOwn(minimalPage, 'printTitlesRows'), false)
assert.equal(minimalPlan.operations.some(operation => operation.op === 'freeze'), false)
assert.equal(minimalPlan.operations.some(operation => operation.op === 'autofilter'), false)
assert.equal(minimalPlan.operations.some(operation => operation.op === 'autoFitColumns'), false)
assert.equal(minimalPlan.operations.some(operation => operation.op === 'autoFitRows'), false)

const emptyPlan = buildFormatTableOperations(openWorkbook(emptyWorkbookBuffer('Empty')), 'Empty', {})
assert.deepEqual(emptyPlan.operations, [])
assert.equal(emptyPlan.summary.empty, true)
assert.equal(emptyPlan.summary.rangeSource, 'usedRange')

// toggle test with business preset: zebra/autoFilter/freeze/fit switches and print:false
const togglePlan = buildFormatTableOperations(makeTableBook(), 'Data', {
  range: 'B2:G6', zebra: false, autoFilter: false, freezeHeader: false,
  fitColumns: false, fitRows: false, print: false,
})
assert.deepEqual(togglePlan.operations.map(operation => operation.op), ['style', 'column'])
assert.equal(togglePlan.operations[0].ranges.some(target => target.style.bgColor === '#F3F6FB'), false)
assert.equal(togglePlan.summary.zebraRows.length, 0)

console.log('design theme/preset/formatTable tests passed')
