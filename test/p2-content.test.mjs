import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { performCreate } from '../src/excel/create.js'
import { performEdit, planEdit } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { parseXml } from '../src/excel/xml.js'
import { readComments, sheetMeta } from '../src/excel/sheet.js'
import { readPageSetup, printPlanForSheet } from '../src/excel/page.js'
import { readWorkbookRange } from '../src/excel/read.js'
import { inspectWorkbook } from '../src/excel/read.js'
import { applyOperations } from '../src/excel/edit.js'
import { XlsxError } from '../src/excel/errors.js'

const workdir = await fs.mkdtemp(path.join(os.tmpdir(), 'xlsx-p2-content-'))
const fixture = fileURLToPath(new URL('./fixtures/rich.xlsx', import.meta.url))

async function open(file) {
  const bytes = await fs.readFile(file)
  return { bytes, workbook: openWorkbook(bytes, { filePath: file }) }
}

async function expectCode(fn, code) {
  await assert.rejects(async () => fn(), error => error instanceof XlsxError && error.code === code)
}

/* ------------------------------------------------------------------ */
/* comments                                                            */
/* ------------------------------------------------------------------ */

const file = path.join(workdir, 'content.xlsx')
await performCreate({
  filePath: file,
  overwrite: true,
  sheets: ['数据', '报表'],
  operations: [
    {
      op: 'set',
      sheet: '报表',
      range: 'A1:D4',
      values: [
        ['项目', '销量', '利润', '备注'],
        ['甲', 100, 20, '正常'],
        ['乙', 250, 45, '增长'],
        ['丙', 80, 12, '下降'],
      ],
    },
    {
      op: 'set',
      sheet: '报表',
      range: 'B6',
      formulas: [['=SUM(B2:B4)']],
    },
    { op: 'column', sheet: '报表', columns: 'A', width: 8 },
    { op: 'column', sheet: '报表', columns: 'B', width: 9 },
  ],
})

const commented = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'comment',
      sheet: '报表',
      commentCells: [
        { ref: 'A1', text: '标题单元格' },
        { ref: 'B2', text: '第一行销量', author: 'Analyst' },
      ],
    },
    { op: 'comment', sheet: '报表', ref: 'C3', text: '单条批注' },
  ],
})
assert.equal(commented.ok, true)
assert.equal(commented.changes.structural, 2)
{
  const { bytes, workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  assert.deepEqual(readComments(workbook, sheet), {
    A1: { author: 'DSH', text: '标题单元格' },
    B2: { author: 'Analyst', text: '第一行销量' },
    C3: { author: 'DSH', text: '单条批注' },
  })
  assert.equal(workbook.hasPart('xl/comments1.xml'), true)
  const commentsXml = workbook.textPart('xl/comments1.xml')
  assert.match(commentsXml, /<authors><author>DSH<\/author><author>Analyst<\/author><\/authors>/u)
  assert.match(commentsXml, /<comment ref="A1" authorId="0"><text><t xml:space="preserve">标题单元格<\/t><\/text><\/comment>/u)
  assert.match(commentsXml, /xml:space="preserve">第一行销量<\/t>/u)
  assert.equal(workbook.contentTypesFor('xl/comments1.xml'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml')
  const vmlPart = 'xl/drawings/vmlDrawing1.vml'
  assert.equal(workbook.hasPart(vmlPart), true)
  assert.equal(workbook.contentTypesFor(vmlPart), 'application/vnd.openxmlformats-officedocument.vmlDrawing')
  const vml = workbook.textPart(vmlPart)
  assert.equal((vml.match(/ObjectType="Note"/gu) ?? []).length, 3)
  assert.match(vml, /<x:Row>1<\/x:Row><x:Column>1<\/x:Column>/u)
  const rels = workbook.loadRels(sheet.partName)
  const commentRel = [...rels.map.values()].find(item => item.type.endsWith('/comments'))
  assert.equal(commentRel.partName, 'xl/comments1.xml')
  const vmlRel = [...rels.map.values()].find(item => item.type.endsWith('/vmlDrawing'))
  assert.equal(vmlRel.partName, vmlPart)
  const sheetXml = workbook.textPart(sheet.partName)
  assert.match(sheetXml, new RegExp(`<legacyDrawing r:id="${vmlRel.id}"/>`, 'u'))
  assert.equal(sheetMeta(workbook, sheet).comments, 3)
  assert.equal(inspectWorkbook(workbook, {}, { path: file, bytes: bytes.length, version: 'v', extension: 'xlsx' }).summary.comments, 3)
}

// Update one note, remove one, keep the other.
const updatedComments = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'comment',
      sheet: '报表',
      commentCells: [
        { ref: 'A1', text: '修改后的标题' },
        { ref: 'B2', remove: true },
      ],
    },
  ],
})
assert.equal(updatedComments.ok, true)
{
  const { workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  assert.deepEqual(readComments(workbook, sheet), {
    A1: { author: 'DSH', text: '修改后的标题' },
    C3: { author: 'DSH', text: '单条批注' },
  })
  assert.equal((workbook.textPart('xl/drawings/vmlDrawing1.vml').match(/ObjectType="Note"/gu) ?? []).length, 2)
}

// Duplicate refs and missing text are refused with the operation context.
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'comment', sheet: '报表', commentCells: [{ ref: 'A1', text: 'a' }, { ref: 'A1', text: 'b' }] }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'comment', sheet: '报表', commentCells: [{ ref: 'A1' }] }],
}), 'INVALID_OPERATION')

// Removing every comment cleans up the comments and VML parts.
const clearedComments = await performEdit({
  filePath: file,
  operations: [{
    op: 'comment',
    sheet: '报表',
    commentCells: [{ ref: 'A1', remove: true }, { ref: 'C3', text: null }],
  }],
})
assert.equal(clearedComments.ok, true)
{
  const { workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  assert.deepEqual(readComments(workbook, sheet), {})
  assert.equal(workbook.hasPart('xl/comments1.xml'), false)
  assert.equal([...workbook.entries.keys()].some(name => name.includes('vmlDrawing')), false)
  const sheetXml = workbook.textPart(sheet.partName)
  assert.doesNotMatch(sheetXml, /<legacyDrawing/u)
  const rels = workbook.loadRels(sheet.partName)
  assert.equal([...rels.map.values()].some(item => item.type.endsWith('/comments')), false)
  assert.equal([...rels.map.values()].some(item => item.type.endsWith('/vmlDrawing')), false)
}

// Adding a note to an existing workbook preserves its existing comments and
// non-comment package parts.
{
  const richCopy = path.join(workdir, 'rich-comment.xlsx')
  await fs.copyFile(fixture, richCopy)
  const before = openWorkbook(await fs.readFile(richCopy), { filePath: richCopy })
  const beforeComments = readComments(before, before.findSheet('Sales'))
  const added = await performEdit({
    filePath: richCopy,
    operations: [{ op: 'comment', sheet: 'Sales', ref: 'Z99', text: '新增批注' }],
  })
  assert.equal(added.ok, true)
  const after = openWorkbook(await fs.readFile(richCopy), { filePath: richCopy })
  const afterComments = readComments(after, after.findSheet('Sales'))
  for (const [reference, comment] of Object.entries(beforeComments)) {
    assert.deepEqual(afterComments[reference], comment, `existing comment ${reference} survives`)
  }
  assert.equal(afterComments.Z99.text, '新增批注')
  assert.equal(Object.keys(afterComments).length, Object.keys(beforeComments).length + 1)
}

/* ------------------------------------------------------------------ */
/* page setup / print area / titles                                    */
/* ------------------------------------------------------------------ */

const paged = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'pageSetup',
      sheet: '报表',
      orientation: 'landscape',
      paperSize: 9,
      scale: 85,
      margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.2, footer: 0.2 },
      header: { left: '销售报表', center: '&D', right: '第 &P 页' },
      footer: '&C第 &P 页 / 共 &N 页',
      centerHorizontally: true,
      centerVertically: true,
      gridLines: true,
      blackAndWhite: true,
      draft: true,
      pageOrder: 'overThenDown',
      printArea: 'A1:D4',
      printTitlesRows: '1:1',
      printTitlesColumns: 'A:A',
    },
  ],
})
assert.equal(paged.ok, true)
{
  const { workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  const setup = readPageSetup(workbook, sheet)
  assert.equal(setup.orientation, 'landscape')
  assert.equal(setup.paperSize, 9)
  assert.equal(setup.paperSizeName, 'A4')
  assert.equal(setup.scale, 85)
  assert.equal(setup.fitToPage, false)
  assert.equal(setup.pageOrder, 'overThenDown')
  assert.deepEqual(setup.margins, { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.2, footer: 0.2 })
  assert.equal(setup.header, '&L销售报表&C&D&R第 &P 页')
  assert.equal(setup.footer, '&C第 &P 页 / 共 &N 页')
  assert.equal(setup.centerHorizontally, true)
  assert.equal(setup.centerVertically, true)
  assert.equal(setup.gridLines, true)
  assert.equal(setup.printArea, 'A1:D4')
  assert.equal(setup.printAreaText, "'报表'!$A$1:$D$4")
  assert.deepEqual(setup.printTitles, { rows: '1:1', columns: 'A:A' })
  const names = workbook.getDefinedNames().filter(entry => entry.name.startsWith('_xlnm.'))
  assert.equal(names.length, 2)
  assert.equal(names.find(entry => entry.name === '_xlnm.Print_Area').localSheetId, sheet.index)
  const sheetXml = workbook.textPart(sheet.partName)
  assert.match(sheetXml, /<printOptions horizontalCentered="1" verticalCentered="1" gridLines="1" blackAndWhite="1" draft="1"\/>/u)
  assert.match(sheetXml, /<pageSetup orientation="landscape" paperSize="9" scale="85" pageOrder="overThenDown"\/>/u)
  assert.match(sheetXml, /<headerFooter><oddHeader>&amp;L销售报表&amp;C&amp;D&amp;R第 &amp;P 页<\/oddHeader><oddFooter>/u)
  const read = readWorkbookRange(workbook, { sheet: '报表', range: 'A1:B2', include: ['pageSetup'] }, { path: file, bytes: 1, version: 'v' })
  assert.equal(read.pageSetup.orientation, 'landscape')
  assert.equal(read.pageSetup.printArea, 'A1:D4')
  const plain = readWorkbookRange(workbook, { sheet: '数据', range: 'A1', include: ['formulas'] }, { path: file, bytes: 1, version: 'v' })
  assert.equal(plain.pageSetup, undefined)
}

// Fit-to-page replaces scale; combining scale with fit is an operation error.
const fit = await performEdit({
  filePath: file,
  operations: [{ op: 'pageSetup', sheet: '报表', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }],
})
assert.equal(fit.ok, true)
{
  const { workbook } = await open(file)
  const setup = readPageSetup(workbook, workbook.findSheet('报表'))
  assert.equal(setup.fitToPage, true)
  assert.equal(setup.fitToWidth, 1)
  assert.equal(setup.fitToHeight, 0)
  assert.equal(setup.scale, 100)
  assert.doesNotMatch(workbook.textPart('xl/worksheets/sheet2.xml'), /<pageSetup[^>]*scale=/u)
}
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'pageSetup', sheet: '报表', scale: 90, fitToWidth: 1 }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'pageSetup', sheet: '报表', orientation: 'diagonal' }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'pageSetup', sheet: '报表', margins: { left: 1, gutter: 2 } }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'pageSetup', sheet: '报表', paperSize: 999 }],
}), 'INVALID_OPERATION')

// Clear print area, print titles, header/footer and booleans.
const clearedSetup = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'pageSetup',
      sheet: '报表',
      printArea: '',
      printTitlesRows: '',
      printTitlesColumns: '',
      header: '',
      footer: '',
      centerHorizontally: false,
      gridLines: false,
      fitToPage: false,
    },
  ],
})
assert.equal(clearedSetup.ok, true)
{
  const { workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  const setup = readPageSetup(workbook, sheet)
  assert.equal(setup.printArea, undefined)
  assert.equal(setup.printTitles, undefined)
  assert.equal(setup.header, undefined)
  assert.equal(setup.footer, undefined)
  assert.equal(setup.centerHorizontally, false)
  assert.equal(setup.gridLines, false)
  assert.equal(setup.fitToPage, false)
  assert.equal(workbook.getDefinedNames().some(entry => entry.name.startsWith('_xlnm.')), false)
  assert.doesNotMatch(workbook.textPart(sheet.partName), /<pageSetup[^>]*(?:fitToWidth|fitToHeight|scale)=/u)
  assert.match(workbook.textPart(sheet.partName), /<printOptions horizontalCentered="0" verticalCentered="1" gridLines="0"/u)
}

// Print plan: multiple pages when content exceeds one page, and one page when
// fit-to-page squeezes a wide sheet.
const many = path.join(workdir, 'many-pages.xlsx')
const manyRows = Array.from({ length: 70 }, (_, row) => Array.from({ length: 12 }, (_, column) => row * 12 + column + 1))
await performCreate({
  filePath: many,
  overwrite: true,
  sheets: ['多页'],
  operations: [
    { op: 'set', sheet: '多页', range: 'A1:L70', values: manyRows },
    { op: 'column', sheet: '多页', columns: 'A:L', width: 18 },
    { op: 'pageSetup', sheet: '多页', orientation: 'portrait', paperSize: 9, printArea: 'A1:L70' },
  ],
})
{
  const { workbook } = await open(many)
  const sheet = workbook.findSheet('多页')
  const plan = printPlanForSheet(workbook, sheet)
  assert.equal(plan.estimated, true)
  assert.ok(plan.pageCount > 1, `expected multiple pages, got ${plan.pageCount}`)
  assert.equal(plan.pages.length, plan.pageCount)
  assert.equal(plan.pages[0].range.startsWith('A1:'), true)
  assert.equal(plan.printArea[0], 'A1:L70')
  for (const page of plan.pages) {
    assert.ok(page.range.length > 0)
    assert.equal(page.area, 1)
  }
}
const fitted = await performEdit({
  filePath: many,
  operations: [{ op: 'pageSetup', sheet: '多页', fitToPage: true, fitToWidth: 1, fitToHeight: 1 }],
})
assert.equal(fitted.ok, true)
{
  const { workbook } = await open(many)
  const plan = printPlanForSheet(workbook, workbook.findSheet('多页'))
  assert.equal(plan.pageCount, 1)
  assert.equal(plan.pages[0].range, 'A1:L70')
  assert.equal(plan.scalePercent < 100, true)
  const read = readWorkbookRange(workbook, { sheet: '多页', range: 'A1:B2', include: ['pageSetup'] }, { path: many, bytes: 1, version: 'v' })
  assert.equal(read.pageSetup.fitToWidth, 1)
  assert.equal(read.pageSetup.fitToHeight, 1)
}

/* ------------------------------------------------------------------ */
/* charts                                                              */
/* ------------------------------------------------------------------ */

const chartsEdit = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'chart',
      sheet: '报表',
      chartType: 'column',
      title: '月度销量',
      anchor: 'F2',
      categories: 'A2:A4',
      series: [
        { name: '销量', values: 'B2:B4' },
        { name: '利润', values: 'C2:C4' },
      ],
      width: 600,
      height: 400,
    },
    {
      op: 'chart',
      sheet: '报表',
      chartType: 'pie',
      anchor: 'F20',
      categories: 'A2:A4',
      series: [{ name: '销量', values: 'B2:B4' }],
    },
  ],
})
assert.equal(chartsEdit.ok, true)
{
  const { bytes, workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  assert.equal(workbook.hasPart('xl/charts/chart1.xml'), true)
  assert.equal(workbook.hasPart('xl/charts/chart2.xml'), true)
  assert.equal(workbook.hasPart('xl/drawings/drawing1.xml'), true)
  assert.equal(workbook.contentTypesFor('xl/charts/chart1.xml'), 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
  assert.equal(workbook.contentTypesFor('xl/drawings/drawing1.xml'), 'application/vnd.openxmlformats-officedocument.drawing+xml')
  const drawingXml = workbook.textPart('xl/drawings/drawing1.xml')
  assert.equal((drawingXml.match(/<xdr:oneCellAnchor>/gu) ?? []).length, 2)
  assert.match(drawingXml, /<xdr:cNvPr id="2" name="Chart 1"\/>/u)
  assert.match(drawingXml, /<xdr:cNvPr id="3" name="Chart 2"\/>/u)
  const drawingRels = workbook.loadRels('xl/drawings/drawing1.xml')
  assert.equal(drawingRels.map.get('rId1').partName, 'xl/charts/chart1.xml')
  assert.equal(drawingRels.map.get('rId2').partName, 'xl/charts/chart2.xml')
  assert.match(drawingXml, /<c:chart xmlns:c="http:\/\/schemas.openxmlformats.org\/drawingml\/2006\/chart"[^>]*r:id="rId1"\/>/u)
  const sheetXml = workbook.textPart(sheet.partName)
  assert.equal((sheetXml.match(/<drawing\b/gu) ?? []).length, 1)
  const chart1 = workbook.textPart('xl/charts/chart1.xml')
  parseXml(chart1)
  assert.match(chart1, /<c:title>.*<a:t>月度销量<\/a:t>/u)
  assert.match(chart1, /<c:barChart><c:barDir val="col"\/><c:grouping val="clustered"\/>/u)
  assert.equal((chart1.match(/<c:ser>/gu) ?? []).length, 2)
  assert.match(chart1, /<c:f>'报表'!\$B\$2:\$B\$4<\/c:f>/u)
  assert.match(chart1, /<c:pt idx="0"><c:v>100<\/c:v><\/c:pt>/u)
  assert.match(chart1, /<c:strCache><c:ptCount val="3"\/><c:pt idx="0"><c:v>甲<\/c:v><\/c:pt>/u)
  assert.match(chart1, /<c:catAx><c:axId val="111111111"\/>/u)
  const chart2 = workbook.textPart('xl/charts/chart2.xml')
  parseXml(chart2)
  assert.match(chart2, /<c:pieChart><c:varyColors val="1"\/>/u)
  assert.doesNotMatch(chart2, /<c:catAx>/u)
  assert.equal(sheetMeta(workbook, sheet).charts, 2)
  assert.equal(workbook.featureCounts().charts, 2)
  assert.equal(workbook.featureCounts().drawings, 1)
  const meta = inspectWorkbook(workbook, { sheet: '报表' }, { path: file, bytes: bytes.length, version: 'v', extension: 'xlsx' })
  assert.equal(meta.summary.charts, 2)
  assert.equal(meta.sheets[0].charts, 2)
}

// Bar, line and area charts and reuse of the existing drawing.
const moreCharts = await performEdit({
  filePath: file,
  operations: [
    { op: 'chart', sheet: '报表', chartType: 'bar', anchor: 'F40', categories: 'A2:A4', series: [{ values: 'B2:B4' }] },
    { op: 'chart', sheet: '报表', chartType: 'line', anchor: 'F58', categories: 'A2:A4', series: [{ name: '利润', values: 'C2:C4' }] },
    { op: 'chart', sheet: '报表', chartType: 'area', anchor: 'F76', categories: 'A2:A4', series: [{ name: '销量', values: 'B2:B4' }] },
  ],
})
assert.equal(moreCharts.ok, true)
{
  const { workbook } = await open(file)
  const drawingXml = workbook.textPart('xl/drawings/drawing1.xml')
  assert.equal((drawingXml.match(/<xdr:oneCellAnchor>/gu) ?? []).length, 5)
  assert.match(workbook.textPart('xl/charts/chart3.xml'), /<c:barChart><c:barDir val="bar"\/>/u)
  assert.match(workbook.textPart('xl/charts/chart4.xml'), /<c:lineChart>/u)
  assert.match(workbook.textPart('xl/charts/chart5.xml'), /<c:areaChart>/u)
  assert.equal(workbook.loadRels('xl/drawings/drawing1.xml').map.size, 5)
  assert.equal(workbook.contentTypesFor('xl/charts/chart5.xml'), 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
}

// Invalid chart requests.
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', sheet: '报表', chartType: 'pie', series: [{ values: 'B2:B4' }, { values: 'C2:C4' }] }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', sheet: '报表', chartType: 'radar', series: [{ values: 'B2:B4' }] }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', sheet: '报表', chartType: 'column', series: [{ values: 'B2:C4' }] }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', sheet: '报表', chartType: 'column', categories: 'A2:A3', series: [{ values: 'B2:B4' }] }],
}), 'INVALID_OPERATION')

/* ------------------------------------------------------------------ */
/* sparklines                                                          */
/* ------------------------------------------------------------------ */

const sparkled = await performEdit({
  filePath: file,
  operations: [
    { op: 'sparkline', sheet: '报表', cell: 'G2', dataRange: 'B2:B4', type: 'column', markers: true, highPoint: true, seriesColor: '#4F81BD' },
    { op: 'sparkline', sheet: '报表', cell: 'G3', dataRange: 'C2:C4', type: 'line', markers: true },
    { op: 'sparkline', sheet: '报表', cell: 'G2', dataRange: 'B2:B4', type: 'winLoss' },
  ],
})
assert.equal(sparkled.ok, true)
{
  const { bytes, workbook } = await open(file)
  const sheet = workbook.findSheet('报表')
  const xml = workbook.textPart(sheet.partName)
  parseXml(xml)
  assert.match(xml, /<extLst><ext uri="\{05C60535-1F16-4fd2-B633-F4F36F0B64E0\}"><x14:sparklineGroups xmlns:x14="http:\/\/schemas.microsoft.com\/office\/spreadsheetml\/2009\/9\/main" xmlns:xm="http:\/\/schemas.microsoft.com\/office\/excel\/2006\/main">/u)
  assert.equal((xml.match(/<x14:sparklineGroup\b/gu) ?? []).length, 2)
  assert.equal((xml.match(/<x14:sparkline>/gu) ?? []).length, 2)
  assert.equal((xml.match(/<xm:sqref>G2<\/xm:sqref>/gu) ?? []).length, 1)
  assert.match(xml, /<x14:sparklineGroup type="winLoss"/u)
  assert.match(xml, /<x14:sparklineGroup type="line"/u)
  assert.match(xml, /<xm:f>'报表'!\$B\$2:\$B\$4<\/xm:f>/u)
  assert.equal(sheetMeta(workbook, sheet).sparklines, 2)
  const inspected = inspectWorkbook(workbook, {}, { path: file, bytes: bytes.length, version: 'v', extension: 'xlsx' })
  assert.equal(inspected.summary.sparklines, 2)
  // Existing chart parts and drawings are untouched by sparkline edits.
  assert.equal(workbook.hasPart('xl/drawings/drawing1.xml'), true)
  assert.equal(workbook.featureCounts().charts, 5)
}

await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'sparkline', sheet: '报表', cell: 'G5', dataRange: 'B2:C4' }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'sparkline', sheet: '报表', cell: 'G5', dataRange: 'B2:B4', type: 'radar' }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'sparkline', sheet: '报表', cell: 'not-a-cell', dataRange: 'B2:B4' }],
}), 'INVALID_OPERATION')

console.log('p2 content tests passed')
