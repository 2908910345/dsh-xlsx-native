import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { performCreate } from '../src/excel/create.js'
import { performEdit } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { sheetMeta } from '../src/excel/sheet.js'
import { parseXml, localName, child, children, attr } from '../src/excel/xml.js'
import { XlsxError } from '../src/excel/errors.js'

const workdir = await fs.mkdtemp(path.join(os.tmpdir(), 'xlsx-charts-advanced-'))
const file = path.join(workdir, 'charts.xlsx')

async function open(target = file) {
  const bytes = await fs.readFile(target)
  return { bytes, workbook: openWorkbook(bytes, { filePath: target }) }
}

async function expectCode(fn, code) {
  await assert.rejects(async () => fn(), error => error instanceof XlsxError && error.code === code)
}

function count(xml, pattern) {
  return (xml.match(pattern) ?? []).length
}

/* ------------------------------------------------------------------ */
/* create: legacy output and advanced fields                           */
/* ------------------------------------------------------------------ */

const created = await performCreate({
  filePath: file,
  overwrite: true,
  sheets: ['Data', 'Dashboard'],
  operations: [{
    op: 'set',
    sheet: 'Data',
    range: 'A1:D4',
    values: [
      ['Month', 'Sales', 'Cost', 'Profit'],
      ['Jan', 100, 60, 40],
      ['Feb', 150, 90, 60],
      ['Mar', 120, 70, 50],
    ],
  }],
})
assert.equal(created.ok, true)

// Chart 1 deliberately uses only the legacy fields to pin the old XML shape.
// Chart 2: styled line. Chart 3: pie with labels/legend none.
// Chart 4: combo column + secondary-axis line. Chart 5: percent-stacked area.
const added = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'chart',
      sheet: 'Dashboard',
      chartType: 'column',
      title: 'Monthly Sales',
      anchor: 'F2',
      categories: 'Data!A2:A4',
      series: [
        { name: 'Sales', values: 'Data!B2:B4' },
        { name: 'Profit', values: 'Data!D2:D4' },
      ],
      width: 600,
      height: 400,
    },
    {
      op: 'chart',
      sheet: 'Dashboard',
      chartType: 'line',
      title: 'Trend',
      anchor: 'F22',
      categories: 'Data!A2:A4',
      series: [{
        name: 'Sales <&>',
        values: 'Data!B2:B4',
        color: 'orange',
        dataLabels: { showValue: true, showSeriesName: true, position: 'top' },
      }],
      smooth: true,
      legend: 'left',
      showGridlines: false,
      dataLabels: false,
    },
    {
      op: 'chart',
      sheet: 'Dashboard',
      chartType: 'pie',
      anchor: 'F42',
      categories: 'Data!A2:A4',
      series: [{ name: 'Sales', values: 'Data!B2:B4', color: '#70AD47' }],
      dataLabels: { showCategoryName: true, showValue: true, position: 'bestFit', numFmt: '0.0' },
      legend: 'right',
    },
    {
      op: 'chart',
      sheet: 'Dashboard',
      chartType: 'column',
      title: 'Combo',
      anchor: 'M2',
      categories: 'Data!A2:A4',
      series: [
        { name: 'Sales', values: 'Data!B2:B4', color: '#4472C4' },
        {
          name: 'Profit',
          values: 'Data!D2:D4',
          type: 'line',
          axis: 'secondary',
          color: 'green',
          smooth: true,
        },
      ],
      yAxisNumFmt: '#,##0',
    },
    {
      op: 'chart',
      sheet: 'Dashboard',
      chartType: 'area',
      title: 'Share',
      anchor: 'M22',
      categories: 'Data!A2:A4',
      series: [
        { name: 'Sales', values: 'Data!B2:B4', color: '#FFC000' },
        { name: 'Cost', values: 'Data!C2:C4', color: '#ED7D31' },
      ],
      grouping: 'percentStacked',
      legend: 'top',
    },
  ],
})
assert.equal(added.ok, true)

{
  const { workbook } = await open()
  for (const part of ['xl/charts/chart1.xml', 'xl/charts/chart2.xml', 'xl/charts/chart3.xml', 'xl/charts/chart4.xml', 'xl/charts/chart5.xml']) {
    assert.equal(workbook.hasPart(part), true, `${part} must exist`)
    parseXml(workbook.textPart(part))
  }
  // Legacy chart shape stays byte-for-byte compatible for these key fragments.
  const legacy = workbook.textPart('xl/charts/chart1.xml')
  assert.match(legacy, /<c:barChart><c:barDir val="col"\/><c:grouping val="clustered"\/><c:varyColors val="0"\/>/u)
  assert.match(legacy, /<c:legend><c:legendPos val="r"\/><c:layout\/><c:overlay val="0"\/><\/c:legend>/u)
  assert.equal(legacy.includes('<c:spPr>'), false, 'legacy series without color must not gain spPr')
  assert.equal(count(legacy, /<c:ser>/gu), 2)
  assert.match(legacy, /<c:f>Data!\$B\$2:\$B\$4<\/c:f>/u)

  // Styled line chart: series color, smooth series override, labels, legend and gridlines.
  const line = workbook.textPart('xl/charts/chart2.xml')
  assert.match(line, /<a:srgbClr val="FFA500"\/>/u)
  assert.match(line, /<c:smooth val="1"\/>/u)
  assert.match(line, /<c:legendPos val="l"\/>/u)
  assert.equal(line.includes('<c:majorGridlines'), false)
  assert.match(line, /<c:v>Sales &lt;&amp;&gt;<\/c:v>/u)
  assert.match(line, /<c:dLbls><c:dLblPos val="t"\/><c:showLegendKey val="0"\/><c:showVal val="1"\/><c:showCatName val="0"\/><c:showSerName val="1"\/><\/c:dLbls>/u)

  // Pie labels, number format and series fill.
  const pie = workbook.textPart('xl/charts/chart3.xml')
  assert.match(pie, /<c:pieChart><c:varyColors val="1"\/>/u)
  assert.match(pie, /<a:srgbClr val="70AD47"\/>/u)
  assert.match(pie, /<c:dLbls><c:numFmt formatCode="0\.0" sourceLinked="0"\/><c:dLblPos val="bestFit"\/>/u)
  assert.match(pie, /<c:showCatName val="1"\/>/u)

  // Combo plot: bar primary axis plus line on secondary value axis.
  const combo = workbook.textPart('xl/charts/chart4.xml')
  assert.match(combo, /<c:barChart>/u)
  assert.match(combo, /<c:lineChart>/u)
  assert.match(combo, /<c:valAx><c:axId val="333333333"\/>/u)
  assert.match(combo, /<c:axPos val="r"\/>/u)
  assert.match(combo, /<c:axId val="111111111"\/><c:axId val="333333333"\/>/u)
  assert.match(combo, /<c:smooth val="1"\/>/u)
  assert.match(combo, /<a:srgbClr val="008000"\/>/u)

  const area = workbook.textPart('xl/charts/chart5.xml')
  assert.match(area, /<c:areaChart><c:grouping val="percentStacked"\/>/u)
  assert.match(area, /<c:legendPos val="t"\/>/u)
  assert.equal(sheetMeta(workbook, workbook.findSheet('Dashboard')).charts, 5)
  const drawing = workbook.textPart('xl/drawings/drawing1.xml')
  parseXml(drawing)
  assert.equal(count(drawing, /<xdr:graphicFrame\b/gu), 5)
}

/* ------------------------------------------------------------------ */
/* update: selective mutation of existing chart XML                    */
/* ------------------------------------------------------------------ */

const updated = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'chart',
      action: 'update',
      sheet: 'Dashboard',
      chart: 1,
      title: 'New <Title> & More',
      legend: 'bottom',
      grouping: 'stacked',
      showGridlines: false,
      xAxisTitle: 'Month',
      yAxisTitle: 'Amount',
      yAxisMin: 0,
      yAxisMax: 300,
      yAxisNumFmt: '#,##0',
      xAxisNumFmt: '@',
      gapWidth: 80,
      overlap: 50,
      dataLabels: { showValue: true, showCategoryName: true, position: 'outsideEnd', numFmt: '0.0' },
      series: [
        { color: '#FF0000', dataLabels: { showValue: true, showSeriesName: true } },
        { color: 'navy' },
      ],
    },
    {
      op: 'chart',
      action: 'update',
      sheet: 'Dashboard',
      chart: 2,
      title: 'Updated Trend',
      smooth: true,
      series: [{ color: '#112233' }],
    },
    {
      op: 'chart',
      action: 'update',
      sheet: 'Dashboard',
      chart: 3,
      title: 'Updated Pie',
      legend: 'none',
      dataLabels: false,
      series: [{ color: '#AABBCC' }],
    },
    {
      op: 'chart',
      action: 'update',
      sheet: 'Dashboard',
      chart: 4,
      legend: 'left',
      series: [
        { type: 'bar', color: '#AA0000' },
        { type: 'area', axis: 'secondary', color: '#00AA00' },
      ],
    },
    {
      op: 'chart',
      action: 'update',
      sheet: 'Dashboard',
      chart: 5,
      grouping: 'stacked',
      gapWidth: 120,
      overlap: 10,
    },
  ],
})
assert.equal(updated.ok, true)

{
  const { workbook } = await open()
  const chart1 = workbook.textPart('xl/charts/chart1.xml')
  parseXml(chart1)
  assert.match(chart1, /<a:t>New &lt;Title&gt; &amp; More<\/a:t>/u)
  assert.equal(chart1.includes('<c:legendPos val="b"/>'), true)
  assert.equal(count(chart1, /<c:legend>/gu), 1, 'legend must be updated, not duplicated')
  assert.match(chart1, /<c:barChart><c:barDir val="col"\/><c:grouping val="stacked"\/>/u)
  assert.match(chart1, /<c:gapWidth val="80"\/><c:overlap val="50"\/>/u)
  assert.equal(chart1.includes('<c:majorGridlines'), false)
  assert.match(chart1, /<a:t>Month<\/a:t>/u)
  assert.match(chart1, /<a:t>Amount<\/a:t>/u)
  assert.match(chart1, /<c:scaling><c:orientation val="minMax"\/><c:max val="300"\/><c:min val="0"\/><\/c:scaling>/u)
  assert.match(chart1, /<c:numFmt formatCode="#,##0" sourceLinked="0"\/>/u)
  assert.match(chart1, /<c:numFmt formatCode="@" sourceLinked="0"\/>/u)
  assert.equal(count(chart1, /<c:spPr>/gu), 2)
  assert.equal(count(chart1, /<c:dLbls>/gu), 2)
  assert.match(chart1, /<a:srgbClr val="FF0000"\/>/u)
  assert.match(chart1, /<a:srgbClr val="000080"\/>/u)
  const chartSpace = parseXml(chart1).children.find(node => node.type === 'element')
  const plotNodes = children(child(chartSpace, 'chart'), 'plotArea')
  const sers = children(plotNodes[0], 'barChart')
  // DOM sanity: exactly two series and one dLbls per series.
  const serNodes = children(sers[0], 'ser')
  assert.equal(serNodes.length, 2)
  for (const ser of serNodes) {
    assert.equal(children(ser, 'dLbls').length, 1)
    assert.equal(children(ser, 'spPr').length, 1)
  }
  assert.match(chart1, /<c:numFmt formatCode="0\.0" sourceLinked="0"\/><c:dLblPos val="outEnd"\/><c:showLegendKey val="0"\/><c:showVal val="1"\/><c:showCatName val="1"\/><c:showSerName val="0"\/>/u)
  assert.match(chart1, /<c:dLbls><c:showLegendKey val="0"\/><c:showVal val="1"\/><c:showCatName val="0"\/><c:showSerName val="1"\/><\/c:dLbls>/u)

  const chart2 = workbook.textPart('xl/charts/chart2.xml')
  assert.match(chart2, /<a:t>Updated Trend<\/a:t>/u)
  assert.match(chart2, /<a:srgbClr val="112233"\/>/u)
  assert.equal(count(chart2, /<c:spPr>/gu), 1)
  assert.equal(count(chart2, /<c:smooth\b/gu), 1)

  const chart3 = workbook.textPart('xl/charts/chart3.xml')
  parseXml(chart3)
  assert.match(chart3, /<a:t>Updated Pie<\/a:t>/u)
  assert.equal(chart3.includes('<c:legend>'), false)
  assert.equal(chart3.includes('<c:dLbls>'), false)
  assert.match(chart3, /<a:srgbClr val="AABBCC"\/>/u)

  const combo = workbook.textPart('xl/charts/chart4.xml')
  parseXml(combo)
  assert.match(combo, /<c:barChart><c:barDir val="bar"\/>/u)
  assert.match(combo, /<c:areaChart>/u)
  assert.equal(combo.includes('<c:lineChart>'), false)
  assert.match(combo, /<c:areaChart><c:grouping val="standard"\/><c:varyColors val="0"\/><c:ser>/u)
  assert.match(combo, /<c:axId val="111111111"\/><c:axId val="333333333"\/>/u)
  assert.equal(count(combo, /<c:valAx>/gu), 2)
  assert.equal(count(combo, /<c:catAx>/gu), 1)
  assert.match(combo, /<c:legendPos val="l"\/>/u)

  const area = workbook.textPart('xl/charts/chart5.xml')
  assert.match(area, /<c:grouping val="stacked"\/>/u)
  assert.match(area, /<c:gapWidth val="120"\/><c:overlap val="10"\/>/u)

  // Unrelated fields survive updates: chart2 still has its title while chart4 still references Data!D.
  assert.match(chart2, /<c:f>Data!\$B\$2:\$B\$4<\/c:f>/u)
  assert.match(combo, /<c:f>Data!\$D\$2:\$D\$4<\/c:f>/u)
}

// Partial update: only the requested title changes; earlier colors/labels stay.
const partial = await performEdit({
  filePath: file,
  operations: [{
    op: 'chart',
    action: 'update',
    sheet: 'Dashboard',
    chart: 1,
    title: 'Only Title',
  }],
})
assert.equal(partial.ok, true)
{
  const { workbook } = await open()
  const chart1 = workbook.textPart('xl/charts/chart1.xml')
  assert.match(chart1, /<a:t>Only Title<\/a:t>/u)
  assert.match(chart1, /<a:srgbClr val="FF0000"\/>/u)
  assert.match(chart1, /<c:grouping val="stacked"\/>/u)
  assert.equal(count(chart1, /<c:dLbls>/gu), 2)
}

// Series data edits replace the reference and cached values without touching styling.
const dataUpdated = await performEdit({
  filePath: file,
  operations: [{
    op: 'chart',
    action: 'update',
    sheet: 'Dashboard',
    chart: 5,
    series: [{ name: 'Renamed Sales', values: 'Data!C2:C4', categories: 'Data!A2:A4' }],
  }],
})
assert.equal(dataUpdated.ok, true)
{
  const { workbook } = await open()
  const area = workbook.textPart('xl/charts/chart5.xml')
  parseXml(area)
  assert.match(area, /<c:tx><c:v>Renamed Sales<\/c:v><\/c:tx>/u)
  assert.match(area, /<c:f>Data!\$C\$2:\$C\$4<\/c:f>/u)
  assert.match(area, /<c:pt idx="0"><c:v>60<\/c:v><\/c:pt>/u)
  assert.match(area, /<c:pt idx="0"><c:v>Jan<\/c:v><\/c:pt>/u)
  assert.match(area, /<c:grouping val="stacked"\/>/u)
  assert.match(area, /<a:srgbClr val="FFC000"\/>/u)
  assert.equal(count(area, /<c:cat>/gu), 2)
}

// Updating a chart loaded from a fixture that uses a default namespace and
// rich unknown markup keeps unrelated series/title structures in the part.
const fixture = fileURLToPath(new URL('./fixtures/rich.xlsx', import.meta.url))
const fixtureCopy = path.join(workdir, 'rich-copy.xlsx')
await fs.copyFile(fixture, fixtureCopy)
const fixtureOriginal = openWorkbook(await fs.readFile(fixtureCopy), { filePath: fixtureCopy })
const beforeChart1 = fixtureOriginal.textPart('xl/charts/chart1.xml')
const fixtureUpdated = await performEdit({
  filePath: fixtureCopy,
  operations: [{
    op: 'chart',
    action: 'update',
    sheet: 'Sales',
    chart: 1,
    title: 'Updated fixture chart',
    series: [{ color: '#123456' }],
  }],
})
assert.equal(fixtureUpdated.ok, true)
{
  const { workbook } = await open(fixtureCopy)
  const afterChart1 = workbook.textPart('xl/charts/chart1.xml')
  parseXml(afterChart1)
  assert.match(afterChart1, /<a:t>Updated fixture chart<\/a:t>/u)
  assert.match(afterChart1, /<a:srgbClr val="123456"\/>/u)
  assert.equal(afterChart1.includes('<chartSpace xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart">'), true)
  assert.match(afterChart1, /<f>'Sales'!\$E\$3:\$E\$12<\/f>/u)
  assert.equal(beforeChart1.includes('<spPr>'), true)
}

/* ------------------------------------------------------------------ */
/* delete and error paths                                              */
/* ------------------------------------------------------------------ */

await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', action: 'update', sheet: 'Dashboard', chart: 99, title: 'x' }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 99 }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 0 }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', action: 'move', sheet: 'Dashboard', chart: 1 }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{
    op: 'chart',
    sheet: 'Dashboard',
    chartType: 'column',
    categories: 'Data!A2:A4',
    series: [{ values: 'Data!B2:B4', color: 'not-a-real-color' }],
  }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{
    op: 'chart',
    sheet: 'Dashboard',
    chartType: 'column',
    categories: 'Data!A2:A4',
    series: [{ values: 'Data!B2:B4', smooth: true }],
  }],
}), 'INVALID_OPERATION')
await expectCode(() => performEdit({
  filePath: file,
  operations: [{ op: 'chart', sheet: 'Dashboard', chartType: 'pie', categories: 'Data!A2:A4', series: [{ values: 'Data!B2:B4', type: 'line' }] }],
}), 'INVALID_OPERATION')

const deleted = await performEdit({
  filePath: file,
  operations: [{ op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 2 }],
})
assert.equal(deleted.ok, true)
{
  const { workbook } = await open()
  assert.equal(workbook.hasPart('xl/charts/chart2.xml'), false, 'deleted chart part must be removed')
  assert.equal(workbook.hasPart('xl/charts/chart1.xml'), true)
  assert.equal(workbook.hasPart('xl/charts/chart3.xml'), true)
  assert.equal(workbook.hasPart('xl/charts/chart4.xml'), true)
  assert.equal(workbook.hasPart('xl/charts/chart5.xml'), true)
  assert.equal(workbook.contentTypes.overrides.has('/xl/charts/chart2.xml'), false)
  const drawing = workbook.textPart('xl/drawings/drawing1.xml')
  parseXml(drawing)
  assert.equal(count(drawing, /<xdr:graphicFrame\b/gu), 4)
  assert.equal(workbook.loadRels('xl/drawings/drawing1.xml').map.size, 4)
  assert.equal(sheetMeta(workbook, workbook.findSheet('Dashboard')).charts, 4)
  assert.equal(workbook.featureCounts().charts, 4)
  for (const name of [...workbook.entries.keys()].filter(n => n.endsWith('.rels') || n.endsWith('.xml'))) {
    if (name.startsWith('xl/charts/') || name.startsWith('xl/drawings/') || name === '[Content_Types].xml') {
      parseXml(workbook.getPart(name))
    }
  }
}

// After deleting chart 2, the old chart 3 is now chart index 2 and can be updated.
const afterDelete = await performEdit({
  filePath: file,
  operations: [
    { op: 'chart', action: 'update', sheet: 'Dashboard', chart: 2, title: 'Now second' },
    { op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 1 },
  ],
})
assert.equal(afterDelete.ok, true)
{
  const { workbook } = await open()
  assert.equal(workbook.hasPart('xl/charts/chart1.xml'), false)
  assert.match(workbook.textPart('xl/charts/chart3.xml'), /<a:t>Now second<\/a:t>/u)
  assert.equal(sheetMeta(workbook, workbook.findSheet('Dashboard')).charts, 3)
  assert.equal(count(workbook.textPart('xl/drawings/drawing1.xml'), /<xdr:graphicFrame\b/gu), 3)
}

// Delete the remaining charts; the workbook remains valid with 0 charts.
const cleared = await performEdit({
  filePath: file,
  operations: [
    { op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 1 },
    { op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 1 },
    { op: 'chart', action: 'delete', sheet: 'Dashboard', chart: 1 },
  ],
})
assert.equal(cleared.ok, true)
{
  const { workbook } = await open()
  assert.equal(sheetMeta(workbook, workbook.findSheet('Dashboard')).charts, 0)
  assert.equal(workbook.featureCounts().charts, 0)
  const drawing = workbook.textPart('xl/drawings/drawing1.xml')
  parseXml(drawing)
  assert.equal(drawing.includes('graphicFrame'), false)
  assert.equal(workbook.loadRels('xl/drawings/drawing1.xml').map.size, 0)
  for (const name of [...workbook.entries.keys()].filter(n => n.startsWith('xl/charts/'))) {
    assert.fail(`orphan chart part remained: ${name}`)
  }
}

console.log('advanced chart tests passed')
