import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { registerTools } from '../src/tools.js'
import { emptyWorkbookBuffer } from '../src/excel/create.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { readWorkbookRange } from '../src/excel/read.js'

const outputDir = path.join(path.dirname(fileURLToPath(import.meta.url)), 'output')
fs.mkdirSync(outputDir, { recursive: true })
const workdir = path.join(outputDir, `blocks-${Date.now()}`)
fs.mkdirSync(workdir, { recursive: true })

/* unit integration: preset + styleFrom + formatTable ---------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Design'), { filePath: 'design.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Design', range: 'A1:D5', values: [
      ['Region', 'Amount', 'Share', 'Date'],
      ['East', 100, 0.1, '2024-01-01'],
      ['West', 200, 0.2, '2024-01-02'],
      ['East', 150, 0.15, '2024-01-03'],
      ['West', 250, 0.25, '2024-01-04'],
    ] },
    { op: 'style', sheet: 'Design', range: 'A1:A1', style: { preset: 'header', bgColor: '#123456' } },
    { op: 'styleFrom', sheet: 'Design', range: 'F1:F2', from: 'A1' },
    { op: 'formatTable', sheet: 'Design', range: 'A1:D5', preset: 'finance', print: true, numberFormats: { C: '0.0%' } },
  ])
  const reopened = validatePackage(wb.save().buffer, ['Design'])
  const read = readWorkbookRange(reopened, {
    sheet: 'Design', range: 'A1:F5',
    include: ['formulas', 'merges', 'layout', 'pageSetup', 'tables'],
  }, { path: 'x', bytes: 1, version: 'v' })
  assert.equal(read.cellStyles.F1, read.cellStyles.F2, 'styleFrom copies the exact style index')
  assert.ok(read.styleDefs[String(read.cellStyles.A1)].font?.bold, 'formatTable applies the header preset')
  assert.equal(read.layout.freeze.cell, 'A2')
  assert.equal(read.layout.autoFilter, 'A1:D5')
  assert.equal(read.pageSetup.printArea, 'A1:D5')
  assert.equal(read.pageSetup.printTitles.rows, '1:1')
  assert.equal(read.styleDefs[String(read.cellStyles.C2)].numFmt, '0.0%', 'explicit numberFormats win')
  assert.equal(read.layout.columns.A.width > 8, true, 'formatTable gave the header columns usable widths')
}

/* tool integration: presets, table, CF, DV, chart and theme inspection --- */
{
  const dataPath = path.join(workdir, 'Report.xlsx')
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: dataPath })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:D5', values: [
      ['Region', 'Amount', 'Share', 'Date'],
      ['East', 100, 0.1, '2024-01-01'],
      ['West', 200, 0.2, '2024-01-02'],
      ['East', 150, 0.15, '2024-01-03'],
      ['West', 250, 0.25, '2024-01-04'],
    ] },
  ])
  fs.writeFileSync(dataPath, validatePackage(wb.save().buffer, ['Data']).save().buffer)

  const tools = []
  const ctx = {
    tools: { register(definition) { tools.push(definition); return () => {} } },
    get(name) {
      if (name === 'workingDirectory') return { ensure: async () => workdir }
      return undefined
    },
  }
  registerTools(ctx, { visualMode: 'off', audit: false, backup: false })
  const tool = name => tools.find(item => item.name === name)
  const edit = tool('xlsx_edit')
  const exec = { signal: new AbortController().signal }

  const first = await edit.execute({
    path: dataPath,
    operations: [
      { op: 'formatTable', sheet: 'Data', range: 'A1:D5', preset: 'business', print: true, numberFormats: { C: '0.0%' } },
      { op: 'styleFrom', sheet: 'Data', range: 'F1', from: 'A1' },
      { op: 'table', action: 'create', sheet: 'Data', name: 'SalesTable', range: 'A1:D5', style: 'TableStyleMedium2', showRowStripes: true },
      { op: 'append', sheet: 'Data', table: 'SalesTable', values: [['East', 300, 0.3, '2024-01-05']] },
      { op: 'conditionalFormat', sheet: 'Data', range: 'B2:B6', predicate: 'top10', rank: 2 },
      { op: 'conditionalFormat', sheet: 'Data', range: 'C2:C5', predicate: 'aboveAverage', style: { bgColor: '#E2EFDA' } },
      { op: 'conditionalFormat', sheet: 'Data', range: 'C2:C5', action: 'remove' },
      { op: 'conditionalFormat', sheet: 'Data', range: 'C2:C6', type: 'colorScale', colors: ['#F8696B', '#FFEB84', '#63BE7B'], thresholds: [{ type: 'min' }, { type: 'percent', value: 50 }, { type: 'max' }] },
      { op: 'dataValidation', sheet: 'Data', range: 'A2:A6', template: 'dropdown', source: ['East', 'West'] },
      { op: 'dataValidation', sheet: 'Data', range: 'D2:D6', template: 'dateRange', min: '2024-01-01', max: '2024-12-31' },
      { op: 'chart', sheet: 'Data', chartType: 'column', title: 'Amount by region', anchor: 'F2', width: 520, height: 300,
        categories: 'A2:A6', series: [{ name: 'Amount', values: 'B2:B6', color: '#4472C4' }],
        legend: 'none', showGridlines: true, dataLabels: { showValue: true, numFmt: '#,##0' }, yAxisTitle: 'Amount' },
    ],
  }, exec)
  assert.equal(first.ok, true, JSON.stringify(first.error ?? first))
  assert.ok(first.executedOperations.some(item => item.op === 'table'))
  assert.ok(first.executedOperations.some(item => item.op === 'formatTable'))

  const second = await edit.execute({
    path: dataPath,
    operations: [
      { op: 'chart', sheet: 'Data', action: 'update', chart: 1, legend: 'bottom', grouping: 'stacked', dataLabels: { showValue: true }, series: [{ color: '#ED7D31' }] },
    ],
  }, exec)
  assert.equal(second.ok, true, JSON.stringify(second.error ?? second))

  const bytes = fs.readFileSync(dataPath)
  const reopened = validatePackage(bytes, ['Data'])
  const inspect = await tool('xlsx_inspect').execute({ path: dataPath, include: ['summary', 'features', 'theme'] }, exec)
  assert.equal(inspect.summary.tables, 1)
  assert.equal(inspect.summary.charts, 1)
  assert.equal(inspect.theme.colors.accent1, '#4472C4')
  assert.equal(inspect.theme.defaults, true)

  const read = readWorkbookRange(reopened, {
    sheet: 'Data', range: 'A1:F6',
    include: ['formulas', 'layout', 'validation', 'conditionalFormats', 'tables', 'pageSetup'],
  }, { path: dataPath, bytes: bytes.length, version: 'v' })
  assert.deepEqual(read.values[5].slice(0, 4), ['East', 300, 0.3, '2024-01-05'])
  assert.equal(read.tables[0].name, 'SalesTable')
  assert.equal(read.tables[0].range, 'A1:D6')
  assert.equal(read.layout.autoFilter, 'A1:D6')
  assert.equal(read.validation.length, 2)
  assert.equal(read.validation.find(item => item.type === 'list').formula1, '"East,West"')
  const dateRule = read.validation.find(item => item.type === 'date')
  assert.equal(dateRule.operator, 'between')
  assert.equal(dateRule.formula1, '2024-01-01')
  assert.equal(dateRule.formula2, '2024-12-31')
  const cfTypes = read.conditionalFormats.flatMap(group => group.rules.map(rule => rule.type))
  assert.ok(cfTypes.includes('top10'))
  assert.ok(cfTypes.includes('colorScale'))
  assert.ok(!cfTypes.includes('aboveAverage'), 'remove deleted the aboveAverage rule')
  assert.equal(read.cellStyles.F1, read.cellStyles.A1, 'styleFrom works via the tool')

  const sheetXml = reopened.sheetText(reopened.findSheet('Data'))
  assert.ok(sheetXml.includes('<cfvo type="min"'))
  assert.ok(sheetXml.includes('<cfvo type="percent" val="50"'))
  assert.ok(sheetXml.includes('<cfvo type="max"'))
  assert.ok(sheetXml.includes('<tableParts count="1"'))
  const chartXml = reopened.textPart('xl/charts/chart1.xml')
  assert.ok(chartXml.includes('legendPos val="b"'))
  assert.ok(chartXml.includes('ED7D31'))
  assert.ok(chartXml.includes('showVal'))
  assert.ok(chartXml.includes('grouping val="stacked"'))
}

console.log('design / rules / table / chart tool integration tests passed')
