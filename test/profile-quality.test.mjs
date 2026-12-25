import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { emptyWorkbookBuffer } from '../src/excel/create.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { profileWorkbook } from '../src/excel/profile.js'
import { qualityWorkbook, formulaPattern } from '../src/excel/quality.js'
import { registerTools } from '../src/tools.js'

const outputDir = path.join(path.dirname(fileURLToPath(import.meta.url)), 'output')
fs.mkdirSync(outputDir, { recursive: true })
const workdir = path.join(outputDir, `profile-quality-${Date.now()}`)
fs.mkdirSync(workdir, { recursive: true })

function buildDataWorkbook() {
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: 'data.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:H5', values: [
      ['Order', 'Amount', 'Rate', 'Date', 'Code', 'Total', 'Check', 'CodeText'],
      ['A', 100, 0.1, '2024-01-01', 'x', null, null, '1001'],
      ['B', 200, 0.2, '2024-01-02', 'y', null, null, null],
      ['C', 300, 0.3, '2024-01-03', 'z', null, null, null],
      ['D', 400, 0.4, '2024-01-04', 'w', null, null, null],
    ] },
    { op: 'style', sheet: 'Data', range: 'C2:C5', style: { numFmt: '0.00%' } },
    { op: 'set', sheet: 'Data', range: 'F2:F5', formulas: [
      ['=B2*(1+C2)'], ['=B3*(1+C3)'], ['=B4+C4'], ['=B5*(1+C5)'],
    ] },
    { op: 'set', sheet: 'Data', range: 'G2', formulas: [['=1/0']] },
    { op: 'set', sheet: 'Data', range: 'G3', formulas: [['=IFERROR(1/0,"ok")']] },
    { op: 'set', sheet: 'Data', range: 'A6', values: [['Total']] },
    { op: 'set', sheet: 'Data', range: 'B6', formulas: [['=SUM(B2:B5)']] },
  ])
  return wb
}

/* profile: header, column types and data quality ------------------------- */
{
  const wb = buildDataWorkbook()
  const profile = profileWorkbook(wb, { sheet: 'Data' })
  const sheet = profile.sheets[0]
  assert.equal(sheet.primary.headerRow, 1)
  assert.equal(sheet.primary.range, 'A1:H6')
  assert.deepEqual(sheet.primary.headers, ['Order', 'Amount', 'Rate', 'Date', 'Code', 'Total', 'Check', 'CodeText'])
  assert.deepEqual(sheet.totalsRows, [6])
  const columns = sheet.candidates[0].columns
  const byHeader = Object.fromEntries(columns.map(column => [column.header, column]))
  assert.equal(byHeader.Amount.inferredType, 'integer')
  assert.equal(byHeader.Amount.role, 'measure')
  assert.equal(byHeader.Rate.inferredType, 'percentage')
  assert.equal(byHeader.Date.inferredType, 'date')
  assert.equal(byHeader.Date.dates.min, '2024-01-01')
  assert.equal(byHeader.Date.suggestedFormat, 'yyyy-mm-dd')
  assert.ok(byHeader.Order.nonEmpty >= 5)
  assert.ok(sheet.issues.some(issue => issue.code === 'NUMBERS_AS_TEXT' && issue.column === 'H'))
  assert.equal(byHeader.Total.formulaCount, 4, 'uncached formula-only data is not dropped as blank')
}

/* profile: duplicate and blank headers ----------------------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Dup'), { filePath: 'dup.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Dup', range: 'A1:C3', values: [
      ['Amount', 'Amount', ''],
      [1, 2, 3],
      [4, 5, 6],
    ] },
  ])
  const sheet = profileWorkbook(wb, { sheet: 'Dup' }).sheets[0]
  assert.ok(sheet.issues.some(issue => issue.code === 'DUPLICATE_HEADER'))
  assert.ok(sheet.issues.some(issue => issue.code === 'BLANK_HEADER' && issue.column === 'C'))
}

/* quality gate: blocking formula errors, consistency and data warnings ---- */
{
  const wb = buildDataWorkbook()
  const quality = qualityWorkbook(wb)
  assert.equal(quality.status, 'warn', 'builtin-only formula errors stay visible but are not authoritative block findings')
  assert.equal(quality.readyToDeliver, false)
  assert.ok(quality.findings.some(item => item.code === 'FORMULA_ERROR' && item.ref === 'G2'))
  assert.ok(quality.findings.some(item => item.code === 'FORMULA_INCONSISTENCY' && item.ref === 'F4'))
  assert.ok(quality.findings.some(item => item.code === 'NUMBERS_AS_TEXT' && item.column === 'H'))
  assert.equal(quality.checks.formulaValidity.status, 'pass')
  assert.equal(quality.checks.layout.estimated, true)
  assert.ok(quality.summary.formulasChecked >= 6)
  assert.equal(formulaPattern('=B2*(1+C2)', 2, 6), formulaPattern('=B9*(1+C9)', 9, 6))
}

/* tool wiring: xlsx_profile and delivery mode ---------------------------- */
{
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
  assert.ok(tool('xlsx_profile'), 'xlsx_profile is registered')

  const saved = validatePackage(buildDataWorkbook().save().buffer, ['Data']).save().buffer
  const dataPath = path.join(workdir, 'data.xlsx')
  fs.writeFileSync(dataPath, saved)
  const exec = { signal: new AbortController().signal }
  const profile = await tool('xlsx_profile').execute({ path: dataPath, sheet: 'Data' }, exec)
  assert.equal(profile.ok, true)
  assert.equal(profile.sheets[0].primary.headerRow, 1)
  assert.ok(profile.options.maxRows > 0)

  const delivery = await tool('xlsx_analyze').execute({ path: dataPath, mode: 'delivery' }, exec)
  assert.equal(delivery.ok, true)
  assert.equal(delivery.mode, 'delivery')
  assert.equal(delivery.delivery.status, 'warn')
  assert.ok(delivery.delivery.checks.visual.status === 'not-checked')
  assert.ok(delivery.delivery.notChecked.some(item => /visual/i.test(item)))
}

/* assertions and independent what-if cases -------------------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Calc'), { filePath: 'calc.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Calc', range: 'A1', values: [[10]] },
    { op: 'set', sheet: 'Calc', range: 'B1', values: [[2]] },
    { op: 'set', sheet: 'Calc', range: 'C1', formulas: [['=A1*B1']] },
  ])
  const calcPath = path.join(workdir, 'calc.xlsx')
  fs.writeFileSync(calcPath, validatePackage(wb.save().buffer, ['Calc']).save().buffer)
  const tools = []
  const ctx = {
    tools: { register(definition) { tools.push(definition); return () => {} } },
    get(name) {
      if (name === 'workingDirectory') return { ensure: async () => workdir }
      return undefined
    },
  }
  registerTools(ctx, { visualMode: 'off', audit: false, backup: false })
  const calc = tools.find(item => item.name === 'xlsx_calc')
  const exec = { signal: new AbortController().signal }
  const failed = await calc.execute({
    path: calcPath,
    assertions: [{ sheet: 'Calc', ref: 'C1', expected: 999 }],
  }, exec)
  assert.equal(failed.ok, true)
  assert.equal(failed.assertionStatus, 'failed')
  assert.equal(failed.assertions.results[0].actual, 20)
  const cases = await calc.execute({
    path: calcPath,
    cases: [
      {
        name: 'double input',
        overrides: [{ sheet: 'Calc', ref: 'A1', value: 20 }],
        assertions: [{ sheet: 'Calc', ref: 'C1', expected: 40 }],
      },
      {
        name: 'missing lookup value is an error',
        assertions: [
          { sheet: 'Calc', ref: 'C1', expected: 20, tolerance: 0.0001 },
          { sheet: 'Calc', ref: 'A1', expected: 10 },
        ],
      },
    ],
  }, exec)
  assert.equal(cases.assertionStatus, 'passed')
  assert.equal(cases.assertionSummary.total, 3)
  assert.equal(cases.cases[0].passed, 1)
  assert.equal(cases.cases[0].results[0].actual, 40)
  assert.equal(cases.whatIf, undefined, 'cases do not leak a top-level what-if')
}

console.log('profile / quality / assertion tests passed')
