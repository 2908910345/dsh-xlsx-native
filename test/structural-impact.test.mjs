import assert from 'node:assert/strict'
import fs from 'node:fs'
import { readZip, writeZip } from '../src/excel/zip.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyStructuralEdit } from '../src/excel/structure.js'
import { readWorkbookRange } from '../src/excel/read.js'

const richBuffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const file = { path: 'rich.xlsx', bytes: richBuffer.length, version: 'v' }

function applyRich(edit) {
  const workbook = openWorkbook(richBuffer, { filePath: 'rich.xlsx' })
  const sheet = workbook.listSheets().find(item => item.name === 'Sales')
  const stats = applyStructuralEdit(workbook, sheet, edit)
  const saved = workbook.save()
  const reopened = openWorkbook(saved.buffer, { filePath: 'rich-edited.xlsx' })
  return { stats, reopened }
}

const read = (workbook, sheet, range, include = ['formulas', 'merges', 'layout', 'tables']) =>
  readWorkbookRange(workbook, { sheet, range, include }, file)

const namesOf = workbook => Object.fromEntries(workbook.getDefinedNames().map(item => [item.name, item.text]))

const impactKeys = [
  'formulas', 'definedNames', 'tables', 'charts', 'pivotCaches', 'comments',
  'validations', 'conditionalFormats', 'hyperlinks', 'merges', 'filters',
]

/* Insert one row at the top: every reference on Sales moves down by one -- */
{
  const { stats, reopened } = applyRich({ axis: 'row', mode: 'insert', start: 1, count: 1 })

  assert.deepEqual(Object.keys(stats.impact).sort(), [...impactKeys].sort(), 'impact exposes every category')
  assert.deepEqual(stats.impact, {
    formulas: 42,          // 20 cell formulas * 2 refs + 2 cross-sheet refs on Dashboard
    definedNames: 4,
    tables: 1,
    charts: 5,             // 3 refs in chart1 + 2 in chart2
    pivotCaches: 0,
    comments: 0,           // rewriteComments scans the legacy shape; see limitation note
    validations: 1,
    conditionalFormats: 3, // two sqrefs + the cfRule expression formula
    hyperlinks: 1,
    merges: 1,
    filters: 2,            // worksheet autoFilter + table autoFilter
  })
  assert.equal(stats.refErrors, 0)
  assert.deepEqual(stats.risk, { hasRefErrors: false })
  assert.equal(stats.refs, 53, 'existing stats.refs accounting is unchanged')
  assert.ok(stats.warnings.some(warning => /translated 53 reference\(s\) in 6 package part\(s\)/u.test(warning)))

  const sales = read(reopened, 'Sales', 'A1:H5')
  assert.equal(sales.formulas.E4, '=C4*D4', 'cell formula shifts with the row')
  assert.equal(sales.layout.autoFilter, 'A3:G23', 'worksheet filter grows/shifts')
  assert.equal(sales.merged[0], 'A2:G2', 'merge moves down')
  assert.equal(sales.tables[0].range, 'A3:G23', 'table range moves down')

  const names = namesOf(reopened)
  assert.equal(names.TotalSales, 'Sales!$E$4:$E$23')
  assert.equal(names.NorthOnly, 'OFFSET(Sales!$A$4,0,0,20,7)')
  assert.equal(names.LocalRate, 'Sales!$D$3')
  assert.ok(reopened.textPart('xl/workbook.xml').includes("'Sales'!$A$3:$G$23"), 'hidden filter-database name shifts')

  const sheetXml = reopened.textPart('xl/worksheets/sheet1.xml')
  assert.ok(sheetXml.includes('sqref="E4:E23"'), 'color-scale conditional format range shifts')
  assert.ok(sheetXml.includes('sqref="G4:G23"'), 'expression conditional format range shifts')
  assert.ok(sheetXml.includes('G4&gt;0.7'), 'expression conditional format formula shifts')
  assert.ok(sheetXml.includes('sqref="A4:A23"'), 'data validation range shifts')
  assert.ok(/<hyperlink[^>]*ref="A3"/u.test(sheetXml), 'hyperlink anchor shifts')
  assert.ok(reopened.textPart('xl/charts/chart1.xml').includes("'Sales'!$E$4:$E$13"), 'chart series shifts')
  assert.ok(reopened.textPart('xl/charts/chart1.xml').includes("'Sales'!$B$4:$B$13"), 'chart categories shift')
  assert.ok(reopened.textPart('xl/charts/chart2.xml').includes("'Sales'!$E$4:$E$13"), 'chart sheet series shifts')
  assert.ok(reopened.textPart('xl/charts/chart2.xml').includes("'Sales'!E3"), 'chart title reference shifts')
}

/* Delete column C: every C3*D3 formula turns into #REF!*C3 ---------------- */
{
  const { stats, reopened } = applyRich({ axis: 'col', mode: 'delete', start: 3, count: 1 })
  assert.deepEqual(stats.impact, {
    formulas: 42, definedNames: 4, tables: 1, charts: 5, pivotCaches: 0, comments: 0,
    validations: 1, conditionalFormats: 3, hyperlinks: 0, merges: 1, filters: 2,
  })
  assert.equal(stats.refErrors, 20, '20 surviving cell formulas reference the deleted column')
  assert.deepEqual(stats.risk, { hasRefErrors: true })

  const sales = read(reopened, 'Sales', 'A1:E3')
  assert.equal(sales.formulas.D3, '=#REF!*C3')
  const names = namesOf(reopened)
  assert.equal(names.TotalSales, 'Sales!$D$3:$D$22')
}

/* Delete column A: names, validation, hyperlink and formula break -------- */
{
  const { stats, reopened } = applyRich({ axis: 'col', mode: 'delete', start: 1, count: 1 })
  assert.deepEqual(stats.impact, {
    formulas: 42, definedNames: 4, tables: 1, charts: 5, pivotCaches: 0, comments: 0,
    validations: 1, conditionalFormats: 3, hyperlinks: 1, merges: 1, filters: 2,
  })
  // 1 defined name (NorthOnly) + 1 validation sqref (dropped) + 1 hyperlink
  // anchor (removed) + 1 Dashboard formula (COUNTA(Sales!A3:A22)).
  assert.equal(stats.refErrors, 4)
  assert.deepEqual(stats.risk, { hasRefErrors: true })
  const names = namesOf(reopened)
  assert.ok(names.NorthOnly.includes('#REF!'), 'local defined name records #REF!')
  const sheetXml = reopened.textPart('xl/worksheets/sheet1.xml')
  assert.ok(!sheetXml.includes('<dataValidation '), 'validation whose whole sqref was deleted is removed')
  assert.ok(!sheetXml.includes('sqref="A3:A22"'))
  assert.ok(!sheetXml.includes('<hyperlinks'), 'hyperlink whose only anchor was deleted is removed')
  assert.ok(reopened.textPart('xl/worksheets/sheet3.xml').includes('Sales!#REF!'), 'cross-sheet formula records #REF!')
}

/* Delete row 3: cfRule formula and local name point at the deleted row ---- */
{
  const { stats, reopened } = applyRich({ axis: 'row', mode: 'delete', start: 3, count: 1 })
  assert.deepEqual(stats.impact, {
    formulas: 40, definedNames: 4, tables: 1, charts: 5, pivotCaches: 0, comments: 0,
    validations: 1, conditionalFormats: 3, hyperlinks: 0, merges: 0, filters: 2,
  })
  // NorthOnly (Sales!$A$3) and the cfRule expression (G3>0.7) both become #REF!.
  assert.equal(stats.refErrors, 2)
  assert.deepEqual(stats.risk, { hasRefErrors: true })
  const names = namesOf(reopened)
  assert.equal(names.NorthOnly, 'OFFSET(Sales!#REF!,0,0,20,7)')
  const sheetXml = reopened.textPart('xl/worksheets/sheet1.xml')
  assert.ok(sheetXml.includes('#REF!&gt;0.7'), 'conditional format formula records #REF!')
  assert.ok(sheetXml.includes('sqref="G3:G21"'), 'conditional format range shrinks')
  const sales = read(reopened, 'Sales', 'A1:H4')
  assert.equal(sales.formulas.E3, '=C3*D3', 'surviving formula follows its shifted row')
  assert.equal(sales.layout.autoFilter, 'A2:G21')
}

/* Pivot cache source range: adjusted on insert, #REF! risk on deletion ---- */
{
  const zip = readZip(richBuffer)
  const pivotName = 'xl/pivotCache/pivotCacheDefinition1.xml'
  const pivotXml = '<?xml version="1.0"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A2:G22" sheet="Sales"/></cacheSource></pivotCacheDefinition>'
  zip.entries.set(pivotName, { name: pivotName, data: Buffer.from(pivotXml, 'utf8'), method: 8, externalAttrs: 0 })
  zip.order.push(pivotName)
  const buffer = writeZip(zip)

  const inserted = openWorkbook(buffer, { filePath: 'rich-pivot.xlsx' })
  const sheet = inserted.listSheets().find(item => item.name === 'Sales')
  const insertStats = applyStructuralEdit(inserted, sheet, { axis: 'row', mode: 'insert', start: 1, count: 1 })
  assert.equal(insertStats.impact.pivotCaches, 1)
  assert.equal(insertStats.refErrors, 0)
  assert.deepEqual(insertStats.risk, { hasRefErrors: false })
  assert.ok(insertStats.warnings.some(warning => warning.includes('adjusted 1 pivot-cache source range(s)')))
  const saved = inserted.save()
  const savedZip = readZip(saved.buffer)
  assert.ok(savedZip.entries.get(pivotName).data.toString('utf8').includes('ref="A3:G23"'), 'pivot source range shifts')

  const deleted = openWorkbook(buffer, { filePath: 'rich-pivot.xlsx' })
  const salesSheet = deleted.listSheets().find(item => item.name === 'Sales')
  const deleteStats = applyStructuralEdit(deleted, salesSheet, { axis: 'row', mode: 'delete', start: 2, count: 21 })
  assert.equal(deleteStats.impact.pivotCaches, 1)
  assert.ok(deleteStats.refErrors > 0)
  assert.deepEqual(deleteStats.risk, { hasRefErrors: true })
}

console.log('structural impact tests passed')
