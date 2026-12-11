import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { readWorkbookRange, inspectWorkbook } from '../src/excel/read.js'

const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const outputDir = new URL('./output/', import.meta.url)
fs.mkdirSync(outputDir, { recursive: true })

const fresh = () => openWorkbook(buffer, { filePath: 'rich.xlsx' })
const read = (wb, sheet, range, include = ['formulas', 'merges', 'layout', 'tables']) =>
  readWorkbookRange(wb, { sheet, range, include }, { path: 'x', bytes: 1, version: 'v' })

function commit(workbook, operations, name) {
  const applied = applyOperations(workbook, operations)
  const saved = workbook.save()
  const reopened = validatePackage(saved.buffer, ['Sales', 'Data'])
  fs.writeFileSync(new URL(name, outputDir), saved.buffer)
  return { applied, reopened, saved }
}

/* Insert one row before the first data row ----------------------------- */
{
  const wb = fresh()
  const { applied, reopened } = commit(wb, [{ op: 'insertRows', sheet: 'Sales', rows: '3' }], 'struct-insert-row.xlsx')
  assert.equal(applied.structural, 1)
  assert.ok(applied.warnings.some(warning => /translated \d+ reference/u.test(warning)))

  const sales = read(reopened, 'Sales', 'A1:H6')
  assert.equal(sales.values[0][0], 'Quarterly sales report')
  assert.equal(sales.values[1][0], 'Region', 'header row stays on row 2')
  assert.equal(sales.values[2][0], null, 'inserted row is empty')
  assert.equal(sales.values[3][0], 'North')
  assert.equal(sales.formulas.E4, '=C4*D4', 'formula follows its row')
  assert.equal(sales.formulas.E3, undefined)
  assert.equal(sales.layout.autoFilter, 'A2:G23', 'filter range grows with the table')
  assert.equal(sales.layout.freeze.cell, 'B3', 'freeze pane is independent of rows')
  assert.equal(sales.merged[0], 'A1:G1', 'title merge above the insertion point is untouched')
  assert.equal(sales.tables[0].range, 'A2:G23', 'table range grows')

  const names = Object.fromEntries(reopened.getDefinedNames().map(item => [item.name, item.text]))
  assert.equal(names.TotalSales, 'Sales!$E$4:$E$23')
  assert.equal(names.NorthOnly, 'OFFSET(Sales!$A$4,0,0,20,7)')
  assert.equal(names.LocalRate, 'Sales!$D$2')
  assert.equal(reopened.featureCounts().charts, 2)
  assert.equal(reopened.featureCounts().comments, 2)

  const chart = reopened.textPart('xl/charts/chart1.xml')
  assert.ok(chart.includes("'Sales'!$E$4:$E$13"), 'chart series grows with the data')
}

/* Delete a data row ----------------------------------------------------- */
{
  const wb = fresh()
  const { reopened } = commit(wb, [{ op: 'deleteRows', sheet: 'Sales', rows: '3' }], 'struct-delete-row.xlsx')
  const sales = read(reopened, 'Sales', 'A1:H4')
  assert.equal(sales.values[2][0], 'South', 'the next row moves up')
  assert.equal(sales.formulas.E3, '=C3*D3')
  assert.equal(sales.layout.autoFilter, 'A2:G21')
  assert.equal(sales.tables[0].range, 'A2:G21')
  const names = Object.fromEntries(reopened.getDefinedNames().map(item => [item.name, item.text]))
  assert.equal(names.TotalSales, 'Sales!$E$3:$E$21')
  assert.equal(names.NorthOnly, 'OFFSET(Sales!#REF!,0,0,20,7)')
  const chart = reopened.textPart('xl/charts/chart1.xml')
  assert.ok(chart.includes("'Sales'!$E$3:$E$11"))
}

/* Insert a column ------------------------------------------------------- */
{
  const wb = fresh()
  const { reopened } = commit(wb, [{ op: 'insertColumns', sheet: 'Sales', columns: 'B' }], 'struct-insert-col.xlsx')
  const sales = read(reopened, 'Sales', 'A1:H3')
  assert.equal(sales.values[1][0], 'Region')
  assert.equal(sales.values[1][1], null, 'inserted column is empty')
  assert.equal(sales.values[1][2], 'Product')
  assert.equal(sales.formulas.F3, '=D3*E3', 'column references shift right')
  assert.equal(sales.layout.autoFilter, 'A2:H22')
  assert.equal(sales.merged[0], 'A1:H1', 'a merge crossing the insertion grows')
  assert.equal(sales.tables[0].range, 'A2:H22')
  assert.equal(sales.tables[0].columns.length, 8, 'the table gains a column')
  const names = Object.fromEntries(reopened.getDefinedNames().map(item => [item.name, item.text]))
  assert.equal(names.TotalSales, 'Sales!$F$3:$F$22')
  assert.equal(names.LocalRate, 'Sales!$E$2')
  assert.equal(names.NorthOnly, 'OFFSET(Sales!$A$3,0,0,20,7)')
  const chart = reopened.textPart('xl/charts/chart1.xml')
  assert.ok(chart.includes("'Sales'!$F$3:$F$12"))
}

/* Delete a column ------------------------------------------------------- */
{
  const wb = fresh()
  const { reopened } = commit(wb, [{ op: 'deleteColumns', sheet: 'Sales', columns: 'C' }], 'struct-delete-col.xlsx')
  const sales = read(reopened, 'Sales', 'A1:E3')
  assert.equal(sales.values[1][1], 'Product', 'D becomes C')
  assert.equal(sales.formulas.D3, '=#REF!*C3', 'references to the deleted column become #REF!')
  assert.equal(sales.layout.autoFilter, 'A2:F22')
  assert.equal(sales.merged[0], 'A1:F1')
  assert.equal(sales.tables[0].columns.length, 6)
  const names = Object.fromEntries(reopened.getDefinedNames().map(item => [item.name, item.text]))
  assert.equal(names.TotalSales, 'Sales!$D$3:$D$22')
}

/* Deleting the merged title row removes the merge ----------------------- */
{
  const wb = fresh()
  const { reopened } = commit(wb, [{ op: 'deleteRows', sheet: 'Sales', rows: '1' }], 'struct-delete-title.xlsx')
  const sales = read(reopened, 'Sales', 'A1:G3')
  assert.equal(sales.values[0][0], 'Region', 'the header row moves to row 1')
  assert.deepEqual(sales.merged ?? [], [])
  assert.equal(sales.layout.autoFilter, 'A1:G21')
}

/* Multi-operation transaction keeps one consistent view ----------------- */
{
  const wb = fresh()
  const { reopened } = commit(wb, [
    { op: 'insertRows', sheet: 'Sales', rows: '3:4' },
    { op: 'set', sheet: 'Sales', range: 'A3', values: [['Added']] },
    { op: 'deleteRows', sheet: 'Sales', rows: '22' },
  ], 'struct-multi.xlsx')
  const sales = read(reopened, 'Sales', 'A1:H6')
  assert.equal(sales.values[2][0], 'Added')
  assert.equal(sales.values[4][0], 'North')
  assert.equal(sales.formulas.E5, '=C5*D5')
  assert.equal(sales.tables[0].range, 'A2:G23')
  const info = inspectWorkbook(reopened, { include: ['sheets'] }, { path: 'x', bytes: 1, version: 'v', extension: 'xlsx' })
  assert.equal(info.sheets[0].usedRange, 'A1:G23')
}

console.log('structural operation tests passed')
