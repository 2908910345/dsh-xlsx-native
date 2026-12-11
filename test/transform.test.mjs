import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { readWorkbookRange } from '../src/excel/read.js'
import { emptyWorkbookBuffer } from '../src/excel/create.js'

const outputDir = new URL('./output/', import.meta.url)
fs.mkdirSync(outputDir, { recursive: true })
function read(wb, sheet, range, include = ['formulas', 'merges', 'layout', 'tables']) {
  return readWorkbookRange(wb, { sheet, range, include }, { path: 'x', bytes: 1, version: 'v' })
}

function persist(workbook, sheets = []) {
  return validatePackage(workbook.save().buffer, sheets)
}

/* append ---------------------------------------------------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:C3', values: [['Name', 'Qty', 'Total'], ['a', 1, null], ['b', 2, null]] },
    { op: 'style', sheet: 'Data', range: 'A2:C2', style: { bold: true } },
    { op: 'autofilter', sheet: 'Data', range: 'A1:C3' },
    { op: 'column', sheet: 'Data', columns: 'A', width: 22 },
  ])
  const reap = openWorkbook(wb.save().buffer, { filePath: 'mem.xlsx' })
  const applied = applyOperations(reap, [
    { op: 'append', sheet: 'Data', values: [['c', 3, null], ['d', 4, null]], formulas: [[null, null, '=B4*2'], [null, null, '=B5*2']] },
  ])
  assert.ok(applied.warnings.some(warning => /appended 2 row/.test(warning)))
  const persisted = reap.save()
  const reopened = validatePackage(persisted.buffer, ['Data'])
  const data = read(reopened, 'Data', 'A1:C6')
  assert.equal(data.values[3][0], 'c')
  assert.equal(data.values[4][0], 'd')
  assert.equal(data.formulas.C4, '=B4*2')
  assert.equal(data.formulas.C5, '=B5*2')
  assert.equal(data.layout.autoFilter, 'A1:C5')
  assert.deepEqual(data.styleDefs['1'], { font: { bold: true } }, 'appended row inherits the row above')
  fs.writeFileSync(new URL('append.xlsx', outputDir), persisted.buffer)
}

/* append to a real table ------------------------------------------------- */
{
  const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
  const wb = openWorkbook(buffer, { filePath: 'rich.xlsx' })
  const applied = applyOperations(wb, [
    { op: 'append', sheet: 'Sales', table: 'SalesTable', values: [['Added', 'Widget', 5, 10, null, null, null]] },
  ])
  assert.ok(applied.warnings.some(warning => /appended 1 row/.test(warning)))
  const saved = wb.save()
  const reopened = validatePackage(saved.buffer, ['Sales'])
  const sales = read(reopened, 'Sales', 'A1:G24')
  assert.equal(sales.values[22][0], 'Added')
  assert.equal(sales.tables[0].range, 'A2:G23')
  assert.equal(sales.layout.autoFilter, 'A2:G23')
  fs.writeFileSync(new URL('append-table.xlsx', outputDir), saved.buffer)
}

/* sort ------------------------------------------------------------------ */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:C5', values: [
      ['Name', 'Score', 'Doubled'],
      ['beta', 20, null],
      ['Alpha', 30, null],
      ['gamma', 10, null],
      ['delta', 20, null],
    ] },
    { op: 'set', sheet: 'Data', range: 'C2', formulas: [['=B2*2']] },
    { op: 'set', sheet: 'Data', range: 'C3', formulas: [['=B3*2']] },
    { op: 'set', sheet: 'Data', range: 'C4', formulas: [['=B4*2']] },
    { op: 'set', sheet: 'Data', range: 'C5', formulas: [['=B5*2']] },
  ])
  applyOperations(wb, [{ op: 'sort', sheet: 'Data', range: 'A2:C5', keys: [{ column: 'B', order: 'desc' }] }])
  const data = read(validatePackage(wb.save().buffer, ['Data']), 'Data', 'A1:C5')
  assert.equal(data.values[1][0], 'Alpha', 'highest score first')
  assert.equal(data.values[1][1], 30)
  assert.equal(data.values[2][0], 'beta', 'ties keep their original order')
  assert.equal(data.values[3][0], 'delta')
  assert.equal(data.values[4][0], 'gamma')
  assert.equal(data.formulas.C2, '=B2*2', 'the formula moves with its row and is translated')
}

/* sort with a header row and a second key -------------------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:C5', values: [
      ['Team', 'Name', 'Score'],
      ['b', 'zed', 10],
      ['a', 'yan', 20],
      ['a', 'ann', 20],
      ['b', 'bob', 10],
    ] },
  ])
  applyOperations(wb, [{ op: 'sort', sheet: 'Data', range: 'A1:C5', hasHeader: true, keys: [{ column: 'A' }, { column: 'B', order: 'desc' }] }])
  const data = read(validatePackage(wb.save().buffer, ['Data']), 'Data', 'A1:C5')
  assert.equal(data.values[0][0], 'Team', 'header stays in place')
  assert.deepEqual(data.values.slice(1).map(row => row[1]), ['yan', 'ann', 'zed', 'bob'])
}

/* dedupe ---------------------------------------------------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:B6', values: [
      ['Name', 'Code'],
      ['a', 'x'],
      ['b', 'y'],
      ['c', 'x'],
      ['d', 'z'],
      ['e', 'y'],
    ] },
  ])
  applyOperations(wb, [{ op: 'dedupe', sheet: 'Data', range: 'A1:B6', keys: [{ column: 2 }] }])
  const saved = wb.save()
  const reopened = validatePackage(saved.buffer, ['Data'])
  const data = read(reopened, 'Data', 'A1:B4')
  assert.equal(data.values[1][1], 'x')
  assert.equal(data.values[2][1], 'y')
  assert.equal(data.values[3][1], 'z')
  assert.equal(data.values[4]?.[1], undefined, 'duplicate rows were deleted')
  fs.writeFileSync(new URL('dedupe.xlsx', outputDir), saved.buffer)
}

/* replace --------------------------------------------------------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Data'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Data', range: 'A1:B4', values: [
      ['Widget', 'widget'],
      ['Widget Pro', null],
      [null, null],
      [null, null],
    ] },
    { op: 'set', sheet: 'Data', range: 'B2', formulas: [['=LEN("widget")']] },
    { op: 'set', sheet: 'Data', range: 'B3', values: [[100]] },
    { op: 'set', sheet: 'Data', range: 'B4', values: [['prefix Widget suffix']] },
  ])
  applyOperations(wb, [{ op: 'replace', sheet: 'Data', find: 'widget', replace: 'gadget' }])
  const data = read(persist(wb, ['Data']), 'Data', 'A1:B4')
  assert.equal(data.values[0][0], 'gadget')
  assert.equal(data.values[0][1], 'gadget')
  assert.equal(data.values[1][0], 'gadget Pro')
  assert.equal(data.formulas.B2, '=LEN("gadget")')
  assert.equal(data.values[3][1], 'prefix gadget suffix')

  applyOperations(wb, [{ op: 'replace', sheet: 'Data', range: 'B3', find: '100', replace: '250' }])
  assert.equal(read(persist(wb, ['Data']), 'Data', 'B3').values[0][0], 250)

  const before = read(persist(wb, ['Data']), 'Data', 'A1').values[0][0]
  applyOperations(wb, [{ op: 'replace', sheet: 'Data', range: 'A1', find: 'GADGET', replace: 'x', matchCase: true }])
  assert.equal(read(persist(wb, ['Data']), 'Data', 'A1').values[0][0], before, 'matchCase leaves other cases alone')
}

console.log('append / sort / dedupe / replace tests passed')
