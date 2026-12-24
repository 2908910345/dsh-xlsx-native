import assert from 'node:assert/strict'
import { emptyWorkbookBuffer } from '../src/excel/create.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { readWorkbookRange } from '../src/excel/read.js'

function read(wb, sheet, range, include = ['formulas', 'layout', 'validation', 'conditionalFormats']) {
  return readWorkbookRange(wb, { sheet, range, include }, { path: 'x', bytes: 1, version: 'v' })
}

function reopened(wb, sheets) {
  return validatePackage(wb.save().buffer, sheets)
}

/* append: formula fill-down, validation/CF extension and filter growth ----- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Guard'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Guard', range: 'A1:C2', values: [['A', 'B', 'C'], [2, 3, null]] },
    { op: 'set', sheet: 'Guard', range: 'C2', formulas: [['=A2*B2']] },
    { op: 'autofilter', sheet: 'Guard', range: 'A1:C2' },
    { op: 'dataValidation', sheet: 'Guard', range: 'A2:A2', type: 'list', list: ['x', 'y'], allowBlank: true },
    { op: 'conditionalFormat', sheet: 'Guard', range: 'A2:A2', type: 'expression', formula1: '=$A2<>""', style: { bgColor: '#FFF2CC' } },
  ])
  const before = reopened(wb, ['Guard'])
  const outcome = applyOperations(before, [
    { op: 'append', sheet: 'Guard', values: [['x', 4], ['y', 5]] },
  ])
  assert.ok(outcome.warnings.some(item => /copied 2 formula/.test(item)))
  const saved = reopened(before, ['Guard'])
  const result = read(saved, 'Guard', 'A1:C4')
  assert.equal(result.formulas.C3, '=A3*B3')
  assert.equal(result.formulas.C4, '=A4*B4')
  assert.equal(result.layout.autoFilter, 'A1:C4')
  assert.equal(result.validation[0].ranges, 'A2:A4', 'data validation grows with the appended rows')
  assert.equal(result.conditionalFormats[0].ranges, 'A2:A4', 'conditional formatting grows with the appended rows')
}

/* sort / dedupe: auto header and trailing total-row protection -------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('Sort'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Sort', range: 'A1:B6', values: [
      ['Name', 'Score'],
      ['b', 20],
      ['a', 30],
      ['d', 10],
      ['c', 25],
      ['Total', null],
    ] },
    { op: 'set', sheet: 'Sort', range: 'B6', formulas: [['=SUM(B2:B5)']] },
  ])
  const book = reopened(wb, ['Sort'])
  const outcome = applyOperations(book, [
    { op: 'sort', sheet: 'Sort', range: 'A1:B6', keys: [{ column: 'B' }] },
  ])
  assert.ok(outcome.warnings.some(item => /auto-detected and preserved the header/.test(item)))
  assert.ok(outcome.warnings.some(item => /preserved 1 trailing total/.test(item)))
  const sorted = read(reopened(book, ['Sort']), 'Sort', 'A1:B6')
  assert.deepEqual(sorted.values.map(row => row[1]), ['Score', 10, 20, 25, 30, null])
  assert.equal(sorted.values[0][0], 'Name', 'header remains at the top')
  assert.equal(sorted.values[5][0], 'Total', 'total row remains at the bottom')
  assert.equal(sorted.formulas.B6, '=SUM(B2:B5)', 'total formula stays anchored to the data block')
}

{
  const wb = openWorkbook(emptyWorkbookBuffer('Dedup'), { filePath: 'mem.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'Dedup', range: 'A1:B7', values: [
      ['Name', 'Code'],
      ['a', 'x'],
      ['b', 'y'],
      ['c', 'x'],
      ['d', 'y'],
      ['e', 'z'],
      ['Total', null],
    ] },
  ])
  const book = reopened(wb, ['Dedup'])
  const outcome = applyOperations(book, [
    { op: 'dedupe', sheet: 'Dedup', range: 'A1:B7', keys: [{ column: 2 }] },
  ])
  assert.ok(outcome.warnings.some(item => /preserved 1 trailing total/.test(item)))
  const after = read(reopened(book, ['Dedup']), 'Dedup', 'A1:B5')
  assert.equal(after.values[0][0], 'Name', 'header survives dedupe')
  assert.deepEqual(after.values.slice(1, 4).map(row => row[1]), ['x', 'y', 'z'])
  assert.equal(after.values[4][0], 'Total', 'total row shifts up with the remaining rows')
}

console.log('append / sort / dedupe guardrail tests passed')
