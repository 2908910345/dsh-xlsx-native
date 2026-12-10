import assert from 'node:assert/strict'
import fs from 'node:fs'
import { createHash } from 'node:crypto'
import { openWorkbook } from '../src/excel/workbook.js'
import { inspectWorkbook, readWorkbookRange } from '../src/excel/read.js'

const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const file = { path: 'rich.xlsx', bytes: buffer.length, version: createHash('sha256').update(buffer).digest('hex').slice(0, 16), extension: 'xlsx' }
const wb = openWorkbook(buffer, { filePath: 'rich.xlsx' })

const inspected = inspectWorkbook(wb, { include: ['summary', 'sheets', 'namedRanges', 'features', 'styles'] }, file)
assert.equal(inspected.sheets.length, 5)
assert.equal(inspected.sheets[0].name, 'Sales')
assert.equal(inspected.summary.charts, 2)
assert.equal(inspected.summary.tables, 1)
assert.equal(inspected.namedRanges.length, 4)
assert.ok(inspected.styles.samples.some(sample => sample.font?.bold === true))
assert.ok(inspected.warnings.length >= 1)

const read = readWorkbookRange(wb, { sheet: 'Sales', range: 'A1:G5' }, file)
assert.equal(read.rows, 5)
assert.equal(read.columns, 7)
assert.equal(read.values[0][0], 'Quarterly sales report')
assert.equal(read.values[1][0], 'Region')
assert.equal(read.values[2][2], 10)
assert.equal(read.values[2][3], 12.5)
assert.equal(read.formulas.E3, '=C3*D3')
assert.equal(read.values[2][5], '2026-01-01')
assert.equal(read.types.F3, 'date')
assert.deepEqual(read.merged, ['A1:G1'])
assert.equal(read.layout.freeze.cell, 'B3')
assert.equal(read.layout.columns.A.width, 12)
assert.ok(read.styleDefs)
assert.equal(read.styleDefs[read.cellStyles.A3].border, 'thin #BFBFBF')

const styled = readWorkbookRange(wb, { sheet: 'Styled', range: 'E5:E16', include: ['layout'] }, file)
assert.equal(styled.values[0][0], 1234.5678)
assert.equal(styled.values[1][0], 0.1234)
assert.equal(styled.values[2][0], '2026-12-10T15:30:00')
assert.equal(styled.values[3][0], '09:45:00')
assert.equal(styled.values[4][0], true)
assert.equal(styled.values[6][0], '#DIV/0!')
assert.equal(styled.types.E11, 'error')
assert.equal(styled.values[7][0], 'Rich text plain')
assert.equal(styled.values[8][0], '00123')
assert.equal(styled.values[9][0], '12:00:00')
assert.equal(styled.types.E14, 'date')
assert.equal(styled.values[10][0], -42)
assert.equal(styled.formulas.E16, '=SUM(E5:E6)')

const truncated = readWorkbookRange(wb, { sheet: 'Sales', range: 'A1:G22', maxCells: 14 }, file)
assert.equal(truncated.truncated, true)
assert.equal(truncated.rows, 2)
assert.equal(truncated.nextRange, 'A3:G22')

const outside = readWorkbookRange(wb, { sheet: 'Sales', range: 'Z100:AA105' }, file)
assert.equal(outside.empty, true)
console.log('inspect/read tests passed', { inspectSheets: inspected.sheets.length, readRows: read.rows })
