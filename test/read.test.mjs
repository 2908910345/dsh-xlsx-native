import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import {
  readComments, readConditionalFormats, readHyperlinks, readLayout, readMerged,
  readTables, readValidations, scanSheetCells, sheetMeta, usedRange,
} from '../src/excel/sheet.js'
import { parseRange } from '../src/excel/refs.js'

const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const wb = openWorkbook(buffer, { filePath: 'rich.xlsx' })
const sales = wb.requireWorksheet('Sales')
const xml = wb.textPart(sales.partName)
const shared = wb.getSharedStrings()

const range = parseRange('A1:G10')
const scan = scanSheetCells(xml, range, shared)
assert.equal(scan.cells.get('A1').value, 'Quarterly sales report')
assert.equal(scan.cells.get('A2').value, 'Region')
assert.equal(scan.cells.get('C3').value, 10)
assert.equal(scan.cells.get('D3').value, 12.5)
assert.equal(scan.cells.get('E3').formula, 'C3*D3')
assert.equal(scan.cells.get('F3').value, 46023)
assert.equal(scan.cells.get('F3').style, 7)
assert.equal(scan.cells.get('B1').value, null)

assert.deepEqual(usedRange(xml), { r1: 1, c1: 1, r2: 22, c2: 7, declared: true })
assert.deepEqual(readMerged(xml, range), ['A1:G1'])
const layout = readLayout(xml, range)
assert.deepEqual(layout.freeze, { cell: 'B3', rows: 2, cols: 1 })
assert.equal(layout.autoFilter, 'A2:G22')
assert.equal(layout.columns.A.width, 12)
assert.equal(layout.columns.G.width, 9)
assert.equal(layout.rows['1'].height, 28)

const meta = sheetMeta(wb, sales)
assert.equal(meta.merges, 1)
assert.equal(meta.tables, 1)
assert.equal(meta.comments, 2)
assert.equal(meta.charts, 1)
assert.equal(meta.images, 1)
assert.equal(meta.validations, 1)
assert.equal(meta.conditionalFormats, 2)
assert.equal(meta.freeze.cell, 'B3')
assert.equal(meta.tabColor, '#1F6FEB')

assert.deepEqual(readValidations(xml).map(item => item.type), ['list'])
assert.equal(readConditionalFormats(xml).length, 2)
assert.equal(readComments(wb, sales).A2.text, 'Region used for the pivot source')
assert.equal(readComments(wb, sales).A2.author, 'Analyst')
assert.equal(readHyperlinks(wb, sales)[0].target, 'https://example.com/report')
assert.equal(readTables(wb, sales)[0].name, 'SalesTable')
assert.equal(readTables(wb, sales)[0].columns.length, 7)

const styled = wb.requireWorksheet('Styled')
const styledMeta = sheetMeta(wb, styled)
assert.equal(styledMeta.showGridLines, false)
const styledLayout = readLayout(wb.textPart(styled.partName), parseRange('A1:F20'))
assert.equal(styledLayout.columns.D.hidden, true)
assert.equal(styledLayout.rows['8'].hidden, true)
assert.equal(styledLayout.freeze.cell, 'B5')
console.log('sheet read tests passed')
