import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { readWorkbookRange } from '../src/excel/read.js'
import { parseRange } from '../src/excel/refs.js'

const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const wb = openWorkbook(buffer, { filePath: 'rich.xlsx' })
const before = wb.featureCounts()
const applied = applyOperations(wb, [
  { op: 'set', sheet: 'Sales', range: 'C3:D3', values: [[100, 2]] },
  { op: 'set', sheet: 'Sales', cells: [
    { ref: 'E3', formula: '=C3*D3' },
    { ref: 'F3', value: '2026-06-01' },
    { ref: 'G3', value: 0.42, style: { numFmt: '0.0%' } },
  ] },
  { op: 'style', sheet: 'Sales', range: 'A1:G1', style: { bold: true, bgColor: '#1F6FEB', color: '#FFFFFF', align: 'center', wrap: true } },
  { op: 'merge', sheet: 'Sales', range: 'A24:B24' },
  { op: 'column', sheet: 'Sales', columns: 'H', width: 20 },
  { op: 'row', sheet: 'Sales', rows: '23', height: 24 },
  { op: 'freeze', sheet: 'Sales', cell: 'C4' },
  { op: 'layout', sheet: 'Sales', tabColor: '#2DA44E', showGridLines: true },
  { op: 'sheet', action: 'add', name: 'Report', index: 1 },
  { op: 'set', sheet: 'Report', range: 'A1:B2', values: [['Name', 'Value'], ['Alpha', 42]] },
  { op: 'style', sheet: 'Report', range: 'A1:B1', style: { bold: true, bgColor: '#FFF2CC' } },
  { op: 'set', sheet: 'Report', cells: [{ ref: 'B3', formula: '=B2*2' }] },
  { op: 'defineName', name: 'EditedRange', refersTo: 'Sales!$C$3:$D$3' },
], { recalc: true })
wb.getStyles().save()
const saved = wb.save()
fs.mkdirSync(new URL('./output/', import.meta.url), { recursive: true })
fs.writeFileSync(new URL('./output/edited-rich.xlsx', import.meta.url), saved.buffer)
const reopened = validatePackage(saved.buffer, ['Sales', 'Report'])
const after = reopened.featureCounts()
assert.equal(after.charts, before.charts)
assert.equal(after.images, before.images)
assert.equal(after.tables, before.tables)
assert.equal(after.pivotTables, before.pivotTables)
assert.equal(after.comments, before.comments)
assert.ok(after.definedNames >= before.definedNames + 1)
assert.equal(reopened.listSheets().map(sheet => sheet.name).slice(0, 3).join(','), 'Sales,Report,Styled')

const read = readWorkbookRange(reopened, { sheet: 'Sales', range: 'C3:G3' }, { path: 'x', bytes: saved.buffer.length, version: 'v' })
assert.equal(read.values[0][0], 100)
assert.equal(read.values[0][1], 2)
assert.equal(read.formulas.E3, '=C3*D3')
assert.equal(read.values[0][3], '2026-06-01')
assert.equal(read.values[0][4], 0.42)
const report = readWorkbookRange(reopened, { sheet: 'Report', range: 'A1:B2' }, { path: 'x', bytes: saved.buffer.length, version: 'v' })
assert.equal(report.values[1][1], 42)
assert.equal(reopened.getStyles().describe(report.cellStyles.A1).font.bold, true)
assert.equal(readWorkbookRange(reopened, { sheet: 'Sales', range: 'A1:G1', include: ['layout'] }, { path: 'x', bytes: 1, version: 'v' }).layout.freeze.cell, 'C4')
assert.ok(reopened.getDefinedNames().some(item => item.name === 'EditedRange'))
assert.ok(applied.changes.length >= 14, `expected at least 14 changed cells, got ${applied.changes.length}`)

// Untouched package parts must remain byte-identical.
const originalEntries = new Map()
const original = openWorkbook(buffer)
for (const [name, entry] of original.entries) originalEntries.set(name, entry.data)
const changed = new Set([...saved.changedParts].map(name => name.replaceAll('/', '\\')))
const allow = new Set([
  'xl/worksheets/sheet1.xml',
  // Styled has a formula depending on an edited Sales cell; its stale cache is invalidated.
  'xl/worksheets/sheet2.xml',
  'xl/worksheets/sheet3.xml',
  'xl/workbook.xml', 'xl/styles.xml', 'xl/_rels/workbook.xml.rels', '[Content_Types].xml',
  'xl/worksheets/_rels/sheet1.xml.rels', 'xl/calcChain.xml',
])
let byteIdentical = 0
for (const [name, data] of originalEntries) {
  if (allow.has(name.replaceAll('\\', '/'))) continue
  const now = reopened.entries.get(name)?.data
  assert.ok(now !== undefined, `missing part ${name}`)
  assert.ok(now.equals(data), `part changed unexpectedly: ${name}`)
  byteIdentical++
}
assert.equal(byteIdentical, 17)
console.log('in-memory edit tests passed', {
  changedCells: applied.changes.length,
  changedParts: saved.changedParts.length,
  byteIdentical,
})
