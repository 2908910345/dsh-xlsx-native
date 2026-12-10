import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { readWorkbookRange } from '../src/excel/read.js'

const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const wb = openWorkbook(buffer, { filePath: 'rich.xlsx' })

assert.throws(() => applyOperations(wb, [{ op: 'merge', sheet: 'Sales', range: 'B1:C1' }]), /overlaps/u)
assert.throws(() => applyOperations(wb, [{ op: 'set', sheet: 'Nope', range: 'A1', values: [[1]] }]), /does not exist/u)
assert.throws(() => applyOperations(wb, [{ op: 'freeze', sheet: 'Sales', cell: 'A1:B2' }]), /freeze expects/u)

const applied = applyOperations(wb, [
  { op: 'sheet', action: 'duplicate', name: 'Dashboard', newName: 'Summary', index: 1 },
  { op: 'sheet', action: 'rename', name: 'Summary', newName: 'Overview' },
  { op: 'sheet', action: 'move', name: 'Overview', index: 5 },
  { op: 'merge', sheet: 'Sales', range: 'A24:B24' },
  { op: 'unmerge', sheet: 'Sales', range: 'A24:B24' },
  { op: 'freeze', sheet: 'Sales' },
  { op: 'autofilter', sheet: 'Sales' },
  { op: 'column', sheet: 'Sales', columns: 'I:J', width: 11, hidden: true, style: { bold: true } },
  { op: 'row', sheet: 'Sales', rows: '30:31', height: 18, style: { italic: true } },
  { op: 'sheet', action: 'delete', name: 'Data' },
  { op: 'defineName', name: 'LocalName', refersTo: 'Sales!$A$1', localSheet: 'Sales' },
])
wb.getStyles().save()
const saved = wb.save()
const reopened = validatePackage(saved.buffer, ['Sales', 'Overview'])
assert.deepEqual(reopened.listSheets().map(sheet => sheet.name), ['Sales', 'Styled', 'Dashboard', 'SalesChart', 'Overview'])
assert.equal(reopened.getDefinedNames().find(item => item.name === 'LocalName').localSheetId, 0)
assert.ok(reopened.getDefinedNames().every(item => item.localSheetId === undefined || item.localSheetId < 5))

const read = readWorkbookRange(reopened, { sheet: 'Sales', range: 'A1:J31', include: ['layout'] }, { path: 'x', bytes: 1, version: 'v' })
assert.equal(read.layout.freeze, undefined)
assert.equal(read.layout.autoFilter, undefined)
assert.equal(read.layout.columns.I.hidden, true)
assert.equal(read.layout.columns.J.width, 11)
const overview = readWorkbookRange(reopened, { sheet: 'Overview', range: 'A1:B5' }, { path: 'x', bytes: 1, version: 'v' })
assert.equal(overview.values[0][0], 'Total')
assert.ok(applied.warnings.some(warning => warning.includes('duplicated')))

// Deleting down to the last visible worksheet must fail.
const wb2 = openWorkbook(buffer)
for (const name of ['Styled', 'Dashboard', 'SalesChart']) {
  applyOperations(wb2, [{ op: 'sheet', action: 'delete', name }])
}
wb2.getStyles().save()
const saved2 = validatePackage(wb2.save().buffer, [])
assert.deepEqual(saved2.listSheets().map(sheet => [sheet.name, sheet.state]), [['Sales', 'visible'], ['Data', 'hidden']])
assert.throws(() => applyOperations(wb2, [{ op: 'sheet', action: 'delete', name: 'Sales' }]), /last visible/u)
console.log('structure tests passed', { sheets: reopened.listSheets().map(sheet => sheet.name) })
