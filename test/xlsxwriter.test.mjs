import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { inspectWorkbook, readWorkbookRange } from '../src/excel/read.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'

const buffer = fs.readFileSync(new URL('./fixtures/xlsxwriter.xlsx', import.meta.url))
const wb = openWorkbook(buffer, { filePath: 'xlsxwriter.xlsx' })
assert.ok(wb.getSharedStrings().length > 10)
const file = { path: 'xlsxwriter.xlsx', bytes: buffer.length, version: 'v', extension: 'xlsx' }
const inspected = inspectWorkbook(wb, { include: ['summary', 'sheets', 'namedRanges', 'features'] }, file)
assert.equal(inspected.sheets.length, 2)
assert.equal(inspected.sheets[0].charts, 1)
assert.equal(inspected.sheets[0].images, 1)
assert.equal(inspected.sheets[0].comments, 1)
assert.equal(inspected.summary.definedNames, 2)

const read = readWorkbookRange(wb, { sheet: 'Data', range: 'A1:G25', include: ['formulas', 'comments', 'hyperlinks'] }, file)
assert.equal(read.values[0][0], 'Region')
assert.equal(read.values[1][0], 'South')
assert.equal(read.values[1][2], 11)
assert.equal(read.formulas.E2, '=C2*D2')
assert.equal(read.values[1][5].startsWith('2026-02'), true)
assert.equal(read.comments.A1.author, 'Fixture')
assert.equal(read.hyperlinks[0].target, 'https://example.com/xlsxwriter')

const sharedBefore = wb.entries.get('xl/sharedStrings.xml').data
const applied = applyOperations(wb, [
  { op: 'set', sheet: 'Data', range: 'A2', values: [['North-Edited']] },
  { op: 'style', sheet: 'Data', range: 'A1:G1', style: { bold: true, bgColor: '#0B5CAD', color: '#FFFFFF' } },
  { op: 'set', sheet: 'Data', cells: [{ ref: 'H2', formula: '=C2+D2' }] },
  { op: 'sheet', action: 'add', name: 'Extra', index: 1 },
  { op: 'set', sheet: 'Extra', range: 'A1', values: [['ok']] },
], { recalc: true })
wb.getStyles().save()
const saved = wb.save()
const reopened = validatePackage(saved.buffer, ['Data', 'Extra'])
assert.ok(reopened.entries.get('xl/sharedStrings.xml').data.equals(sharedBefore))
assert.equal(reopened.listSheets().map(sheet => sheet.name).join(','), 'Data,Extra,Hidden')
const after = readWorkbookRange(reopened, { sheet: 'Data', range: 'A1:H3', include: ['comments'] }, { path: 'x', bytes: 1, version: 'v' })
assert.equal(after.values[1][0], 'North-Edited')
assert.equal(after.formulas.H2, '=C2+D2')
fs.mkdirSync(new URL('./output/', import.meta.url), { recursive: true })
fs.writeFileSync(new URL('./output/edited-xlsxwriter.xlsx', import.meta.url), saved.buffer)
console.log('xlsxwriter fixture tests passed', { changed: applied.changes.length, sharedStrings: reopened.getSharedStrings().length })
