import assert from 'node:assert/strict'
import fs from 'node:fs'
import { readZip, writeZip } from '../src/excel/zip.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { readWorkbookRange } from '../src/excel/read.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { translateFormula } from '../src/excel/formula.js'

assert.equal(translateFormula('B2*C2', { row: 2, col: 2 }, { row: 5, col: 2 }), 'B5*C5')
assert.equal(translateFormula('SUM($B$2:B2)+"A1"+\'Sheet 1\'!C2', { row: 2, col: 2 }, { row: 5, col: 4 }), 'SUM($B$2:D5)+"A1"+\'Sheet 1\'!E5')
assert.equal(translateFormula('LOG10(A1)', { row: 1, col: 1 }, { row: 2, col: 1 }), 'LOG10(A2)')

const zip = readZip(fs.readFileSync(new URL('./fixtures/simple.xlsx', import.meta.url)))
let sheet = zip.entries.get('xl/worksheets/sheet1.xml').data.toString('utf8')
sheet = sheet.replace(
  '<c r="D2"><f>B2*C2</f><v></v></c>',
  '<c r="D2"><f t="shared" ref="D2:D11" si="0">B2*C2</f><v></v></c>',
)
for (let row = 3; row <= 11; row++) {
  sheet = sheet.replace(`<c r="D${row}"><f>B${row}*C${row}</f><v></v></c>`, `<c r="D${row}"><f t="shared" si="0"/><v></v></c>`)
}
zip.entries.get('xl/worksheets/sheet1.xml').data = Buffer.from(sheet, 'utf8')
const buffer = writeZip(zip)

const wb = openWorkbook(buffer, { filePath: 'shared.xlsx' })
const file = { path: 'shared.xlsx', bytes: buffer.length, version: 'v' }
const read = readWorkbookRange(wb, { sheet: 'Data', range: 'A1:D11' }, file)
assert.equal(read.formulas.D2, '=B2*C2')
assert.equal(read.formulas.D5, '=B5*C5')
assert.equal(read.formulas.D11, '=B11*C11')

const applied = applyOperations(wb, [
  { op: 'set', sheet: 'Data', cells: [{ ref: 'D5', value: 999 }] },
], { recalc: true })
wb.getStyles().save()
const saved = wb.save()
const reopened = validatePackage(saved.buffer, ['Data'])
const after = readWorkbookRange(reopened, { sheet: 'Data', range: 'A1:D11' }, file)
assert.equal(after.formulas.D5, undefined)
assert.equal(after.values[4][3], 999)
assert.equal(after.formulas.D4, '=B4*C4')
assert.equal(after.formulas.D6, '=B6*C6')
assert.equal(after.formulas.D11, '=B11*C11')
assert.ok(applied.warnings.some(warning => warning.includes('shared formula group')))
fs.mkdirSync(new URL('./output/', import.meta.url), { recursive: true })
fs.writeFileSync(new URL('./output/shared-formula.xlsx', import.meta.url), saved.buffer)

// Array formulas may not be edited one cell at a time.
const zip2 = readZip(fs.readFileSync(new URL('./fixtures/simple.xlsx', import.meta.url)))
let sheet2 = zip2.entries.get('xl/worksheets/sheet1.xml').data.toString('utf8')
sheet2 = sheet2.replace('</row><row r="4">', '</row><row r="4">').replace(
  '<c r="D4"><f>B4*C4</f><v></v></c>',
  '<c r="D4"><f t="array" ref="D4:D5">B4*C4</f><v></v></c>',
)
zip2.entries.get('xl/worksheets/sheet1.xml').data = Buffer.from(sheet2, 'utf8')
const wb2 = openWorkbook(writeZip(zip2))
assert.throws(() => applyOperations(wb2, [{ op: 'set', sheet: 'Data', cells: [{ ref: 'D5', value: 1 }] }]), /array formula/u)
console.log('shared formula tests passed')
