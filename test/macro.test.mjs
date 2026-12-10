import assert from 'node:assert/strict'
import fs from 'node:fs'
import { fileURLToPath } from 'node:url'
import { performEdit } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { createHash } from 'node:crypto'

const source = fileURLToPath(new URL('./fixtures/macro.xlsm', import.meta.url))
const target = fileURLToPath(new URL(`./output/macro-copy-${Date.now()}.xlsm`, import.meta.url))
fs.mkdirSync(new URL('./output/', import.meta.url), { recursive: true })
fs.copyFileSync(source, target)

const original = fs.readFileSync(source)
const originalWb = openWorkbook(original)
assert.equal(originalWb.hasMacros, true)
const vbaBefore = originalWb.entries.get('xl/vbaProject.bin').data
assert.ok(vbaBefore.length > 0)

const version = createHash('sha256').update(original).digest('hex').slice(0, 16)
const result = await performEdit({
  filePath: target,
  expectVersion: version,
  operations: [
    { op: 'set', sheet: 'Sales', range: 'C3', values: [[777]] },
    { op: 'style', sheet: 'Sales', range: 'A1', style: { bold: true } },
  ],
})
const after = fs.readFileSync(target)
const afterWb = openWorkbook(after)
assert.equal(afterWb.hasMacros, true)
const vbaAfter = afterWb.entries.get('xl/vbaProject.bin').data
assert.ok(vbaAfter.equals(vbaBefore), 'vbaProject.bin must be preserved byte for byte')
assert.equal(afterWb.listSheets().length, 5)
assert.equal(result.featuresAfter.macros, true)
assert.ok(result.warnings.some(warning => warning.includes('VBA')))
console.log('macro preservation test passed', { vbaBytes: vbaBefore.length })
