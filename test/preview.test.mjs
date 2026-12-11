import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { performEdit } from '../src/excel/edit.js'
import { performCreate } from '../src/excel/create.js'
import { evaluateWorkbook } from '../src/excel/evaluate.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { versionOf } from '../src/excel/fsutil.js'

import { fileURLToPath } from 'node:url'

const fixturePath = fileURLToPath(new URL('./fixtures/rich.xlsx', import.meta.url))
const outputDir = path.join(process.cwd(), 'test', 'output')
fs.mkdirSync(outputDir, { recursive: true })

/* dry run preview ------------------------------------------------------- */
const before = fs.readFileSync(fixturePath)
const dry = await performEdit({
  filePath: fixturePath,
  dryRun: true,
  previewFile: true,
  operations: [
    { op: 'set', sheet: 'Sales', range: 'C3:G3', values: [[10, 2.5, null, '2026-02-01', 0.25]] },
    { op: 'set', sheet: 'Sales', range: 'E3', formulas: [['=C3*D3']] },
  ],
})
assert.equal(dry.dryRun, true)
assert.equal(dry.version, versionOf(before), 'dry run reports the on-disk version')
assert.ok(dry.wouldBeVersion !== dry.version)
assert.equal(dry.preview.sheets.length, 1)
const preview = dry.preview.sheets[0]
assert.equal(preview.sheet, 'Sales')
assert.equal(preview.values[0][0], 2.5, 'preview shows the would-be values')
assert.equal(preview.formulas.E3, '=C3*D3')
assert.ok(fs.existsSync(dry.previewPath), 'previewFile writes a renderable copy')
const previewWorkbook = openWorkbook(fs.readFileSync(dry.previewPath), { filePath: dry.previewPath })
assert.equal(evaluateWorkbook(previewWorkbook, { sheet: 'Sales' }).calculated.find(entry => entry.ref === 'E3')?.value, 25)
assert.deepEqual(fs.readFileSync(fixturePath), before, 'the fixture itself is untouched')

/* calculation on a real edit ------------------------------------------- */
const copyPath = path.join(outputDir, 'preview-edit.xlsx')
fs.copyFileSync(fixturePath, copyPath)
const edited = await performEdit({
  filePath: copyPath,
  calculate: true,
  operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[11]] }],
})
assert.ok(edited.calculation !== undefined, 'calculate:true evaluates the edited sheet')
const e3 = edited.calculation.calculated.find(entry => entry.ref === 'E3')
assert.equal(e3?.value, 137.5)
assert.deepEqual(edited.calculation.mismatch, [])

/* mismatch detection on a workbook with a stale cache ------------------- */
const stalePath = path.join(outputDir, `stale-cache-${Date.now()}.xlsx`)
await performCreate({
  filePath: stalePath,
  overwrite: true,
  sheets: ['Calc'],
  operations: [
    { op: 'set', sheet: 'Calc', range: 'A1:B2', values: [[2, 3], [null, null]] },
    { op: 'set', sheet: 'Calc', range: 'B2', formulas: [['=A1*B1']] },
  ],
})
// Patch the cached <v> of B2 to a wrong value, exactly as a stale file would
// carry one, then confirm both the tool result and xlsx_calc report it.
const staleBuffer = fs.readFileSync(stalePath)
const zip = openWorkbook(staleBuffer, { filePath: stalePath })
const sheetXml = zip.textPart('xl/worksheets/sheet1.xml').replace('<f>A1*B1</f>', '<f>A1*B1</f><v>99</v>')
const { writeZip, readZip } = await import('../src/excel/zip.js')
const reopened = readZip(staleBuffer)
reopened.entries.set('xl/worksheets/sheet1.xml', {
  name: 'xl/worksheets/sheet1.xml', data: Buffer.from(sheetXml, 'utf8'), method: 8, externalAttrs: 0,
})
const patched = writeZip({ entries: reopened.entries, order: reopened.order, comment: reopened.comment })
fs.writeFileSync(stalePath, patched)
const staleWorkbook = openWorkbook(patched, { filePath: stalePath })
const evaluation = evaluateWorkbook(staleWorkbook, { sheet: 'Calc' })
assert.equal(evaluation.mismatch.length, 1)
assert.equal(evaluation.mismatch[0].ref, 'B2')
assert.equal(evaluation.mismatch[0].cached, 99)
assert.equal(evaluation.mismatch[0].computed, 6)

console.log('dry-run preview and calculation tests passed')
