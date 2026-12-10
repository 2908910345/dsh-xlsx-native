import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createHash } from 'node:crypto'
import { performEdit } from '../src/excel/edit.js'
import { listBackups } from '../src/excel/backup.js'

const source = new URL('./fixtures/simple.xlsx', import.meta.url)
const outputDir = new URL('./output/', import.meta.url)
fs.mkdirSync(outputDir, { recursive: true })
const target = new URL(`./output/simple-copy-${Date.now()}.xlsx`, import.meta.url)
fs.copyFileSync(source, target)
const filePath = fileURLToPath(target)

const buffer = fs.readFileSync(filePath)
const version = createHash('sha256').update(buffer).digest('hex').slice(0, 16)

const dry = await performEdit({
  filePath,
  expectVersion: version,
  dryRun: true,
  operations: [{ op: 'set', sheet: 'Data', range: 'B2:C3', values: [[7, 8], [9, 10]] }],
})
assert.equal(dry.dryRun, true)
assert.equal(dry.changes.cells, 4)
assert.equal(fs.readFileSync(filePath).equals(buffer), true)

const edit = await performEdit({
  filePath,
  expectVersion: version,
  operations: [
    { op: 'set', sheet: 'Data', range: 'B2:C3', values: [[7, 8], [9, 10]] },
    { op: 'style', sheet: 'Data', range: 'A1:D1', style: { bold: true, bgColor: '#FFF2CC', align: 'center' } },
    { op: 'set', sheet: 'Data', cells: [{ ref: 'D2', formula: '=B2*C2' }] },
  ],
  backup: true,
})
assert.equal(edit.ok, true)
assert.ok(edit.backup.endsWith('.bak.xlsx'))
assert.ok(fs.existsSync(edit.backup))
assert.notEqual(edit.version, version)
assert.equal(edit.changes.cells, 8)
assert.ok(edit.diff.some(entry => entry.ref === 'B2' && entry.to.v === 7))

const backups = await listBackups(filePath)
assert.equal(backups.length, 1)
assert.equal(backups[0].version, version)

const beforeConflict = fs.readFileSync(filePath)
await assert.rejects(performEdit({
  filePath,
  expectVersion: version,
  operations: [{ op: 'set', sheet: 'Data', range: 'A1:B1', values: [['x', 'y']] }],
}), /changed since it was read/u)
assert.equal(fs.readFileSync(filePath).equals(beforeConflict), true)

const beforeFailure = fs.readFileSync(filePath)
await assert.rejects(performEdit({
  filePath,
  operations: [
    { op: 'set', sheet: 'Data', range: 'A1:B1', values: [['a', 'b']] },
    { op: 'set', sheet: 'Missing', range: 'A1:B1', values: [['a', 'b']] },
  ],
}), /Missing/u)
assert.equal(fs.readFileSync(filePath).equals(beforeFailure), true)
assert.equal((await listBackups(filePath)).length, 1)

const unsafe = await performEdit({
  filePath,
  operations: [{ op: 'set', sheet: 'Data', range: 'A1:B1', values: [['ok', 'safe']] }],
  backup: false,
  dryRun: true,
})
assert.equal(unsafe.changes.cells, 2)
console.log('file edit tests passed', { backup: path.basename(edit.backup), diff: edit.diff.length })
