import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { registerTools } from '../src/tools.js'

const output = fileURLToPath(new URL('./output', import.meta.url))
const workdir = path.join(output, `tools-wd-${Date.now()}`)
await fs.mkdir(workdir, { recursive: true })

const calls = []
const ctx = {
  tools: {
    register(definition) {
      calls.push(definition)
      return () => {}
    },
  },
  get(name) {
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    return undefined
  },
}
const dispose = registerTools(ctx, {})
const expectedNames = ['xlsx_inspect', 'xlsx_read', 'xlsx_profile', 'xlsx_create', 'xlsx_edit', 'xlsx_job', 'xlsx_calc', 'xlsx_backup', 'xlsx_batch', 'xlsx_visual', 'xlsx_audit', 'xlsx_export', 'xlsx_analyze', 'xlsx_convert']
assert.equal(calls.length, expectedNames.length)
assert.deepEqual(calls.map(tool => tool.name).sort(), [...expectedNames].sort())
for (const tool of calls) {
  assert.equal(typeof tool.description, 'string')
  assert.ok(tool.description.length > 40)
  assert.equal(tool.parameters.type, 'object')
  assert.equal(typeof tool.output.render, 'function')
  assert.equal(typeof tool.execute, 'function')
}
assert.equal(typeof dispose, 'function')

const fixture = fileURLToPath(new URL('./fixtures/rich.xlsx', import.meta.url))
const exec = { signal: new AbortController().signal, agent: undefined, name: 'xlsx_edit' }
const tool = name => calls.find(item => item.name === name)

const inspect = await tool('xlsx_inspect').execute({ path: fixture, include: ['summary', 'sheets'] }, exec)
assert.equal(inspect.sheets.length, 5)
assert.ok(inspect.file.version)
assert.equal(inspect.file.extension, 'xlsx')

const read = await tool('xlsx_read').execute({ path: fixture, sheet: 'Sales', range: 'A1:E3', include: ['formulas'] }, exec)
assert.equal(read.values[0][0], 'Quarterly sales report')
assert.equal(read.formulas.E3, '=C3*D3')

// A missing file is a structured, retryable-aware failure, not a thrown error.
const missing = await tool('xlsx_read').execute({ path: path.join(workdir, 'missing.xlsx') }, exec)
assert.equal(missing.ok, false)
assert.equal(missing.error.code, 'FILE_NOT_FOUND')
assert.equal(missing.error.retryable, false)
assert.equal(typeof missing.error.message, 'string')

// .xls is now accepted as a readable format; without the Host Office engine the
// conversion fails with a structured, explicit code instead of "unsupported".
const legacy = path.join(workdir, 'book.xls')
await fs.writeFile(legacy, Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]))
const legacyRead = await tool('xlsx_read').execute({ path: legacy }, exec)
assert.equal(legacyRead.ok, false)
assert.equal(legacyRead.error.code, 'OFFICE_UNAVAILABLE')
assert.match(legacyRead.error.hint ?? '', /Office kit|\.xlsx/u)

const dry = await tool('xlsx_edit').execute({
  path: fixture,
  dryRun: true,
  operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[999]] }],
}, exec)
assert.equal(dry.ok, true)
assert.equal(dry.dryRun, true)
assert.equal(dry.changes.cells, 1)

// A real edit on a copy writes a workspace audit entry.
const editable = path.join(workdir, 'edit-copy.xlsx')
await fs.copyFile(fixture, editable)
const edited = await tool('xlsx_edit').execute({
  path: editable,
  operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[777]] }],
}, exec)
assert.equal(edited.ok, true)
assert.ok(edited.version)
assert.ok(typeof edited.backup === 'string')
assert.ok(Array.isArray(edited.diff))
assert.equal(edited.diff[0].ref, 'C3')

const auditFile = path.join(workdir, '.dsh-xlsx', 'audit.jsonl')
const auditText = await fs.readFile(auditFile, 'utf8')
const auditEntry = JSON.parse(auditText.trim().split('\n').at(-1))
assert.equal(auditEntry.tool, 'xlsx_edit')
assert.equal(auditEntry.path, editable)
assert.equal(auditEntry.actor.user.length > 0, true)
assert.ok(auditEntry.backup)

const audit = await tool('xlsx_audit').execute({ path: editable }, exec)
assert.ok(audit.total >= 1)
assert.equal(audit.entries[0].path, editable)

const backups = await tool('xlsx_backup').execute({ path: editable, action: 'list' }, exec)
assert.ok(Array.isArray(backups.backups))
assert.ok(backups.backups.length >= 1, 'the edit must have created a backup')
const restored = await tool('xlsx_backup').execute({ path: editable, action: 'restore', backup: backups.backups[0].id }, exec)
assert.equal(restored.ok, true)
assert.ok(restored.safetyBackup)

const calc = await tool('xlsx_calc').execute({ path: fixture, sheet: 'Sales' }, exec)
assert.ok(calc.checked > 0)
assert.ok(Array.isArray(calc.mismatch))

// What-if: in-memory overrides recalculate without touching the workbook.
const fixtureBeforeWhatIf = await fs.readFile(fixture)
const whatIf = await tool('xlsx_calc').execute({
  path: fixture,
  sheet: 'Sales',
  range: 'E3',
  overrides: [
    { sheet: 'Sales', ref: 'C3', value: 100 },
    { sheet: 'Sales', ref: 'D3', value: 2 },
  ],
}, exec)
assert.equal(whatIf.whatIf.persisted, false)
assert.equal(whatIf.whatIf.changedCells, 2)
assert.equal(whatIf.calculated.find(entry => entry.ref === 'E3')?.value, 200)
assert.deepEqual(await fs.readFile(fixture), fixtureBeforeWhatIf, 'what-if must not write the workbook')
const unchangedRead = await tool('xlsx_read').execute({ path: fixture, sheet: 'Sales', range: 'E3', include: ['formulas'] }, exec)
assert.equal(unchangedRead.formulas.E3, '=C3*D3')

const createdPath = path.join(workdir, `tool-create-${Date.now()}.xlsx`)
const created = await tool('xlsx_create').execute({
  path: createdPath,
  sheets: ['One', 'Two'],
  operations: [{ op: 'set', sheet: 'One', range: 'A1', values: [['hello']] }],
}, exec)
assert.deepEqual(created.sheets, ['One', 'Two'])
const createdRead = await tool('xlsx_read').execute({ path: createdPath, sheet: 'One', range: 'A1' }, exec)
assert.equal(createdRead.values[0][0], 'hello')

const batchA = path.join(workdir, 'batch-a.xlsx')
const batchB = path.join(workdir, 'batch-b.xlsx')
await fs.copyFile(createdPath, batchA)
await fs.copyFile(createdPath, batchB)
const batch = await tool('xlsx_batch').execute({
  files: [batchA, { path: batchB, operations: [{ op: 'set', sheet: 'One', range: 'B1', values: [['second']] }] }],
  operations: [{ op: 'set', sheet: 'One', range: 'A2', values: [['batched']] }],
}, exec)
assert.equal(batch.ok, true)
assert.equal(batch.summary.succeeded, 2)
assert.equal(batch.results.length, 2)

// The visual tool needs the Host Office engine; without it the failure is explicit.
const visual = await tool('xlsx_visual').execute({ path: fixture, action: 'render' }, exec)
assert.equal(visual.ok, false)
assert.equal(visual.error.code, 'OFFICE_UNAVAILABLE')

// Creating a legacy workbook in place is refused with a dedicated code.
const xlsTarget = await tool('xlsx_create').execute({ path: path.join(workdir, 'new.xls') }, exec)
assert.equal(xlsTarget.ok, false)
assert.equal(xlsTarget.error.code, 'XLS_WRITE_UNSUPPORTED')

// zh locale: tool descriptions and error messages are Chinese at registration.
const zhCalls = []
const zhCtx = { tools: { register(definition) { zhCalls.push(definition); return () => {} } }, get() { return undefined } }
registerTools(zhCtx, { locale: 'zh' })
const zhRead = zhCalls.find(item => item.name === 'xlsx_read')
assert.match(zhRead.description, /读取一个工作表区域/u)
const zhMissing = await zhRead.execute({ path: path.join(workdir, 'nope.xlsx') }, { signal: new AbortController().signal })
assert.equal(zhMissing.ok, false)
assert.match(zhMissing.error.message, /不存在|无法/u)

// Volatile config refs (Settings > Plugins) are read live at call time.
const refCalls = []
const refCtx = { tools: { register(definition) { refCalls.push(definition); return () => {} } }, get() { return undefined } }
registerTools(refCtx, {
  locale: { get: () => 'zh' },
  backup: { get: () => false },
  visualMode: { get: () => 'off' },
})
const refEdit = refCalls.find(item => item.name === 'xlsx_edit')
assert.match(refEdit.description, /原子编辑/u)
const refRead = refCalls.find(item => item.name === 'xlsx_read')
const refMissing = await refRead.execute({ path: path.join(workdir, 'nope2.xlsx') }, { signal: new AbortController().signal })
assert.equal(refMissing.ok, false)
assert.match(refMissing.error.message, /不存在|无法/u)

console.log('tool registration and execution tests passed')
