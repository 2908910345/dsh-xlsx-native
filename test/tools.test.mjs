import assert from 'node:assert/strict'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { registerTools } from '../src/tools.js'

const calls = []
const ctx = {
  tools: {
    register(definition) {
      calls.push(definition)
      return () => {}
    },
  },
  get() { return undefined },
}
const dispose = registerTools(ctx, {})
assert.equal(calls.length, 4)
assert.deepEqual(calls.map(tool => tool.name).sort(), ['xlsx_backup', 'xlsx_edit', 'xlsx_inspect', 'xlsx_read'])
for (const tool of calls) {
  assert.equal(typeof tool.description, 'string')
  assert.equal(tool.parameters.type, 'object')
  assert.equal(typeof tool.output.render, 'function')
  assert.equal(typeof tool.execute, 'function')
}
assert.equal(typeof dispose, 'function')

const fixture = fileURLToPath(new URL('./fixtures/rich.xlsx', import.meta.url))
const exec = { signal: new AbortController().signal, agent: undefined }
const inspectTool = calls.find(tool => tool.name === 'xlsx_inspect')
const inspect = await inspectTool.execute({ path: fixture, include: ['summary', 'sheets'] }, exec)
assert.equal(inspect.sheets.length, 5)
assert.ok(inspect.file.version)
assert.equal(inspect.file.extension, 'xlsx')

const readTool = calls.find(tool => tool.name === 'xlsx_read')
const read = await readTool.execute({ path: fixture, sheet: 'Sales', range: 'A1:E3', include: ['formulas'] }, exec)
assert.equal(read.values[0][0], 'Quarterly sales report')
assert.equal(read.formulas.E3, '=C3*D3')

const editTool = calls.find(tool => tool.name === 'xlsx_edit')
const dry = await editTool.execute({
  path: fixture,
  dryRun: true,
  operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[999]] }],
}, exec)
assert.equal(dry.ok, true)
assert.equal(dry.dryRun, true)
assert.equal(dry.changes.cells, 1)

const backupTool = calls.find(tool => tool.name === 'xlsx_backup')
const backups = await backupTool.execute({ path: fixture, action: 'list' }, exec)
assert.ok(Array.isArray(backups.backups))

await assert.rejects(
  readTool.execute({ path: path.join(path.dirname(fixture), 'missing.xlsx') }, exec),
  /file not found/u,
)
await assert.rejects(
  readTool.execute({ path: path.join(path.dirname(fixture), 'book.xls') }, exec),
  /legacy \.xls/u,
)
console.log('tool registration and execution tests passed')
