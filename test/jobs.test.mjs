import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { registerTools } from '../src/tools.js'

const workdir = await fs.mkdtemp(path.join(os.tmpdir(), 'xlsx-jobs-'))
/** @type {any[]} */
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
registerTools(ctx, { visualMode: 'off' })
const tool = name => calls.find(item => item.name === name)
const exec = { signal: new AbortController().signal, agent: undefined, session: { id: 'test-session' }, name: 'xlsx_edit' }

const file = path.join(workdir, 'jobs.xlsx')
const created = await tool('xlsx_create').execute({ path: file, overwrite: true, sheets: ['Calc'] }, exec)
if (!created.ok) console.error('create failed:', created)
assert.equal(created.ok, true)

// Force a background job and poll it to completion through xlsx_job.
const rowCount = 2000
const started = await tool('xlsx_edit').execute({
  path: file,
  background: true,
  requestId: 'req-1',
  operations: [{
    op: 'set',
    sheet: 'Calc',
    range: `A1:A${rowCount}`,
    values: Array.from({ length: rowCount }, (_, index) => [index + 1]),
  }],
}, exec)
assert.equal(started.ok, true)
assert.equal(started.accepted, true)
assert.equal(started.status, 'running')
assert.match(started.job_id, /^job_/u)

const finished = await tool('xlsx_job').execute({ jobId: started.job_id, waitMs: 10000 }, exec)
assert.equal(finished.ok, true)
assert.equal(finished.status, 'done')
assert.equal(finished.job_id, started.job_id)
assert.equal(finished.changes.cells, rowCount)
assert.ok(typeof finished.version === 'string' && finished.version.length > 0)
assert.ok(finished.changes !== undefined, 'final result carries the change summary')

// Reusing the requestId replays the recorded result instead of editing again.
const bytesBefore = await fs.readFile(file)
const replay = await tool('xlsx_edit').execute({
  path: file,
  requestId: 'req-1',
  operations: [{
    op: 'set',
    sheet: 'Calc',
    range: `A1:A${rowCount}`,
    values: Array.from({ length: rowCount }, (_, index) => [index + 1]),
  }],
}, exec)
assert.equal(replay.ok, true)
assert.equal(replay.idempotentReplay, true)
assert.equal(replay.version, finished.version)
assert.deepEqual(await fs.readFile(file), bytesBefore, 'idempotent replay must not rewrite the workbook')

// A second requestId is a distinct edit and runs normally.
const versionBefore = finished.version
const second = await tool('xlsx_edit').execute({
  path: file,
  requestId: 'req-2',
  operations: [{ op: 'set', sheet: 'Calc', range: 'B1', values: [[42]] }],
}, exec)
assert.equal(second.ok, true)
assert.notEqual(second.version, versionBefore)
assert.equal(second.idempotentReplay, undefined)

// Unknown job ids produce a structured error.
const missing = await tool('xlsx_job').execute({ jobId: 'job_does_not_exist' }, exec)
assert.equal(missing.ok, false)
assert.equal(missing.error.code, 'JOB_NOT_FOUND')

await fs.rm(workdir, { recursive: true, force: true })
console.log('async job tests passed', { jobId: started.job_id, cells: finished.changes.cells })
