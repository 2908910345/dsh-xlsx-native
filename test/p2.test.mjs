import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { classifyFsError, toToolError, XlsxError } from '../src/excel/errors.js'
import { authorizeWrite } from '../src/excel/sandbox.js'
import { convertToXlsx, renderPng } from '../src/excel/office.js'
import { encodePng } from '../src/excel/png.js'
import { resolveLocale } from '../src/excel/locale.js'
import { registerTools } from '../src/tools.js'
import { visualCheck } from '../src/excel/visual.js'

const fixture = fileURLToPath(new URL('./fixtures/rich.xlsx', import.meta.url))
const root = fileURLToPath(new URL('./output', import.meta.url))
const workdir = path.join(root, `p2-${Date.now()}`)
await fs.mkdir(workdir, { recursive: true })

/* errors ---------------------------------------------------------------- */

const busy = classifyFsError(Object.assign(new Error('locked'), { code: 'EBUSY' }), 'book.xlsx')
assert.equal(busy.code, 'FILE_BUSY')
assert.equal(busy.retryable, true)
const denied = classifyFsError(Object.assign(new Error('denied'), { code: 'EPERM' }), 'book.xlsx')
assert.equal(denied.code, 'FILE_ACCESS')
assert.equal(denied.retryable, false)
const structured = toToolError(busy, 'en')
assert.equal(structured.ok, false)
assert.equal(structured.error.retryable, true)
assert.equal(typeof structured.error.hint, 'string')
const zhStructured = toToolError(new XlsxError('FILE_NOT_FOUND', 'missing', { zh: '不存在', zhHint: '检查路径' }), 'zh')
assert.equal(zhStructured.error.message, '不存在')
assert.equal(zhStructured.error.hint, '检查路径')

/* locale ---------------------------------------------------------------- */

assert.equal(resolveLocale('zh'), 'zh')
assert.equal(resolveLocale('en'), 'en')
assert.equal(resolveLocale('auto'), resolveLocale('auto'))
assert.equal(resolveLocale('fr'), 'en')

/* sandbox --------------------------------------------------------------- */

const allowInside = { workspaceRoot: path.resolve(workdir), additionalWritableRoots: [] }
const outside = path.join(workdir, '..', 'outside.xlsx')
const policyOf = policy => ({ resolve: () => policy })
const baseExec = { name: 'xlsx_edit', callId: 'call-1', agent: { session: { id: 's1' } }, signal: new AbortController().signal }

await authorizeWrite({ get: () => policyOf({ ...allowInside, mode: 'danger-full-access' }) }, baseExec, outside)
await authorizeWrite({ get: () => policyOf({ ...allowInside, mode: 'workspace-write' }) }, baseExec, path.join(workdir, 'in.xlsx'))

await assert.rejects(
  authorizeWrite({ get: () => policyOf({ ...allowInside, mode: 'read-only' }) }, baseExec, path.join(workdir, 'in.xlsx')),
  error => error instanceof XlsxError && error.code === 'SANDBOX_DENIED',
)

// Outside the root without an approval channel fails closed.
await assert.rejects(
  authorizeWrite({ get: name => (name === 'sandboxPolicy' ? policyOf({ ...allowInside, mode: 'workspace-write' }) : undefined) }, baseExec, outside),
  error => error instanceof XlsxError && error.code === 'APPROVAL_REQUIRED',
)

// An allowed-once approval permits the write; a rejection does not.
const allowApproval = {
  get: name => name === 'sandboxPolicy'
    ? policyOf({ ...allowInside, mode: 'workspace-write' })
    : { request: async () => 'allowed-once' },
}
await authorizeWrite(allowApproval, baseExec, outside)
const rejectApproval = {
  get: name => name === 'sandboxPolicy'
    ? policyOf({ ...allowInside, mode: 'workspace-write' })
    : { request: async () => 'rejected' },
}
await assert.rejects(
  authorizeWrite(rejectApproval, baseExec, outside),
  error => error instanceof XlsxError && error.code === 'SANDBOX_DENIED',
  'a rejected approval must deny the write',
)

/* fake Office kit ------------------------------------------------------- */

const pixels = (width, height, mutate) => {
  const data = new Uint8Array(width * height * 4)
  for (let i = 0; i < data.length; i += 4) {
    data[i] = 240
    data[i + 1] = 240
    data[i + 2] = 240
    data[i + 3] = 255
  }
  mutate?.(data)
  return data
}
const basePng = encodePng({ width: 8, height: 6, data: pixels(8, 6) })
const changedPng = encodePng({ width: 8, height: 6, data: pixels(8, 6, data => { data[0] = 0; data[1] = 0; data[2] = 255 }) })

/** @type {any[]} */
const conversions = []
/** @type {any[]} */
const renderRequests = []
const fakeKit = {
  async convertTo(request) {
    conversions.push(request)
    const copy = path.join(workdir, `converted-${conversions.length}.xlsx`)
    await fs.copyFile(fixture, copy)
    return { path: copy, bytes: (await fs.stat(copy)).size, missingFonts: [] }
  },
  async renderImages(request) {
    renderRequests.push(request)
    return {
      images: [{ png: globalThis.__renderPng ?? basePng, width: 8, height: 6, sheet: request.sheet }],
      pageCount: 1,
      dpi: request.dpi ?? 144,
      missingFonts: [],
    }
  },
}

const kitCtx = {
  get(name) {
    if (name === 'officeKit') return fakeKit
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    return undefined
  },
}

/* office adapter -------------------------------------------------------- */

const legacyBytes = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3])
const converted = await convertToXlsx({ ctx: kitCtx, exec: {}, filePath: path.join(workdir, 'legacy.xls'), bytes: legacyBytes, version: 'v1' })
assert.equal(converted.converted, true)
assert.ok(converted.buffer.length > 1000)
assert.equal(conversions.length, 1)
assert.equal(conversions[0].extension, 'xls')
assert.equal(conversions[0].format, 'xlsx')

const rendered = await renderPng({ ctx: kitCtx, filePath: path.join(workdir, 'book.xlsx'), bytes: Buffer.alloc(1), version: 'v1', sheet: 'Sales', dpi: 120 })
assert.equal(rendered.width, 8)
assert.ok(Buffer.isBuffer(rendered.png))
assert.ok(renderRequests.length > 0, 'renderPng asked the Office kit for an image')
for (const request of renderRequests) {
  assert.ok(request.maxPixels >= 1 && request.maxPixels <= 16_777_216, `maxPixels ${request.maxPixels} must fit the Host LibreOffice kit limit`)
  assert.ok(request.maxDimension >= 1 && request.maxDimension <= 16_777_216, 'maxDimension must fit the Host LibreOffice kit limit')
}

/* visual ---------------------------------------------------------------- */

const workbookCopy = path.join(workdir, 'visual.xlsx')
await fs.copyFile(fixture, workbookCopy)
const workbookBytes = await fs.readFile(workbookCopy)
const captured = await visualCheck({
  ctx: kitCtx,
  cwd: workdir,
  filePath: workbookCopy,
  bytes: workbookBytes,
  version: 'aaaaaaaaaaaaaaaa',
  sheet: 'Sales',
  action: 'capture',
})
assert.equal(captured.action, 'capture')
assert.ok(await fs.stat(captured.baseline.path))

const identical = await visualCheck({
  ctx: kitCtx,
  cwd: workdir,
  filePath: workbookCopy,
  bytes: workbookBytes,
  version: 'bbbbbbbbbbbbbbbb',
  sheet: 'Sales',
  action: 'compare',
})
assert.equal(identical.action, 'compare')
assert.equal(identical.comparison.identical, true)
assert.equal(identical.comparison.changedPixels, 0)

globalThis.__renderPng = changedPng
const different = await visualCheck({
  ctx: kitCtx,
  cwd: workdir,
  filePath: workbookCopy,
  bytes: workbookBytes,
  version: 'cccccccccccccccc',
  sheet: 'Sales',
  action: 'compare',
})
assert.equal(different.comparison.identical, false)
assert.equal(different.comparison.changedPixels, 1)
assert.ok(different.comparison.bbox)
assert.ok(different.comparison.regions.length >= 1)
assert.ok(await fs.stat(different.images.diff))
globalThis.__renderPng = basePng

// An author-supplied expected image replaces the stored baseline.
const expectedPath = path.join(workdir, 'expected.png')
await fs.writeFile(expectedPath, basePng)
const againstExpected = await visualCheck({
  ctx: kitCtx,
  cwd: workdir,
  filePath: workbookCopy,
  bytes: workbookBytes,
  version: 'dddddddddddddddd',
  sheet: 'Sales',
  action: 'compare',
  expected: expectedPath,
})
assert.equal(againstExpected.comparison.identical, true)
assert.equal(againstExpected.expected.path, expectedPath)
assert.equal(againstExpected.baseline, null)
const expectedChanged = path.join(workdir, 'expected-changed.png')
await fs.writeFile(expectedChanged, changedPng)
const againstChangedExpected = await visualCheck({
  ctx: kitCtx,
  cwd: workdir,
  filePath: workbookCopy,
  bytes: workbookBytes,
  version: 'eeeeeeeeeeeeeeee',
  sheet: 'Sales',
  action: 'compare',
  expected: expectedChanged,
})
assert.equal(againstChangedExpected.comparison.identical, false)
assert.equal(againstChangedExpected.comparison.changedPixels, 1)

/* tools with the fake kit ---------------------------------------------- */

const tools = {}
const registerCtx = {
  get(name) {
    if (name === 'officeKit') return fakeKit
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    return undefined
  },
  tools: { register(definition) { tools[definition.name] = definition; return () => {} } },
}
registerTools(registerCtx, {})
const exec = { signal: new AbortController().signal, agent: undefined, name: 'xlsx_edit' }

const xlsPath = path.join(workdir, 'book.xls')
await fs.writeFile(xlsPath, legacyBytes)
const xlsRead = await tools.xlsx_read.execute({ path: xlsPath, sheet: 'Sales', range: 'A1:E2' }, exec)
assert.equal(xlsRead.converted, true)
assert.equal(xlsRead.sourceFormat, 'xls')
assert.equal(xlsRead.values.length, 2)

const xlsEdit = await tools.xlsx_edit.execute({
  path: xlsPath,
  operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[321]] }],
}, exec)
assert.equal(xlsEdit.ok, true)
assert.equal(xlsEdit.savedAs, path.join(workdir, 'book.xlsx'))
assert.equal(xlsEdit.convertedFrom, xlsPath)
const saved = await tools.xlsx_read.execute({ path: xlsEdit.savedAs, sheet: 'Sales', range: 'C3' }, exec)
assert.equal(saved.values[0][0], 321)
const sourceUntouched = await fs.readFile(xlsPath)
assert.ok(sourceUntouched.equals(legacyBytes))
assert.equal(xlsEdit.visual?.capturedBaseline, true, 'the first edit captures a visual baseline')

const xlsEditAgain = await tools.xlsx_edit.execute({
  path: xlsPath,
  overwrite: true,
  operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[322]] }],
}, exec)
assert.equal(xlsEditAgain.ok, true)
assert.equal(xlsEditAgain.replaced, true)
assert.equal(xlsEditAgain.visual?.identical, true, 'the second edit compares against the baseline')

const visualTool = await tools.xlsx_visual.execute({ path: workbookCopy, sheet: 'Sales', action: 'capture' }, exec)
assert.equal(visualTool.ok, true)
assert.equal(visualTool.action, 'capture')

const convertSource = path.join(workdir, 'convert.xls')
await fs.writeFile(convertSource, legacyBytes)
const convertedTool = await tools.xlsx_convert.execute({ path: convertSource }, exec)
assert.equal(convertedTool.ok, true)
assert.equal(convertedTool.output, path.join(workdir, 'convert.xlsx'))
const convertedRead = await tools.xlsx_read.execute({ path: convertedTool.output, sheet: 'Sales', range: 'A1' }, exec)
assert.ok(Array.isArray(convertedRead.values))
const convertedAgain = await tools.xlsx_convert.execute({ path: convertSource }, exec)
assert.equal(convertedAgain.ok, false)
assert.equal(convertedAgain.error.code, 'OUTPUT_EXISTS')

const audit = await tools.xlsx_audit.execute({ limit: 5 }, exec)
assert.ok(audit.total >= 1)
assert.ok(audit.entries.some(entry => entry.path === xlsEdit.savedAs))

// Batch: a failing file stops the rest only when continueOnError is false.
const batch = await tools.xlsx_batch.execute({
  files: [path.join(workdir, 'missing.xlsx'), { path: xlsPath, operations: [{ op: 'set', sheet: 'Sales', range: 'C4', values: [[1]] }] }],
  operations: [{ op: 'set', sheet: 'Sales', range: 'C5', values: [[2]] }],
  continueOnError: false,
}, exec)
assert.equal(batch.ok, false)
assert.equal(batch.results[0].ok, false)
assert.equal(batch.results[0].error.code, 'FILE_NOT_FOUND')
assert.equal(batch.results[1].skipped, true)

console.log('p2 environment tests passed')
