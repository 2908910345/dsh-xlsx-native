import assert from 'node:assert/strict'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * The Client half is a browser module: it registers a lazy factory through
 * `window.__ModuleLoader__`. This test evaluates it with a tiny React
 * substitute, registers the views into a fake slot table, and renders every
 * view once against a representative tool payload so a syntax or shape error
 * fails before someone restarts DSH.
 */

let loaded
globalThis.window = {
  __ModuleLoader__: {
    load(definition) {
      loaded = definition
    },
  },
}

const h = (type, props, ...children) => ({ type, props: { ...(props ?? {}), children: children.length === 0 ? undefined : children.length === 1 ? children[0] : children } })
const react = {
  createElement: h,
  useState: initial => [initial, () => {}],
  useEffect: () => {},
  useRef: value => ({ current: value }),
  useMemo: (factory) => factory(),
  useCallback: value => value,
}

await import('../client.js')

assert.ok(loaded, 'client.js must call window.__ModuleLoader__.load')
assert.equal(loaded.id, 'dsh-xlsx-native')
assert.equal(typeof loaded.factory, 'function')

const module = loaded.factory(name => {
  if (name === 'react') return react
  throw new Error(`unexpected require(${name})`)
})
assert.deepEqual(module.inject, ['slots', 'sessions'])

const registered = []
const ctx = {
  sessions: {
    scope: () => ({ remote: { commands: { execute: async () => ({ ok: true }) } } }),
  },
  get: () => undefined,
  slots: {
    inject(_key, callback) {
      const effect = callback()
      for (const dispose of effect) registered.push(dispose)
      return () => {}
    },
    register(options, component) {
      registered.push({ options, component })
      return () => {}
    },
  },
}
module.apply(ctx)

const views = new Map(registered.filter(item => item?.options).map(item => [item.options.key, item.component]))
assert.equal(views.size, 14)
for (const key of ['xlsx_read', 'xlsx_inspect', 'xlsx_profile', 'xlsx_calc', 'xlsx_edit', 'xlsx_create', 'xlsx_batch', 'xlsx_backup', 'xlsx_audit', 'xlsx_visual', 'xlsx_convert', 'xlsx_job', 'xlsx_export', 'xlsx_analyze']) {
  assert.ok(views.has(key), `missing view for ${key}`)
}

const workdir = fileURLToPath(new URL('./output', import.meta.url)).replace(/\\/gu, '/')
const propsFor = (toolName, payload) => ({
  phase: 'result',
  toolName,
  sessionId: 'session-1',
  cwd: workdir,
  openFile: () => {},
  useDisclosure: () => [false, () => {}],
  useContextMenu: () => ({ getTriggerProps: () => ({}) }),
  block: { content: [{ type: 'text', text: JSON.stringify(payload) }], isError: false, name: toolName },
})

const samples = {
  xlsx_read: { values: [[1, 'a', null], [2, 'b', true]], types: [['number', 'text', 'text'], ['number', 'text', 'boolean']], sheet: 'Sales', range: 'A1:C2' },
  xlsx_inspect: { file: { path: '/work/a.xlsx' }, sheets: [{ name: 'Sales', usedRange: 'A1:C20' }, { name: 'Data', usedRange: 'A1:B2' }], features: { tables: 1, charts: 2 } },
  xlsx_profile: { ok: true, file: { path: '/work/a.xlsx' }, sheets: [{ name: 'Sales', primary: { range: 'A2:G20', headerRow: 2, confidence: 'high' }, issues: [{ code: 'NUMBERS_AS_TEXT' }] }] },
  xlsx_calc: { file: { path: '/work/a.xlsx' }, checked: 3, mismatch: [{ sheet: 'Sales', ref: 'A1', formula: '=1+2', cached: 3, computed: 4 }], unsupportedCount: 0 },
  xlsx_edit: {
    ok: true, path: '/work/a.xlsx', version: 'abc', backup: 'C:/work/.dsh-xlsx/backups/x/a.bak.xlsx',
    backups: [
      { id: 'a.20261211-100000.bak.xlsx', createdAt: '2026-12-11T02:00:00.000Z', bytes: 4096 },
      { id: 'a.20261210-100000.bak.xlsx', createdAt: '2026-12-10T02:00:00.000Z', bytes: 4096 },
    ],
    changes: { cells: 2, formulas: 1, styles: 0, structural: 0 },
    diff: [{ sheet: 'Sales', ref: 'A1', from: { v: 1 }, to: { v: 2 } }, { sheet: 'Sales', ref: 'B1', from: { v: null }, to: { v: 'x' } }],
    visual: { identical: true, images: { diff: 'C:/work/.dsh-xlsx/visual/x.diff.png' } },
  },
  xlsx_create: { ok: true, path: '/work/new.xlsx', sheets: ['One', 'Two'], changes: { cells: 1 } },
  xlsx_batch: { ok: false, summary: { total: 2, succeeded: 1, failed: 1 }, results: [
    { path: '/work/a.xlsx', ok: true, result: { changes: { cells: 1 } } },
    { path: '/work/b.xlsx', ok: false, error: { code: 'FILE_BUSY', message: 'busy' } },
  ] },
  xlsx_backup: { ok: true, file: '/work/a.xlsx', backups: [{ id: 'a.20261211.bak.xlsx', createdAt: '2026-12-11T03:00:00.000Z', bytes: 4096 }] },
  xlsx_audit: { entries: [{ ts: '2026-12-11T03:00:00.000Z', tool: 'xlsx_edit', path: '/work/a.xlsx', changes: { cells: 1 }, actor: { sessionId: 'session-1' } }], total: 1 },
  xlsx_visual: { ok: true, action: 'compare', file: { path: '/work/a.xlsx' }, view: { sheet: 'Sales', width: 8, height: 6 }, comparison: { identical: false, changedRatio: 0.05, changedPixels: 5 } },
  xlsx_convert: { ok: true, source: '/work/a.xls', output: '/work/a.xlsx', bytes: 2048 },
  xlsx_job: { ok: true, accepted: true, job_id: 'job-1', status: 'running' },
  xlsx_export: { ok: true, source: '/work/a.xlsx', output: '/work/a.pdf', format: 'pdf', bytes: 2048, overwrite: false, missingFonts: [] },
  xlsx_analyze: { ok: true, file: { path: '/work/a.xlsx' }, summary: { formulaCells: 3, formulaConstants: 1, hardcodedOverrides: 1, layoutIssues: 2, printPages: 1, unsupportedFunctions: ['XLOOKUP'] } },
}

for (const [key, payload] of Object.entries(samples)) {
  const component = views.get(key)
  const element = component(propsFor(key, payload))
  assert.ok(element && typeof element.type === 'function', `${key} must render a component`)
  const rendered = element.type(element.props)
  assert.ok(rendered !== undefined && rendered !== null, `${key} rendered nothing`)
}

// Delivery mode has its own summary shape.
{
  const component = views.get('xlsx_analyze')
  const element = component(propsFor('xlsx_analyze', {
    ok: true, mode: 'delivery', file: { path: '/work/a.xlsx' },
    delivery: { status: 'warn', summary: { block: 0, warn: 1, notChecked: 1 }, notChecked: ['visual check not run'] },
  }))
  assert.ok(element.type(element.props))
}

// A structured error payload renders the error card, not a crash.
for (const key of ['xlsx_read', 'xlsx_edit']) {
  const component = views.get(key)
  const element = component(propsFor(key, { ok: false, error: { code: 'FILE_BUSY', message: 'busy', hint: 'close Excel', retryable: true } }))
  const rendered = element.type(element.props)
  assert.ok(rendered !== null)
}

// The edit card exposes a restore button when a backup is present.
const editElement = views.get('xlsx_edit')(propsFor('xlsx_edit', samples.xlsx_edit))
const editView = editElement.type(editElement.props)
const buttons = []
const HOST_TAGS = new Set(['div', 'span', 'button', 'table', 'thead', 'tbody', 'tr', 'th', 'td', 'pre', 'details', 'summary'])
const walk = (node, depth = 0) => {
  if (Array.isArray(node)) {
    for (const entry of node) walk(entry, depth)
    return
  }
  if (node === null || typeof node !== 'object') return
  if (node.type === 'button') buttons.push(node)
  if (typeof node.type === 'function' && depth < 8) {
    walk(node.type(node.props), depth + 1)
    return
  }
  if (HOST_TAGS.has(node.type)) walk(node.props?.children, depth)
}
walk(editView)
assert.ok(buttons.length >= 1, 'the edit card must offer a restore button')
const restore = buttons.find(button => String(button.props?.children ?? '').match(/Restore|回滚/u))
assert.ok(restore, 'the restore button must be labelled')
await restore.props.onClick()
assert.equal(restore.props.disabled, false)

console.log('client view tests passed')
