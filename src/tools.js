/**
 * Model-facing tool registration.
 *
 * Registers the workbook tools on `ctx.tools` with plain JSON Schema and no
 * imports from DSH packages, so the bundle stays dependency-free. The tool
 * layer owns:
 *
 * - path resolution against the Session working directory,
 * - sandbox/approval checks before every write,
 * - legacy `.xls`/`.ods` bridging through the Host Office engine,
 * - workspace-visible backups, the audit trail and visual baselines,
 * - a structured `{ ok: false, error: { code, message, hint, retryable } }`
 *   result for every expected failure,
 * - localized (English/Chinese) descriptions and presentation titles.
 */

import { promises as fs } from 'node:fs'
import path from 'node:path'
import { performCreate } from './excel/create.js'
import { appendAudit, actorOf, editAuditRecord, readAudit } from './excel/audit.js'
import { createBackup, listBackups, readBackup, removeBackup, resolveBackup } from './excel/backup.js'
import { applyOperations, persistCalculatedCaches, planEdit, performEdit, validatePackage, writeConvertedResult } from './excel/edit.js'
import { XlsxError, asXlsxError, fail, toToolError } from './excel/errors.js'
import { evaluateWorkbook } from './excel/evaluate.js'
import { fileIdentity, readFileBounded, resolveFilePath, versionOf, withFileLock, writeFileAtomic } from './excel/fsutil.js'
import { descriptionsFor, presentationTitles, resolveLocale, sharedText } from './excel/locale.js'
import { convertToXlsx, needsConversion } from './excel/office.js'
import { inspectWorkbook, readWorkbookRange } from './excel/read.js'
import { authorizeWrite } from './excel/sandbox.js'
import { visualCheck } from './excel/visual.js'
import { openWorkbook } from './excel/workbook.js'
import { backupDirectory, auditFile } from './excel/workspace.js'
import { analyzeWorkbook } from './excel/analyze.js'
import { analyzeSheetLayout } from './excel/layout.js'
import { profileWorkbook } from './excel/profile.js'
import { qualityWorkbook } from './excel/quality.js'
import { convertToPdf, recalculateWithOffice } from './excel/office.js'
import { scanSheetCells, usedRange } from './excel/sheet.js'
import { clampRangeToCells, formatCellRef, parseCellRef, parseRange } from './excel/refs.js'

const XLSX_FAMILY = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm'])
const READABLE = new Set([...XLSX_FAMILY, '.xls', '.ods'])
const DEFAULT_MAX_FILE_BYTES = 64 * 1024 * 1024
const MAX_BATCH_FILES = 100
const DEFAULT_JOB_WAIT_MS = 15_000
const MAX_JOB_WAIT_MS = 300_000
const MAX_JOBS = 100
const OLE2_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])

/** @type {Map<string, any>} */
const jobs = new Map()
/** @type {Map<string, any>} */
const requestJobs = new Map()
let jobCounter = 0

const STYLE_DESCRIPTION = 'Compact style object. Recognized fields: preset (title, subtitle, header, subheader, body, input, formula, total, note, warning, success, error, kpi, zebra), bold, italic, underline, strike, size, font (name), color, bgColor, fill ("solid" or a color), border ("thin" or {left/right/top/bottom: "thin #RRGGBB"}), borderColor (paired with border), align (general/left/right/center/fill/justify/centerContinuous/distributed), valign (top/center/middle/bottom/justify/distributed), wrap (boolean; pair with row height or autoFitRows), indent, rotation (0-180), shrink, numFmt (format code such as "0.00%" or "yyyy-mm-dd"), locked, hidden. Explicit fields override a preset.'

const STYLE_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  description: STYLE_DESCRIPTION,
  properties: {
    preset: { type: 'string', description: 'Semantic style preset: title, subtitle, header, subheader, body, input, formula, total, note, warning, success, error, kpi or zebra. Explicit fields override preset values.' },
    bold: { type: 'boolean' },
    italic: { type: 'boolean' },
    underline: { oneOf: [{ type: 'boolean' }, { type: 'string', enum: ['single', 'double', 'singleAccounting', 'doubleAccounting'] }] },
    strike: { type: 'boolean' },
    size: { type: 'number', description: 'Font size in points (1-409).' },
    font: { type: 'string', description: 'Font family name.' },
    color: { type: 'string', description: 'Font color: #RRGGBB, #AARRGGBB, CSS color name, theme:N or indexed:N.' },
    bgColor: { type: 'string', description: 'Solid fill color.' },
    fill: { oneOf: [{ type: 'boolean' }, { type: 'string' }], description: '"solid", "none", false or a color string.' },
    border: {
      oneOf: [
        { type: 'boolean', enum: [false] },
        { type: 'string', description: 'Line style such as thin, medium, dashed, dotted, thick or double, optionally followed by a color.' },
        {
          type: 'object', additionalProperties: false,
          properties: {
            left: { type: 'string' }, right: { type: 'string' }, top: { type: 'string' }, bottom: { type: 'string' }, diagonal: { type: 'string' },
          },
        },
      ],
    },
    borderColor: { type: 'string', description: 'Border color; must be paired with border.' },
    align: { type: 'string', enum: ['general', 'left', 'right', 'center', 'fill', 'justify', 'centerContinuous', 'distributed', 'default'], description: 'Horizontal alignment.' },
    valign: { type: 'string', enum: ['top', 'center', 'middle', 'bottom', 'justify', 'distributed', 'default'], description: 'Vertical alignment.' },
    wrap: { type: 'boolean', description: 'Word wrap. Row height is independent: pair it with a row height or autoFitRows.' },
    indent: { type: 'integer', description: 'Indent level (0-250).' },
    rotation: { type: 'integer', description: 'Text rotation (0-180).' },
    shrink: { type: 'boolean' },
    numFmt: { oneOf: [{ type: 'string' }, { type: 'integer' }], description: 'Format code such as "0.00%" or a known built-in numeric id.' },
    locked: { type: 'boolean' },
    hidden: { type: 'boolean' },
  },
}

const DATA_LABELS_SCHEMA = {
  oneOf: [
    { type: 'boolean' },
    {
      type: 'object',
      additionalProperties: false,
      properties: {
        showValue: { type: 'boolean' },
        showSeriesName: { type: 'boolean' },
        showCategoryName: { type: 'boolean' },
        showLegendKey: { type: 'boolean' },
        position: { type: 'string', enum: ['center', 'top', 'bottom', 'left', 'right', 'insideEnd', 'outsideEnd', 'insideBase', 'bestFit'] },
        numFmt: { type: 'string', description: 'Number format code for the data labels.' },
      },
    },
  ],
  description: 'chart: show data labels globally or for one series. Boolean true shows values; an object selects value/series/category/legend text, position and number format.',
}

/* ------------------------------------------------------------------ */
/* config                                                              */
/* ------------------------------------------------------------------ */

/**
 * Read one configuration value, accepting a live `.volatile()` reference so a
 * settings-page edit takes effect without restarting the plugin.
 * @param {any} config
 * @param {string} name
 * @param {unknown} fallback
 */
function option(config, name, fallback) {
  const value = config?.[name]
  if (value === undefined || value === null) return fallback
  if (typeof value === 'object' && typeof value.get === 'function') {
    try {
      const current = value.get()
      return current === undefined ? fallback : current
    } catch {
      return fallback
    }
  }
  return value
}

/** @param {any} config @param {string} name @param {number} fallback @param {number} min @param {number} max */
function numericOption(config, name, fallback, min, max) {
  const value = Number(option(config, name, fallback))
  if (!Number.isFinite(value)) return fallback
  return Math.min(Math.max(Math.trunc(value), min), max)
}

/** @param {any} config */
function maxBytesOf(config) {
  return numericOption(config, 'maxFileBytes', DEFAULT_MAX_FILE_BYTES, 1024, 512 * 1024 * 1024)
}

/** @param {any} config @returns {'en'|'zh'} */
function localeNow(config) {
  return resolveLocale(option(config, 'locale', 'auto'))
}

/** @param {string} cwd @param {any} config */
function backupDirFor(cwd, config) {
  return backupDirectory(cwd, option(config, 'backupDir', ''))
}

/** @param {any} config @param {string} cwd */
async function recordAudit(config, cwd, record) {
  if (option(config, 'audit', true) === false) return null
  await appendAudit(cwd, record)
  return auditFile(cwd)
}

/* ------------------------------------------------------------------ */
/* helpers                                                             */
/* ------------------------------------------------------------------ */

/** @param {string} filePath */
function extensionOf(filePath) {
  return path.extname(filePath).toLowerCase()
}

function assertReadable(filePath) {
  const extension = extensionOf(filePath)
  if (READABLE.has(extension)) return
  if (extension === '.xlsb') {
    fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": .xlsb is a binary workbook, not an OOXML package`, 'Convert it to .xlsx first.', {
      zh: `无法读取 "${filePath}"：.xlsb 是二进制工作簿，不是 OOXML 包`,
      zhHint: '先转换成 .xlsx。',
    })
  }
  if (extension === '.csv') {
    fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": .csv is a plain-text table, not a workbook`, 'Import the CSV into a new .xlsx with the host tools, or convert it with the Office engine.', {
      zh: `无法读取 "${filePath}"：.csv 是纯文本表格，不是工作簿`,
      zhHint: '先用宿主工具导入为 .xlsx，或用 Office 引擎转换。',
    })
  }
  fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": unsupported extension ${extension || '(none)'}`, 'Supported formats are .xlsx, .xlsm, .xltx, .xltm, .xls and .ods.', {
    zh: `无法读取 "${filePath}"：不支持的扩展名 ${extension || '(无)'}`,
    zhHint: '支持的格式：.xlsx、.xlsm、.xltx、.xltm、.xls、.ods。',
  })
}

function assertEditable(filePath) {
  const extension = extensionOf(filePath)
  if (XLSX_FAMILY.has(extension) || extension === '.xls' || extension === '.ods') return
  fail('UNSUPPORTED_FORMAT', `cannot edit "${filePath}": unsupported extension ${extension || '(none)'}`, 'Supported formats are .xlsx, .xlsm, .xltx, .xltm and (converted) .xls/.ods.', {
    zh: `无法编辑 "${filePath}"：不支持的扩展名 ${extension || '(无)'}`,
    zhHint: '支持的格式：.xlsx、.xlsm、.xltx、.xltm，以及（转换后）的 .xls/.ods。',
  })
}

/** @param {string} filePath */
function convertedTargetOf(filePath) {
  const extension = extensionOf(filePath)
  return path.join(path.dirname(filePath), `${path.basename(filePath, extension)}.xlsx`)
}

function looksLikeOle2(buffer) {
  return buffer.length >= 8 && buffer.subarray(0, 8).equals(OLE2_MAGIC)
}

function looksLikeZip(buffer) {
  return buffer.length >= 4 && buffer[0] === 0x50 && buffer[1] === 0x4b
}

function validateRestoredBytes(filePath, bytes) {
  const extension = extensionOf(filePath)
  if (XLSX_FAMILY.has(extension)) {
    validatePackage(bytes, [])
    return
  }
  if (extension === '.xls' && !looksLikeOle2(bytes)) {
    fail('VALIDATE_FAILED', `backup bytes are not a valid BIFF .xls workbook`)
  }
  if (extension === '.ods' && !looksLikeZip(bytes)) {
    fail('VALIDATE_FAILED', `backup bytes are not a valid .ods package`)
  }
}

/** Resolve the session working directory without making it mandatory. */
async function workingDirectory(ctx, exec) {
  const service = ctx.get?.('workingDirectory')
  if (service === undefined) return process.cwd()
  try {
    return await service.ensure(exec.agent, exec.signal)
  } catch {
    return process.cwd()
  }
}

function renderJson(value) {
  return [{ type: 'text', text: JSON.stringify(value) }]
}

/**
 * Project a result onto lossless JSON: drop undefined object properties,
 * turn undefined array slots into null, and replace non-finite numbers with
 * null. Tool results are validated before rendering, so `undefined` cannot be
 * passed through even though JSON.stringify would silently drop it.
 */
function jsonSafe(value) {
  if (value === null || value === undefined) return null
  const type = typeof value
  if (type === 'string' || type === 'boolean') return value
  if (type === 'number') {
    if (!Number.isFinite(value)) return null
    // JSON has a single zero; -0 is not lossless and is rejected by the Host.
    return value === 0 ? 0 : value
  }
  if (type !== 'object') return null
  if (Array.isArray(value)) return value.map(entry => jsonSafe(entry))
  const output = {}
  for (const [key, entry] of Object.entries(value)) {
    if (entry === undefined) continue
    output[key] = jsonSafe(entry)
  }
  return output
}

function fileCard(kind, title, filePath) {
  const card = { card: 'generic', title, kind }
  if (typeof filePath === 'string' && filePath !== '') card.locations = [{ path: filePath }]
  return card
}

/**
 * Wrap a tool body: expected failures become a structured error result so the
 * model can branch on `code` and retry transient failures.
 * @param {any} config
 * @param {(args: any, exec: any) => Promise<any>} handler
 */
function run(config, handler) {
  return async (args, exec) => {
    try {
      return jsonSafe(await handler(args ?? {}, exec))
    } catch (error) {
      return jsonSafe(toToolError(error, localeNow(config)))
    }
  }
}

/* ------------------------------------------------------------------ */
/* long-running jobs                                                   */
/* ------------------------------------------------------------------ */

/** @param {any} exec */
function sessionKeyOf(exec) {
  const id = exec?.session?.id ?? exec?.agent?.session?.id
  return typeof id === 'string' && id !== '' ? id : 'global'
}

/** @param {any} args */
function requestIdOf(args) {
  const value = args?.requestId
  if (typeof value !== 'string') return undefined
  const trimmed = value.trim()
  return trimmed === '' ? undefined : trimmed
}

function pruneJobs() {
  if (jobs.size <= MAX_JOBS) return
  for (const [id, job] of jobs) {
    if (jobs.size <= MAX_JOBS) break
    if (job.status === 'running') continue
    jobs.delete(id)
    if (job.key !== undefined && requestJobs.get(job.key) === job) requestJobs.delete(job.key)
  }
}

/**
 * Start a tool body as a background job, or return the job already bound to
 * the same `requestId` so a retry is idempotent instead of writing twice.
 * @param {string} tool
 * @param {any} args
 * @param {any} exec
 * @param {any} config
 * @param {() => Promise<any>} body
 */
function startJob(tool, args, exec, config, body) {
  const requestId = requestIdOf(args)
  const key = requestId === undefined ? undefined : `${tool}\u0000${sessionKeyOf(exec)}\u0000${requestId}`
  if (key !== undefined) {
    const existing = requestJobs.get(key)
    if (existing !== undefined) return { job: existing, replayed: true }
  }
  const id = `job_${Date.now().toString(36)}_${(++jobCounter).toString(36)}`
  let settle
  const completion = new Promise(resolve => { settle = resolve })
  /** @type {any} */
  const job = {
    id, tool, requestId, key, status: 'running',
    startedAt: Date.now(), finishedAt: null,
    result: undefined, error: undefined, completion,
  }
  jobs.set(id, job)
  if (key !== undefined) requestJobs.set(key, job)
  Promise.resolve()
    .then(body)
    .then(result => {
      job.status = 'done'
      job.result = jsonSafe(result)
      job.finishedAt = Date.now()
    })
    .catch(error => {
      job.status = 'error'
      const structured = jsonSafe(toToolError(error, localeNow(config)))
      job.error = structured.error
      job.errorExtras = {
        ...(structured.applied === undefined ? {} : { applied: structured.applied }),
        ...(structured.committed === undefined ? {} : { committed: structured.committed }),
        ...(structured.rolledBack === undefined ? {} : { rolledBack: structured.rolledBack }),
        ...(structured.phase === undefined ? {} : { phase: structured.phase }),
        ...(structured.executedOperations === undefined ? {} : { executedOperations: structured.executedOperations }),
        ...(structured.stagedOperations === undefined ? {} : { stagedOperations: structured.stagedOperations }),
      }
      job.finishedAt = Date.now()
    })
    .finally(() => {
      settle(job)
      pruneJobs()
    })
  return { job, replayed: false }
}

/** @param {any} job @param {number} waitMs */
async function waitForJob(job, waitMs) {
  if (job.status !== 'running' || waitMs <= 0) return
  let timer
  try {
    await Promise.race([
      job.completion,
      new Promise(resolve => { timer = setTimeout(resolve, waitMs) }),
    ])
  } finally {
    if (timer !== undefined) clearTimeout(timer)
  }
}

function runningJobPayload(job) {
  return {
    ok: true,
    accepted: true,
    job_id: job.id,
    status: 'running',
    tool: job.tool,
    startedAt: new Date(job.startedAt).toISOString(),
    elapsedMs: Date.now() - job.startedAt,
    ...(job.requestId === undefined ? {} : { requestId: job.requestId }),
    hint: 'The operation is still running in the background. Poll xlsx_job with this job_id (optionally waitMs) instead of repeating the edit; reuse the same requestId if you retry.',
  }
}

function finishedJobPayload(job) {
  if (job.status === 'error') {
    return {
      ok: false,
      job_id: job.id,
      status: 'error',
      ...(job.requestId === undefined ? {} : { requestId: job.requestId }),
      ...(job.errorExtras ?? {}),
      error: job.error,
    }
  }
  return {
    ...job.result,
    job_id: job.id,
    status: 'done',
    ...(job.requestId === undefined ? {} : { requestId: job.requestId }),
  }
}

/**
 * Run a tool body as a job and wait up to `waitMs` (0 = return immediately).
 * Fast calls still return the normal result shape; slow calls return a job id
 * and keep running.
 */
async function executeAsJob(tool, args, exec, config, body) {
  const { job, replayed } = startJob(tool, args, exec, config, body)
  const requestedWait = Number(args?.waitMs)
  const configuredWait = numericOption(config, 'jobWaitMs', DEFAULT_JOB_WAIT_MS, 0, MAX_JOB_WAIT_MS)
  const waitMs = args?.background === true
    ? 0
    : Number.isFinite(requestedWait)
      ? Math.min(Math.max(Math.trunc(requestedWait), 0), MAX_JOB_WAIT_MS)
      : configuredWait
  if (waitMs > 0) await waitForJob(job, waitMs)
  if (job.status === 'running') return runningJobPayload(job)
  if (job.status === 'error') {
    return {
      ok: false,
      job_id: job.id,
      ...(replayed ? { idempotentReplay: true } : {}),
      ...(job.requestId === undefined ? {} : { requestId: job.requestId }),
      ...(job.errorExtras ?? {}),
      error: job.error,
    }
  }
  return replayed ? { ...job.result, idempotentReplay: true } : job.result
}

/* ------------------------------------------------------------------ */
/* workbook loading                                                    */
/* ------------------------------------------------------------------ */

/**
 * Read a workbook, converting legacy `.xls`/`.ods` bytes through the Host
 * Office engine when needed.
 * @param {any} ctx
 * @param {any} exec
 * @param {{path: string}} args
 * @param {any} config
 */
async function loadWorkbook(ctx, exec, args, config) {
  const cwd = await workingDirectory(ctx, exec)
  const filePath = resolveFilePath(args.path, cwd)
  assertReadable(filePath)
  const { buffer, stat } = await readFileBounded(filePath, maxBytesOf(config))
  const version = versionOf(buffer)
  const extension = extensionOf(filePath)
  const conversion = needsConversion(extension)
    ? await convertToXlsx({ ctx, exec, filePath, bytes: buffer, version, signal: exec.signal })
    : { buffer, sourceExtension: extension.slice(1), converted: false, warnings: [] }
  const workbook = openWorkbook(conversion.buffer, { filePath })
  return {
    cwd,
    filePath,
    buffer,
    stat,
    version,
    extension,
    converted: conversion.converted,
    conversionWarnings: conversion.warnings,
    workbookBuffer: conversion.buffer,
    workbook,
  }
}

/* ------------------------------------------------------------------ */
/* restore                                                             */
/* ------------------------------------------------------------------ */

/**
 * Restore one workbook from a backup. Shared by the xlsx_backup tool and the
 * xlsx-rollback command, so the UI and the model use one implementation.
 * @param {any} ctx
 * @param {any} exec
 * @param {{path: string, backup?: string, expectVersion?: string}} args
 * @param {any} config
 */
async function restoreFromBackup(ctx, exec, args, config) {
  const cwd = await workingDirectory(ctx, exec)
  const filePath = resolveFilePath(args.path, cwd)
  assertReadable(filePath)
  await authorizeWrite(ctx, exec, filePath, { reason: `Restore "${filePath}" from a backup` })
  const maxBytes = maxBytesOf(config)
  const backupPath = await resolveBackup(filePath, args.backup ?? fail('INVALID_ARGUMENT', 'restore needs a backup id or path', 'Call xlsx_backup with action="list" first.'), { backupDir: backupDirFor(cwd, config) })
  const current = await readFileBounded(filePath, maxBytes)
  if (args.expectVersion !== undefined && versionOf(current.buffer) !== args.expectVersion) {
    fail('VERSION_CONFLICT', `"${filePath}" changed since version ${args.expectVersion}; re-read it before restoring`, sharedText(localeNow(config), 'hint.reRead'))
  }
  const bytes = await readBackup(backupPath, maxBytes)
  validateRestoredBytes(filePath, bytes)
  const identity = await fileIdentity(filePath)
  const restored = await withFileLock(identity, async () => {
    const safety = await createBackup(filePath, current.buffer, {
      version: versionOf(current.buffer),
      backupDir: backupDirFor(cwd, config),
      keep: numericOption(config, 'keepBackups', 20, 1, 200),
      maxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
    })
    await writeFileAtomic(filePath, bytes)
    const committed = await fs.readFile(filePath)
    if (versionOf(committed) !== versionOf(bytes)) {
      fail('WRITE_VERIFY_FAILED', 'the restored file hash does not match the backup', 'Retry the restore.', { retryable: true })
    }
    validateRestoredBytes(filePath, committed)
    return {
      ok: true,
      file: filePath,
      restoredFrom: backupPath,
      safetyBackup: safety.path,
      version: versionOf(committed),
      bytes: committed.length,
    }
  })
  const auditPath = await recordAudit(config, cwd, {
    tool: 'xlsx_backup',
    actor: actorOf(exec),
    path: filePath,
    action: 'restore',
    restoredFrom: backupPath,
    safetyBackup: restored.safetyBackup,
    version: restored.version,
    previousVersion: versionOf(current.buffer),
  })
  return auditPath === null ? restored : { ...restored, audit: auditPath }
}

/* ------------------------------------------------------------------ */
/* edit core                                                           */
/* ------------------------------------------------------------------ */

/**
 * Edit one workbook. `.xlsx` family files are edited in place; a `.xls`/`.ods`
 * source is converted, edited, and saved as a sibling `.xlsx` (never BIFF).
 * @param {any} ctx
 * @param {any} exec
 * @param {any} args
 * @param {any} config
 */
async function executeEdit(ctx, exec, args, config) {
  try {
    return await executeEditCore(ctx, exec, args, config)
  } catch (error) {
    if (error !== null && typeof error === 'object') {
      const existing = error.details !== null && typeof error.details === 'object' ? error.details : {}
      error.details = {
        ...existing,
        ...(existing.applied === undefined ? { applied: false } : {}),
        ...(existing.committed === undefined ? { committed: false } : {}),
        ...(existing.rolledBack === undefined ? { rolledBack: false } : {}),
        ...(existing.phase === undefined ? { phase: 'preflight' } : {}),
        ...(existing.executedOperations === undefined ? { executedOperations: [] } : {}),
      }
    }
    throw error
  }
}

async function executeEditCore(ctx, exec, args, config) {
  if (Object.hasOwn(args, 'sheet')) {
    fail(
      'INVALID_ARGUMENT',
      'xlsx_edit does not accept a top-level sheet; put sheet on every worksheet-scoped operation instead',
      'Example: {"operations":[{"op":"set","sheet":"Input","range":"A1","values":[[1]]}]}',
    )
  }
  const cwd = await workingDirectory(ctx, exec)
  const filePath = resolveFilePath(args.path, cwd)
  assertEditable(filePath)
  const extension = extensionOf(filePath)
  const legacy = needsConversion(extension)
  // A legacy source is never written; only the .xlsx destination needs the
  // sandbox/approval check (applied below once the target is known).
  if (!legacy && args.dryRun !== true) await authorizeWrite(ctx, exec, filePath, { reason: `Edit "${filePath}"` })

  if (!needsConversion(extension)) {
    const result = await performEdit({
      filePath,
      operations: args.operations,
      cwd,
      dryRun: args.dryRun === true,
      backup: args.backup === undefined ? option(config, 'backup', true) !== false : args.backup !== false,
      expectVersion: args.expectVersion,
      recalc: args.recalc !== false,
      calculate: args.calculate === true,
      calculateAll: args.calculateAll === true,
      ...(args.recalculateSheets === undefined ? {} : { recalculateSheets: args.recalculateSheets }),
      ...(args.formulaLint === undefined ? {} : { formulaLint: args.formulaLint }),
      ...(args.sampleCheck === undefined ? {} : { sampleCheck: args.sampleCheck }),
      ...(args.dependencyCheck === undefined ? {} : { dependencyCheck: args.dependencyCheck }),
      previewFile: args.previewFile === true,
      maxFileBytes: maxBytesOf(config),
      backupDir: backupDirFor(cwd, config),
      keepBackups: numericOption(config, 'keepBackups', 20, 1, 200),
      backupMaxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
    })
    if (result.ok && result.dryRun !== true && result.unchanged !== true) {
      try {
        const auditPath = await recordAudit(config, cwd, editAuditRecord({
          tool: 'xlsx_edit',
          actor: actorOf(exec),
          filePath,
          result,
          extra: { previousVersion: args.expectVersion },
        }))
        if (auditPath !== null) result.audit = auditPath
      } catch (error) {
        result.auditError = error instanceof Error ? error.message : String(error)
      }
      if (result.backup !== null) result.restore = { tool: 'xlsx_backup', action: 'restore', backup: path.basename(String(result.backup)) }
      try {
        result.backups = (await listBackups(filePath, { backupDir: backupDirFor(cwd, config) })).slice(0, 10)
      } catch {
        result.backups = []
      }
      result.visual = args.visual === false
        ? { skipped: true, reason: 'visual check disabled for this call' }
        : await maybeAutoVisual(ctx, exec, config, cwd, filePath, result, args.visual === true)
      if (args.layout !== false) result.layoutReview = await layoutReviewForFile(filePath, args)
    }
    return result
  }

  // Legacy source: convert, edit in memory, then publish a real .xlsx.
  const { buffer } = await readFileBounded(filePath, maxBytesOf(config))
  const sourceVersion = versionOf(buffer)
  if (args.expectVersion !== undefined && String(args.expectVersion) !== sourceVersion) {
    fail('VERSION_CONFLICT', `"${filePath}" changed since it was read (expected ${args.expectVersion}, current ${sourceVersion})`, sharedText(localeNow(config), 'hint.reRead'))
  }
  const conversion = await convertToXlsx({ ctx, exec, filePath, bytes: buffer, version: sourceVersion, signal: exec.signal })
  const target = args.saveAs === undefined ? convertedTargetOf(filePath) : resolveFilePath(args.saveAs, cwd)
  if (extensionOf(target) !== '.xlsx') {
    fail('INVALID_ARGUMENT', `saveAs must be an .xlsx path, got "${target}"`, 'A .xls/.ods source cannot be written in place; choose an .xlsx destination.')
  }
  const planned = planEdit({
    buffer: conversion.buffer,
    filePath: target,
    operations: args.operations,
    version: sourceVersion,
    recalc: args.recalc,
    calculate: args.calculate === true,
    calculateAll: args.calculateAll === true,
    ...(args.recalculateSheets === undefined ? {} : { recalculateSheets: args.recalculateSheets }),
    ...(args.formulaLint === undefined ? {} : { formulaLint: args.formulaLint }),
    ...(args.sampleCheck === undefined ? {} : { sampleCheck: args.sampleCheck }),
    ...(args.dependencyCheck === undefined ? {} : { dependencyCheck: args.dependencyCheck }),
  })
  const result = planned.result
  result.dryRun = args.dryRun === true
  result.committed = false
  result.rolledBack = false
  result.phase = 'preflight'
  result.convertedFrom = filePath
  result.sourceFormat = extension.slice(1)
  result.warnings = [...conversion.warnings, ...(result.warnings ?? [])]
  if (planned.unchanged) return result
  if (args.dryRun === true) {
    result.wouldBeVersion = versionOf(planned.savedBuffer)
    result.wouldBeBytes = planned.savedBuffer.length
    result.stagedOperations = result.executedOperations
    result.phase = 'staged'
    result.savedAs = target
    result.hint = sharedText(localeNow(config), 'hint.savedAs')
    return result
  }
  await authorizeWrite(ctx, exec, target, { reason: `Write converted workbook "${target}"` })
  const wrote = await writeConvertedResult({
    sourcePath: filePath,
    destination: target,
    savedBuffer: planned.savedBuffer,
    expectedVersion: sourceVersion,
    overwrite: args.overwrite === true,
    backup: args.backup === undefined ? option(config, 'backup', true) !== false : args.backup !== false,
    backupDir: backupDirFor(cwd, config),
    keepBackups: numericOption(config, 'keepBackups', 20, 1, 200),
    backupMaxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
    maxFileBytes: maxBytesOf(config),
    cwd,
  })
  result.path = wrote.path
  result.version = wrote.version
  result.bytes = wrote.bytes
  result.backup = wrote.backup
  result.savedAs = wrote.path
  result.replaced = wrote.replaced
  result.originalVersion = sourceVersion
  result.applied = true
  result.committed = true
  result.rolledBack = false
  result.phase = 'committed'
  result.committedOperations = result.executedOperations
  result.hint = sharedText(localeNow(config), 'hint.savedAs')
  try {
    const auditPath = await recordAudit(config, cwd, editAuditRecord({
      tool: 'xlsx_edit',
      actor: actorOf(exec),
      filePath: wrote.path,
      result,
      extra: { previousVersion: sourceVersion, convertedFrom: filePath, savedAs: wrote.path },
    }))
    if (auditPath !== null) result.audit = auditPath
  } catch (error) {
    result.auditError = error instanceof Error ? error.message : String(error)
  }
  if (wrote.backup !== null) result.restore = { tool: 'xlsx_backup', action: 'restore', backup: path.basename(String(wrote.backup)) }
  try {
    result.backups = (await listBackups(wrote.path, { backupDir: backupDirFor(cwd, config) })).slice(0, 10)
  } catch {
    result.backups = []
  }
  result.visual = args.visual === false
    ? { skipped: true, reason: 'visual check disabled for this call' }
    : await maybeAutoVisual(ctx, exec, config, cwd, wrote.path, result, args.visual === true)
  if (args.layout !== false) result.layoutReview = await layoutReviewForFile(wrote.path, args)
  return result
}

/**
 * Compare the committed workbook with its stored visual baseline when the
 * Office engine is available and the config asks for it. A missing engine or a
 * failing render never fails the edit.
 * @param {any} ctx
 * @param {any} exec
 * @param {any} config
 * @param {string} cwd
 * @param {string} filePath
 * @param {any} result the committed edit result
 */
async function maybeAutoVisual(ctx, exec, config, cwd, filePath, result, forced = false) {
  if (!forced && option(config, 'visualMode', 'compare') === 'off') return undefined
  try {
    const committed = await fs.readFile(filePath)
    const version = versionOf(committed)
    let sheet
    try {
      const workbook = openWorkbook(committed, { filePath })
      const sheets = workbook.listSheets().filter(entry => entry.kind === 'worksheet')
      const changed = Array.isArray(result.diff) && result.diff.length > 0 ? result.diff[0].sheet : undefined
      sheet = sheets.find(entry => entry.name === changed)?.name
        ?? sheets.find(entry => entry.visibility !== 'hidden')?.name
        ?? sheets[0]?.name
    } catch { /* fall back to the renderer's default sheet */ }
    const visual = await visualCheck({
      ctx,
      exec,
      cwd,
      filePath,
      bytes: committed,
      version,
      extension: extensionOf(filePath).slice(1),
      sheet,
      dpi: 120,
      action: 'compare',
      signal: exec.signal,
    })
    return {
      action: visual.action,
      ...(visual.comparison === undefined ? {} : {
        identical: visual.comparison.identical,
        changedRatio: visual.comparison.changedRatio,
        changedPixels: visual.comparison.changedPixels,
      }),
      ...(visual.capturedBaseline === true ? { capturedBaseline: true } : {}),
      ...(visual.layout === undefined ? {} : { layout: visual.layout }),
      images: visual.images,
      ...(visual.note === undefined ? {} : { note: visual.note }),
    }
  } catch (error) {
    return { skipped: true, reason: error instanceof Error ? error.message : String(error) }
  }
}

/**
 * Cheap post-write layout review that does not depend on the Office renderer.
 * It deliberately returns only the top issues per sheet; xlsx_analyze remains
 * the full, paginated audit.
 */
async function layoutReviewForFile(filePath, args = {}) {
  try {
    const bytes = await fs.readFile(filePath)
    const workbook = openWorkbook(bytes, { filePath })
    const maxIssues = Number.isInteger(args.layoutMaxIssues) && args.layoutMaxIssues > 0 ? Math.min(args.layoutMaxIssues, 100) : 20
    const maxCells = Number.isInteger(args.layoutMaxCells) && args.layoutMaxCells > 0 ? args.layoutMaxCells : 20_000
    const sheets = []
    const issueCounts = {}
    let issueTotal = 0
    for (const sheet of workbook.listSheets()) {
      if (sheet.kind !== 'worksheet') continue
      const analyzed = analyzeSheetLayout(workbook, sheet, { maxIssues, maxCells, printPlan: false })
      if (analyzed.skipped === true) continue
      issueTotal += analyzed.issueTotal ?? 0
      for (const [type, count] of Object.entries(analyzed.issueCounts ?? {})) issueCounts[type] = (issueCounts[type] ?? 0) + count
      sheets.push({
        sheet: sheet.name,
        issueTotal: analyzed.issueTotal ?? 0,
        issueCounts: analyzed.issueCounts ?? {},
        issues: analyzed.issues ?? [],
        ...(analyzed.issuesTruncated === true ? { issuesTruncated: true } : {}),
        ...(analyzed.truncated === true ? { truncated: true } : {}),
      })
    }
    return {
      estimated: true,
      issueTotal,
      issueCounts,
      sheets,
      note: 'Heuristic layout review: wrapClipped -> autoFitRows; hash/truncated -> autoFitColumns; overflow is informational. Verify with xlsx_visual before delivery.',
    }
  } catch (error) {
    return { skipped: true, reason: error instanceof Error ? error.message : String(error) }
  }
}

/* ------------------------------------------------------------------ */
/* schemas                                                             */
/* ------------------------------------------------------------------ */

function buildOperationSchema() {
  return {
    type: 'object',
    additionalProperties: false,
    required: ['op'],
    properties: {
      op: { type: 'string', enum: ['set', 'style', 'styleFrom', 'formatTable', 'clear', 'merge', 'unmerge', 'column', 'row', 'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'append', 'fillDown', 'fillRight', 'sort', 'dedupe', 'replace', 'freeze', 'autofilter', 'layout', 'sheet', 'defineName', 'dataValidation', 'conditionalFormat', 'protect', 'hyperlink', 'comment', 'pageSetup', 'table', 'chart', 'sparkline', 'autoFitColumns', 'autoFitRows'], description: 'Operation kind.' },
      sheet: { type: 'string', description: 'Required on every worksheet-scoped write operation: exact worksheet name. It never falls back to the first visible sheet. The sheet operation is workbook-level and uses name instead.' },
      range: { type: 'string', description: 'A1 range for set/style/clear/merge/unmerge/autofilter. autofilter: omit range (or pass remove:true) to remove the filter.' },
      values: { type: 'array', items: { type: 'array' }, description: 'set: 2D values starting at range top-left; null/undefined cells are skipped (unlike cells[].value:null, which clears content). Strings beginning with "=" are stored as TEXT with a warning; put formulas in formulas/cell.formula or pass valueType:"text" explicitly. ISO date strings such as "2024-01-01" become Excel dates; use valueType:"text" to keep them literal.' },
      valueType: { type: 'string', enum: ['auto', 'text', 'date', 'number', 'boolean'], description: 'set: how values/cells[].value are interpreted. auto (default) detects ISO date strings; date forces ISO string or serial to an Excel date; text keeps ISO-looking strings as text.' },
      heights: { type: 'object', additionalProperties: true, description: 'row: compact map of row selection to height, e.g. {"2": 24, "3:5": 18}; a value of "auto" clears a custom height.' },
      widths: { type: 'object', additionalProperties: true, description: 'column: compact map of column selection to width, e.g. {"A": 14, "B:C": 18}. Applies widths in one operation.' },
      formulas: { type: 'array', items: { type: 'array' }, description: 'set: 2D formula strings (leading = optional) parallel to values.' },
      styles: { type: 'array', items: { type: 'array' }, description: 'set: 2D style objects parallel to values.' },
      cells: {
        type: 'array',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['ref'],
          properties: {
            ref: { type: 'string', description: 'Cell reference such as B2.' },
            value: { description: 'Cell value: string, number, boolean or null (null clears content).' },
            valueType: { type: 'string', enum: ['auto', 'text', 'date', 'number', 'boolean'], description: 'How value is interpreted; date converts an ISO date string or serial to an Excel date, text keeps ISO strings as text.' },
            formula: { type: 'string', description: 'Formula without or with a leading =.' },
            style: STYLE_SCHEMA,
            clear: { type: 'string', enum: ['content', 'style', 'all'], description: 'Clear content, style, or both before writing.' },
          },
        },
        description: 'set: sparse cell writes; each entry is one cell.',
      },
      commentCells: {
        type: 'array',
        description: 'comment: cells to annotate or clear. Each entry is {ref, text} to set a note, or {ref, remove:true} (or text:null) to delete it. Optional author.',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['ref'],
          properties: {
            ref: { type: 'string', description: 'Cell reference such as B2.' },
            text: { description: 'Comment text (up to 32767 characters); null removes the comment.' },
            author: { type: 'string', description: 'Optional author name (default DSH).' },
            remove: { type: 'boolean', description: 'Remove the comment at ref.' },
          },
        },
      },
      style: {
        oneOf: [
          STYLE_SCHEMA,
          { type: 'string', description: 'table: OOXML table style name such as TableStyleMedium9.' },
        ],
        description: `style/set/formatTable: style object applied to cells or ranges. table: table style name. ${STYLE_DESCRIPTION}`,
      },
      mode: { type: 'string', enum: ['merge', 'replace'], description: 'style/column/row: merge (default) keeps existing properties (for column/row, the dimension default style); replace starts from the default style.' },
      ranges: {
        type: 'array',
        description: 'style: compact array of {range, style, mode?} entries applied in one operation (e.g. borders on several areas at once).',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['range', 'style'],
          properties: {
            range: { type: 'string', description: 'A1 range to style.' },
            style: STYLE_SCHEMA,
            mode: { type: 'string', enum: ['merge', 'replace'], description: 'merge (default) or replace.' },
          },
        },
      },
      what: { type: 'string', enum: ['content', 'style', 'all'], description: 'clear: what to remove (default content).' },
      columns: { description: 'column: column selection such as "A:C", "A" or ["A","C:E"]; insertColumns/deleteColumns: one column range such as "B" or "C:D"; autoFitColumns: optional columns to widen (omit for every clipped column; wrapClipped and overflow are not widened).', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      width: { type: 'number', description: 'column: width in character units (0-255). chart: optional chart width in pixels (50-4000, default 640).' },
      hidden: { type: 'boolean', description: 'column/row: hide or show.' },
      rows: { description: 'row: row selection such as "2:5", "7" or ["2","5:8"]; insertRows/deleteRows: one row range such as "3" or "5:7"; autoFitRows: optional rows to fit (omit for every clipped wrapped row).', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      height: { description: 'row: height in points (0-409), or "auto" to clear a custom height and return to automatic sizing. chart: optional chart height in pixels (50-4000, default 360).', oneOf: [{ type: 'number' }, { type: 'string', enum: ['auto'] }] },
      cell: { type: 'string', description: 'freeze: top-left cell of the scrolling pane, e.g. B2 (omit to unfreeze). sparkline: the single target cell such as B2.' },
      defaultRowHeight: { type: 'number', description: 'layout: default row height.' },
      defaultColWidth: { type: 'number', description: 'layout: default column width.' },
      showGridLines: { type: 'boolean', description: 'layout: show or hide grid lines.' },
      tabColor: { type: 'string', description: 'layout: tab color (#RRGGBB or theme:N); use "none" to clear.' },
      action: { type: 'string', enum: ['add', 'create', 'update', 'resize', 'rename', 'swap', 'delete', 'move', 'duplicate', 'replace', 'remove'], description: 'sheet: add/rename/swap/delete/move/duplicate (swap uses sheets:[A,B] and rewrites references once); table: create(default)/update/resize/rename/delete; chart: add(default)/update/delete; conditionalFormat: add(default)/replace/remove.' },
      name: { type: 'string', description: 'sheet: existing worksheet name or new name; table: new table name; chart series: series name; assertion/scenario: optional label.' },
      sheets: { type: 'array', items: { type: 'string' }, minItems: 2, maxItems: 2, description: 'sheet action swap: exactly two existing worksheet names whose names should be exchanged atomically.' },
      newName: { type: 'string', description: 'sheet rename/duplicate: new name.' },
      index: { type: 'integer', description: 'sheet add/move/duplicate: zero-based target position.' },
      localSheet: { description: 'defineName: optional worksheet name (or index) for a sheet-local name.', oneOf: [{ type: 'string' }, { type: 'integer' }] },
      refersTo: { type: 'string', description: 'defineName: formula/reference the name points to, such as Sales!$B$2:$B$100.' },
      table: { description: 'append: extend an existing table (name or true for the first table on the sheet). table operation: existing table name for update/resize/rename/delete, or optional name for create.', oneOf: [{ type: 'string' }, { type: 'boolean' }] },
      keys: {
        type: 'array',
        description: 'sort/dedupe: key columns in priority order. A key column is a letter ("B") or a 1-based offset inside range.',
        items: {
          type: 'object',
          additionalProperties: false,
          properties: {
            column: { description: 'Column letter or 1-based offset inside range.', oneOf: [{ type: 'string' }, { type: 'integer' }] },
            order: { type: 'string', enum: ['asc', 'desc'], description: 'sort: direction (default asc).' },
          },
        },
      },
      hasHeader: { type: 'boolean', description: 'sort/dedupe/formatTable: keep the first row as a header. For sort/dedupe, omit to auto-detect a high-confidence header; true/false makes the intent explicit.' },
      keep: { type: 'string', enum: ['first', 'last'], description: 'dedupe: which duplicate row to keep (default first).' },
      find: { type: 'string', description: 'replace: literal text (or regular expression when regex is true).' },
      replace: { type: 'string', description: 'replace: replacement text (empty clears the match).' },
      target: { type: 'string', enum: ['values', 'formulas', 'both'], description: 'replace: what to search; default both.' },
      matchCase: { type: 'boolean', description: 'replace: case-sensitive matching (default false).' },
      regex: { type: 'boolean', description: 'replace: treat find as a regular expression.' },
      wholeCell: { type: 'boolean', description: 'replace: match only when the entire cell text equals find.' },
      type: { type: 'string', description: 'dataValidation: list, whole, decimal, date, time, textLength, custom or any. conditionalFormat: expression, cellIs, colorScale, dataBar, iconSet, duplicateValues, uniqueValues, containsBlanks, notContainsBlanks, containsErrors, notContainsErrors, top10, aboveAverage or containsText (prefer preset/predicate). sparkline: line (default), column or winLoss.' },
      operator: { type: 'string', description: 'dataValidation comparison operator (between, notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual) or the same set for conditionalFormat cellIs.' },
      list: { type: 'array', items: { type: 'string' }, description: 'dataValidation type "list": dropdown options; encoded as a quoted comma list (use formula1 for a range reference instead).' },
      formula1: { type: 'string', description: 'dataValidation: first formula/value (for list either "a,b" or a range reference). conditionalFormat expression: condition formula; cellIs: comparison value formula.' },
      formula2: { type: 'string', description: 'dataValidation/conditionalFormat cellIs: second formula for between/notBetween.' },
      allowBlank: { type: 'boolean', description: 'dataValidation: allow empty cells.' },
      showInputMessage: { type: 'boolean', description: 'dataValidation: show the input prompt.' },
      showErrorMessage: { type: 'boolean', description: 'dataValidation: show the error alert.' },
      promptTitle: { type: 'string', description: 'dataValidation: input prompt title.' },
      prompt: { type: 'string', description: 'dataValidation: input prompt text.' },
      errorTitle: { type: 'string', description: 'dataValidation: error alert title.' },
      error: { type: 'string', description: 'dataValidation: error alert text.' },
      errorStyle: { type: 'string', enum: ['stop', 'warning', 'information'], description: 'dataValidation: error alert style.' },
      colors: { type: 'array', items: { type: 'string' }, description: 'conditionalFormat colorScale: two or three colors; dataBar: one color.' },
      color: { type: 'string', description: 'conditionalFormat dataBar: single bar color.' },
      iconSet: { type: 'string', description: 'conditionalFormat iconSet: e.g. 3TrafficLights1, 3Arrows, 4Arrows, 5Arrows, 5Rating.' },
      showValue: { type: 'boolean', description: 'conditionalFormat dataBar: show the cell value next to the bar (default true).' },
      stopIfTrue: { type: 'boolean', description: 'conditionalFormat: stop evaluating lower-priority rules when this rule is true.' },
      priority: { type: 'integer', description: 'conditionalFormat: optional rule priority (1 is highest); defaults to the next unused priority.' },
      enabled: { type: 'boolean', description: 'protect: true (default) add sheet protection, false remove it.' },
      password: { type: 'string', description: 'protect: optional worksheet password (legacy Excel hash).' },
      allow: { type: 'array', items: { type: 'string' }, description: 'protect: permissions to leave allowed, e.g. ["sort","autoFilter","selectLockedCells","selectUnlockedCells"]. Default allows selection, sorting and filtering.' },
      remove: { type: 'boolean', description: 'protect: true removes sheet protection (same as enabled:false). comment: true removes the comment at ref. autofilter: true removes the worksheet auto filter (same as omitting range). conditionalFormat: true removes all rules touching range.' },
      ref: { type: 'string', description: 'hyperlink: target cell reference such as A1. comment: cell reference when using the single-ref form with text/remove.' },
      url: { type: 'string', description: 'hyperlink: external URL target.' },
      location: { type: 'string', description: 'hyperlink: internal target such as "目录!A1" or "\'报价\'!B2" (navigation inside the workbook).' },
      display: { type: 'string', description: 'hyperlink: optional display text.' },
      tooltip: { type: 'string', description: 'hyperlink: optional tooltip.' },
      text: { type: 'string', description: 'comment: note text (use "" with remove:true or text:null to delete). conditionalFormat preset textContains: substring to match.' },
      author: { type: 'string', description: 'comment: optional author for the single-ref form (default DSH).' },
      orientation: { type: 'string', enum: ['portrait', 'landscape'], description: 'pageSetup: page orientation.' },
      paperSize: { type: 'integer', description: 'pageSetup: paper size code (1 Letter, 5 Legal, 8 A3, 9 A4, 11 A5, ... 1-118).' },
      scale: { type: 'integer', description: 'pageSetup: print scale percentage (10-400); clears fit-to-page.' },
      fitToPage: { type: 'boolean', description: 'pageSetup: fit print area to fitToWidth x fitToHeight pages (false clears fit-to-page).' },
      fitToWidth: { type: 'integer', description: 'pageSetup: number of pages wide to fit (0 = automatic, 1-1000); implies fitToPage:true.' },
      fitToHeight: { type: 'integer', description: 'pageSetup: number of pages tall to fit (0 = automatic, 1-1000); implies fitToPage:true.' },
      pageOrder: { type: 'string', enum: ['downThenOver', 'overThenDown'], description: 'pageSetup: order pages are numbered and printed.' },
      firstPageNumber: { type: 'integer', description: 'pageSetup: first printed page number.' },
      useFirstPageNumber: { type: 'boolean', description: 'pageSetup: start page numbering at firstPageNumber.' },
      margins: {
        type: 'object',
        additionalProperties: false,
        description: 'pageSetup: page margins in inches.',
        properties: {
          left: { type: 'number', description: 'Left margin in inches.' },
          right: { type: 'number', description: 'Right margin in inches.' },
          top: { type: 'number', description: 'Top margin in inches.' },
          bottom: { type: 'number', description: 'Bottom margin in inches.' },
          header: { type: 'number', description: 'Header margin in inches.' },
          footer: { type: 'number', description: 'Footer margin in inches.' },
        },
      },
      header: {
        description: 'pageSetup: header text. A string uses Excel header codes (&L left, &C center, &R right, &P page, &N pages, &D date), or an object {left, center, right}; pass "" to clear.',
        oneOf: [
          { type: 'string' },
          {
            type: 'object',
            additionalProperties: false,
            properties: {
              left: { type: 'string' },
              center: { type: 'string' },
              right: { type: 'string' },
            },
          },
        ],
      },
      footer: {
        description: 'pageSetup: footer text, same string or {left, center, right} form as header.',
        oneOf: [
          { type: 'string' },
          {
            type: 'object',
            additionalProperties: false,
            properties: {
              left: { type: 'string' },
              center: { type: 'string' },
              right: { type: 'string' },
            },
          },
        ],
      },
      centerHorizontally: { type: 'boolean', description: 'pageSetup: center the print area horizontally on the page.' },
      centerVertically: { type: 'boolean', description: 'pageSetup: center the print area vertically on the page.' },
      gridLines: { type: 'boolean', description: 'pageSetup: print grid lines.' },
      blackAndWhite: { type: 'boolean', description: 'pageSetup: print in black and white.' },
      draft: { type: 'boolean', description: 'pageSetup: draft quality printing.' },
      printArea: { type: 'string', description: 'pageSetup: print area range such as "A1:D20"; pass "" to clear. Stored as the sheet-local _xlnm.Print_Area name.' },
      printTitlesRows: { type: 'string', description: 'pageSetup: rows repeated on each printed page, such as "1:2"; pass "" to clear.' },
      printTitlesColumns: { type: 'string', description: 'pageSetup: columns repeated on each printed page, such as "A:B"; pass "" to clear.' },
      chartType: { type: 'string', enum: ['column', 'bar', 'line', 'area', 'pie'], description: 'chart: chart family (column = vertical bars, bar = horizontal bars, line, area, pie).' },
      title: { type: 'string', description: 'chart: optional chart title (empty string lets the application auto-title).' },
      series: {
        type: 'array',
        description: 'chart: one or more series. Each has values (single-row or single-column range; required when adding a series), optional name/categories, color, smooth, dataLabels, type (column/bar/line/area for combo plots) and axis (primary/secondary). Pie takes exactly one series.',
        items: {
          type: 'object',
          additionalProperties: false,
          properties: {
            name: { type: 'string', description: 'Series name.' },
            values: { type: 'string', description: 'Single-row or single-column A1 range with the series values, optionally sheet-qualified.' },
            categories: { type: 'string', description: 'Optional single-row/column range with category labels; overrides chart categories for this series.' },
            color: { type: 'string', description: 'Series color (#RRGGBB, named color, theme:N or indexed:N).' },
            smooth: { type: 'boolean', description: 'Smooth this line series.' },
            dataLabels: DATA_LABELS_SCHEMA,
            type: { type: 'string', enum: ['column', 'bar', 'line', 'area'], description: 'Series chart type for a combo plot.' },
            axis: { type: 'string', enum: ['primary', 'secondary'], description: 'Value axis for this series; secondary adds a right-hand value axis.' },
          },
        },
      },
      categories: { type: 'string', description: 'chart: optional shared category range (same length as each series).' },
      anchor: { type: 'string', description: 'chart: top-left cell where the chart floats, e.g. E2. Defaults to a blank column after the used range.' },
      dataRange: { type: 'string', description: 'sparkline: source data as a single-row or single-column A1 range, e.g. A2:A10 (may name another sheet).' },
      markers: { type: 'boolean', description: 'sparkline: show markers.' },
      highPoint: { type: 'boolean', description: 'sparkline: highlight the high point.' },
      lowPoint: { type: 'boolean', description: 'sparkline: highlight the low point.' },
      negative: { type: 'boolean', description: 'sparkline: highlight negative values.' },
      firstPoint: { type: 'boolean', description: 'sparkline: highlight the first point.' },
      lastPoint: { type: 'boolean', description: 'sparkline: highlight the last point.' },
      displayXAxis: { type: 'boolean', description: 'sparkline: display the horizontal axis.' },
      displayHidden: { type: 'boolean', description: 'sparkline: include data from hidden rows/columns.' },
      seriesColor: { type: 'string', description: 'sparkline: series color (#RRGGBB or named color).' },
      negativeColor: { type: 'string', description: 'sparkline: negative point color.' },
      axisColor: { type: 'string', description: 'sparkline: axis color.' },
      markersColor: { type: 'string', description: 'sparkline: marker color.' },
      firstColor: { type: 'string', description: 'sparkline: first point color.' },
      lastColor: { type: 'string', description: 'sparkline: last point color.' },
      highColor: { type: 'string', description: 'sparkline: high point color.' },
      lowColor: { type: 'string', description: 'sparkline: low point color.' },
      from: { type: 'string', description: 'styleFrom: source cell such as "A1" or "Sales!A1" whose exact style is copied to range.' },
      preset: { type: 'string', description: 'formatTable: visual preset business (default), finance or minimal. conditionalFormat: rule preset name (alias of predicate): duplicates, unique, blanks, notBlanks, errors, notErrors, top10, bottom10, aboveAverage, belowAverage, textContains, dateWithinDays. For cell styles put preset inside the style object.' },
      predicate: { type: 'string', description: 'conditionalFormat preset alias. One of duplicates, unique, blanks, notBlanks, errors, notErrors, top10, bottom10, aboveAverage, belowAverage, textContains, dateWithinDays. preset is an alias for this field.' },
      thresholds: {
        type: 'array',
        description: 'conditionalFormat colorScale/dataBar/iconSet thresholds. Each entry is {type:"min"|"max"|"num"|"percent"|"percentile"|"formula", value?:number|string}. Counts must match the colors/icons; min/max omit value.',
        items: {
          type: 'object',
          additionalProperties: false,
          required: ['type'],
          properties: {
            type: { type: 'string', enum: ['min', 'max', 'num', 'percent', 'percentile', 'formula'] },
            value: { oneOf: [{ type: 'number' }, { type: 'string' }] },
          },
        },
      },
      template: { type: 'string', enum: ['dropdown', 'numberRange', 'dateRange', 'required'], description: 'dataValidation template: dropdown (list/source), numberRange (min/max, optional integer:true), dateRange (min/max), required (non-empty text).' },
      source: { description: 'dataValidation dropdown source: an A1 range string, a formula, or an array of option strings.', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      min: { description: 'dataValidation numberRange/dateRange lower bound: number, ISO date or formula/reference.', oneOf: [{ type: 'number' }, { type: 'string' }] },
      max: { description: 'dataValidation numberRange/dateRange upper bound: number, ISO date or formula/reference.', oneOf: [{ type: 'number' }, { type: 'string' }] },
      integer: { type: 'boolean', description: 'dataValidation numberRange: true uses whole-number validation.' },
      days: { type: 'number', description: 'conditionalFormat dateWithinDays: look-ahead window in days (positive finite number).' },
      rank: { type: 'integer', description: 'conditionalFormat top10/bottom10: number of items (1-1000, default 10).' },
      percent: { type: 'boolean', description: 'conditionalFormat top10/bottom10: rank as a percentage of the range.' },
      minLength: { type: 'integer', description: 'conditionalFormat dataBar: minimum bar length percentage (0-100).' },
      maxLength: { type: 'integer', description: 'conditionalFormat dataBar: maximum bar length percentage (0-100).' },
      zebra: { type: 'boolean', description: 'formatTable: apply alternating row shading (default true).' },
      totalsRow: { type: 'boolean', description: 'formatTable: style the last row as a total row (default false).' },
      autoFilter: { type: 'boolean', description: 'formatTable: add an auto filter for the data body (default true with a header).' },
      freezeHeader: { type: 'boolean', description: 'formatTable: freeze rows above the header and columns left of it (default true with a header).' },
      fitColumns: { type: 'boolean', description: 'formatTable: run autoFitColumns after styling (default true).' },
      fitRows: { type: 'boolean', description: 'formatTable: run autoFitRows after styling (default true).' },
      print: { type: 'boolean', description: 'formatTable: add print-ready landscape/fit-to-width/repeat-header page setup (default false).' },
      numberFormats: { type: 'object', additionalProperties: { type: 'string' }, description: 'formatTable: explicit number formats keyed by column letter or header name, e.g. {D:"$#,##0.00"}.' },
      autoFormulas: { type: 'boolean', description: 'append: copy formulas from the row above into appended cells that have no explicit value/formula (default true).' },
      showHeader: { type: 'boolean', description: 'table create: treat the first range row as a header row (default true).' },
      showFirstColumn: { type: 'boolean', description: 'table: emphasize the first column.' },
      showLastColumn: { type: 'boolean', description: 'table: emphasize the last column.' },
      showRowStripes: { type: 'boolean', description: 'table: banded rows (default true).' },
      showColumnStripes: { type: 'boolean', description: 'table: banded columns (default false).' },
      showTotals: { type: 'boolean', description: 'table: show/mark a totals row. The table range must already include that last row; use totalsFunctions to set per-column aggregation metadata.' },
      totalsFunctions: { type: 'object', additionalProperties: { type: 'string' }, description: 'table: metadata mapping header name or column letter to sum/count/average/max/min for totalsRowFunction.' },
      chart: { type: 'integer', description: 'chart update/delete: one-based position of the chart among chart frames on the worksheet (default 1).' },
      legend: { type: 'string', enum: ['none', 'right', 'left', 'top', 'bottom'], description: 'chart: legend position; none removes the legend.' },
      grouping: { type: 'string', enum: ['clustered', 'stacked', 'percentStacked', 'standard'], description: 'chart: grouping for bar/column/line/area plots (column/area clustered maps to standard for line/area).' },
      showGridlines: { type: 'boolean', description: 'chart: show or hide the primary value-axis major gridlines.' },
      xAxisTitle: { type: 'string', description: 'chart: category-axis title.' },
      yAxisTitle: { type: 'string', description: 'chart: value-axis title.' },
      yAxisMin: { type: 'number', description: 'chart: primary value-axis minimum.' },
      yAxisMax: { type: 'number', description: 'chart: primary value-axis maximum.' },
      yAxisNumFmt: { type: 'string', description: 'chart: primary value-axis number format code.' },
      xAxisNumFmt: { type: 'string', description: 'chart: category-axis number format code.' },
      gapWidth: { type: 'integer', description: 'chart: bar/column/area gap width percentage (0-500).' },
      overlap: { type: 'integer', description: 'chart: bar/column/area overlap percentage (-100..100).' },
      smooth: { type: 'boolean', description: 'chart: smooth line series (line charts).' },
      dataLabels: DATA_LABELS_SCHEMA,
      maxCells: { type: 'integer', description: 'autoFitColumns/autoFitRows: maximum cells to scan for layout recommendations (default 200000).' },
      maxHeight: { type: 'number', description: 'autoFitRows: maximum row height in points (0-409, default 409). Capped rows still clip and are reported in warnings.' },
    },
  }
}

/* ------------------------------------------------------------------ */
/* registration                                                        */
/* ------------------------------------------------------------------ */

/**
 * Register the workbook tools and, when the Host exposes the command registry,
 * the `xlsx-rollback` slash command used by the Client backup timeline.
 * @param {any} ctx
 * @param {any} [config]
 * @returns {() => void} cleanup for all registrations
 */
export function registerTools(ctx, config = {}) {
  const locale = localeNow(config)
  const descriptions = descriptionsFor(locale)
  const titles = presentationTitles(locale)
  /** @type {(() => void)[]} */
  const disposers = []

  disposers.push(ctx.tools.register(inspectTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(readTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(profileTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(createTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(editTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(jobTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(calcTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(backupTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(batchTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(visualTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(auditTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(analyzeTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(exportTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(convertTool(ctx, config, descriptions, titles)))

  const commands = ctx.get?.('commands')
  if (typeof commands?.register === 'function') {
    disposers.push(commands.register({
      name: 'xlsx-rollback',
      description: 'Restore a workbook from a backup: /xlsx-rollback {"path":"book.xlsx","backup":"<id>"}',
      input: { hint: '{"path":"book.xlsx","backup":"<backup id>"}' },
      handler: async invocation => {
        const localeForCommand = localeNow(config)
        try {
          const parsed = parseRollbackInput(invocation.rawInput)
          const result = await restoreFromBackup(ctx, commandExec(invocation), parsed, config)
          return { kind: 'success', text: localeForCommand === 'zh' ? `已从备份恢复 ${result.file}（版本 ${result.version}）` : `Restored ${result.file} from ${path.basename(String(result.restoredFrom))} (version ${result.version})` }
        } catch (error) {
          const structured = toToolError(error, localeForCommand)
          return { kind: 'error', text: `${structured.error.code}: ${structured.error.message}${structured.error.hint === undefined ? '' : ` — ${structured.error.hint}`}` }
        }
      },
    }))
  }

  return () => {
    for (const dispose of disposers.reverse()) dispose()
  }
}

/** @param {any} invocation */
function commandExec(invocation) {
  return {
    agent: invocation.agent,
    session: invocation.agent?.session,
    signal: invocation.signal,
    name: 'xlsx-rollback',
  }
}

/** @param {string} rawInput */
function parseRollbackInput(rawInput) {
  const text = String(rawInput ?? '').trim()
  if (text === '') fail('INVALID_ARGUMENT', 'xlsx-rollback needs a workbook path and a backup id', 'Use /xlsx-rollback {"path":"book.xlsx","backup":"<id>"}.')
  if (text.startsWith('{')) {
    try {
      const parsed = JSON.parse(text)
      if (typeof parsed?.path !== 'string' || typeof parsed?.backup !== 'string') {
        fail('INVALID_ARGUMENT', 'xlsx-rollback JSON needs string fields "path" and "backup"')
      }
      return { path: parsed.path, backup: parsed.backup }
    } catch (error) {
      if (error instanceof XlsxError) throw error
      fail('INVALID_ARGUMENT', `xlsx-rollback JSON is invalid: ${error instanceof Error ? error.message : String(error)}`, 'Use /xlsx-rollback {"path":"book.xlsx","backup":"<id>"}.')
    }
  }
  const parts = text.match(/"[^"]*"|\S+/gu) ?? []
  if (parts.length < 2) fail('INVALID_ARGUMENT', 'xlsx-rollback needs a workbook path and a backup id', 'Use /xlsx-rollback {"path":"book.xlsx","backup":"<id>"}.')
  const backup = parts.pop().replace(/^"|"$/gu, '')
  const workbook = parts.join(' ').replace(/^"|"$/gu, '')
  return { path: workbook, backup }
}

/* ------------------------------------------------------------------ */
/* tools                                                               */
/* ------------------------------------------------------------------ */

function inspectTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_inspect',
    description: descriptions.xlsx_inspect,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path, absolute or relative to the session working directory.' },
        sheet: { type: 'string', description: 'Optional exact worksheet name; omit to inspect every sheet.' },
        include: {
          type: 'array',
          description: 'Optional sections: summary, sheets, namedRanges, features, styles, theme, warnings. Default: summary, sheets, warnings.',
          items: { type: 'string', enum: ['summary', 'sheets', 'namedRanges', 'features', 'styles', 'theme', 'warnings'] },
        },
        maxStyles: { type: 'integer', description: 'Maximum number of distinct style samples to return (default 40, max 200).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.inspect} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const loaded = await loadWorkbook(ctx, exec, args, config)
      const value = inspectWorkbook(loaded.workbook, args, {
        path: loaded.filePath,
        bytes: loaded.buffer.length,
        version: loaded.version,
        extension: loaded.extension.slice(1),
      })
      if (loaded.converted) {
        value.sourceFormat = loaded.extension.slice(1)
        value.converted = true
        value.warnings = [...(value.warnings ?? []), ...loaded.conversionWarnings]
      }
      return value
    }),
  }
}

function readTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_read',
    description: descriptions.xlsx_read,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path.' },
        sheet: { type: 'string', description: 'Worksheet name or zero-based index; default is the first visible worksheet.' },
        range: { type: 'string', description: 'A1 range such as A1:F20, A1, A:A or 2:5; default is the used range. A sheet prefix is accepted.' },
        maxCells: { type: 'integer', description: 'Maximum cells to return (default 2000, hard limit 20000). Truncation returns nextRange.' },
        styleDetail: { type: 'string', enum: ['none', 'compact', 'full'], description: 'Style detail: none omits styles, compact (default) returns non-default styles only, full keeps the complete descriptor.' },
        include: {
          type: 'array',
          description: 'Optional sections: formulas, merges, layout, pageSetup, validation, comments, hyperlinks, tables, conditionalFormats, calculation. Default: formulas, merges, layout. pageSetup adds the sheet print settings, margins, headers/footers, print area/titles and manual breaks. calculation adds formulaCache: formula cells whose cached <v> is missing, stale or unsupported.',
          items: { type: 'string', enum: ['formulas', 'merges', 'layout', 'pageSetup', 'validation', 'comments', 'hyperlinks', 'tables', 'conditionalFormats', 'calculation'] },
        },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.read} ${String(args?.sheet ?? 'sheet')} ${String(args?.range ?? '')}`.trim(), args?.path),
    execute: run(config, async (args, exec) => {
      const loaded = await loadWorkbook(ctx, exec, args, config)
      const value = readWorkbookRange(loaded.workbook, args, {
        path: loaded.filePath,
        bytes: loaded.buffer.length,
        version: loaded.version,
      })
      if (loaded.converted) {
        value.sourceFormat = loaded.extension.slice(1)
        value.converted = true
      }
      return value
    }),
  }
}

function profileTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_profile',
    description: descriptions.xlsx_profile,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path, absolute or relative to the session working directory.' },
        sheet: { type: 'string', description: 'Optional worksheet name or zero-based index; default profiles every worksheet.' },
        range: { type: 'string', description: 'Optional A1 range to profile on one worksheet (requires sheet, or a sheet-qualified range).' },
        maxRows: { type: 'integer', description: 'Maximum rows scanned per sheet (default 50000, max 200000).' },
        maxColumns: { type: 'integer', description: 'Maximum columns scanned per sheet (default 80, max 500).' },
        maxDistinct: { type: 'integer', description: 'Maximum distinct values retained per column before counts are capped (default 25, max 200).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.profile} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const loaded = await loadWorkbook(ctx, exec, args, config)
      const profile = profileWorkbook(loaded.workbook, {
        sheet: args.sheet,
        range: args.range,
        maxRows: args.maxRows,
        maxColumns: args.maxColumns,
        maxDistinct: args.maxDistinct,
      })
      return {
        ok: true,
        file: fileInfoOf(loaded),
        ...(loaded.converted ? { convertedFrom: loaded.filePath, sourceFormat: loaded.extension.slice(1), warnings: loaded.conversionWarnings } : {}),
        ...profile,
      }
    }),
  }
}

function createTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_create',
    description: descriptions.xlsx_create,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'New workbook path (.xlsx or .xltx), absolute or relative to the session working directory.' },
        sheets: { type: 'array', items: { type: 'string' }, description: 'New workbook only: worksheet names in tab order; the first becomes the initial sheet. Not allowed with template or overwrite.' },
        template: { type: 'string', description: 'Optional existing workbook to use as the starting point. With no operations the bytes are copied verbatim.' },
        operations: { type: 'array', items: buildOperationSchema(), description: 'Operations applied after creation, in order (same schema as xlsx_edit).' },
        overwrite: { type: 'boolean', description: 'Replace an existing file (default false). The existing workbook is used as the base and a backup is kept.' },
        dryRun: { type: 'boolean', description: 'Build and validate the workbook without writing it.' },
        layout: { type: 'boolean', description: 'Attach a compact native layoutReview of the written workbook (issueCounts, top issues, suggested actions). Default true; pass false to skip.' },
        layoutMaxIssues: { type: 'integer', description: 'layoutReview: maximum issues per sheet (default 20, capped at 100).' },
        layoutMaxCells: { type: 'integer', description: 'layoutReview: maximum cells scanned per sheet (default 20000).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.create} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const cwd = await workingDirectory(ctx, exec)
      const filePath = resolveFilePath(args.path, cwd)
      const extension = extensionOf(filePath)
      if (extension !== '.xlsx' && extension !== '.xltx') {
        fail('XLS_WRITE_UNSUPPORTED', `cannot create "${filePath}": new workbooks are .xlsx/.xltx only, got ${extension || '(none)'}`, 'Create an .xlsx, then use xlsx_convert if you need a legacy copy.', {
          zh: `无法新建 "${filePath}"：新工作簿只能使用 .xlsx/.xltx，得到 ${extension || '(无)'}`,
          zhHint: '先新建 .xlsx；需要旧格式时再转换。',
        })
      }
      if (args.dryRun !== true) await authorizeWrite(ctx, exec, filePath, { reason: `Create "${filePath}"` })
      if (args.template !== undefined && args.template !== null && args.template !== '') {
        const templatePath = resolveFilePath(args.template, cwd)
        if (!XLSX_FAMILY.has(extensionOf(templatePath))) {
          fail('UNSUPPORTED_FORMAT', `template "${templatePath}" is not an OOXML workbook`, 'Use an .xlsx/.xlsm/.xltx/.xltm template, or convert the legacy template with xlsx_convert first.', {
            zh: `模板 "${templatePath}" 不是 OOXML 工作簿`,
            zhHint: '请使用 .xlsx/.xlsm/.xltx/.xltm 模板，或先用 xlsx_convert 转换旧模板。',
          })
        }
      }
      const result = await performCreate({
        filePath,
        cwd,
        sheets: args.sheets,
        template: args.template,
        operations: args.operations ?? [],
        overwrite: args.overwrite === true,
        dryRun: args.dryRun === true,
        backupDir: backupDirFor(cwd, config),
        keepBackups: numericOption(config, 'keepBackups', 20, 1, 200),
        backupMaxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
      })
      if (result.ok && result.dryRun !== true) {
        const auditPath = await recordAudit(config, cwd, editAuditRecord({
          tool: 'xlsx_create',
          actor: actorOf(exec),
          filePath,
          result,
          extra: { previousVersion: undefined },
        }))
        if (auditPath !== null) result.audit = auditPath
        if (args.layout !== false) result.layoutReview = await layoutReviewForFile(filePath, args)
      }
      return result
    }),
  }
}

function editTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_edit',
    description: descriptions.xlsx_edit,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path', 'operations'],
      properties: {
        path: { type: 'string', description: 'Workbook path (.xlsx/.xlsm/.xltx/.xltm, or a legacy .xls/.ods that is converted first).' },
        operations: { type: 'array', items: buildOperationSchema(), description: 'One or more operations, each with an op field.' },
        dryRun: { type: 'boolean', description: 'Compute changes and validation without writing (default false). A dry run reports the current version/bytes and the hypothetical wouldBeVersion/wouldBeBytes.' },
        backup: { type: 'boolean', description: 'Create a backup before writing (default true).' },
        expectVersion: { type: 'string', description: 'Version token returned by xlsx_inspect/xlsx_read; a mismatch refuses the edit.' },
        recalc: { type: 'boolean', description: 'When content changes, invalidate affected downstream caches and mark the workbook fullCalcOnLoad (default true). Pass false only when stale caches are acceptable.' },
        calculate: { type: 'boolean', description: 'Evaluate the whole workbook with the built-in engine and persist computed results as cached values, so cross-sheet dependants cannot stay stale. calculation.sheets reports per-sheet totals; pair with recalculateSheets to request only named sheets.' },
        calculateAll: { type: 'boolean', description: 'Evaluate every worksheet in the workbook and persist all computed results as cached values, regardless of which sheets were edited. Reports calculation.sheets per sheet.' },
        recalculateSheets: { type: 'array', items: { type: 'string' }, description: 'Evaluate and cache the named worksheets, or ["all"] for the whole workbook when combined with calculate/calculateAll.' },
        formulaLint: { type: 'boolean', description: 'Return formulaLint: static compatibility check of written formulas against the built-in engine (unsupported functions, parse errors).' },
        sampleCheck: { description: 'Return sampleCheck: trial-evaluate written formulas after the edit (true = 20 samples, or an integer 1-1000) and list error/unsupported results.', oneOf: [{ type: 'boolean' }, { type: 'integer' }] },
        dependencyCheck: { type: 'boolean', description: 'Return dependencyCheck: parsed references, functions and unsupported functions for the written formulas.' },
        previewFile: { type: 'boolean', description: 'dryRun only: also write the would-be result to a temp .xlsx and return previewPath, so a rendering tool can screenshot it.' },
        saveAs: { type: 'string', description: '.xls/.ods only: the .xlsx output path. Defaults to the source path with a .xlsx extension.' },
        overwrite: { type: 'boolean', description: '.xls/.ods only: replace an existing saveAs target (default false).' },
        visual: { type: 'boolean', description: 'Force or disable the post-write visual comparison (default follows the plugin visualMode).' },
        layout: { type: 'boolean', description: 'Attach a compact native layoutReview after a committed edit (issueCounts, top issues, suggested actions). Default true; pass false to skip.' },
        layoutMaxIssues: { type: 'integer', description: 'layoutReview: maximum issues per sheet (default 20, capped at 100).' },
        layoutMaxCells: { type: 'integer', description: 'layoutReview: maximum cells scanned per sheet (default 20000).' },
        requestId: { type: 'string', description: 'Idempotency key. Retrying with the same requestId in the same Session returns the existing job/result instead of applying the edit twice.' },
        background: { type: 'boolean', description: 'Return a job_id immediately and run the edit in the background.' },
        waitMs: { type: 'integer', description: 'Maximum milliseconds to wait before returning a job_id (default 15000, max 300000; 0 returns immediately).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.edit} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => executeAsJob('xlsx_edit', args, exec, config, () => executeEdit(ctx, exec, args, config))),
  }
}

function jobTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_job',
    description: descriptions.xlsx_job,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['jobId'],
      properties: {
        jobId: { type: 'string', description: 'Job id returned by xlsx_edit or xlsx_batch when it exceeded its wait threshold.' },
        waitMs: { type: 'integer', description: 'Wait up to this many milliseconds for the job to finish (default 0, max 300000).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.job} ${String(args?.jobId ?? '')}`.trim(), undefined),
    execute: run(config, async args => {
      const job = jobs.get(String(args.jobId))
      if (job === undefined) {
        fail('JOB_NOT_FOUND', `job "${args.jobId}" was not found or has expired`, 'Use the job_id returned by xlsx_edit or xlsx_batch; finished jobs are kept for the latest 100 operations.')
      }
      const requestedWait = Number(args.waitMs ?? 0)
      const waitMs = Number.isFinite(requestedWait)
        ? Math.min(Math.max(Math.trunc(requestedWait), 0), MAX_JOB_WAIT_MS)
        : 0
      if (job.status === 'running' && waitMs > 0) await waitForJob(job, waitMs)
      if (job.status === 'running') return runningJobPayload(job)
      return finishedJobPayload(job)
    }),
  }
}

/**
 * Validate `overrides` and apply them to the loaded workbook in memory.
 * @param {any} loaded
 * @param {any} overrides
 */
function applyWhatIfOverrides(loaded, overrides) {
  if (!Array.isArray(overrides) || overrides.length === 0) {
    fail('INVALID_ARGUMENT', 'overrides must be a non-empty array of {sheet, ref, value} entries')
  }
  const grouped = new Map()
  for (const [position, override] of overrides.entries()) {
    if (override === null || typeof override !== 'object' || Array.isArray(override)) {
      fail('INVALID_ARGUMENT', `override ${position + 1} must be an object like {"sheet":"Sales","ref":"A1","value":42}`)
    }
    if (typeof override.sheet !== 'string' && typeof override.sheet !== 'number') {
      fail('INVALID_ARGUMENT', `override ${position + 1} needs a sheet name or index`)
    }
    if (typeof override.ref !== 'string' || override.ref.trim() === '') {
      fail('INVALID_ARGUMENT', `override ${position + 1} needs a cell ref such as B2`)
    }
    if (!Object.hasOwn(override, 'value') || (override.value !== null && typeof override.value === 'object')) {
      fail('INVALID_ARGUMENT', `override ${position + 1} needs a scalar value (string, number, boolean or null)`)
    }
    const key = typeof override.sheet === 'number' ? `#${override.sheet}` : override.sheet
    if (!grouped.has(key)) grouped.set(key, { sheet: override.sheet, cells: [] })
    grouped.get(key).cells.push({ ref: override.ref, value: override.value })
  }
  const operations = [...grouped.values()].map(group => ({ op: 'set', sheet: group.sheet, cells: group.cells }))
  const applied = applyOperations(loaded.workbook, operations, { recalc: false })
  return applied
}

function fileInfoOf(loaded) {
  return {
    path: loaded.filePath,
    bytes: loaded.buffer.length,
    version: loaded.version,
    ...(loaded.converted ? { sourceFormat: loaded.extension.slice(1), converted: true } : {}),
  }
}

function sameCalcValue(left, right) {
  const leftNull = left === null || left === undefined
  const rightNull = right === null || right === undefined
  if (leftNull || rightNull) return leftNull && rightNull
  if (typeof left === 'number' && typeof right === 'number') {
    if (!Number.isFinite(left) || !Number.isFinite(right)) return left === right
    return Math.abs(left - right) <= 1e-9
  }
  if (typeof left === 'object' && typeof right === 'object') return JSON.stringify(left) === JSON.stringify(right)
  return left === right
}

/**
 * Validate and run one assertion set against a workbook view. Assertions are
 * intentionally read-only and always evaluate the full workbook so a cell
 * outside the display range can still be checked.
 */
function runAssertionSet(workbook, assertions, label) {
  if (!Array.isArray(assertions) || assertions.length === 0) {
    fail('INVALID_ARGUMENT', `${label} needs a non-empty assertions array`)
  }
  const normalized = assertions.map((entry, position) => {
    if (entry === null || typeof entry !== 'object' || Array.isArray(entry)) {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} must be an object with sheet, ref and expected`)
    }
    if (typeof entry.sheet !== 'string' && typeof entry.sheet !== 'number') {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} needs a sheet name or index`)
    }
    if (typeof entry.ref !== 'string' || entry.ref.trim() === '') {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} needs a cell ref such as B2`)
    }
    let parsed
    try { parsed = parseCellRef(entry.ref) } catch (error) {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} has invalid ref "${entry.ref}": ${error instanceof Error ? error.message : String(error)}`)
    }
    if (!Object.hasOwn(entry, 'expected')) {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} needs an expected value (number, string, boolean, null or {error:"#DIV/0!"})`)
    }
    if (entry.expected !== null && typeof entry.expected === 'object'
      && (Array.isArray(entry.expected) || typeof entry.expected.error !== 'string')) {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} expected object must look like {"error":"#DIV/0!"}`)
    }
    const tolerance = entry.tolerance === undefined ? 1e-9 : Number(entry.tolerance)
    if (!Number.isFinite(tolerance) || tolerance < 0) {
      fail('INVALID_ARGUMENT', `${label} assertion ${position + 1} tolerance must be a non-negative finite number`)
    }
    return {
      name: typeof entry.name === 'string' && entry.name.trim() !== '' ? entry.name.trim() : `assertion ${position + 1}`,
      sheet: entry.sheet,
      ref: formatCellRef(parsed.row, parsed.col),
      expected: entry.expected,
      tolerance,
    }
  })
  const evaluated = evaluateWorkbook(workbook, { maxCells: 2_000_000 })
  const calculated = new Map()
  for (const entry of evaluated.calculated) calculated.set(`${entry.sheet}\u0000${entry.ref}`, entry.value)
  const unsupported = new Map()
  for (const entry of evaluated.unsupported) unsupported.set(`${entry.sheet}\u0000${entry.ref}`, entry.reason)

  const results = normalized.map(assertion => {
    let sheet
    try { sheet = workbook.findSheet(assertion.sheet) }
    catch (error) {
      return {
        name: assertion.name, sheet: assertion.sheet, ref: assertion.ref,
        expected: assertion.expected, actual: null, passed: false,
        reason: error instanceof Error ? error.message : String(error),
      }
    }
    if (sheet.kind !== 'worksheet') {
      return {
        name: assertion.name, sheet: sheet.name, ref: assertion.ref,
        expected: assertion.expected, actual: null, passed: false,
        reason: `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`,
      }
    }
    const key = `${sheet.name}\u0000${assertion.ref}`
    let actual
    let unsupportedReason
    if (calculated.has(key)) actual = calculated.get(key)
    else {
      const read = readWorkbookRange(workbook, {
        sheet: sheet.name, range: assertion.ref, include: ['formulas'], styleDetail: 'none', maxCells: 1,
      }, { path: '<assertion>', bytes: 0, version: '' })
      if (read.formulas !== undefined && Object.hasOwn(read.formulas, assertion.ref)) {
        unsupportedReason = unsupported.get(key) ?? 'formula was not evaluated (possibly beyond the calculation scan cap)'
      } else actual = read.values?.[0]?.[0] ?? null
    }
    if (unsupportedReason !== undefined) {
      return {
        name: assertion.name, sheet: sheet.name, ref: assertion.ref,
        expected: assertion.expected, actual: null, passed: false,
        reason: `formula not evaluated: ${unsupportedReason}`,
      }
    }
    let passed
    const actualIsError = actual !== null && typeof actual === 'object' && typeof actual.error === 'string'
    const expectedIsError = assertion.expected !== null && typeof assertion.expected === 'object'
    if (actualIsError || expectedIsError) {
      passed = actualIsError && expectedIsError
        ? actual.error === assertion.expected.error
        : actualIsError && typeof assertion.expected === 'string' && actual.error === assertion.expected
    } else if (typeof actual === 'number' && typeof assertion.expected === 'number') {
      passed = Math.abs(actual - assertion.expected) <= assertion.tolerance
    } else {
      passed = actual === assertion.expected
    }
    return {
      name: assertion.name, sheet: sheet.name, ref: assertion.ref,
      expected: assertion.expected, actual, passed, tolerance: assertion.tolerance,
      ...(passed ? {} : { reason: 'actual value does not match expected' }),
    }
  })
  const passed = results.filter(result => result.passed).length
  return {
    label,
    total: results.length,
    passed,
    failed: results.length - passed,
    ok: passed === results.length,
    results,
  }
}

/**
 * Build a fresh in-memory workbook view with optional what-if inputs.
 * @param {any} loaded
 * @param {any[]|undefined} overrides
 */
function scenarioWorkbook(loaded, overrides) {
  if (overrides === undefined || (Array.isArray(overrides) && overrides.length === 0)) return loaded.workbook
  const simulated = openWorkbook(loaded.workbook.save().buffer, { filePath: loaded.filePath })
  applyWhatIfOverrides({ ...loaded, workbook: simulated }, overrides)
  return openWorkbook(simulated.save().buffer, { filePath: loaded.filePath })
}

/**
 * Recalculate through the Host LibreOffice engine and report the engine's
 * cached values against the workbook's previous caches.
 * @param {any} ctx @param {any} exec @param {any} args @param {any} config @param {any} loaded
 */
const CALC_DEFAULT_MAX_CELLS = 1_000_000
const CALC_DEFAULT_MAX_ENTRIES = 1000
const CALC_MAX_ENTRIES = 20_000
const CALC_FILTERS = new Set(['all', 'calculated', 'mismatch', 'unsupported', 'errors'])

/** Normalize maxEntries/filter for xlsx_calc outputs. */
function calcOutputOptions(args) {
  const filter = args.filter ?? 'all'
  if (!CALC_FILTERS.has(filter)) {
    fail('INVALID_ARGUMENT', `xlsx_calc filter must be one of all, calculated, mismatch, unsupported or errors, got ${JSON.stringify(filter)}`)
  }
  const requested = Number(args.maxEntries)
  const maxEntries = Number.isFinite(requested) && requested > 0
    ? Math.min(Math.floor(requested), CALC_MAX_ENTRIES)
    : CALC_DEFAULT_MAX_ENTRIES
  return { filter, maxEntries }
}

/** Shape calculated/mismatch/unsupported arrays according to maxEntries and filter. */
function formatCalcOutput(evaluated, args) {
  const { filter, maxEntries } = calcOutputOptions(args)
  const allCalculated = evaluated.calculated ?? []
  const allMismatch = evaluated.mismatch ?? []
  const allUnsupported = evaluated.unsupported ?? []
  const isErrorValue = value => value !== null && typeof value === 'object' && typeof value.error === 'string'
  const errorCalculated = allCalculated.filter(entry => isErrorValue(entry.value))
  let calculated = allCalculated
  let mismatch = allMismatch
  let unsupported = allUnsupported
  if (filter === 'calculated') {
    mismatch = []
    unsupported = []
  } else if (filter === 'mismatch') {
    calculated = []
    unsupported = []
  } else if (filter === 'unsupported') {
    calculated = []
    mismatch = []
  } else if (filter === 'errors') {
    calculated = errorCalculated
    mismatch = allMismatch.filter(entry => isErrorValue(entry.computed) || isErrorValue(entry.cached))
    unsupported = allUnsupported
  }
  return {
    filter,
    maxEntries,
    calculated: calculated.slice(0, maxEntries),
    calculatedTruncated: Math.max(0, calculated.length - maxEntries),
    mismatch: mismatch.slice(0, maxEntries),
    mismatchTruncated: Math.max(0, mismatch.length - maxEntries),
    unsupported: unsupported.slice(0, maxEntries),
    unsupportedCount: allUnsupported.length,
    errorCount: errorCalculated.length,
  }
}

/**
 * Write a recalculated workbook buffer back to the source path with the same
 * safety guarantees as xlsx_edit (sandbox check, version guard, backup, atomic
 * write, verify, audit).
 */
async function writeCalculatedWorkbook(ctx, exec, args, config, loaded, newBuffer, auditExtra = {}) {
  const extension = extensionOf(loaded.filePath)
  if (!XLSX_FAMILY.has(extension)) {
    fail(
      'INVALID_ARGUMENT',
      `xlsx_calc persist supports only .xlsx/.xlsm/.xltx/.xltm workbooks, got ${extension || '(none)'}`,
      'Convert the workbook with xlsx_convert first, or call xlsx_calc with persist:false.',
    )
  }
  await authorizeWrite(ctx, exec, loaded.filePath, { reason: `Persist recalculated caches to "${loaded.filePath}"` })
  const identity = await fileIdentity(loaded.filePath)
  return withFileLock(identity, async () => {
    const current = await fs.readFile(loaded.filePath)
    if (versionOf(current) !== loaded.version) {
      fail('VERSION_CONFLICT', `"${loaded.filePath}" changed while it was being calculated (expected ${loaded.version}, current ${versionOf(current)})`, 'Re-read the workbook and retry xlsx_calc.')
    }
    let backupRecord = null
    if (args.backup !== false && option(config, 'backup', true) !== false) {
      try {
        backupRecord = await createBackup(loaded.filePath, loaded.buffer, {
          version: loaded.version,
          backupDir: backupDirFor(loaded.cwd, config),
          keep: numericOption(config, 'keepBackups', 20, 1, 200),
          maxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
        })
      } catch (error) {
        fail('BACKUP_FAILED', `cannot create a backup for "${loaded.filePath}": ${error instanceof Error ? error.message : String(error)}`, 'The workbook was not modified.')
      }
    }
    try {
      await writeFileAtomic(loaded.filePath, newBuffer)
    } catch (error) {
      if (backupRecord !== null) await removeBackup(backupRecord.path)
      throw asXlsxError(error, 'WRITE_FAILED')
    }
    try {
      const committed = await fs.readFile(loaded.filePath)
      if (versionOf(committed) !== versionOf(newBuffer)) {
        fail('WRITE_VERIFY_FAILED', `the written file hash does not match (expected ${versionOf(newBuffer)}, got ${versionOf(committed)})`)
      }
      validatePackage(committed, [])
    } catch (error) {
      await writeFileAtomic(loaded.filePath, loaded.buffer).catch(() => {})
      if (backupRecord !== null) await removeBackup(backupRecord.path)
      throw asXlsxError(error, 'WRITE_VERIFY_FAILED')
    }
    let auditPath = null
    let auditError
    try {
      auditPath = await recordAudit(config, loaded.cwd, {
        tool: 'xlsx_calc',
        actor: actorOf(exec),
        path: loaded.filePath,
        action: 'persist',
        version: versionOf(newBuffer),
        bytes: newBuffer.length,
        backup: backupRecord?.path ?? null,
        ...auditExtra,
      })
    } catch (error) {
      auditError = error instanceof Error ? error.message : String(error)
    }
    return {
      version: versionOf(newBuffer),
      bytes: newBuffer.length,
      backup: backupRecord?.path ?? null,
      ...(auditPath === null ? {} : { audit: auditPath }),
      ...(auditError === undefined ? {} : { auditError }),
    }
  })
}

async function calculateWithOffice(ctx, exec, args, config, loaded) {
  if (args.persist === true && args.overrides !== undefined) {
    fail('INVALID_ARGUMENT', 'xlsx_calc persist:true cannot be combined with overrides; what-if calculations never write to disk')
  }
  let sourceBytes = loaded.workbookBuffer
  let whatIf
  if (args.overrides !== undefined) {
    const applied = applyWhatIfOverrides(loaded, args.overrides)
    sourceBytes = loaded.workbook.save().buffer
    whatIf = { overrides: args.overrides, changedCells: applied.changes.length, persisted: false }
  }
  const recalculated = await recalculateWithOffice({
    ctx,
    exec,
    filePath: loaded.filePath,
    bytes: sourceBytes,
    version: whatIf === undefined ? loaded.version : versionOf(sourceBytes),
    extension: loaded.converted ? '.xlsx' : loaded.extension,
    signal: exec.signal,
  })
  let before
  let after
  try {
    before = openWorkbook(loaded.workbookBuffer, { filePath: loaded.filePath })
    after = openWorkbook(recalculated.buffer, { filePath: loaded.filePath })
  } catch (error) {
    fail('RECALC_FAILED', `the recalculated workbook could not be parsed: ${error instanceof Error ? error.message : String(error)}`, 'Check that the workbook opens in Excel/WPS, or use engine:"builtin".')
  }
  const scope = args.sheet === undefined
    ? after.listSheets().filter(sheet => sheet.kind === 'worksheet')
    : [after.findSheet(args.sheet)]
  for (const sheet of scope) {
    if (sheet.kind !== 'worksheet') fail('SHEET_NOT_WORKSHEET', `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`)
  }
  let explicitRange
  if (args.range !== undefined && args.range !== null && String(args.range).trim() !== '') {
    const parsed = parseRange(args.range)
    explicitRange = { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
  }
  const maxCells = Number.isFinite(Number(args.maxCells)) && Number(args.maxCells) > 0
    ? Math.floor(Number(args.maxCells))
    : CALC_DEFAULT_MAX_CELLS
  let scanned = 0
  let checked = 0
  let truncated = false
  let mismatchTotal = 0
  const calculated = []
  const mismatch = []
  const sharedAfter = after.getSharedStrings()
  const sharedBefore = before.getSharedStrings()
  for (const sheet of scope) {
    const remaining = maxCells - scanned
    if (remaining <= 0) { truncated = true; break }
    const wanted = explicitRange ?? usedRange(after.sheetText(sheet))
    const clamped = clampRangeToCells(wanted, remaining)
    const range = { r1: clamped.r1, c1: clamped.c1, r2: clamped.r2, c2: clamped.c2 }
    const cellCount = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1)
    scanned += cellCount
    if (clamped.truncated) truncated = true
    const afterScan = scanSheetCells(after.sheetText(sheet), range, sharedAfter)
    const beforeSheet = before.listSheets().find(item => item.name === sheet.name && item.kind === 'worksheet')
    const beforeScan = beforeSheet === undefined
      ? { cells: new Map() }
      : scanSheetCells(before.sheetText(beforeSheet), range, sharedBefore)
    for (const cell of afterScan.cells.values()) {
      if (typeof cell.formula !== 'string' || cell.formula === '') continue
      checked++
      const computed = cell.error === true ? { error: String(cell.value) } : (cell.value ?? null)
      const previous = beforeScan.cells.get(cell.ref)
      const cached = previous === undefined ? null : previous.error === true ? { error: String(previous.value) } : (previous.value ?? null)
      calculated.push({ sheet: sheet.name, ref: cell.ref, formula: `=${cell.formula}`, value: computed })
      if (!sameCalcValue(cached, computed)) {
        mismatchTotal++
        mismatch.push({ sheet: sheet.name, ref: cell.ref, formula: `=${cell.formula}`, cached, computed })
      }
    }
  }
  const output = formatCalcOutput({ calculated, mismatch, unsupported: [] }, args)
  const result = {
    ok: true,
    file: fileInfoOf(loaded),
    engine: 'office',
    ...(whatIf === undefined ? {} : { whatIf }),
    checked,
    ...output,
    changedCount: mismatchTotal,
    truncated,
    missingFonts: recalculated.missingFonts,
    persisted: false,
    note: 'Recalculated with the Host LibreOffice engine. Values are its cached results from a temporary workbook.',
  }
  if (args.persist === true) {
    const wrote = await writeCalculatedWorkbook(ctx, exec, args, config, loaded, recalculated.buffer, { engine: 'office', checked })
    result.persisted = true
    result.version = wrote.version
    result.bytes = wrote.bytes
    result.backup = wrote.backup
    if (wrote.audit !== undefined) result.audit = wrote.audit
    if (wrote.auditError !== undefined) result.auditError = wrote.auditError
    result.file = { ...result.file, version: wrote.version, bytes: wrote.bytes }
    result.note = 'Recalculated with the Host LibreOffice engine and persisted the cached results into the workbook.'
  }
  return result
}

function calcTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_calc',
    description: descriptions.xlsx_calc,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path.' },
        sheet: { type: 'string', description: 'Optional worksheet name or zero-based index; default is every worksheet.' },
        range: { type: 'string', description: 'Optional A1 range on that worksheet; default is everything on the selected sheets.' },
        maxCells: { type: 'integer', description: 'Maximum cells scanned (default 1000000). Hitting the cap sets truncated:true.' },
        engine: { type: 'string', enum: ['builtin', 'office'], description: 'Evaluation backend (default builtin). builtin uses the in-process formula engine; office sends an in-memory copy to the Host LibreOffice engine for recalculation (covers formulas the built-in engine does not implement).' },
        persist: { type: 'boolean', description: 'Write recalculated cached values back into the workbook (backup + atomic write + audit). Not allowed with overrides. For legacy .xls/.ods convert to .xlsx first.' },
        expectVersion: { type: 'string', description: 'Refuse to calculate/persist if the workbook changed since this version token.' },
        backup: { type: 'boolean', description: 'Create a backup before persisting (default true).' },
        maxEntries: { type: 'integer', description: 'Maximum calculated/mismatch/unsupported entries returned (default 1000, max 20000; truncated counts are reported).' },
        filter: { type: 'string', enum: ['all', 'calculated', 'mismatch', 'unsupported', 'errors'], description: 'Which result kind to return: all (default), only calculated values, only mismatches, only unsupported formulas, or only error results.' },
        requestId: { type: 'string', description: 'Idempotency key for background jobs.' },
        background: { type: 'boolean', description: 'Return a job_id immediately and run the calculation in the background.' },
        waitMs: { type: 'integer', description: 'Maximum milliseconds to wait before returning a job_id (default 15000, max 300000; 0 returns immediately).' },
        overrides: {
          type: 'array',
          description: 'Optional in-memory what-if inputs: temporarily set cells to scalar values, recalculate and return the results without writing the workbook. Each entry needs sheet, ref and value.',
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['sheet', 'ref', 'value'],
            properties: {
              sheet: { type: 'string', description: 'Worksheet name or zero-based index.' },
              ref: { type: 'string', description: 'Cell reference such as B2.' },
              value: { description: 'Temporary scalar value: string, number, boolean or null.' },
            },
          },
        },
        assertions: {
          type: 'array',
          description: 'Optional expected-result assertions against the base workbook (or after top-level overrides). Each entry is {sheet, ref, expected, tolerance?, name?}; expected can be a number, string, boolean, null or {"error":"#DIV/0!"}. Use together with cases for regression-style tests. Read-only and incompatible with persist.',
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['sheet', 'ref', 'expected'],
            properties: {
              sheet: { oneOf: [{ type: 'string' }, { type: 'integer' }], description: 'Worksheet name or zero-based index.' },
              ref: { type: 'string', description: 'Cell reference such as D5.' },
              expected: { description: 'Expected scalar value, or {"error":"#DIV/0!"}. Numbers are compared with tolerance (default 1e-9).' },
              tolerance: { type: 'number', description: 'Absolute numeric tolerance (default 1e-9).' },
              name: { type: 'string', description: 'Optional assertion label.' },
            },
          },
        },
        cases: {
          type: 'array',
          description: 'Optional independent what-if scenarios. Each case applies its overrides to a fresh in-memory copy, evaluates the whole workbook and checks its assertions. Returns per-case passed/failed details; nothing is written.',
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['assertions'],
            properties: {
              name: { type: 'string', description: 'Scenario label.' },
              overrides: {
                type: 'array',
                description: 'Inputs for this scenario ({sheet, ref, value} entries); omit to assert against the unchanged workbook.',
                items: {
                  type: 'object',
                  additionalProperties: false,
                  required: ['sheet', 'ref', 'value'],
                  properties: {
                    sheet: { oneOf: [{ type: 'string' }, { type: 'integer' }] },
                    ref: { type: 'string' },
                    value: { description: 'Temporary scalar value: string, number, boolean or null.' },
                  },
                },
              },
              assertions: {
                type: 'array',
                items: {
                  type: 'object',
                  additionalProperties: false,
                  required: ['sheet', 'ref', 'expected'],
                  properties: {
                    sheet: { oneOf: [{ type: 'string' }, { type: 'integer' }] },
                    ref: { type: 'string' },
                    expected: { description: 'Expected scalar value or {"error":"#DIV/0!"}.' },
                    tolerance: { type: 'number' },
                    name: { type: 'string' },
                  },
                },
              },
            },
          },
        },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.calc} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => executeAsJob('xlsx_calc', args, exec, config, () => executeCalc(ctx, exec, args, config))),
  }
}

async function executeCalc(ctx, exec, args, config) {
      const engine = args.engine ?? 'builtin'
      if (engine !== 'builtin' && engine !== 'office') {
        fail('INVALID_ARGUMENT', 'xlsx_calc engine must be "builtin" or "office"')
      }
      if (args.persist === true && (args.overrides !== undefined || args.assertions !== undefined || args.cases !== undefined)) {
        fail('INVALID_ARGUMENT', 'xlsx_calc persist:true cannot be combined with overrides, assertions or cases; what-if and assertion runs never write to disk')
      }
      const loaded = await loadWorkbook(ctx, exec, args, config)
      if (args.expectVersion !== undefined && String(args.expectVersion) !== loaded.version) {
        fail('VERSION_CONFLICT', `"${loaded.filePath}" changed since it was read (expected ${args.expectVersion}, current ${loaded.version})`, 'Re-read the workbook and retry xlsx_calc.')
      }
      if (engine === 'office') {
        if (args.assertions !== undefined || args.cases !== undefined) {
          fail('INVALID_ARGUMENT', 'xlsx_calc assertions/cases currently require engine:"builtin"', 'Run the assertions with engine:"builtin", or call engine:"office" without assertions to inspect its recalculated values.')
        }
        return calculateWithOffice(ctx, exec, args, config, loaded)
      }
      let targetWorkbook = loaded.workbook
      let whatIf
      if (args.overrides !== undefined) {
        const applied = applyWhatIfOverrides(loaded, args.overrides)
        // Evaluate a serialized in-memory copy so dirty DOM changes are visible;
        // nothing is written to disk.
        const simulated = openWorkbook(loaded.workbook.save().buffer, { filePath: loaded.filePath })
        targetWorkbook = simulated
        whatIf = { overrides: args.overrides, changedCells: applied.changes.length, persisted: false }
      }
      const evaluated = evaluateWorkbook(targetWorkbook, {
        sheet: args.sheet,
        range: args.range,
        maxCells: args.maxCells ?? CALC_DEFAULT_MAX_CELLS,
      })
      const output = formatCalcOutput(evaluated, args)
      const result = {
        ok: true,
        file: fileInfoOf(loaded),
        engine: 'builtin',
        ...(whatIf === undefined ? {} : { whatIf }),
        checked: evaluated.checked,
        ...output,
        truncated: evaluated.truncated,
        persisted: false,
        ...(evaluated.unsupported.length > 0 ? {
          hint: `${evaluated.unsupported.length} formula(s) use functions or features beyond the built-in engine; call xlsx_calc with engine:"office" to recalculate them with the Host LibreOffice engine.`,
        } : {}),
      }
      if (args.assertions !== undefined || args.cases !== undefined) {
        const groups = []
        if (args.assertions !== undefined) {
          const baseAssertions = runAssertionSet(targetWorkbook, args.assertions, 'base assertions')
          result.assertions = baseAssertions
          groups.push(baseAssertions)
        }
        if (args.cases !== undefined) {
          if (!Array.isArray(args.cases) || args.cases.length === 0) {
            fail('INVALID_ARGUMENT', 'xlsx_calc cases must be a non-empty array of scenario objects')
          }
          const caseResults = []
          for (const [position, scenario] of args.cases.entries()) {
            if (scenario === null || typeof scenario !== 'object' || Array.isArray(scenario)) {
              fail('INVALID_ARGUMENT', `xlsx_calc case ${position + 1} must be an object with assertions`)
            }
            const name = typeof scenario.name === 'string' && scenario.name.trim() !== '' ? scenario.name.trim() : `case ${position + 1}`
            if (scenario.overrides !== undefined && !Array.isArray(scenario.overrides)) {
              fail('INVALID_ARGUMENT', `xlsx_calc case ${position + 1} overrides must be an array`)
            }
            const scenarioBook = scenarioWorkbook(loaded, scenario.overrides)
            const ran = runAssertionSet(scenarioBook, scenario.assertions, name)
            caseResults.push({
              name,
              overrides: scenario.overrides ?? [],
              ...ran,
            })
            groups.push(ran)
          }
          result.cases = caseResults
        }
        const total = groups.reduce((sum, group) => sum + group.total, 0)
        const passed = groups.reduce((sum, group) => sum + group.passed, 0)
        result.assertionSummary = {
          total, passed, failed: total - passed, ok: passed === total,
        }
        result.assertionStatus = passed === total ? 'passed' : 'failed'
      }
      if (args.persist === true) {
        const cache = persistCalculatedCaches(loaded.workbook, evaluated)
        result.persist = { cached: cache.cached, skipped: cache.skipped, sheets: cache.sheets }
        if (cache.cached > 0) {
          const saved = loaded.workbook.save()
          validatePackage(saved.buffer, [])
          const wrote = await writeCalculatedWorkbook(ctx, exec, args, config, loaded, saved.buffer, { engine: 'builtin', checked: evaluated.checked, cached: cache.cached })
          result.persisted = true
          result.version = wrote.version
          result.bytes = wrote.bytes
          result.backup = wrote.backup
          if (wrote.audit !== undefined) result.audit = wrote.audit
          if (wrote.auditError !== undefined) result.auditError = wrote.auditError
          result.file = { ...result.file, version: wrote.version, bytes: wrote.bytes }
        } else {
          result.persistNote = 'no computed values were available to cache in the selected scope'
        }
      }
      return result
}

function backupTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_backup',
    description: descriptions.xlsx_backup,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path.' },
        action: { type: 'string', enum: ['list', 'restore'], description: 'list (default) or restore.' },
        backup: { type: 'string', description: 'restore: backup id from the list, or an absolute backup path.' },
        expectVersion: { type: 'string', description: 'restore: refuse if the current workbook changed since this version.' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.backup} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const cwd = await workingDirectory(ctx, exec)
      const filePath = resolveFilePath(args.path, cwd)
      assertReadable(filePath)
      const action = args.action ?? 'list'
      if (action === 'list') {
        const backups = await listBackups(filePath, { backupDir: backupDirFor(cwd, config) })
        return {
          ok: true,
          file: filePath,
          backups,
          hint: backups.length === 0 ? sharedText(localeNow(config), 'hint.noBackups') : sharedText(localeNow(config), 'hint.restore'),
        }
      }
      if (action !== 'restore') fail('INVALID_OPERATION', `unknown backup action "${action}"; use list or restore`)
      return restoreFromBackup(ctx, exec, args, config)
    }),
  }
}

function batchTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_batch',
    description: descriptions.xlsx_batch,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['files'],
      properties: {
        files: {
          type: 'array',
          maxItems: MAX_BATCH_FILES,
          items: {
            oneOf: [
              { type: 'string' },
              {
                type: 'object',
                additionalProperties: false,
                required: ['path'],
                properties: {
                  path: { type: 'string', description: 'Workbook path.' },
                  operations: { type: 'array', items: buildOperationSchema(), description: 'Per-file operations; falls back to the batch operations.' },
                  expectVersion: { type: 'string', description: 'Per-file version guard.' },
                  backup: { type: 'boolean', description: 'Per-file backup override.' },
                  overwrite: { type: 'boolean', description: '.xls/.ods saveAs override.' },
                  saveAs: { type: 'string', description: '.xls/.ods output path.' },
                },
              },
            ],
          },
          description: 'Workbook paths, or per-file edit requests.',
        },
        operations: { type: 'array', items: buildOperationSchema(), description: 'Operations applied to every file that does not carry its own list.' },
        dryRun: { type: 'boolean', description: 'Validate the whole batch without writing.' },
        continueOnError: { type: 'boolean', description: 'Keep going after a failed file (default true).' },
        backup: { type: 'boolean', description: 'Backup each file before writing (default true).' },
        calculate: { type: 'boolean', description: 'Include calculation results in every per-file result.' },
        visual: { type: 'boolean', description: 'Also run the visual comparison for each file (default off for batches).' },
        requestId: { type: 'string', description: 'Idempotency key. Retrying with the same requestId in the same Session returns the existing job/result instead of re-applying the batch.' },
        background: { type: 'boolean', description: 'Return a job_id immediately and run the batch in the background.' },
        waitMs: { type: 'integer', description: 'Maximum milliseconds to wait before returning a job_id (default 15000, max 300000; 0 returns immediately).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.batch} ${Array.isArray(args?.files) ? args.files.length : 0} file(s)`, Array.isArray(args?.files) ? args.files[0]?.path ?? args.files[0] : args?.files),
    execute: run(config, async (args, exec) => executeAsJob('xlsx_batch', args, exec, config, () => executeBatch(ctx, exec, args, config))),
  }
}

async function executeBatch(ctx, exec, args, config) {
      const files = Array.isArray(args.files) ? args.files : []
      if (files.length === 0) fail('INVALID_ARGUMENT', 'files must be a non-empty array of paths')
      if (files.length > MAX_BATCH_FILES) fail('INVALID_ARGUMENT', `at most ${MAX_BATCH_FILES} files are allowed per batch`)
      const continueOnError = args.continueOnError !== false
      /** @type {any[]} */
      const results = []
      let stopped = false
      for (const entry of files) {
        const request = typeof entry === 'string' ? { path: entry } : entry
        if (stopped) {
          results.push({ path: request.path, ok: false, skipped: true, error: { code: 'BATCH_SKIPPED', message: 'an earlier file failed and continueOnError is false', retryable: false } })
          continue
        }
        const operations = request.operations ?? args.operations
        if (!Array.isArray(operations) || operations.length === 0) {
          results.push({ path: request.path, ok: false, error: { code: 'INVALID_ARGUMENT', message: `no operations were supplied for "${request.path}"`, retryable: false } })
          if (!continueOnError) stopped = true
          continue
        }
        try {
          const result = await executeEdit(ctx, exec, {
            path: request.path,
            operations,
            dryRun: args.dryRun === true,
            backup: request.backup ?? args.backup,
            expectVersion: request.expectVersion,
            overwrite: request.overwrite,
            saveAs: request.saveAs,
            calculate: args.calculate === true,
            visual: args.visual === true ? true : false,
          }, config)
          results.push({ path: request.path, ok: true, result })
        } catch (error) {
          const structured = toToolError(error, localeNow(config))
          results.push({ path: request.path, ok: false, error: structured.error })
          if (!continueOnError) stopped = true
        }
      }
      const succeeded = results.filter(item => item.ok).length
      return {
        ok: results.every(item => item.ok),
        dryRun: args.dryRun === true,
        summary: { total: results.length, succeeded, failed: results.length - succeeded },
        results,
      }
}

function visualTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_visual',
    description: descriptions.xlsx_visual,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path.' },
        action: { type: 'string', enum: ['render', 'capture', 'compare'], description: 'render (image only), capture (save baseline), or compare (default: diff against the baseline).' },
        sheet: { type: 'string', description: 'Worksheet name; defaults to the first sheet the renderer picks.' },
        range: { type: 'string', description: 'Optional A1 range to render instead of the whole sheet.' },
        dpi: { type: 'integer', description: 'Render resolution in DPI (48-300, default 144).' },
        expected: { type: 'string', description: 'compare: path to an expected PNG; when set, the render is compared with that image instead of the stored baseline.' },
        page: { type: 'integer', description: 'Render one printed page of the worksheet (1-based, from the estimated print plan) instead of a baseline comparison. Omit range when using page/pages.' },
        pages: { type: 'boolean', description: 'Render every printed page of the worksheet as separate PNGs (up to maxPages); baselines are not used in this paginated preview mode.' },
        maxPages: { type: 'integer', description: 'pages: maximum number of pages to render (default 20, max 100).' },
        layout: { type: 'boolean', description: 'Attach native layout diagnostics (### hash cells, truncated/overflowing text, wrapped clipping, narrow columns, print page estimate) to the result. Default true; pass false to skip.' },
        hideFilterButtons: { type: 'boolean', description: 'Render from an in-memory copy with worksheet auto-filter dropdowns removed (the source file is not modified).' },
        scale: { type: 'integer', description: 'Render at this display zoom percentage (10-400) by setting worksheet view zoom on the in-memory copy. Cannot be combined with fitToWidth.' },
        fitToWidth: { description: 'Auto-fit the used range to this many pages wide (true = 1, integer 1-100) and render at the computed zoom; the source file is not modified.', oneOf: [{ type: 'boolean' }, { type: 'integer' }] },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.visual} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const cwd = await workingDirectory(ctx, exec)
      const filePath = resolveFilePath(args.path, cwd)
      assertReadable(filePath)
      const { buffer } = await readFileBounded(filePath, maxBytesOf(config))
      return visualCheck({
        ctx,
        exec,
        cwd,
        filePath,
        bytes: buffer,
        version: versionOf(buffer),
        extension: extensionOf(filePath).slice(1),
        sheet: args.sheet,
        range: args.range,
        dpi: args.dpi,
        page: args.page,
        pages: args.pages,
        maxPages: args.maxPages,
        layout: args.layout,
        hideFilterButtons: args.hideFilterButtons,
        scale: args.scale,
        fitToWidth: args.fitToWidth,
        expected: args.expected === undefined ? undefined : resolveFilePath(args.expected, cwd),
        action: args.action,
        signal: exec.signal,
      })
    }),
  }
}

function auditTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_audit',
    description: descriptions.xlsx_audit,
    parameters: {
      type: 'object',
      additionalProperties: false,
      properties: {
        path: { type: 'string', description: 'Only entries for this workbook (absolute or relative to the session directory).' },
        sessionId: { type: 'string', description: 'Only entries from this Session id.' },
        tool: { type: 'string', description: 'Only entries written by this tool (e.g. xlsx_edit).' },
        since: { type: 'string', description: 'ISO timestamp lower bound.' },
        limit: { type: 'integer', description: 'Maximum entries returned (default 50, max 500).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.audit} ${args?.path === undefined ? '' : path.basename(String(args.path))}`.trim(), args?.path),
    execute: run(config, async (args, exec) => {
      const cwd = await workingDirectory(ctx, exec)
      return readAudit(cwd, {
        path: args.path,
        sessionId: args.sessionId,
        tool: args.tool,
        since: args.since,
        limit: args.limit,
      })
    }),
  }
}

function exportTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_export',
    description: descriptions.xlsx_export,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path to export (the source file is not modified).' },
        format: { type: 'string', enum: ['pdf'], description: 'Output format; only pdf is supported.' },
        output: { type: 'string', description: 'Destination PDF path; defaults to the source path with a .pdf extension.' },
        overwrite: { type: 'boolean', description: 'Replace an existing destination PDF (default false); the previous file is backed up.' },
        expectVersion: { type: 'string', description: 'Refuse to export if the source workbook changed since this version token.' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.export} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      if (args.format !== undefined && args.format !== 'pdf') {
        fail('INVALID_ARGUMENT', 'xlsx_export supports format "pdf" only')
      }
      const cwd = await workingDirectory(ctx, exec)
      const filePath = resolveFilePath(args.path, cwd)
      assertReadable(filePath)
      const { buffer } = await readFileBounded(filePath, maxBytesOf(config))
      const version = versionOf(buffer)
      if (args.expectVersion !== undefined && String(args.expectVersion) !== version) {
        fail('VERSION_CONFLICT', `"${filePath}" changed since it was read (expected ${args.expectVersion}, current ${version})`, 'Re-read the workbook and retry the export.')
      }
      const extension = extensionOf(filePath)
      const destination = args.output === undefined
        ? path.join(path.dirname(filePath), `${path.basename(filePath, extension)}.pdf`)
        : resolveFilePath(args.output, cwd)
      if (extensionOf(destination) !== '.pdf') {
        fail('INVALID_ARGUMENT', `output must be a .pdf path, got "${destination}"`)
      }
      await authorizeWrite(ctx, exec, destination, { reason: `Export PDF "${destination}"` })
      let existed = false
      let previous = null
      try {
        previous = await fs.readFile(destination)
        existed = true
      } catch (error) {
        if (!(error instanceof Error && /** @type {any} */ (error).code === 'ENOENT')) {
          throw asXlsxError(error, 'FILE_ACCESS')
        }
      }
      if (existed && args.overwrite !== true) {
        fail('OUTPUT_EXISTS', `"${destination}" already exists`, 'Pass overwrite:true to replace it, or choose another output path.')
      }
      const exported = await convertToPdf({
        ctx,
        exec,
        filePath,
        bytes: buffer,
        version,
        extension,
        signal: exec.signal,
      })
      let backupRecord = null
      if (existed && previous !== null && option(config, 'backup', true) !== false) {
        backupRecord = await createBackup(destination, previous, {
          version: versionOf(previous),
          backupDir: backupDirFor(cwd, config),
          keep: numericOption(config, 'keepBackups', 20, 1, 200),
          maxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
        })
      }
      try {
        await writeFileAtomic(destination, exported.pdf)
        const committed = await fs.readFile(destination)
        if (versionOf(committed) !== versionOf(exported.pdf)) {
          fail('WRITE_VERIFY_FAILED', 'the written PDF hash does not match the exported bytes')
        }
        if (committed.length < 5 || committed.subarray(0, 5).toString('latin1') !== '%PDF-') {
          fail('WRITE_VERIFY_FAILED', 'the written output is not a valid PDF')
        }
      } catch (error) {
        if (existed && previous !== null) await writeFileAtomic(destination, previous).catch(() => {})
        else await fs.unlink(destination).catch(() => {})
        throw asXlsxError(error, 'WRITE_FAILED')
      }
      const result = {
        ok: true,
        source: filePath,
        output: destination,
        format: 'pdf',
        version: versionOf(exported.pdf),
        sourceVersion: version,
        bytes: exported.pdf.length,
        overwrite: existed,
        backup: backupRecord?.path ?? null,
        missingFonts: exported.missingFonts,
        via: exported.via,
      }
      const auditPath = await recordAudit(config, cwd, {
        tool: 'xlsx_export',
        actor: actorOf(exec),
        path: destination,
        action: 'export',
        source: filePath,
        sourceVersion: version,
        format: 'pdf',
        version: result.version,
        backup: result.backup,
      })
      if (auditPath !== null) result.audit = auditPath
      return result
    }),
  }
}

function cachedFormulaValue(cell) {
  return cell?.error === true ? { error: String(cell.value) } : (cell?.value ?? null)
}

/**
 * Turn a LibreOffice-recalculated copy into authoritative formula evidence for
 * the delivery gate. The source workbook is never modified.
 */
function buildOfficeFormulaEvidence(original, recalculated) {
  const errors = []
  const stale = []
  let checked = 0
  for (const sheet of recalculated.listSheets()) {
    if (sheet.kind !== 'worksheet') continue
    const afterXml = recalculated.sheetText(sheet)
    const afterRange = usedRange(afterXml)
    const afterScan = scanSheetCells(afterXml, afterRange, recalculated.getSharedStrings())
    const beforeSheet = original.listSheets().find(item => item.kind === 'worksheet' && item.name.toLowerCase() === sheet.name.toLowerCase())
    let beforeScan
    if (beforeSheet !== undefined) {
      const beforeXml = original.sheetText(beforeSheet)
      beforeScan = scanSheetCells(beforeXml, usedRange(beforeXml), original.getSharedStrings())
    }
    for (const cell of afterScan.cells.values()) {
      if (typeof cell.formula !== 'string' || cell.formula === '') continue
      checked++
      const computed = cachedFormulaValue(cell)
      const formula = `=${cell.formula}`
      if (computed !== null && typeof computed === 'object' && typeof computed.error === 'string') {
        errors.push({ sheet: sheet.name, ref: cell.ref, formula, value: computed })
      }
      const previous = beforeScan?.cells.get(cell.ref)
      if (previous === undefined || previous.formula !== cell.formula) continue
      const cached = cachedFormulaValue(previous)
      if (cached !== null && !sameCalcValue(cached, computed)) {
        stale.push({ sheet: sheet.name, ref: cell.ref, formula, cached, computed })
      }
    }
  }
  return { engine: 'office', checked, errors, stale, truncated: false }
}

function analyzeTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_analyze',
    description: descriptions.xlsx_analyze,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Workbook path.' },
        mode: { type: 'string', enum: ['audit', 'delivery'], description: 'audit (default) returns the existing structural audit; delivery runs a whole-workbook readiness gate (formula errors and consistency, data profile, layout, hard-coded values) and reports pass/warn/block/not-checked.' },
        engine: { type: 'string', enum: ['auto', 'builtin', 'office'], description: 'delivery formula engine (default auto): auto uses the Host Office recalculation when available and falls back to builtin with the engine reported; office requires Office; builtin never invokes Office.' },
        sheet: { type: 'string', description: 'Optional worksheet name or zero-based index; default every worksheet.' },
        range: { type: 'string', description: 'Optional A1 range scoped to one worksheet (requires sheet).' },
        include: {
          type: 'array',
          description: 'Sections to compute (default all): dependencies (formula references, functions, defined names, dependents), hardcoded (numeric literals in formulas and hard-coded cell overrides), layout (###/truncation/overflow/wrap clipping/narrow columns), printPlan (estimated page ranges and headers/footers/margins).',
          items: { type: 'string', enum: ['dependencies', 'hardcoded', 'layout', 'printPlan'] },
        },
        maxEntries: { type: 'integer', description: 'Maximum list entries returned per section (default 200, max 5000).' },
        maxCells: { type: 'integer', description: 'Maximum cells scanned in total (default 200000).' },
        maxIssues: { type: 'integer', description: 'Maximum layout issues returned per sheet (default 100).' },
        ignoreConstantValues: { type: 'array', items: { type: 'number' }, description: 'hardcoded: exact numeric literals inside formulas to ignore, e.g. [0.005, 1].' },
        ignoreConstantBelow: { type: 'number', description: 'hardcoded: ignore formula numeric literals whose absolute value is below this threshold (e.g. 0.01 hides 0.005).' },
        ignoreConstantCells: { type: 'array', items: { type: 'string' }, description: 'hardcoded: cell whitelist such as ["Calc!B5"] or ["B5"] (omit sheet to match every sheet) whose formula constants are ignored.' },
        maxReferences: { type: 'integer', description: 'Maximum cell/range references returned per formula (default 50, max 500).' },
        maxFindings: { type: 'integer', description: 'delivery mode: maximum findings returned (default 200, max 2000).' },
        visual: { type: 'boolean', description: 'delivery mode: render with the Host Office engine and attach render status. Without visualViews it renders args.sheet/args.range (or the renderer\'s default view). When the renderer is unavailable the check is reported as not-checked, never as passed.' },
        visualViews: { type: 'array', maxItems: 8, description: 'delivery mode with visual:true: explicit views to render, e.g. [{"sheet":"Input","range":"A1:H20"},{"sheet":"Summary"}]. Up to 8 views; use xlsx_visual page/pages for print-page previews.', items: { type: 'object', additionalProperties: false, properties: { sheet: { type: 'string', description: 'Worksheet name.' }, range: { type: 'string', description: 'Optional A1 range on that worksheet.' } } } },
        dpi: { type: 'integer', description: 'delivery mode with visual:true: render DPI (48-300, default 120).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.analyze} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const loaded = await loadWorkbook(ctx, exec, args, config)
      if (args.mode === 'delivery') {
        const requestedEngine = args.engine ?? 'auto'
        let formulaEvidence
        let formulaEngineInfo = { requested: requestedEngine, used: 'builtin', authoritative: false }
        if (requestedEngine !== 'builtin') {
          try {
            const recalculated = await recalculateWithOffice({
              ctx,
              exec,
              filePath: loaded.filePath,
              bytes: loaded.workbookBuffer,
              version: loaded.version,
              extension: loaded.converted ? '.xlsx' : loaded.extension,
              signal: exec.signal,
            })
            const after = openWorkbook(recalculated.buffer, { filePath: loaded.filePath })
            formulaEvidence = buildOfficeFormulaEvidence(loaded.workbook, after)
            formulaEngineInfo = {
              requested: requestedEngine,
              used: 'office',
              authoritative: true,
              checked: formulaEvidence.checked,
            }
          } catch (error) {
            if (requestedEngine === 'office') throw error
            formulaEngineInfo = {
              requested: requestedEngine,
              used: 'builtin',
              authoritative: false,
              fallbackReason: error instanceof Error ? error.message : String(error),
            }
          }
        }
        const delivery = qualityWorkbook(loaded.workbook, {
          maxCells: args.maxCells,
          maxEntries: args.maxEntries,
          maxFindings: args.maxFindings,
          formulaEvidence,
        })
        delivery.formulaEngine = formulaEngineInfo
        let visual
        if (args.visual === true) {
          const requestedViews = Array.isArray(args.visualViews) && args.visualViews.length > 0
            ? args.visualViews
            : [{ sheet: args.sheet, range: args.range }]
          const views = requestedViews.slice(0, 8)
          const renderedViews = []
          const rawResults = []
          const failures = []
          const cwd = await workingDirectory(ctx, exec)
          for (const view of views) {
            if (view === null || typeof view !== 'object' || Array.isArray(view)) {
              const reason = 'visualViews entries must be objects like {"sheet":"Input","range":"A1:H20"}'
              failures.push({ reason })
              delivery.notChecked.push(`Office visual check was not completed: ${reason}`)
              continue
            }
            const sheet = view.sheet ?? args.sheet
            const range = view.range ?? (views.length === 1 ? args.range : undefined)
            try {
              const rendered = await visualCheck({
                ctx,
                exec,
                cwd,
                filePath: loaded.filePath,
                bytes: loaded.buffer,
                version: loaded.version,
                extension: loaded.extension.slice(1),
                sheet,
                range,
                dpi: args.dpi ?? 120,
                action: 'render',
                layout: true,
                signal: exec.signal,
              })
              rawResults.push(rendered)
              renderedViews.push({
                status: rendered.layout?.issueTotal > 0 ? 'warn' : 'pass',
                sheet: rendered.view?.sheet,
                range: rendered.view?.range,
                image: rendered.images?.current,
                missingFonts: rendered.missingFonts,
                layoutIssueCount: rendered.layout?.issueTotal ?? 0,
              })
            } catch (error) {
              const reason = error instanceof Error ? error.message : String(error)
              failures.push({ sheet, ...(range === undefined ? {} : { range }), reason })
              delivery.notChecked.push(`Office visual check was not completed for ${sheet ?? 'the default view'}${range === undefined ? '' : `!${range}`}: ${reason}`)
            }
          }
          if (requestedViews.length > views.length) {
            delivery.notChecked.push(`Only the first ${views.length} visual views were rendered; ${requestedViews.length - views.length} requested view(s) were not checked`)
          }
          delivery.summary.notChecked = delivery.notChecked.length
          if (renderedViews.length > 0) {
            const visualStatus = renderedViews.some(view => view.status === 'warn') ? 'warn' : 'pass'
            delivery.checks.visual = {
              status: failures.length > 0 ? 'warn' : visualStatus,
              rendered: true,
              renderedViews: renderedViews.length,
              views: renderedViews,
              ...(failures.length > 0 ? { failures } : {}),
              sheet: renderedViews[0].sheet,
              range: renderedViews[0].range,
              image: renderedViews[0].image,
              missingFonts: renderedViews[0].missingFonts,
              layoutIssueCount: renderedViews[0].layoutIssueCount,
            }
            if (visualStatus === 'warn' || failures.length > 0) {
              delivery.summary.warn++
              delivery.summary.totalFindings++
            }
            visual = rawResults.length === 1 && failures.length === 0
              ? rawResults[0]
              : { views: rawResults, failures }
          } else {
            const reason = failures[0]?.reason ?? 'no visual view was rendered'
            visual = { skipped: true, reason, failures }
            delivery.checks.visual = { status: 'not-checked', rendered: false, reason, failures }
          }
        } else {
          delivery.checks.visual = { status: 'not-checked', rendered: false, reason: 'visual:true was not requested' }
          delivery.notChecked.push('Office visual check was not run; call xlsx_visual or xlsx_analyze mode:"delivery", visual:true')
          delivery.summary.notChecked = delivery.notChecked.length
        }
        delivery.status = delivery.summary.block > 0
          ? 'block'
          : ((delivery.summary.gatingWarn ?? 0) > 0 || delivery.notChecked.length > 0 ? 'warn' : 'pass')
        delivery.readyToDeliver = delivery.status === 'pass'
        return {
          ok: true,
          file: fileInfoOf(loaded),
          mode: 'delivery',
          summary: {
            ...delivery.analysis.summary,
            blockFindings: delivery.summary.block,
            warnFindings: delivery.summary.warn,
            notChecked: delivery.summary.notChecked,
          },
          delivery,
          ...(visual === undefined ? {} : { visual }),
        }
      }
      const analysis = analyzeWorkbook(loaded.workbook, {
        sheet: args.sheet,
        range: args.range,
        include: args.include,
        maxEntries: args.maxEntries,
        maxCells: args.maxCells,
        maxIssues: args.maxIssues,
        maxReferences: args.maxReferences,
        ignoreConstantValues: args.ignoreConstantValues,
        ignoreConstantBelow: args.ignoreConstantBelow,
        ignoreConstantCells: args.ignoreConstantCells,
      })
      return {
        ok: true,
        file: fileInfoOf(loaded),
        ...analysis,
      }
    }),
  }
}

function convertTool(ctx, config, descriptions, titles) {
  return {
    name: 'xlsx_convert',
    description: descriptions.xlsx_convert,
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path'],
      properties: {
        path: { type: 'string', description: 'Source workbook path (.xls or .ods).' },
        output: { type: 'string', description: 'Destination .xlsx path; defaults to the source path with a .xlsx extension.' },
        overwrite: { type: 'boolean', description: 'Replace an existing destination (default false).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.convert} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const cwd = await workingDirectory(ctx, exec)
      const filePath = resolveFilePath(args.path, cwd)
      assertReadable(filePath)
      const extension = extensionOf(filePath)
      if (!needsConversion(extension)) {
        fail('INVALID_ARGUMENT', `"${filePath}" is already an OOXML workbook; nothing to convert`, 'Use xlsx_edit to change it.')
      }
      const { buffer } = await readFileBounded(filePath, maxBytesOf(config))
      const version = versionOf(buffer)
      const converted = await convertToXlsx({ ctx, exec, filePath, bytes: buffer, version, signal: exec.signal })
      const destination = args.output === undefined
        ? convertedTargetOf(filePath)
        : resolveFilePath(args.output, cwd)
      if (extensionOf(destination) !== '.xlsx') {
        fail('INVALID_ARGUMENT', `output must be an .xlsx path, got "${destination}"`)
      }
      await authorizeWrite(ctx, exec, destination, { reason: `Write converted workbook "${destination}"` })
      let existed = false
      let previous = null
      try {
        previous = await fs.readFile(destination)
        existed = true
      } catch (error) {
        if (error instanceof Error && /** @type {any} */ (error).code !== 'ENOENT') throw error
      }
      if (existed && args.overwrite !== true) {
        fail('OUTPUT_EXISTS', `"${destination}" already exists`, 'Pass overwrite:true to replace it, or choose another output path.')
      }
      validatePackage(converted.buffer, [])
      if (existed && option(config, 'backup', true) !== false) {
        await createBackup(destination, previous, {
          version: versionOf(previous),
          backupDir: backupDirFor(cwd, config),
          keep: numericOption(config, 'keepBackups', 20, 1, 200),
          maxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
        })
      }
      try {
        await writeFileAtomic(destination, converted.buffer)
      } catch (error) {
        if (existed && previous !== null) await writeFileAtomic(destination, previous).catch(() => {})
        else await fs.unlink(destination).catch(() => {})
        throw error
      }
      const result = {
        ok: true,
        source: filePath,
        output: destination,
        version: versionOf(converted.buffer),
        bytes: converted.buffer.length,
        overwrite: existed,
        warnings: converted.warnings,
      }
      const auditPath = await recordAudit(config, cwd, {
        tool: 'xlsx_convert',
        actor: actorOf(exec),
        path: destination,
        action: 'convert',
        source: filePath,
        version: result.version,
        backup: null,
      })
      if (auditPath !== null) result.audit = auditPath
      return result
    }),
  }
}
