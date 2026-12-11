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
import { createBackup, listBackups, readBackup, resolveBackup } from './excel/backup.js'
import { planEdit, performEdit, validatePackage, writeConvertedResult } from './excel/edit.js'
import { XlsxError, fail, toToolError } from './excel/errors.js'
import { evaluateWorkbook } from './excel/evaluate.js'
import { fileIdentity, readFileBounded, resolveFilePath, versionOf, withFileLock, writeFileAtomic } from './excel/fsutil.js'
import { descriptionsFor, presentationTitles, resolveLocale, sharedText } from './excel/locale.js'
import { convertToXlsx, needsConversion } from './excel/office.js'
import { inspectWorkbook, readWorkbookRange } from './excel/read.js'
import { authorizeWrite } from './excel/sandbox.js'
import { visualCheck } from './excel/visual.js'
import { openWorkbook } from './excel/workbook.js'
import { backupDirectory, auditFile } from './excel/workspace.js'

const XLSX_FAMILY = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm'])
const READABLE = new Set([...XLSX_FAMILY, '.xls', '.ods'])
const DEFAULT_MAX_FILE_BYTES = 64 * 1024 * 1024
const MAX_BATCH_FILES = 100
const OLE2_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])

const STYLE_DESCRIPTION = 'Compact style object. Recognized fields: bold, italic, underline, strike, size, font (name), color, bgColor, fill ("solid" or a color), border ("thin" or {left/right/top/bottom: "thin #RRGGBB"}), borderColor, align (horizontal), valign, wrap, indent, rotation (0-180), shrink, numFmt (format code such as "0.00%" or "yyyy-mm-dd"), locked, hidden.'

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
  if (type === 'number') return Number.isFinite(value) ? value : null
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
      previewFile: args.previewFile === true,
      maxFileBytes: maxBytesOf(config),
      backupDir: backupDirFor(cwd, config),
      keepBackups: numericOption(config, 'keepBackups', 20, 1, 200),
      backupMaxAgeDays: numericOption(config, 'backupMaxAgeDays', 14, 0, 3650),
    })
    if (result.ok && result.dryRun !== true && result.unchanged !== true) {
      const auditPath = await recordAudit(config, cwd, editAuditRecord({
        tool: 'xlsx_edit',
        actor: actorOf(exec),
        filePath,
        result,
        extra: { previousVersion: args.expectVersion },
      }))
      if (auditPath !== null) result.audit = auditPath
      if (result.backup !== null) result.restore = { tool: 'xlsx_backup', action: 'restore', backup: path.basename(String(result.backup)) }
      result.backups = (await listBackups(filePath, { backupDir: backupDirFor(cwd, config) })).slice(0, 10)
      result.visual = args.visual === false
        ? { skipped: true, reason: 'visual check disabled for this call' }
        : await maybeAutoVisual(ctx, exec, config, cwd, filePath, result, args.visual === true)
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
  })
  const result = planned.result
  result.dryRun = args.dryRun === true
  result.convertedFrom = filePath
  result.sourceFormat = extension.slice(1)
  result.warnings = [...conversion.warnings, ...(result.warnings ?? [])]
  if (planned.unchanged) return result
  if (args.dryRun === true) {
    result.wouldBeVersion = versionOf(planned.savedBuffer)
    result.wouldBeBytes = planned.savedBuffer.length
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
  result.hint = sharedText(localeNow(config), 'hint.savedAs')
  const auditPath = await recordAudit(config, cwd, editAuditRecord({
    tool: 'xlsx_edit',
    actor: actorOf(exec),
    filePath: wrote.path,
    result,
    extra: { previousVersion: sourceVersion, convertedFrom: filePath, savedAs: wrote.path },
  }))
  if (auditPath !== null) result.audit = auditPath
  if (wrote.backup !== null) result.restore = { tool: 'xlsx_backup', action: 'restore', backup: path.basename(String(wrote.backup)) }
  result.backups = (await listBackups(wrote.path, { backupDir: backupDirFor(cwd, config) })).slice(0, 10)
  result.visual = args.visual === false
    ? { skipped: true, reason: 'visual check disabled for this call' }
    : await maybeAutoVisual(ctx, exec, config, cwd, wrote.path, result, args.visual === true)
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
      images: visual.images,
      ...(visual.note === undefined ? {} : { note: visual.note }),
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
      op: { type: 'string', enum: ['set', 'style', 'clear', 'merge', 'unmerge', 'column', 'row', 'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'append', 'sort', 'dedupe', 'replace', 'freeze', 'autofilter', 'layout', 'sheet', 'defineName'], description: 'Operation kind.' },
      sheet: { type: 'string', description: 'Target worksheet name or zero-based index. Omit for the first visible worksheet. For the sheet operation, use name instead.' },
      range: { type: 'string', description: 'A1 range for set/style/clear/merge/unmerge/autofilter.' },
      values: { type: 'array', items: { type: 'array' }, description: 'set: 2D values starting at range top-left; null/undefined cells are skipped.' },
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
            formula: { type: 'string', description: 'Formula without or with a leading =.' },
            style: { type: 'object', additionalProperties: true, description: STYLE_DESCRIPTION },
            clear: { type: 'string', enum: ['content', 'style', 'all'], description: 'Clear content, style, or both before writing.' },
          },
        },
        description: 'set: sparse cell writes; each entry is one cell.',
      },
      style: { type: 'object', additionalProperties: true, description: `Style object applied to written cells or the whole range for the style operation. ${STYLE_DESCRIPTION}` },
      mode: { type: 'string', enum: ['merge', 'replace'], description: 'style: merge (default) keeps existing properties; replace uses only the supplied style.' },
      what: { type: 'string', enum: ['content', 'style', 'all'], description: 'clear: what to remove (default content).' },
      columns: { description: 'column: column selection such as "A:C", "A" or ["A","C:E"]; insertColumns/deleteColumns: one column range such as "B" or "C:D".', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      width: { type: 'number', description: 'column: width in character units (0-255).' },
      hidden: { type: 'boolean', description: 'column/row: hide or show.' },
      rows: { description: 'row: row selection such as "2:5", "7" or ["2","5:8"]; insertRows/deleteRows: one row range such as "3" or "5:7".', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      height: { type: 'number', description: 'row: height in points (0-409).' },
      cell: { type: 'string', description: 'freeze: top-left cell of the scrolling pane, e.g. B2. Omit to unfreeze.' },
      defaultRowHeight: { type: 'number', description: 'layout: default row height.' },
      defaultColWidth: { type: 'number', description: 'layout: default column width.' },
      showGridLines: { type: 'boolean', description: 'layout: show or hide grid lines.' },
      tabColor: { type: 'string', description: 'layout: tab color (#RRGGBB or theme:N); use "none" to clear.' },
      action: { type: 'string', enum: ['add', 'rename', 'delete', 'move', 'duplicate'], description: 'sheet: action. rename also rewrites formulas, defined names, internal hyperlinks, chart series and validation formulas that referenced the old name.' },
      name: { type: 'string', description: 'sheet: existing worksheet name for rename/delete/move/duplicate; new worksheet name for add.' },
      newName: { type: 'string', description: 'sheet rename/duplicate: new name.' },
      index: { type: 'integer', description: 'sheet add/move/duplicate: zero-based target position.' },
      localSheet: { description: 'defineName: optional worksheet name (or index) for a sheet-local name.', oneOf: [{ type: 'string' }, { type: 'integer' }] },
      refersTo: { type: 'string', description: 'defineName: formula/reference the name points to, such as Sales!$B$2:$B$100.' },
      table: { description: 'append: extend this table (name or true for the first table on the sheet) when the appended rows belong to it.', oneOf: [{ type: 'string' }, { type: 'boolean' }] },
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
      hasHeader: { type: 'boolean', description: 'sort/dedupe: keep the first row of range as a header and do not move or compare it.' },
      keep: { type: 'string', enum: ['first', 'last'], description: 'dedupe: which duplicate row to keep (default first).' },
      find: { type: 'string', description: 'replace: literal text (or regular expression when regex is true).' },
      replace: { type: 'string', description: 'replace: replacement text (empty clears the match).' },
      target: { type: 'string', enum: ['values', 'formulas', 'both'], description: 'replace: what to search; default both.' },
      matchCase: { type: 'boolean', description: 'replace: case-sensitive matching (default false).' },
      regex: { type: 'boolean', description: 'replace: treat find as a regular expression.' },
      wholeCell: { type: 'boolean', description: 'replace: match only when the entire cell text equals find.' },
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
  disposers.push(ctx.tools.register(createTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(editTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(calcTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(backupTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(batchTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(visualTool(ctx, config, descriptions, titles)))
  disposers.push(ctx.tools.register(auditTool(ctx, config, descriptions, titles)))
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
          description: 'Optional sections: summary, sheets, namedRanges, features, styles, warnings. Default: summary, sheets, warnings.',
          items: { type: 'string', enum: ['summary', 'sheets', 'namedRanges', 'features', 'styles', 'warnings'] },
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
          description: 'Optional sections: formulas, merges, layout, validation, comments, hyperlinks, tables, conditionalFormats. Default: formulas, merges, layout.',
          items: { type: 'string', enum: ['formulas', 'merges', 'layout', 'validation', 'comments', 'hyperlinks', 'tables', 'conditionalFormats'] },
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
        recalc: { type: 'boolean', description: 'When formulas are written, mark the workbook fullCalcOnLoad (default true).' },
        calculate: { type: 'boolean', description: 'Evaluate the edited sheets with the built-in engine and include calculation.calculated / calculation.mismatch (runs automatically when a formula was written).' },
        previewFile: { type: 'boolean', description: 'dryRun only: also write the would-be result to a temp .xlsx and return previewPath, so a rendering tool can screenshot it.' },
        saveAs: { type: 'string', description: '.xls/.ods only: the .xlsx output path. Defaults to the source path with a .xlsx extension.' },
        overwrite: { type: 'boolean', description: '.xls/.ods only: replace an existing saveAs target (default false).' },
        visual: { type: 'boolean', description: 'Force or disable the post-write visual comparison (default follows the plugin visualMode).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.edit} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => executeEdit(ctx, exec, args, config)),
  }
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
        maxCells: { type: 'integer', description: 'Maximum cells scanned (default 200000). Hitting the cap sets truncated:true.' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('read', `${titles.calc} ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    execute: run(config, async (args, exec) => {
      const loaded = await loadWorkbook(ctx, exec, args, config)
      const evaluated = evaluateWorkbook(loaded.workbook, {
        sheet: args.sheet,
        range: args.range,
        maxCells: args.maxCells,
      })
      return {
        file: { path: loaded.filePath, bytes: loaded.buffer.length, version: loaded.version, ...(loaded.converted ? { sourceFormat: loaded.extension.slice(1), converted: true } : {}) },
        checked: evaluated.checked,
        calculated: evaluated.calculated.slice(0, 200),
        calculatedTruncated: Math.max(0, evaluated.calculated.length - 200),
        mismatch: evaluated.mismatch.slice(0, 100),
        mismatchTruncated: Math.max(0, evaluated.mismatch.length - 100),
        unsupported: evaluated.unsupported.slice(0, 20),
        unsupportedCount: evaluated.unsupported.length,
        truncated: evaluated.truncated,
      }
    }),
  }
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
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `${titles.batch} ${Array.isArray(args?.files) ? args.files.length : 0} file(s)`, Array.isArray(args?.files) ? args.files[0]?.path ?? args.files[0] : args?.files),
    execute: run(config, async (args, exec) => {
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
    }),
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
