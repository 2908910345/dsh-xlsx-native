/**
 * Model-facing tool registration for xlsx_inspect, xlsx_read, xlsx_edit and
 * xlsx_backup.
 *
 * Tools are registered directly on ctx.tools with plain JSON Schema and no
 * imports from the DSH packages, so the bundle has no runtime dependency and
 * can be installed from a local directory or a GitHub repository.
 */

import { promises as fs } from 'node:fs'
import path from 'node:path'
import { performEdit, validatePackage } from './excel/edit.js'
import { openWorkbook } from './excel/workbook.js'
import { inspectWorkbook, readWorkbookRange } from './excel/read.js'
import { createBackup, listBackups, readBackup, resolveBackup } from './excel/backup.js'
import { fileIdentity, readFileBounded, resolveFilePath, versionOf, withFileLock, writeFileAtomic } from './excel/fsutil.js'
import { XlsxError, fail } from './excel/errors.js'

const READABLE_EXTENSIONS = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm'])
const DEFAULT_MAX_FILE_BYTES = 64 * 1024 * 1024

const STYLE_DESCRIPTION = 'Compact style object. Recognized fields: bold, italic, underline, strike, size, font (name), color, bgColor, fill ("solid" or a color), border ("thin" or {left/right/top/bottom: "thin #RRGGBB"}), borderColor, align (horizontal), valign, wrap, indent, rotation (0-180), shrink, numFmt (format code such as "0.00%" or "yyyy-mm-dd"), locked, hidden.'

/** @param {string} filePath */
function extensionOf(filePath) {
  return path.extname(filePath).toLowerCase()
}

function assertReadable(filePath) {
  const extension = extensionOf(filePath)
  if (READABLE_EXTENSIONS.has(extension)) return
  if (extension === '.xlsb') {
    fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": .xlsb is a binary workbook, not an OOXML package`, 'Convert it to .xlsx first.')
  }
  if (extension === '.xls') {
    fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": legacy .xls workbooks are not OOXML packages`, 'Save it as .xlsx in Excel/WPS, then retry.')
  }
  if (extension === '.ods') {
    fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": .ods is not an OOXML workbook`, 'Convert it to .xlsx first.')
  }
  fail('UNSUPPORTED_FORMAT', `cannot read "${filePath}": unsupported extension ${extension || '(none)'}`, 'Supported formats are .xlsx, .xlsm, .xltx and .xltm.')
}

/** Resolve the session working directory without making it mandatory. */
async function workingDirectory(ctx, exec) {
  const service = ctx.get?.('workingDirectory')
  if (service === undefined || exec.agent === undefined) return process.cwd()
  try {
    return await service.ensure(exec.agent, exec.signal)
  } catch {
    return process.cwd()
  }
}

async function readRequest(ctx, args, exec) {
  const cwd = await workingDirectory(ctx, exec)
  const filePath = resolveFilePath(args.path, cwd)
  assertReadable(filePath)
  return { cwd, filePath }
}

function errorMessage(error) {
  if (error instanceof XlsxError) {
    return error.hint === undefined ? error.message : `${error.message}\n${error.hint}`
  }
  return error instanceof Error ? error.message : String(error)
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
  return { card: 'generic', title, kind, locations: [{ path: filePath }] }
}

/**
 * Register the four tools.
 * @param {any} ctx
 * @param {any} [config]
 * @returns {() => void} cleanup for all registrations
 */
export function registerTools(ctx, config = {}) {
  const settings = {
    maxFileBytes: Number(config?.maxFileBytes ?? DEFAULT_MAX_FILE_BYTES),
    backup: config?.backup !== false,
    backupDir: config?.backupDir,
    keepBackups: Number(config?.keepBackups ?? 20),
    backupMaxAgeDays: Number(config?.backupMaxAgeDays ?? 14),
  }
  /** @type {(() => void)[]} */
  const disposers = []

  disposers.push(ctx.tools.register(inspectTool(ctx, settings)))
  disposers.push(ctx.tools.register(readTool(ctx, settings)))
  disposers.push(ctx.tools.register(editTool(ctx, settings)))
  disposers.push(ctx.tools.register(backupTool(ctx, settings)))
  return () => {
    for (const dispose of disposers.reverse()) dispose()
  }
}

function inspectTool(ctx, settings) {
  return {
    name: 'xlsx_inspect',
    description: 'Inspect an Excel workbook (.xlsx/.xlsm) before editing: sheets and visibility, used ranges, tables, charts, images, comments, validations, conditional formats, defined names, styles and warnings. Read-only; returns a version token for xlsx_edit. Call this first, then xlsx_read for cell values.',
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
    presentCall: args => fileCard('read', `Inspect ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    async execute(args, exec) {
      try {
        const { filePath } = await readRequest(ctx, args, exec)
        const { buffer } = await readFileBounded(filePath, settings.maxFileBytes)
        const workbook = openWorkbook(buffer, { filePath })
        const value = inspectWorkbook(workbook, args, {
          path: filePath,
          bytes: buffer.length,
          version: versionOf(buffer),
          extension: extensionOf(filePath).slice(1),
        })
        return jsonSafe(value)
      } catch (error) {
        throw new Error(errorMessage(error), { cause: error })
      }
    },
  }
}

function readTool(ctx, settings) {
  return {
    name: 'xlsx_read',
    description: 'Read one range of an Excel worksheet. Returns a 2D values matrix, sparse formulas, deduplicated cell styles, merged ranges and layout (freeze, auto filter, row heights, column widths). Dates are ISO strings and are marked in types. Use maxCells to bound output; nextRange continues where it stopped. Read-only.',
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
    presentCall: args => fileCard('read', `Read ${String(args?.sheet ?? 'sheet')} ${String(args?.range ?? '')}`.trim(), args?.path),
    async execute(args, exec) {
      try {
        const { filePath } = await readRequest(ctx, args, exec)
        const { buffer } = await readFileBounded(filePath, settings.maxFileBytes)
        const workbook = openWorkbook(buffer, { filePath })
        return jsonSafe(readWorkbookRange(workbook, args, {
          path: filePath,
          bytes: buffer.length,
          version: versionOf(buffer),
        }))
      } catch (error) {
        throw new Error(errorMessage(error), { cause: error })
      }
    },
  }
}

function editTool(ctx, settings) {
  const operationSchema = {
    type: 'object',
    additionalProperties: false,
    required: ['op'],
    properties: {
      op: { type: 'string', enum: ['set', 'style', 'clear', 'merge', 'unmerge', 'column', 'row', 'freeze', 'autofilter', 'layout', 'sheet', 'defineName'], description: 'Operation kind.' },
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
      columns: { description: 'column: column selection such as "A:C", "A" or ["A","C:E"].', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      width: { type: 'number', description: 'column: width in character units (0-255).' },
      hidden: { type: 'boolean', description: 'column/row: hide or show.' },
      rows: { description: 'row: row selection such as "2:5", "7" or ["2","5:8"].', oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
      height: { type: 'number', description: 'row: height in points (0-409).' },
      cell: { type: 'string', description: 'freeze: top-left cell of the scrolling pane, e.g. B2. Omit to unfreeze.' },
      defaultRowHeight: { type: 'number', description: 'layout: default row height.' },
      defaultColWidth: { type: 'number', description: 'layout: default column width.' },
      showGridLines: { type: 'boolean', description: 'layout: show or hide grid lines.' },
      tabColor: { type: 'string', description: 'layout: tab color (#RRGGBB or theme:N); use "none" to clear.' },
      action: { type: 'string', enum: ['add', 'rename', 'delete', 'move', 'duplicate'], description: 'sheet: action.' },
      name: { type: 'string', description: 'sheet: existing worksheet name for rename/delete/move/duplicate; new worksheet name for add.' },
      newName: { type: 'string', description: 'sheet rename/duplicate: new name.' },
      index: { type: 'integer', description: 'sheet add/move/duplicate: zero-based target position.' },
      localSheet: { description: 'defineName: optional worksheet name (or index) for a sheet-local name.', oneOf: [{ type: 'string' }, { type: 'integer' }] },
      refersTo: { type: 'string', description: 'defineName: formula/reference the name points to, such as Sales!$B$2:$B$100.' },
    },
  }
  return {
    name: 'xlsx_edit',
    description: 'Atomically edit an Excel workbook: values, formulas, styles, clears, merges, column/row layout, freeze, auto filter, worksheet add/rename/delete/move/duplicate, and defined names. Operations apply in order; the file is backed up (default), written atomically, reopened and verified. Formulas are stored without cached results; the workbook is marked for recalculation. Use expectVersion from xlsx_inspect/xlsx_read to reject stale edits. Prefer one call with several operations over many calls.',
    parameters: {
      type: 'object',
      additionalProperties: false,
      required: ['path', 'operations'],
      properties: {
        path: { type: 'string', description: 'Workbook path (.xlsx/.xlsm/.xltx/.xltm).' },
        operations: { type: 'array', items: operationSchema, description: 'One or more operations, each with an op field.' },
        dryRun: { type: 'boolean', description: 'Compute changes and validation without writing (default false).' },
        backup: { type: 'boolean', description: 'Create a backup before writing (default true).' },
        expectVersion: { type: 'string', description: 'Version token returned by xlsx_inspect/xlsx_read; a mismatch refuses the edit.' },
        recalc: { type: 'boolean', description: 'When formulas are written, mark the workbook fullCalcOnLoad (default true).' },
      },
    },
    output: { schema: {}, render: (_args, value) => renderJson(value) },
    presentCall: args => fileCard('other', `Edit ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    async execute(args, exec) {
      try {
        const cwd = await workingDirectory(ctx, exec)
        return jsonSafe(await performEdit({
          filePath: args.path,
          operations: args.operations,
          cwd,
          dryRun: args.dryRun === true,
          backup: args.backup === undefined ? settings.backup : args.backup !== false,
          expectVersion: args.expectVersion,
          recalc: args.recalc !== false,
          maxFileBytes: settings.maxFileBytes,
          backupDir: settings.backupDir,
          keepBackups: settings.keepBackups,
          backupMaxAgeDays: settings.backupMaxAgeDays,
        }))
      } catch (error) {
        throw new Error(errorMessage(error), { cause: error })
      }
    },
  }
}

function backupTool(ctx, settings) {
  return {
    name: 'xlsx_backup',
    description: 'List or restore automatic backups for a workbook. Each successful xlsx_edit creates a backup before writing. Restore validates the backup, backs up the current file, replaces it atomically and verifies the result.',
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
    presentCall: args => fileCard('other', `${String(args?.action ?? 'list')} backups for ${path.basename(String(args?.path ?? 'workbook'))}`, args?.path),
    async execute(args, exec) {
      try {
        const cwd = await workingDirectory(ctx, exec)
        const filePath = resolveFilePath(args.path, cwd)
        assertReadable(filePath)
        const action = args.action ?? 'list'
        if (action === 'list') {
          const backups = await listBackups(filePath, { backupDir: settings.backupDir })
          return jsonSafe({
            file: filePath,
            backups,
            hint: backups.length === 0 ? 'No backups yet; the first xlsx_edit with backup enabled creates one.' : 'Pass a backup id to action="restore" to roll back.',
          })
        }
        if (action !== 'restore') fail('INVALID_OPERATION', `unknown backup action "${action}"; use list or restore`)
        const backupPath = await resolveBackup(filePath, args.backup ?? fail('INVALID_OPERATION', 'restore needs a backup id or path'), { backupDir: settings.backupDir })
        const current = await readFileBounded(filePath, settings.maxFileBytes)
        if (args.expectVersion !== undefined && versionOf(current.buffer) !== args.expectVersion) {
          fail('VERSION_CONFLICT', `"${filePath}" changed since version ${args.expectVersion}; re-read it before restoring`)
        }
        const bytes = await readBackup(backupPath, settings.maxFileBytes)
        validatePackage(bytes, [])
        const version = versionOf(current.buffer)
        const identity = await fileIdentity(filePath)
        return await withFileLock(identity, async () => {
          const safety = await createBackup(filePath, current.buffer, {
            version,
            backupDir: settings.backupDir,
            keep: settings.keepBackups,
            maxAgeDays: settings.backupMaxAgeDays,
          })
          await writeFileAtomic(filePath, bytes)
          const committed = await fs.readFile(filePath)
          validatePackage(committed, [])
          return jsonSafe({
            ok: true,
            file: filePath,
            restoredFrom: backupPath,
            safetyBackup: safety.path,
            version: versionOf(committed),
            bytes: committed.length,
          })
        })
      } catch (error) {
        throw new Error(errorMessage(error), { cause: error })
      }
    },
  }
}
