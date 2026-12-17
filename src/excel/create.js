/**
 * Create a new workbook, or a copy of a template, in one call.
 *
 * The new package is assembled from the smallest set of OOXML parts Excel
 * accepts (content types, root relationships, workbook, minimal styles and one
 * worksheet), then handed to the normal edit transaction so `set`, `style`,
 * `column`, `freeze`, `autofilter`, `insertRows` and friends all work on it
 * immediately.
 */

import { promises as fs } from 'node:fs'
import path from 'node:path'
import { createBackup } from './backup.js'
import { fail } from './errors.js'
import { fileIdentity, readFileBounded, resolveFilePath, versionOf, withFileLock, writeFileAtomic } from './fsutil.js'
import { applyOperations, validatePackage } from './edit.js'
import { openWorkbook } from './workbook.js'
import { writeZip } from './zip.js'

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT_SHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
const SHEET = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>`
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="${NS_MAIN}"><numFmts count="0"/><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`

/**
 * Build the bytes of an empty one-sheet workbook.
 * @param {string} [sheetName]
 * @returns {Buffer}
 */
export function emptyWorkbookBuffer(sheetName = 'Sheet1') {
  const name = String(sheetName).replace(/[&<>"]/gu, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[character])
  const entries = new Map()
  const order = []
  const add = (partName, content) => {
    entries.set(partName, { name: partName, data: Buffer.from(content, 'utf8'), method: 8, externalAttrs: 0 })
    order.push(partName)
  }
  add('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT_SHEET}"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT_WORKSHEET}"/><Override PartName="/xl/styles.xml" ContentType="${CT_STYLES}"/></Types>`)
  add('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  add('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="0"/></workbook>`)
  add('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`)
  add('xl/styles.xml', STYLES)
  add('xl/worksheets/sheet1.xml', SHEET)
  return writeZip({ entries, order, comment: '' })
}

/**
 * Create a workbook at `filePath`.
 * @param {{
 *   filePath: string, cwd?: string, sheets?: string[], template?: string,
 *   operations?: any[], overwrite?: boolean, dryRun?: boolean, recalc?: boolean,
 *   backupDir?: string, keepBackups?: number, backupMaxAgeDays?: number
 * }} request
 */
export async function performCreate(request) {
  const filePath = resolveFilePath(request.filePath, request.cwd)
  const extension = path.extname(filePath).toLowerCase()
  if (!['.xlsx', '.xltx'].includes(extension)) {
    fail('UNSUPPORTED_FORMAT', `cannot create "${filePath}": new workbooks are .xlsx (or .xltx) only, got ${extension || '(none)'}`)
  }
  if (Array.isArray(request.sheets) && request.sheets.length > 0 && request.template !== undefined) {
    fail('INVALID_OPERATION', 'sheets cannot be combined with template: edit the template copy with a sheet operation instead')
  }
  const templatePath = request.template === undefined || request.template === null || request.template === ''
    ? null
    : resolveFilePath(request.template, request.cwd)
  const operations = request.operations ?? []
  const identity = await fileIdentity(filePath)
  return withFileLock(identity, async () => {
    let exists = false
    let existing = null
    try {
      existing = await fs.readFile(filePath)
      exists = true
    } catch (error) {
      if (error instanceof Error && error.code !== 'ENOENT') {
        fail('FILE_ACCESS', `cannot inspect "${filePath}": ${error.message}`)
      }
    }
    if (exists && request.overwrite !== true) {
      fail('FILE_EXISTS', `"${filePath}" already exists`, 'Pass overwrite: true to replace it (a backup of the old file is created), or choose another path.')
    }

    const templateBytes = templatePath === null ? null : (await readFileBounded(templatePath, 64 * 1024 * 1024)).buffer
    if (templateBytes !== null && operations.length === 0) {
      // A plain "copy this template" keeps every byte, including charts,
      // pivots and VBA that a re-serialization could disturb.
      const templateWorkbook = openWorkbook(templateBytes, { filePath: templatePath })
      const version = versionOf(templateBytes)
      const copy = {
        ok: true,
        dryRun: request.dryRun === true,
        path: filePath,
        created: true,
        template: templatePath,
        version,
        bytes: templateBytes.length,
        backup: null,
        sheets: templateWorkbook.listSheets().map(sheet => sheet.name),
        changes: { cells: 0, formulas: 0, styles: 0, structural: 0, operations: 0 },
        warnings: [],
        features: { before: templateWorkbook.featureCounts(), after: templateWorkbook.featureCounts() },
      }
      if (request.dryRun === true) {
        copy.exists = exists
        return copy
      }
      if (exists && existing !== null) {
        copy.backup = (await createBackup(filePath, existing, {
          version: versionOf(existing),
          backupDir: request.backupDir,
          keep: request.keepBackups,
          maxAgeDays: request.backupMaxAgeDays,
        })).path
      }
      await writeFileAtomic(filePath, templateBytes)
      const copied = await fs.readFile(filePath)
      if (versionOf(copied) !== version) fail('WRITE_VERIFY_FAILED', 'the copied template does not match the source bytes')
      validatePackage(copied, [])
      return copy
    }
    const skeleton = templateBytes ?? (exists && request.overwrite === true ? existing : null) ?? emptyWorkbookBuffer()
    const base = templateBytes ?? (exists && request.overwrite === true ? existing : null)
    const workbook = openWorkbook(skeleton, { filePath: base === null ? '<new>' : templatePath ?? filePath })
    if (base === null) {
      prepareSheets(workbook, request.sheets)
    } else if (Array.isArray(request.sheets) && request.sheets.length > 0) {
      fail('INVALID_OPERATION', 'sheets cannot be combined with an existing workbook or template; use a sheet operation instead')
    }
    const featuresBefore = workbook.featureCounts()
    const applied = operations.length === 0
      ? { changes: [], warnings: [], formulasWritten: 0, stylesCreated: { xfs: 0 }, structural: 0 }
      : applyOperations(workbook, operations, { recalc: request.recalc !== false })
    const saved = workbook.save()
    validatePackage(saved.buffer, applied.changes.map(change => change.partName))

    const result = {
      ok: true,
      dryRun: request.dryRun === true,
      path: filePath,
      created: true,
      replaced: exists,
      template: templatePath,
      version: versionOf(saved.buffer),
      bytes: saved.buffer.length,
      backup: null,
      sheets: workbook.listSheets().map(sheet => sheet.name),
      changes: {
        cells: applied.changes.length,
        formulas: applied.formulasWritten,
        styles: applied.stylesCreated.xfs,
        structural: applied.structural,
        operations: operations.length,
      },
      warnings: applied.warnings,
      features: { before: featuresBefore, after: workbook.featureCounts() },
    }
    if (request.dryRun === true) {
      result.exists = exists
      return result
    }
    if (exists && existing !== null) {
      result.backup = (await createBackup(filePath, existing, {
        version: versionOf(existing),
        backupDir: request.backupDir,
        keep: request.keepBackups,
        maxAgeDays: request.backupMaxAgeDays,
      })).path
    }
    await writeFileAtomic(filePath, saved.buffer)
    const committed = await fs.readFile(filePath)
    if (versionOf(committed) !== result.version) {
      fail('WRITE_VERIFY_FAILED', `the created file hash does not match (expected ${result.version}, got ${versionOf(committed)})`)
    }
    validatePackage(committed, [])
    return result
  })
}

/** Rename the skeleton's first sheet and append the requested ones. */
function prepareSheets(workbook, names) {
  if (!Array.isArray(names) || names.length === 0) return
  const cleaned = names.map(name => workbook.validateSheetName(String(name)))
  const first = workbook.listSheets()[0]
  if (first.name !== cleaned[0]) {
    if (cleaned[0].toLowerCase() !== first.name.toLowerCase()) workbook.renameSheet(first, cleaned[0])
  }
  for (let index = 1; index < cleaned.length; index++) {
    workbook.addSheet(cleaned[index], index)
  }
}
