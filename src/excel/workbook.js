/**
 * OOXML workbook package model.
 *
 * The model opens the ZIP container, resolves the workbook part and its
 * relationships, and exposes sheets, styles, shared strings and content types.
 * Saving re-serializes only the parts that were explicitly marked dirty; every
 * other package part is written back from its original bytes, which is what
 * keeps charts, pivot caches, VBA, images and unknown extensions intact.
 */

import { posix } from 'node:path'
import { readZip, writeZip } from './zip.js'
import { Styles } from './styles.js'
import { XlsxError, fail } from './errors.js'
import { rewriteSheetMappings } from './refs.js'
import {
  attr, child, children, cloneNode, el, ensureChild, getText, localName,
  parseXml, removeAttr, removeChild, serializeXml, setAttr, text,
} from './xml.js'

export const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const NS_STRICT_MAIN = 'http://purl.oclc.org/ooxml/spreadsheetml/main'
export const NS_STRICT_R = 'http://purl.oclc.org/ooxml/officeDocument/relationships'
export const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
export const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
export const CT_SHARED_STRINGS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'
export const CT_WORKBOOK_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
export const CT_WORKBOOK_XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
export const REL_WORKSHEET = `${NS_R}/worksheet`
export const REL_CHARTSHEET = `${NS_R}/chartsheet`
export const REL_STYLES = `${NS_R}/styles`
export const REL_SHARED_STRINGS = `${NS_R}/sharedStrings`
export const REL_DRAWING = `${NS_R}/drawing`
export const REL_TABLE = `${NS_R}/table`
export const REL_COMMENTS = `${NS_R}/comments`
export const REL_PIVOT_TABLE = `${NS_R}/pivotTable`
export const REL_CALC_CHAIN = `${NS_R}/calcChain`

const CFB_MAGIC = Buffer.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])
const WORKSHEET_PART_RE = /^xl\/worksheets\/sheet(\d+)\.xml$/u

/** Largest worksheet XML this plugin will parse into a DOM. */
export const MAX_SHEET_XML_BYTES = 96 * 1024 * 1024

/** Sort sheet XML child order for the few elements this plugin inserts. */
const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr',
  'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState',
  'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting',
  'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
  'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
  'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls',
  'webPublishItems', 'tableParts', 'extLst',
]

const WORKBOOK_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets',
  'functionGroups', 'externalReferences', 'definedNames', 'calcPr', 'oleSize',
  'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
  'fileRecoveryPr', 'webPublishObjects', 'extLst',
]

/** Normalize a ZIP part name: forward slashes, no leading slash, no dot segments. */
export function normalizePartName(name) {
  const parts = String(name).replaceAll('\\', '/').split('/')
  const output = []
  for (const part of parts) {
    if (part === '' || part === '.') continue
    if (part === '..') {
      if (output.length === 0) fail('INVALID_PART', `invalid package part name "${name}"`)
      output.pop()
      continue
    }
    output.push(part)
  }
  return output.join('/')
}

/** Resolve a relationship target against the part that owns the relationship. */
export function resolveRelationshipTarget(basePart, target) {
  let decoded = String(target)
  try { decoded = decodeURIComponent(decoded) } catch { /* keep the raw target */ }
  const hash = decoded.indexOf('#')
  if (hash !== -1) decoded = decoded.slice(0, hash)
  if (decoded.startsWith('/')) return normalizePartName(decoded)
  return normalizePartName(posix.join(posix.dirname(basePart), decoded))
}

/** Rels part name for a package part (`xl/workbook.xml` -> `xl/_rels/workbook.xml.rels`). */
export function relsPathFor(partName) {
  const directory = posix.dirname(partName)
  return directory === '.' ? `_rels/${posix.basename(partName)}.rels` : `${directory}/_rels/${posix.basename(partName)}.rels`
}

/** Content type override path (`/xl/worksheets/sheet1.xml`). */
function overridePath(partName) {
  return `/${partName}`
}

/**
 * Open an xlsx/xlsm package from bytes.
 * @param {Buffer|Uint8Array} buffer
 * @param {{filePath?: string}} [options]
 * @returns {Workbook}
 */
export function openWorkbook(buffer, options = {}) {
  const bytes = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer)
  if (bytes.length >= 8 && bytes.subarray(0, 8).equals(CFB_MAGIC)) {
    fail('XLS_ENCRYPTED_OR_BINARY',
      'this file is an OLE/CFB container, not an OOXML package: it is either a legacy .xls workbook or an encrypted workbook',
      'Convert it to .xlsx in Excel/WPS, or remove the password, then retry.')
  }
  const zip = readZip(bytes)
  return new Workbook(zip, bytes, options.filePath)
}

export class Workbook {
  /**
   * @param {{entries: Map<string, any>, order: string[], comment: string}} zip
   * @param {Buffer} buffer
   * @param {string|undefined} filePath
   */
  constructor(zip, buffer, filePath) {
    this.entries = zip.entries
    this.order = zip.order
    this.comment = zip.comment
    this.filePath = filePath
    this.bytes = buffer
    this.xmlDirty = new Map()
    this.rawDirty = new Map()
    this.deletedParts = new Set()
    this.relsCache = new Map()
    this.relsDirty = new Set()
    this.sheetDocCache = new Map()
    this.sharedStrings = null
    this.styles = null
    this.warnings = []
    this.formulaTouched = false
    this.recalcRequested = false

    const contentTypesDoc = this.parsePart('[Content_Types].xml')
    this.contentTypesDoc = contentTypesDoc
    this.contentTypesRoot = firstElement(contentTypesDoc, 'Types')

    const rootRels = this.loadRels('')
    let workbookPath = 'xl/workbook.xml'
    const officeDocument = [...rootRels.map.values()].find(rel => rel.type.endsWith('/officeDocument'))
    if (officeDocument !== undefined && !officeDocument.external) workbookPath = officeDocument.partName
    if (!this.entries.has(workbookPath)) {
      fail('INVALID_XLSX', `invalid xlsx package: workbook part "${workbookPath}" is missing`)
    }
    this.workbookPath = workbookPath
    this.workbookDoc = this.parsePart(workbookPath)
    this.workbookRoot = firstElement(this.workbookDoc, 'workbook')
    if (this.workbookRoot === undefined) fail('INVALID_XLSX', 'invalid xlsx package: workbook.xml has no workbook root element')

    const namespace = attr(this.workbookRoot, 'xmlns') ?? ''
    this.mainNs = namespace === NS_STRICT_MAIN ? NS_STRICT_MAIN : NS_MAIN
    this.rNs = this.mainNs === NS_STRICT_MAIN ? NS_STRICT_R : NS_R
    this.strict = this.mainNs === NS_STRICT_MAIN

    const workbookRels = this.loadRels(workbookPath)
    this.workbookRels = workbookRels

    const sheetsRoot = child(this.workbookRoot, 'sheets')
    if (sheetsRoot === undefined) fail('INVALID_XLSX', 'invalid xlsx package: workbook.xml has no <sheets> element')
    this.sheetsElement = sheetsRoot
    /** @type {any[]} */
    this.sheets = []
    let index = 0
    for (const sheetElement of children(sheetsRoot, 'sheet')) {
      const name = attr(sheetElement, 'name') ?? `Sheet${index + 1}`
      const relationId = relationshipIdOf(sheetElement)
      const relation = relationId === undefined ? undefined : workbookRels.map.get(relationId)
      if (relation === undefined) {
        fail('INVALID_XLSX', `invalid xlsx package: worksheet "${name}" has no matching relationship "${relationId ?? ''}"`)
      }
      const kind = relation.type.endsWith('/chartsheet') ? 'chartsheet'
        : relation.type.endsWith('/dialogsheet') ? 'dialogsheet' : 'worksheet'
      this.sheets.push({
        index,
        name,
        sheetId: Number(attr(sheetElement, 'sheetId') ?? index + 1),
        state: attr(sheetElement, 'state') ?? 'visible',
        relationId,
        partName: relation.partName,
        kind,
        element: sheetElement,
      })
      index++
    }

    const workbookPr = child(this.workbookRoot, 'workbookPr')
    const date1904 = attr(workbookPr, 'date1904')
    this.date1904 = date1904 === '1' || date1904 === 'true'
    this.calcPr = child(this.workbookRoot, 'calcPr')
    this.contentTypes = this.parseContentTypes()
    this.hasMacros = this.detectMacros()
    this.signed = this.detectSignature()
    this.hasExternalLinks = [...this.entries.keys()].some(name => name.startsWith('xl/externalLinks/'))
    if (this.strict) {
      this.warnings.push('This workbook uses Strict Open XML; reading works, but some editors may not accept small structural edits.')
    }
    if (this.signed) {
      this.warnings.push('This workbook carries a digital signature; editing it would invalidate the signature.')
    }
  }

  /* ------------------------------------------------------------------ */
  /* parts                                                               */
  /* ------------------------------------------------------------------ */

  parsePart(partName) {
    const entry = this.entries.get(partName)
    if (entry === undefined) fail('INVALID_XLSX', `invalid xlsx package: part "${partName}" is missing`)
    try {
      return parseXml(entry.data)
    } catch (error) {
      throw new XlsxError('XML_INVALID', `cannot parse package part "${partName}": ${error instanceof Error ? error.message : String(error)}`, { cause: error })
    }
  }

  getPart(partName) {
    return this.entries.get(partName)?.data
  }

  textPart(partName) {
    const data = this.getPart(partName)
    return data === undefined ? undefined : data.toString('utf8')
  }

  /** Decoded worksheet XML with the memory guard applied. */
  sheetText(sheet) {
    const entry = this.entries.get(sheet.partName)
    if (entry === undefined) {
      fail('INVALID_XLSX', `invalid xlsx package: worksheet part "${sheet.partName}" for "${sheet.name}" is missing`)
    }
    const liveDoc = this.sheetDocCache.get(sheet.partName) ?? this.xmlDirty.get(sheet.partName)
    const data = liveDoc === undefined ? entry.data : Buffer.from(serializeXml(liveDoc), 'utf8')
    if (data.length > MAX_SHEET_XML_BYTES) {
      fail('SHEET_TOO_LARGE', `worksheet "${sheet.name}" has ${data.length} bytes of XML; the safety limit is ${MAX_SHEET_XML_BYTES} bytes`, 'Split the worksheet or raise the limit if the host has enough memory.')
    }
    return data.toString('utf8')
  }

  hasPart(partName) {
    return this.entries.has(partName)
  }

  markXmlDirty(partName, doc) {
    this.xmlDirty.set(partName, doc)
    this.rawDirty.delete(partName)
  }

  markRawDirty(partName, data) {
    this.rawDirty.set(partName, Buffer.isBuffer(data) ? data : Buffer.from(data))
    this.xmlDirty.delete(partName)
  }

  addXmlPart(partName, doc) {
    const name = normalizePartName(partName)
    if (!this.entries.has(name)) this.order.push(name)
    this.entries.set(name, {
      name, data: Buffer.from(serializeXml(doc), 'utf8'), method: 8, externalAttrs: 0,
    })
    this.markXmlDirty(name, doc)
    this.deletedParts.delete(name)
  }

  addRawPart(partName, data) {
    const name = normalizePartName(partName)
    if (!this.entries.has(name)) this.order.push(name)
    const buffer = Buffer.isBuffer(data) ? data : Buffer.from(data)
    this.entries.set(name, { name, data: buffer, method: 8, externalAttrs: 0 })
    this.markRawDirty(name, buffer)
    this.deletedParts.delete(name)
  }

  deletePart(partName) {
    const name = normalizePartName(partName)
    this.deletedParts.add(name)
    this.xmlDirty.delete(name)
    this.rawDirty.delete(name)
  }

  /* ------------------------------------------------------------------ */
  /* relationships and content types                                     */
  /* ------------------------------------------------------------------ */

  /**
   * Load and cache relationships for a part. `partName` is `''` for the
   * package root (`_rels/.rels`).
   */
  loadRels(partName) {
    const cacheKey = partName
    const cached = this.relsCache.get(cacheKey)
    if (cached !== undefined) return cached
    const relsPath = partName === '' ? '_rels/.rels' : relsPathFor(partName)
    const record = { path: relsPath, exists: this.entries.has(relsPath), doc: undefined, root: undefined, map: new Map(), basePart: partName }
    if (record.exists) {
      try {
        record.doc = this.parsePart(relsPath)
      } catch {
        record.doc = parseXml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
      }
      record.root = firstElement(record.doc, 'Relationships')
      if (record.root !== undefined) {
        for (const relationship of children(record.root, 'Relationship')) {
          const id = attr(relationship, 'Id')
          const type = attr(relationship, 'Type') ?? ''
          const target = attr(relationship, 'Target') ?? ''
          const external = (attr(relationship, 'TargetMode') ?? '') === 'External'
          if (id === undefined) continue
          record.map.set(id, {
            id, type, target, external, element: relationship,
            partName: external ? target : resolveRelationshipTarget(partName, target),
          })
        }
      }
    }
    this.relsCache.set(cacheKey, record)
    return record
  }

  ensureRels(partName) {
    const record = this.loadRels(partName)
    if (record.root === undefined) {
      record.doc = parseXml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
      record.root = firstElement(record.doc, 'Relationships')
      record.exists = true
    }
    return record
  }

  addRelationship(basePart, id, type, target, external = false) {
    const record = this.ensureRels(basePart)
    if (record.map.has(id)) fail('INVALID_RELATIONSHIP', `relationship id "${id}" already exists in ${record.path}`)
    const element = el('Relationship', { Id: id, Type: type, Target: target, ...(external ? { TargetMode: 'External' } : {}) })
    record.root.children.push(element)
    record.map.set(id, { id, type, target, external, element, partName: external ? target : resolveRelationshipTarget(basePart, target) })
    this.relsDirty.add(record.path)
    return element
  }

  removeRelationship(basePart, id) {
    const record = this.loadRels(basePart)
    const relation = record.map.get(id)
    if (relation === undefined) return false
    removeChild(record.root, relation.element)
    record.map.delete(id)
    this.relsDirty.add(record.path)
    return true
  }

  relationshipPart(basePart, predicate) {
    const record = this.loadRels(basePart)
    for (const relation of record.map.values()) {
      if (!relation.external && predicate(relation)) return relation
    }
    return undefined
  }

  parseContentTypes() {
    const root = this.contentTypesRoot
    const defaults = new Map()
    const overrides = new Map()
    if (root !== undefined) {
      for (const item of children(root, 'Default')) {
        const extension = (attr(item, 'Extension') ?? '').toLowerCase()
        if (extension !== '') defaults.set(extension, attr(item, 'ContentType') ?? '')
      }
      for (const item of children(root, 'Override')) {
        const partName = attr(item, 'PartName') ?? ''
        if (partName !== '') overrides.set(partName, { type: attr(item, 'ContentType') ?? '', element: item })
      }
    }
    return { defaults, overrides }
  }

  contentTypesFor(partName) {
    const override = this.contentTypes.overrides.get(overridePath(partName))
    if (override !== undefined) return override.type
    const extension = posix.extname(partName).slice(1).toLowerCase()
    return this.contentTypes.defaults.get(extension)
  }

  setContentType(partName, contentType) {
    const key = overridePath(partName)
    const existing = this.contentTypes.overrides.get(key)
    if (existing !== undefined) {
      setAttr(existing.element, 'ContentType', contentType)
    } else {
      const element = el('Override', { PartName: key, ContentType: contentType })
      if (this.contentTypesRoot === undefined) fail('INVALID_XLSX', 'invalid xlsx package: [Content_Types].xml has no Types root')
      this.contentTypesRoot.children.push(element)
      this.contentTypes.overrides.set(key, { type: contentType, element })
    }
    this.markXmlDirty('[Content_Types].xml', this.contentTypesDoc)
  }

  removeContentType(partName) {
    const key = overridePath(partName)
    const existing = this.contentTypes.overrides.get(key)
    if (existing === undefined) return
    removeChild(this.contentTypesRoot, existing.element)
    this.contentTypes.overrides.delete(key)
    this.markXmlDirty('[Content_Types].xml', this.contentTypesDoc)
  }

  /* ------------------------------------------------------------------ */
  /* detection                                                           */
  /* ------------------------------------------------------------------ */

  detectMacros() {
    if (this.entries.has('xl/vbaProject.bin')) return true
    for (const type of this.contentTypes?.overrides?.values?.() ?? []) {
      if (String(type.type).includes('macroEnabled')) return true
    }
    return [...(this.contentTypes?.overrides?.values?.() ?? [])].some(entry => String(entry.type).includes('vbaProject'))
  }

  detectSignature() {
    return [...this.entries.keys()].some(name => name.startsWith('_xmlsignatures/'))
  }

  /* ------------------------------------------------------------------ */
  /* sheets                                                              */
  /* ------------------------------------------------------------------ */

  listSheets() {
    return this.sheets
  }

  findSheet(nameOrIndex) {
    if (nameOrIndex === undefined || nameOrIndex === null || nameOrIndex === '') {
      return this.sheets.find(sheet => sheet.state === 'visible' && sheet.kind === 'worksheet')
        ?? this.sheets.find(sheet => sheet.kind === 'worksheet')
    }
    if (typeof nameOrIndex === 'number') {
      const sheet = this.sheets[nameOrIndex]
      if (sheet === undefined) fail('SHEET_NOT_FOUND', `worksheet index ${nameOrIndex} does not exist; the workbook has ${this.sheets.length} sheet(s)`)
      return sheet
    }
    const text = String(nameOrIndex)
    const exact = this.sheets.find(sheet => sheet.name === text)
    if (exact !== undefined) return exact
    const folded = this.sheets.find(sheet => sheet.name.toLowerCase() === text.toLowerCase())
    if (folded !== undefined) return folded
    fail('SHEET_NOT_FOUND', `worksheet "${text}" does not exist; available sheets: ${this.sheets.map(sheet => JSON.stringify(sheet.name)).join(', ')}`)
  }

  requireWorksheet(nameOrIndex) {
    const sheet = this.findSheet(nameOrIndex)
    if (sheet.kind !== 'worksheet') {
      fail('SHEET_NOT_WORKSHEET', `sheet "${sheet.name}" is a ${sheet.kind}, not a cell worksheet`)
    }
    return sheet
  }

  getSheetDoc(sheet) {
    const cached = this.sheetDocCache.get(sheet.partName)
    if (cached !== undefined) return cached
    if (!this.entries.has(sheet.partName)) {
      fail('INVALID_XLSX', `invalid xlsx package: worksheet part "${sheet.partName}" for "${sheet.name}" is missing`)
    }
    const doc = this.parsePart(sheet.partName)
    this.sheetDocCache.set(sheet.partName, doc)
    return doc
  }

  markSheetDirty(sheet, doc) {
    this.markXmlDirty(sheet.partName, doc)
  }

  /* ------------------------------------------------------------------ */
  /* styles and shared strings                                           */
  /* ------------------------------------------------------------------ */

  getStylesPartName() {
    const relation = this.relationshipPart(this.workbookPath, rel => rel.type.endsWith('/styles'))
    return relation?.partName ?? 'xl/styles.xml'
  }

  getSharedStringsPartName() {
    const relation = this.relationshipPart(this.workbookPath, rel => rel.type.endsWith('/sharedStrings'))
    return relation?.partName ?? 'xl/sharedStrings.xml'
  }

  getStyles() {
    if (this.styles === null) this.styles = new Styles(this)
    return this.styles
  }

  getSharedStrings() {
    if (this.sharedStrings !== null) return this.sharedStrings
    const partName = this.getSharedStringsPartName()
    const entry = this.entries.get(partName)
    if (entry === undefined) {
      this.sharedStrings = []
      return this.sharedStrings
    }
    const doc = this.parsePart(partName)
    const root = firstElement(doc, 'sst')
    const strings = []
    if (root !== undefined) {
      for (const item of children(root, 'si')) {
        strings.push(getText(item, ['rPh', 'phoneticPr']))
      }
    }
    this.sharedStrings = strings
    return strings
  }

  /* ------------------------------------------------------------------ */
  /* defined names                                                       */
  /* ------------------------------------------------------------------ */

  getDefinedNames() {
    const root = child(this.workbookRoot, 'definedNames')
    if (root === undefined) return []
    return children(root, 'definedName').map(element => ({
      name: attr(element, 'name') ?? '',
      localSheetId: attr(element, 'localSheetId') === undefined ? undefined : Number(attr(element, 'localSheetId')),
      hidden: (attr(element, 'hidden') ?? '') === '1' || (attr(element, 'hidden') ?? '') === 'true',
      text: getText(element),
      element,
    }))
  }

  addOrUpdateDefinedName(name, refersTo, localSheetId) {
    const target = String(name).trim()
    if (!/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(target)) {
      fail('INVALID_NAME', `invalid defined name "${name}"; use letters, digits, underscore, backslash or dot, starting with a letter, underscore or backslash`)
    }
    let refers = String(refersTo).trim()
    if (refers.startsWith('=')) refers = refers.slice(1)
    if (refers === '') fail('INVALID_NAME', 'refersTo must not be empty')
    if (/[\u0000-\u001F]/.test(refers)) fail('INVALID_NAME', 'refersTo contains control characters')
    let root = child(this.workbookRoot, 'definedNames')
    if (root === undefined) {
      root = el('definedNames')
      insertWorkbookElement(this.workbookRoot, root)
    }
    const existing = children(root, 'definedName').find(element =>
      attr(element, 'name') === target
      && String(attr(element, 'localSheetId') ?? '') === String(localSheetId ?? ''))
    if (existing !== undefined) {
      const unchanged = attr(existing, 'name') === target && getText(existing) === refers
      if (unchanged) return 'unchanged'
      setAttr(existing, 'name', target)
      existing.children = [text(refers)]
      existing.selfClosing = false
      if (localSheetId !== undefined) setAttr(existing, 'localSheetId', String(localSheetId))
      this.markXmlDirty(this.workbookPath, this.workbookDoc)
      return 'updated'
    }
    const element = el('definedName', {
      name: target,
      ...(localSheetId === undefined ? {} : { localSheetId: String(localSheetId) }),
    }, [text(refers)])
    root.children.push(element)
    root.selfClosing = false
    this.markXmlDirty(this.workbookPath, this.workbookDoc)
    return 'created'
  }

  /* ------------------------------------------------------------------ */
  /* sheet management                                                    */
  /* ------------------------------------------------------------------ */

  validateSheetName(name, except = undefined) {
    const text = String(name ?? '')
    if (text.length === 0 || text.length > 31) fail('INVALID_SHEET_NAME', 'worksheet names must contain 1-31 characters')
    if (/[\\/?*[\]:]/u.test(text)) fail('INVALID_SHEET_NAME', 'worksheet names cannot contain \\ / ? * [ ] :')
    if (text.startsWith("'") || text.endsWith("'")) fail('INVALID_SHEET_NAME', "worksheet names cannot start or end with an apostrophe")
    const folded = text.toLowerCase()
    const excluded = except === undefined ? new Set() : new Set(Array.isArray(except) ? except : [except])
    for (const sheet of this.sheets) {
      if (excluded.has(sheet)) continue
      if (sheet.name.toLowerCase() === folded) fail('INVALID_SHEET_NAME', `a worksheet named "${text}" already exists (names are case-insensitive)`)
    }
    return text
  }

  nextWorksheetPartName() {
    let maximum = 0
    for (const name of this.entries.keys()) {
      const match = WORKSHEET_PART_RE.exec(name)
      if (match !== null) maximum = Math.max(maximum, Number(match[1]))
    }
    let candidate = maximum + 1
    while (this.entries.has(`xl/worksheets/sheet${candidate}.xml`)) candidate++
    return `xl/worksheets/sheet${candidate}.xml`
  }

  nextSheetId() {
    return this.sheets.reduce((maximum, sheet) => Math.max(maximum, sheet.sheetId), 0) + 1
  }

  nextRelationshipId(basePart) {
    const record = this.loadRels(basePart)
    let maximum = 0
    for (const id of record.map.keys()) {
      const match = /^rId(\d+)$/u.exec(id)
      if (match !== null) maximum = Math.max(maximum, Number(match[1]))
    }
    let candidate = maximum + 1
    while (record.map.has(`rId${candidate}`)) candidate++
    return `rId${candidate}`
  }

  ensureWorkbookRelationshipNamespace() {
    if (attr(this.workbookRoot, 'xmlns:r') === undefined) {
      setAttr(this.workbookRoot, 'xmlns:r', this.rNs)
      this.markXmlDirty(this.workbookPath, this.workbookDoc)
    }
  }

  /**
   * Add a worksheet at `index` (0..count).
   * @param {string} name
   * @param {number} [index]
   * @param {{initialXml?: string}} [options]
   */
  addSheet(name, index = this.sheets.length, options = {}) {
    const sheetName = this.validateSheetName(name)
    if (!Number.isInteger(index)) fail('INVALID_OPERATION', `sheet index must be an integer, got ${JSON.stringify(index)}`)
    const position = Math.max(0, Math.min(index, this.sheets.length))
    const orderBefore = this.sheets.map(item => item.partName)
    const partName = this.nextWorksheetPartName()
    const sheetId = this.nextSheetId()
    const relationId = this.nextRelationshipId(this.workbookPath)
    this.ensureWorkbookRelationshipNamespace()

    const worksheetXml = options.initialXml ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${this.mainNs}" xmlns:r="${this.rNs}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>`
    this.addRawPart(partName, Buffer.from(worksheetXml, 'utf8'))
    this.setContentType(partName, CT_WORKSHEET)
    const worksheetRelationship = this.strict ? `${NS_STRICT_R}/worksheet` : REL_WORKSHEET
    this.addRelationship(this.workbookPath, relationId, worksheetRelationship, posix.relative(posix.dirname(this.workbookPath), partName))

    const sheetElement = el('sheet', {
      name: sheetName,
      sheetId: String(sheetId),
      state: 'visible',
      'r:id': relationId,
    })
    this.markXmlDirty(this.workbookPath, this.workbookDoc)

    const record = {
      index: position, name: sheetName, sheetId, state: 'visible', relationId,
      partName, kind: 'worksheet', element: sheetElement,
    }
    this.sheets.splice(position, 0, record)
    this.reindexSheets()
    this.syncSheets()
    this.remapLocalSheetIds(orderBefore)
    this.sheetDocCache.delete(partName)
    return record
  }

  deleteSheet(sheet) {
    if (this.sheets.length <= 1) fail('LAST_SHEET', 'cannot delete the last worksheet in a workbook')
    const visible = this.sheets.filter(item => item.state === 'visible')
    if (sheet.state === 'visible' && visible.length <= 1) {
      fail('LAST_VISIBLE_SHEET', 'cannot delete the last visible worksheet; make another sheet visible first')
    }
    const index = sheet.index
    removeChild(this.sheetsElement, sheet.element)
    this.removeRelationship(this.workbookPath, sheet.relationId)
    this.deletePart(sheet.partName)
    const sheetRels = relsPathFor(sheet.partName)
    if (this.entries.has(sheetRels)) this.deletePart(sheetRels)
    this.removeContentType(sheet.partName)
    this.sheets.splice(index, 1)
    this.reindexSheets()
    this.syncSheets()
    const namesRoot = child(this.workbookRoot, 'definedNames')
    if (namesRoot !== undefined) {
      for (const element of [...children(namesRoot, 'definedName')]) {
        const local = attr(element, 'localSheetId')
        if (local === undefined) continue
        const value = Number(local)
        if (value === index) removeChild(namesRoot, element)
        else if (value > index) setAttr(element, 'localSheetId', String(value - 1))
      }
    }
    this.markXmlDirty(this.workbookPath, this.workbookDoc)
  }

  renameSheet(sheet, newName) {
    return this.renameSheetMappings([{ sheet, newName }], { action: 'rename' })
  }

  /** Atomically exchange two worksheet names and rewrite every reference once. */
  swapSheets(first, second) {
    if (first === second) {
      return { warnings: [], referenceChanges: [], referenceSummary: { references: 0, parts: [], byKind: {} } }
    }
    return this.renameSheetMappings([
      { sheet: first, newName: second.name },
      { sheet: second, newName: first.name },
    ], { action: 'swap' })
  }

  /**
   * Rename several sheets in one transaction. Names are validated together so
   * a swap is legal, then every reference is rewritten with one simultaneous
   * mapping instead of a sequence of intermediate renames.
   * @param {{sheet: any, newName: string}[]} entries
   * @param {{action?: string}} [options]
   */
  renameSheetMappings(entries, options = {}) {
    const changes = entries.map(entry => ({
      sheet: entry.sheet,
      oldName: entry.sheet.name,
      newName: String(entry.newName ?? ''),
    }))
    const changedSheets = changes.map(change => change.sheet)
    const seenSheets = new Set()
    for (const change of changes) {
      if (seenSheets.has(change.sheet)) fail('INVALID_OPERATION', `worksheet "${change.sheet.name}" was listed more than once in one rename transaction`)
      seenSheets.add(change.sheet)
    }
    const claimed = new Map()
    for (const change of changes) {
      const validated = this.validateSheetName(change.newName, changedSheets)
      const folded = validated.toLowerCase()
      if (claimed.has(folded) && claimed.get(folded) !== change.sheet) {
        fail('INVALID_SHEET_NAME', `worksheet names must stay unique after this transaction: two sheets would be named "${validated}"`)
      }
      claimed.set(folded, change.sheet)
      change.newName = validated
    }
    const effective = changes.filter(change => change.sheet.name !== change.newName)
    const empty = { warnings: [], referenceChanges: [], referenceSummary: { references: 0, parts: [], byKind: {} } }
    if (effective.length === 0) return empty
    for (const change of effective) {
      setAttr(change.sheet.element, 'name', change.newName)
      change.sheet.name = change.newName
    }
    this.markXmlDirty(this.workbookPath, this.workbookDoc)
    const stats = this.rewriteSheetNameReferences(effective.map(change => ({ oldName: change.oldName, newName: change.newName })))
    const warnings = []
    if (stats.references > 0) {
      if (effective.length === 1) {
        warnings.push(`rewrote ${stats.references} reference(s) to "${effective[0].oldName}" in ${stats.parts.length} part(s) after the rename`)
      } else if (options.action === 'swap') {
        warnings.push(`rewrote ${stats.references} reference(s) while swapping "${effective[0].oldName}" and "${effective[1].oldName}" in ${stats.parts.length} part(s)`)
      } else {
        warnings.push(`rewrote ${stats.references} reference(s) while renaming ${effective.length} sheets in ${stats.parts.length} part(s)`)
      }
      const chartParts = stats.parts.filter(part => part.startsWith('xl/charts/'))
      if (chartParts.length > 0) {
        warnings.push(`chart series were repointed at the new sheet name(s); refresh them in Excel/WPS if the charts were not already up to date`)
      }
    }
    return { warnings, referenceChanges: stats.changes, referenceSummary: stats }
  }

  /**
   * Rewrite `Old!` / `'Old Name'!` references after a rename: worksheet
   * formulas, conditional-formatting and validation formulas, internal
   * hyperlinks, defined names, chart series, pivot-cache sources and table
   * formulas. Rewriting a package part makes save() re-serialize it; every
   * part the rename does not touch keeps its original bytes.
   * @param {{oldName: string, newName: string}[]} mappings
   * @returns {{references: number, parts: string[], changes: any[], byKind: Record<string, number>}}
   */
  rewriteSheetNameReferences(mappings) {
    let references = 0
    const parts = new Set()
    const changes = []
    const byKind = {}
    const visit = (partName, doc) => {
      let count = 0
      const sheetName = this.sheets.find(sheet => sheet.partName === partName)?.name
      const inCharts = partName.startsWith('xl/charts/')
      const inTables = partName.startsWith('xl/tables/')
      const record = (kind, before, after, extra = {}) => {
        count++
        references++
        byKind[kind] = (byKind[kind] ?? 0) + 1
        changes.push({
          partName,
          kind,
          ...(sheetName === undefined ? {} : { sheet: sheetName }),
          ...extra,
          before,
          after,
        })
      }
      const rewriteElement = (element, location) => {
        const tag = localName(element.name)
        if (tag === 'f' || tag === 'formula' || tag === 'calculatedColumnFormula'
          || tag === 'totalsRowFormula' || tag === 'definedName') {
          const current = getText(element)
          const next = rewriteSheetMappings(current, mappings)
          if (next !== current) {
            element.children = [text(next)]
            element.selfClosing = false
            const kind = tag === 'definedName'
              ? 'definedName'
              : tag === 'f'
                ? (inCharts ? 'chartFormula' : 'cellFormula')
                : (inTables ? 'tableFormula' : 'formula')
            const extra = {}
            if (tag === 'definedName') {
              extra.name = attr(element, 'name') ?? ''
              const local = attr(element, 'localSheetId')
              if (local !== undefined) {
                const owner = this.sheets[Number(local)]
                if (owner !== undefined) extra.localSheet = owner.name
              }
            } else if (location.cellRef !== undefined) {
              extra.ref = location.cellRef
            }
            record(kind, current, next, extra)
          }
          return
        }
        for (const attributeName of ['formula1', 'formula2', 'location']) {
          const value = attr(element, attributeName)
          if (value === undefined) continue
          const next = rewriteSheetMappings(value, mappings)
          if (next !== value) {
            setAttr(element, attributeName, next)
            const extra = { element: tag, attribute: attributeName }
            const ownerRef = attr(element, 'ref') ?? attr(element, 'sqref') ?? location.cellRef
            if (ownerRef !== undefined) extra.ref = ownerRef
            record(tag === 'hyperlink' ? 'hyperlink' : (inCharts ? 'chartFormula' : 'formulaAttribute'), value, next, extra)
          }
        }
        if (tag === 'worksheetSource' && attr(element, 'sheet') !== undefined) {
          const current = attr(element, 'sheet')
          const hit = mappings.find(mapping => String(current).toLowerCase() === mapping.oldName.toLowerCase())
          if (hit !== undefined) {
            setAttr(element, 'sheet', hit.newName)
            const tableName = attr(element, 'name')
            record('worksheetSource', current, hit.newName, tableName === undefined ? {} : { name: tableName })
          }
        }
      }
      const walk = (node, location) => {
        if (node === undefined || !Array.isArray(node.children)) return
        for (const item of node.children) {
          if (item.type !== 'element') continue
          const childLocation = localName(item.name) === 'c' && attr(item, 'r') !== undefined
            ? { ...location, cellRef: attr(item, 'r') }
            : location
          rewriteElement(item, childLocation)
          walk(item, childLocation)
        }
      }
      walk(doc, {})
      if (count > 0) {
        this.markXmlDirty(partName, doc)
        parts.add(partName)
      }
    }
    // Reuse the cached worksheet documents so an earlier cell edit in the same
    // transaction is not discarded.
    for (const item of this.sheets) {
      if (item.kind !== 'worksheet' || !this.hasPart(item.partName)) continue
      visit(item.partName, this.getSheetDoc(item))
    }
    for (const partName of this.entries.keys()) {
      if (!/^xl\/(?:charts|pivotCache|tables)\/[^/]+\.xml$/u.test(partName)) continue
      // A part already rewritten earlier in this transaction must be revisited
      // through its pending document, not re-parsed from the original bytes.
      const pending = this.xmlDirty.get(partName)
      if (pending !== undefined) {
        visit(partName, pending)
        continue
      }
      let doc
      try {
        doc = this.parsePart(partName)
      } catch {
        continue
      }
      visit(partName, doc)
    }
    visit(this.workbookPath, this.workbookDoc)
    return { references, parts: [...parts], changes, byKind }
  }

  /** Keep sheet-local defined names pointing at the right sheet after a shift. */
  remapLocalSheetIds(orderBefore) {
    const namesRoot = child(this.workbookRoot, 'definedNames')
    if (namesRoot === undefined) return
    let changed = false
    for (const element of children(namesRoot, 'definedName')) {
      const local = attr(element, 'localSheetId')
      if (local === undefined) continue
      const partName = orderBefore[Number(local)]
      if (partName === undefined) continue
      const next = this.sheets.findIndex(item => item.partName === partName)
      if (next === -1) continue
      if (String(next) !== local) {
        setAttr(element, 'localSheetId', String(next))
        changed = true
      }
    }
    if (changed) this.markXmlDirty(this.workbookPath, this.workbookDoc)
  }

  moveSheet(sheet, targetIndex) {
    const from = sheet.index
    const to = Math.max(0, Math.min(targetIndex, this.sheets.length - 1))
    if (from === to) return false
    const orderBefore = this.sheets.map(item => item.partName)
    const [record] = this.sheets.splice(from, 1)
    this.sheets.splice(to, 0, record)
    this.reindexSheets()
    this.syncSheets()
    this.remapLocalSheetIds(orderBefore)
    this.markXmlDirty(this.workbookPath, this.workbookDoc)
    return true
  }

  /** Rebuild <sheets> from the current sheet order (drops stray whitespace). */
  syncSheets() {
    this.sheetsElement.children = this.sheets.map(sheet => sheet.element)
    this.sheetsElement.selfClosing = false
  }

  duplicateSheet(sheet, newName, index = this.sheets.length) {
    const name = this.validateSheetName(newName)
    if (sheet.kind !== 'worksheet') fail('SHEET_NOT_WORKSHEET', `cannot duplicate ${sheet.kind} "${sheet.name}"`)
    const doc = cloneNode(this.getSheetDoc(sheet))
    const root = firstElement(doc, 'worksheet')
    for (const tag of ['drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'tableParts', 'webPublishItems', 'hyperlinks']) {
      const element = child(root, tag)
      if (element !== undefined) removeChild(root, element)
    }
    // A duplicated sheet must not advertise the same VBA code name, or an
    // .xlsm copy ends up with two sheets claiming one project module.
    const sheetPr = child(root, 'sheetPr')
    if (sheetPr !== undefined && attr(sheetPr, 'codeName') !== undefined) removeAttr(sheetPr, 'codeName')
    const xml = serializeXml(doc)
    const created = this.addSheet(name, index, { initialXml: xml })
    this.sheetDocCache.set(created.partName, doc)
    return { sheet: created, warnings: ['duplicated cells, styles and formulas only; drawings, tables and external hyperlinks were not copied'] }
  }

  reindexSheets() {
    this.sheets.forEach((sheet, index) => { sheet.index = index })
  }

  /* ------------------------------------------------------------------ */
  /* recalculation                                                       */
  /* ------------------------------------------------------------------ */

  /**
   * Mark the workbook for a full calculation on open and drop the stale
   * calculation chain, which Excel rebuilds.
   * @param {boolean} [force]
   */
  ensureRecalculation(force = true) {
    if (!force) return
    let calcPr = child(this.workbookRoot, 'calcPr')
    if (calcPr === undefined) {
      calcPr = el('calcPr')
      insertWorkbookElement(this.workbookRoot, calcPr)
    }
    setAttr(calcPr, 'fullCalcOnLoad', '1')
    setAttr(calcPr, 'forceFullCalc', '1')
    if (attr(calcPr, 'calcId') === undefined) setAttr(calcPr, 'calcId', '0')
    this.markXmlDirty(this.workbookPath, this.workbookDoc)

    const calcChain = this.relationshipPart(this.workbookPath, rel => rel.type.endsWith('/calcChain'))
    if (calcChain !== undefined) {
      this.removeRelationship(this.workbookPath, calcChain.id)
      this.deletePart(calcChain.partName)
      this.removeContentType(calcChain.partName)
      const chainRels = relsPathFor(calcChain.partName)
      if (this.entries.has(chainRels)) this.deletePart(chainRels)
    }
    this.recalcRequested = true
  }

  /* ------------------------------------------------------------------ */
  /* save                                                                */
  /* ------------------------------------------------------------------ */

  serializeDirty() {
    for (const [partName, doc] of this.xmlDirty) {
      const data = Buffer.from(serializeXml(doc), 'utf8')
      const existing = this.entries.get(partName)
      if (existing === undefined) {
        this.entries.set(partName, { name: partName, data, method: 8, externalAttrs: 0 })
        this.order.push(partName)
      } else {
        existing.data = data
      }
    }
    for (const [partName, data] of this.rawDirty) {
      const existing = this.entries.get(partName)
      if (existing === undefined) {
        this.entries.set(partName, { name: partName, data, method: 8, externalAttrs: 0 })
        this.order.push(partName)
      } else {
        existing.data = data
      }
    }
    for (const [path, doc] of this.relsCache.entries()) {
      if (doc.doc !== undefined && this.relsDirty.has(doc.path) && !this.xmlDirty.has(doc.path)) {
        const existing = this.entries.get(doc.path)
        const data = Buffer.from(serializeXml(doc.doc), 'utf8')
        if (existing === undefined) {
          this.entries.set(doc.path, { name: doc.path, data, method: 8, externalAttrs: 0 })
          this.order.push(doc.path)
        } else {
          existing.data = data
        }
      }
    }
  }

  /**
   * Serialize the package.
   * @returns {{buffer: Buffer, changedParts: string[], deletedParts: string[]}}
   */
  save() {
    if (this.signed) {
      fail('SIGNED_WORKBOOK', 'refusing to edit a digitally signed workbook: saving would invalidate the signature')
    }
    this.serializeDirty()
    for (const name of this.deletedParts) {
      this.entries.delete(name)
    }
    const order = this.order.filter(name => this.entries.has(name))
    for (const name of this.entries.keys()) {
      if (!order.includes(name)) order.push(name)
    }
    const buffer = writeZip({ entries: this.entries, order, comment: this.comment })
    return {
      buffer,
      changedParts: [...new Set([...this.xmlDirty.keys(), ...this.rawDirty.keys(), ...this.relsDirty])].sort(),
      deletedParts: [...this.deletedParts].sort(),
    }
  }

  /** Cheap feature counts used before/after an edit for the preservation report. */
  featureCounts() {
    let charts = 0
    let images = 0
    let pivotTables = 0
    let tables = 0
    let comments = 0
    let drawings = 0
    for (const name of this.entries.keys()) {
      if (name.startsWith('xl/charts/chart')) charts++
      else if (name.startsWith('xl/media/')) images++
      else if (name.startsWith('xl/pivotTables/')) pivotTables++
      else if (name.startsWith('xl/tables/')) tables++
      else if (name.startsWith('xl/comments')) {
        const text = this.entries.get(name)?.data?.toString('utf8') ?? ''
        comments += (text.match(/<(?:\w+:)?comment\b/gu) ?? []).length
      } else if (name.startsWith('xl/drawings/drawing')) drawings++
    }
    return {
      sheets: this.sheets.length,
      charts,
      images,
      drawings,
      pivotTables,
      tables,
      comments,
      definedNames: this.getDefinedNames().length,
      macros: this.hasMacros,
      externalLinks: this.hasExternalLinks,
    }
  }
}

/* -------------------------------------------------------------------- */
/* helpers                                                               */
/* -------------------------------------------------------------------- */

function firstElement(doc, name) {
  const found = doc.children.find(node => node.type === 'element' && localName(node.name) === name)
  if (found !== undefined) return found
  return undefined
}

function docElement(doc, name) {
  const found = doc.children.find(node => node.type === 'element' && localName(node.name) === name)
  if (found !== undefined) return found
  return el(name)
}

/** `r:id` on a sheet, tolerating another prefix. */
function relationshipIdOf(element) {
  for (const attribute of element.attrs) {
    if (localName(attribute.name) === 'id') return attribute.value
  }
  return undefined
}

/** Insert a workbook child at the schema-correct position. */
export function insertWorkbookElement(root, element) {
  const name = localName(element.name)
  const rank = WORKBOOK_ORDER.indexOf(name)
  if (rank === -1) {
    root.children.push(element)
    root.selfClosing = false
    return
  }
  let insertAt = root.children.length
  for (let index = 0; index < root.children.length; index++) {
    const node = root.children[index]
    if (node.type !== 'element') continue
    const nodeRank = WORKBOOK_ORDER.indexOf(localName(node.name))
    if (nodeRank > rank) { insertAt = index; break }
  }
  root.children.splice(insertAt, 0, element)
  root.selfClosing = false
}

/** Insert a worksheet child at the schema-correct position. */
export function insertWorksheetElement(root, element) {
  const name = localName(element.name)
  const rank = WORKSHEET_ORDER.indexOf(name)
  if (rank === -1) {
    root.children.push(element)
    root.selfClosing = false
    return
  }
  let insertAt = root.children.length
  for (let index = 0; index < root.children.length; index++) {
    const node = root.children[index]
    if (node.type !== 'element') continue
    const nodeRank = WORKSHEET_ORDER.indexOf(localName(node.name))
    if (nodeRank > rank) { insertAt = index; break }
  }
  root.children.splice(insertAt, 0, element)
  root.selfClosing = false
}

export { ensureChild }
