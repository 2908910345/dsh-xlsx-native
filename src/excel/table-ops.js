/**
 * Native Excel ListObject (table) operations.
 *
 * `applyTableOperation(workbook, sheet, root, operation)` creates, updates,
 * resizes, renames or deletes one table on one worksheet. The helper is
 * deliberately self-contained: it mutates the table part, the worksheet's
 * `<tableParts>` (at the schema-correct position), the worksheet → table
 * relationship, and `[Content_Types].xml`.
 *
 * The caller owns saving the worksheet document. This module marks the
 * worksheet dirty through `workbook.markSheetDirty(sheet, root)` whenever it
 * changes `<tableParts>`, and marks the table part dirty through `saveTable`
 * whenever table XML changes. The returned `{ changed, action, table }`
 * outcome also lets callers such as `edit.js` mark their own transaction state.
 * A caller that does not want this module to touch `workbook.xmlDirty` can
 * still rely on `changed === true` and persist `root` itself.
 *
 * No cell value or cell style is written by any action. In particular
 * `showTotals` / `totalsFunctions` are metadata-only: the caller's range must
 * already include the totals row, and totals cells/formulas are never filled.
 */

import { posix } from 'node:path'
import { fail } from './errors.js'
import {
  attr, child, children, el, localName, removeAttr, removeChild, serializeXml, setAttr,
} from './xml.js'
import { columnToIndex, formatCellRef, formatRange, parseRange, rangesOverlap } from './refs.js'
import { scanSheetCells } from './sheet.js'
import { listTables, saveTable } from './tables.js'
import {
  insertWorksheetElement, NS_MAIN, NS_R, NS_STRICT_R, relsPathFor,
} from './workbook.js'

const CT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
const DEFAULT_TABLE_STYLE = 'TableStyleMedium9'
const TOTALS_FUNCTIONS = new Set(['sum', 'count', 'average', 'max', 'min'])
const ACTIONS = new Set(['create', 'update', 'resize', 'rename', 'delete'])
const TABLE_CHILD_ORDER = ['autoFilter', 'sortState', 'tableColumns', 'tableStyleInfo', 'extLst']

function isRecord(value) {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}

function flag(value) {
  return value ? '1' : '0'
}

function parseBooleanOption(operation, key, fallback) {
  const value = operation[key]
  if (value === undefined) return fallback
  if (typeof value === 'boolean') return value
  if (value === 1 || value === 0) return value === 1
  if (typeof value === 'string') {
    const normalized = value.trim().toLowerCase()
    if (normalized === '1' || normalized === 'true') return true
    if (normalized === '0' || normalized === 'false') return false
  }
  fail('INVALID_OPERATION', `table ${key} must be a boolean (true or false), got ${JSON.stringify(value)}`)
}

function parseStyleName(value) {
  if (typeof value !== 'string') {
    fail('INVALID_OPERATION', `table style must be a string such as "TableStyleMedium9", got ${JSON.stringify(value)}`)
  }
  const style = value.trim()
  if (style === '') fail('INVALID_OPERATION', 'table style must not be empty')
  if (value !== style) fail('INVALID_OPERATION', `table style "${value}" must not have leading or trailing whitespace`)
  if (style.length > 255) fail('INVALID_OPERATION', `table style name is ${style.length} characters; the limit is 255`)
  if (/[\u0000-\u001F\u007F]/u.test(style)) fail('INVALID_OPERATION', 'table style contains control characters')
  return style
}

function parseStyleOptions(operation) {
  return {
    style: operation.style === undefined ? undefined : parseStyleName(operation.style),
    showFirstColumn: parseBooleanOption(operation, 'showFirstColumn', undefined),
    showLastColumn: parseBooleanOption(operation, 'showLastColumn', undefined),
    showRowStripes: parseBooleanOption(operation, 'showRowStripes', undefined),
    showColumnStripes: parseBooleanOption(operation, 'showColumnStripes', undefined),
  }
}

function hasStyleChanges(options) {
  return Object.values(options).some(value => value !== undefined)
}

function requireRange(operation, sheet, action) {
  if (typeof operation.range !== 'string' || operation.range.trim() === '') {
    fail('INVALID_OPERATION', `table ${action} requires range as an A1 range string such as "A1:C4"`)
  }
  const raw = operation.range.trim()
  const bare = raw.slice(raw.lastIndexOf('!') + 1).replaceAll('$', '')
  if (/^[A-Za-z]{1,3}:[A-Za-z]{1,3}$/u.test(bare) || /^\d+:\d+$/u.test(bare)) {
    fail('INVALID_RANGE', `table range "${raw}" must use explicit cells such as A1:C4`, 'Tables cannot span whole rows or whole columns.')
  }
  let parsed
  try {
    parsed = parseRange(raw)
  } catch (error) {
    fail('INVALID_RANGE', `invalid table range "${raw}": ${error instanceof Error ? error.message : String(error)}`)
  }
  if (parsed.sheet !== undefined && parsed.sheet.toLowerCase() !== sheet.name.toLowerCase()) {
    fail('INVALID_RANGE', `table range "${raw}" refers to sheet "${parsed.sheet}", not "${sheet.name}"`, 'A table belongs to one worksheet; use a plain A1 range on the target sheet.')
  }
  return { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
}

function rangeHeight(range) {
  return range.r2 - range.r1 + 1
}

function rangeWidth(range) {
  return range.c2 - range.c1 + 1
}

function allTables(workbook) {
  const output = []
  for (const candidate of workbook.listSheets()) {
    if (candidate.kind !== 'worksheet') continue
    let tables
    try {
      tables = listTables(workbook, candidate)
    } catch {
      continue
    }
    for (const table of tables) output.push({ sheet: candidate, table })
  }
  return output
}

function autoTableName(workbook) {
  const used = new Set(allTables(workbook).map(({ table }) => table.displayName.toLowerCase()))
  let index = 1
  while (used.has(`table${index}`)) index++
  return `Table${index}`
}

function validateTableName(workbook, rawName, excludePartName) {
  if (typeof rawName !== 'string' || rawName === '') {
    fail('INVALID_TABLE_NAME', `table name must be a non-empty string, got ${JSON.stringify(rawName)}`)
  }
  if (rawName !== rawName.trim()) {
    fail('INVALID_TABLE_NAME', `table name ${JSON.stringify(rawName)} must not start or end with whitespace`)
  }
  if (rawName.length > 255) {
    fail('INVALID_TABLE_NAME', `table name is ${rawName.length} characters; Excel allows at most 255`)
  }
  if (!/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/u.test(rawName)) {
    fail(
      'INVALID_TABLE_NAME',
      `invalid table name "${rawName}": start with a letter, underscore or backslash and use only letters, digits, underscore, period or backslash (no spaces)`,
      'Use a name such as "SalesTable" or "_Sales_2024".',
    )
  }
  if (/^[A-Za-z]{1,3}\d+$/u.test(rawName) || /^[Rr]\d*[Cc]\d*$/u.test(rawName) || /^[RrCc]$/u.test(rawName)) {
    fail('INVALID_TABLE_NAME', `invalid table name "${rawName}": a table name cannot look like a cell reference (such as A1 or R1C1) or be R/C`)
  }
  for (const { sheet, table } of allTables(workbook)) {
    if (excludePartName !== undefined && table.partName === excludePartName) continue
    const existing = attr(table.root, 'displayName') ?? attr(table.root, 'name') ?? table.displayName
    if (existing.toLowerCase() === rawName.toLowerCase()) {
      fail(
        'TABLE_NAME_CONFLICT',
        `a table named "${existing}" already exists on "${sheet.name}"; table names are unique case-insensitively across the workbook`,
        'Choose another table name, or rename/delete the existing table first.',
      )
    }
  }
  return rawName
}

function nextTableId(workbook) {
  const used = new Set()
  for (const { table } of allTables(workbook)) {
    const id = Number(attr(table.root, 'id'))
    if (Number.isInteger(id) && id > 0) used.add(id)
  }
  let id = 1
  while (used.has(id)) id++
  return id
}

function nextTablePartName(workbook) {
  let index = 1
  for (;;) {
    const partName = `xl/tables/table${index}.xml`
    if (!workbook.hasPart(partName) && !(workbook.deletedParts instanceof Set && workbook.deletedParts.has(partName))) {
      return partName
    }
    index++
  }
}

function resolveTable(workbook, sheet, operation, action) {
  const selector = operation.table
  const tables = listTables(workbook, sheet)
  if (selector === undefined || selector === null) {
    if (tables.length === 1) return tables[0]
    if (tables.length === 0) fail('TABLE_NOT_FOUND', `no tables exist on "${sheet.name}"`)
    fail(
      'INVALID_OPERATION',
      `table ${action} needs table (the existing table name); "${sheet.name}" has: ${tables.map(table => table.displayName).join(', ')}`,
    )
  }
  if (selector === true) {
    if (tables.length > 0) return tables[0]
    fail('TABLE_NOT_FOUND', `no tables exist on "${sheet.name}"`)
  }
  if (typeof selector !== 'string') fail('INVALID_OPERATION', 'table must be an existing table name (string) or true')
  const found = tables.find(table => table.displayName.toLowerCase() === selector.toLowerCase())
  if (found === undefined) {
    fail(
      'TABLE_NOT_FOUND',
      `no table named "${selector}" on "${sheet.name}"; available: ${tables.map(table => table.displayName).join(', ') || '(none)'}`,
    )
  }
  return found
}

function readHeaderNames(workbook, root, sheet, range) {
  const scan = scanSheetCells(
    serializeXml(root),
    { r1: range.r1, c1: range.c1, r2: range.r1, c2: range.c2 },
    workbook.getSharedStrings(),
  )
  const names = []
  const seen = new Map()
  for (let column = range.c1; column <= range.c2; column++) {
    const reference = formatCellRef(range.r1, column)
    const cell = scan.cells.get(reference)
    if (cell?.error) {
      fail('INVALID_TABLE_HEADER', `table header cell ${reference} contains an error value; make row ${range.r1} plain text headers`)
    }
    const raw = cell?.value
    if (raw === null || raw === undefined || String(raw).trim() === '') {
      fail(
        'INVALID_TABLE_HEADER',
        `table header cell ${reference} is empty; table headers must be non-empty text in row ${range.r1}`,
        'Fill the header row before creating or resizing the table.',
      )
    }
    const name = String(raw).trim()
    if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(name)) {
      fail('INVALID_TABLE_HEADER', `table header cell ${reference} contains control characters`)
    }
    if (name.length > 255) {
      fail('INVALID_TABLE_HEADER', `table header in ${reference} is ${name.length} characters; the limit is 255`)
    }
    const key = name.toLowerCase()
    if (seen.has(key)) {
      fail(
        'INVALID_TABLE_HEADER',
        `duplicate table header "${name}" at ${seen.get(key)} and ${reference}; headers must be unique case-insensitively`,
        'Rename one of the duplicate header cells before creating or resizing the table.',
      )
    }
    seen.set(key, reference)
    names.push(name)
  }
  return names
}

/**
 * Resolve `totalsFunctions` keys (header names first, then absolute worksheet
 * column letters) to 0-based column indexes. Pure validation: no DOM change.
 */
function resolveTotalsFunctions(value, columnNames, range) {
  if (!isRecord(value)) {
    fail('INVALID_OPERATION', 'table totalsFunctions must be an object mapping header names or column letters to sum, count, average, max or min')
  }
  const byName = new Map()
  columnNames.forEach((name, index) => byName.set(name.toLowerCase(), index))
  const assigned = new Map()
  const entries = []
  for (const [rawKey, rawFunction] of Object.entries(value)) {
    const key = String(rawKey).trim()
    if (key === '') fail('INVALID_OPERATION', 'table totalsFunctions keys must be header names or column letters')
    let index
    const named = byName.get(key.toLowerCase())
    if (named !== undefined) {
      index = named
    } else if (/^[A-Za-z]{1,3}$/u.test(key)) {
      const offset = columnToIndex(key) - range.c1
      if (offset >= 0 && offset < columnNames.length) index = offset
    }
    if (index === undefined) {
      fail(
        'INVALID_OPERATION',
        `totalsFunctions key "${rawKey}" is not a header (${columnNames.join(', ')}) or a worksheet column letter inside ${formatRange(range.r1, range.c1, range.r2, range.c2)}`,
        'Use a column header name or an absolute column letter covered by the table range.',
      )
    }
    if (assigned.has(index)) {
      fail('INVALID_OPERATION', `totalsFunctions sets column "${columnNames[index]}" more than once (keys "${assigned.get(index)}" and "${rawKey}")`)
    }
    let fn
    if (typeof rawFunction === 'string') fn = rawFunction.trim().toLowerCase()
    if (fn === undefined || !TOTALS_FUNCTIONS.has(fn)) {
      fail(
        'INVALID_OPERATION',
        `totalsFunctions["${rawKey}"] must be one of sum, count, average, max or min, got ${JSON.stringify(rawFunction)}`,
      )
    }
    assigned.set(index, String(rawKey))
    entries.push({ index, fn })
  }
  return entries
}

function validateTotalsHeight(range, headerRows, totalsRows) {
  if (totalsRows <= 0) return
  const height = rangeHeight(range)
  const minimum = headerRows + totalsRows
  if (height < minimum) {
    fail(
      'INVALID_TABLE_RANGE',
      `table range ${formatRange(range.r1, range.c1, range.r2, range.c2)} has ${height} row(s), but totals need the range to already include ${headerRows} header row(s) plus ${totalsRows} totals row(s) (at least ${minimum} rows)`,
      'Extend the range to include the totals row before enabling showTotals; tables are never resized and totals cells are never filled automatically.',
    )
  }
}

function tableChildRank(element) {
  return TABLE_CHILD_ORDER.indexOf(localName(element.name))
}

function insertTableChild(root, element) {
  const rank = tableChildRank(element)
  if (rank === -1) {
    root.children.push(element)
    root.selfClosing = false
    return
  }
  let insertAt = root.children.length
  for (let index = 0; index < root.children.length; index++) {
    const node = root.children[index]
    if (node.type !== 'element') continue
    const nodeRank = tableChildRank(node)
    if (nodeRank > rank) {
      insertAt = index
      break
    }
  }
  root.children.splice(insertAt, 0, element)
  root.selfClosing = false
}

function applyStyleUpdate(root, options) {
  if (!hasStyleChanges(options)) return
  let info = child(root, 'tableStyleInfo')
  if (info === undefined) {
    info = el('tableStyleInfo', {
      name: options.style ?? DEFAULT_TABLE_STYLE,
      showFirstColumn: flag(options.showFirstColumn ?? false),
      showLastColumn: flag(options.showLastColumn ?? false),
      showRowStripes: flag(options.showRowStripes ?? true),
      showColumnStripes: flag(options.showColumnStripes ?? false),
    })
    insertTableChild(root, info)
    return
  }
  if (options.style !== undefined) setAttr(info, 'name', options.style)
  if (options.showFirstColumn !== undefined) setAttr(info, 'showFirstColumn', flag(options.showFirstColumn))
  if (options.showLastColumn !== undefined) setAttr(info, 'showLastColumn', flag(options.showLastColumn))
  if (options.showRowStripes !== undefined) setAttr(info, 'showRowStripes', flag(options.showRowStripes))
  if (options.showColumnStripes !== undefined) setAttr(info, 'showColumnStripes', flag(options.showColumnStripes))
}

function effectiveHeaderRows(root) {
  const raw = attr(root, 'headerRowCount')
  if (raw === undefined) return 1
  const value = Number(raw)
  return Number.isFinite(value) && value >= 0 ? Math.floor(value) : 1
}

function effectiveTotalsRows(root) {
  const raw = attr(root, 'totalsRowCount')
  if (raw === undefined) return 0
  const value = Number(raw)
  return Number.isFinite(value) && value > 0 ? Math.floor(value) : 0
}

function setHeaderRowCount(root, rowCount) {
  setAttr(root, 'headerRowCount', String(rowCount))
}

function setTotalsAttrs(root, showTotals, totalsRows = 1) {
  if (showTotals) {
    setAttr(root, 'totalsRowCount', String(totalsRows))
    if (attr(root, 'totalsRowShown') !== undefined) removeAttr(root, 'totalsRowShown')
  } else {
    if (attr(root, 'totalsRowCount') !== undefined) removeAttr(root, 'totalsRowCount')
    setAttr(root, 'totalsRowShown', '0')
  }
}

function syncAutoFilter(root, range, totalsRows) {
  const lastFilterRow = range.r2 - (totalsRows > 0 ? totalsRows : 0)
  const existing = child(root, 'autoFilter')
  if (lastFilterRow < range.r1) {
    if (existing !== undefined) removeChild(root, existing)
    return
  }
  const reference = formatRange(range.r1, range.c1, lastFilterRow, range.c2)
  if (existing !== undefined) {
    setAttr(existing, 'ref', reference)
    return
  }
  insertTableChild(root, el('autoFilter', { ref: reference }))
}

function planResizedColumns(oldColumns, headerNames, width) {
  const usedOldIds = new Set()
  const old = oldColumns.map((column, index) => {
    let id = Number(attr(column.element, 'id'))
    if (!Number.isInteger(id) || id < 1 || usedOldIds.has(id)) id = undefined
    else usedOldIds.add(id)
    return { element: column.element, name: column.name || `Column${index + 1}`, id }
  })
  const assignment = new Array(width).fill(-1)
  const usedOld = new Set()
  if (headerNames !== null) {
    for (let i = 0; i < width; i++) {
      const target = headerNames[i].toLowerCase()
      for (let j = 0; j < old.length; j++) {
        if (usedOld.has(j)) continue
        if (old[j].name.toLowerCase() === target) {
          assignment[i] = j
          usedOld.add(j)
          break
        }
      }
    }
  }
  for (let i = 0; i < width; i++) {
    if (assignment[i] !== -1) continue
    if (i < old.length && !usedOld.has(i)) {
      assignment[i] = i
      usedOld.add(i)
      continue
    }
    for (let j = 0; j < old.length; j++) {
      if (!usedOld.has(j)) {
        assignment[i] = j
        usedOld.add(j)
        break
      }
    }
  }
  const usedIds = new Set()
  for (const index of assignment) {
    if (index !== -1 && old[index].id !== undefined) usedIds.add(old[index].id)
  }
  const usedNames = new Set()
  const planned = []
  for (let i = 0; i < width; i++) {
    const index = assignment[i]
    let id
    let name
    if (index !== -1) {
      const base = old[index]
      id = base.id
      if (id === undefined) {
        id = 1
        while (usedIds.has(id)) id++
        usedIds.add(id)
      }
      if (headerNames !== null) {
        name = headerNames[i]
        usedNames.add(name.toLowerCase())
      } else {
        let candidate = base.name
        if (usedNames.has(candidate.toLowerCase())) {
          const original = candidate
          let suffix = 2
          while (usedNames.has(`${original}_${suffix}`.toLowerCase())) suffix++
          candidate = `${original}_${suffix}`
        }
        name = candidate
        usedNames.add(name.toLowerCase())
      }
      planned.push({ element: base.element, name, id, reuse: true })
    } else {
      id = 1
      while (usedIds.has(id)) id++
      usedIds.add(id)
      if (headerNames !== null) {
        name = headerNames[i]
        usedNames.add(name.toLowerCase())
      } else {
        const base = `Column${i + 1}`
        let candidate = base
        let suffix = 2
        while (usedNames.has(candidate.toLowerCase())) {
          candidate = `${base}_${suffix}`
          suffix++
        }
        name = candidate
        usedNames.add(name.toLowerCase())
      }
      planned.push({ element: el('tableColumn', { id: String(id), name }), name, id, reuse: false })
    }
  }
  return planned
}

function applyTotalsFunctions(columns, entries) {
  for (const entry of entries) {
    const column = columns[entry.index]
    if (column !== undefined) setAttr(column.element, 'totalsRowFunction', entry.fn)
  }
}

function buildTableDoc(workbook, params) {
  const attributes = {
    xmlns: workbook.mainNs ?? NS_MAIN,
    id: String(params.id),
    name: params.name,
    displayName: params.name,
    ref: formatRange(params.range.r1, params.range.c1, params.range.r2, params.range.c2),
    headerRowCount: String(params.headerRows),
  }
  if (params.totalsRows > 0) attributes.totalsRowCount = String(params.totalsRows)
  else attributes.totalsRowShown = '0'
  const root = el('table', attributes)
  const filterRow = params.range.r2 - (params.totalsRows > 0 ? params.totalsRows : 0)
  if (filterRow >= params.range.r1) {
    root.children.push(el('autoFilter', { ref: formatRange(params.range.r1, params.range.c1, filterRow, params.range.c2) }))
  }
  const totalsByIndex = new Map((params.totalsEntries ?? []).map(entry => [entry.index, entry.fn]))
  const columnsElement = el('tableColumns', { count: String(params.columnNames.length) })
  params.columnNames.forEach((name, index) => {
    const column = el('tableColumn', {
      id: String(index + 1),
      name,
      ...(totalsByIndex.has(index) ? { totalsRowFunction: totalsByIndex.get(index) } : {}),
    })
    columnsElement.children.push(column)
  })
  columnsElement.selfClosing = false
  root.children.push(columnsElement)
  root.children.push(el('tableStyleInfo', {
    name: params.style,
    showFirstColumn: flag(params.showFirstColumn),
    showLastColumn: flag(params.showLastColumn),
    showRowStripes: flag(params.showRowStripes),
    showColumnStripes: flag(params.showColumnStripes),
  }))
  root.selfClosing = false
  return {
    type: 'doc',
    children: [
      { type: 'pi', value: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' },
      root,
    ],
  }
}

function tableRelationshipType(workbook) {
  return `${workbook.rNs ?? NS_R}/table`
}

function relationshipPrefix(root, workbook) {
  const namespaces = new Set([NS_R, NS_STRICT_R, workbook.rNs].filter(Boolean))
  for (const attribute of root.attrs) {
    if (!attribute.name.startsWith('xmlns:')) continue
    if (namespaces.has(attribute.value)) return attribute.name.slice(6)
  }
  return 'r'
}

function ensureRelationshipNamespace(root, workbook) {
  const prefix = relationshipPrefix(root, workbook)
  const name = `xmlns:${prefix}`
  if (attr(root, name) === undefined) setAttr(root, name, workbook.rNs ?? NS_R)
  return prefix
}

function appendTablePart(root, workbook, relationshipId) {
  const prefix = ensureRelationshipNamespace(root, workbook)
  let tableParts = child(root, 'tableParts')
  if (tableParts === undefined) {
    tableParts = el('tableParts', { count: '0' })
    insertWorksheetElement(root, tableParts)
  }
  tableParts.children.push(el('tablePart', { [`${prefix}:id`]: relationshipId }))
  tableParts.selfClosing = false
  setAttr(tableParts, 'count', String(children(tableParts, 'tablePart').length))
}

function relationshipIdOf(element) {
  for (const attribute of element.attrs) {
    if (localName(attribute.name) === 'id') return attribute.value
  }
  return undefined
}

function removeTablePartEntry(root, relationshipId) {
  const tableParts = child(root, 'tableParts')
  if (tableParts === undefined) return false
  let removed = false
  for (const part of [...children(tableParts, 'tablePart')]) {
    if (relationshipIdOf(part) !== relationshipId) continue
    removeChild(tableParts, part)
    removed = true
  }
  if (!removed) return false
  const remaining = children(tableParts, 'tablePart').length
  if (remaining === 0) removeChild(root, tableParts)
  else setAttr(tableParts, 'count', String(remaining))
  return true
}

function describeTable(table) {
  const root = table.root
  const styleInfo = child(root, 'tableStyleInfo')
  const columns = children(child(root, 'tableColumns'), 'tableColumn').map(column => ({
    id: Number(attr(column, 'id')),
    name: attr(column, 'name') ?? '',
    ...(attr(column, 'totalsRowFunction') !== undefined
      ? { totalsRowFunction: attr(column, 'totalsRowFunction') }
      : {}),
  }))
  const headerRows = effectiveHeaderRows(root)
  const totalsRows = effectiveTotalsRows(root)
  const filter = child(root, 'autoFilter')
  const styleFlag = name => styleInfo === undefined
    ? null
    : (attr(styleInfo, name) === '1' || attr(styleInfo, name) === 'true')
  return {
    name: attr(root, 'displayName') ?? attr(root, 'name') ?? table.displayName,
    xmlName: attr(root, 'name') ?? '',
    displayName: attr(root, 'displayName') ?? '',
    id: Number(attr(root, 'id')),
    partName: table.partName,
    range: attr(root, 'ref') ?? '',
    columns: columns.map(column => column.name),
    columnDetails: columns,
    style: styleInfo === undefined ? null : (attr(styleInfo, 'name') ?? null),
    showFirstColumn: styleFlag('showFirstColumn'),
    showLastColumn: styleFlag('showLastColumn'),
    showRowStripes: styleFlag('showRowStripes'),
    showColumnStripes: styleFlag('showColumnStripes'),
    headerRowCount: headerRows,
    totalsRowCount: totalsRows,
    showHeader: headerRows > 0,
    showTotals: totalsRows > 0,
    autoFilter: filter === undefined ? null : (attr(filter, 'ref') ?? null),
    totalsFunctions: Object.fromEntries(
      columns
        .filter(column => column.totalsRowFunction !== undefined)
        .map(column => [column.name, column.totalsRowFunction]),
    ),
  }
}

function applyCreate(workbook, sheet, root, operation) {
  const range = requireRange(operation, sheet, 'create')
  const showHeader = parseBooleanOption(operation, 'showHeader', true)
  const showTotals = parseBooleanOption(operation, 'showTotals', false)
  const styleOptions = parseStyleOptions(operation)
  const style = {
    style: styleOptions.style ?? DEFAULT_TABLE_STYLE,
    showFirstColumn: styleOptions.showFirstColumn ?? false,
    showLastColumn: styleOptions.showLastColumn ?? false,
    showRowStripes: styleOptions.showRowStripes ?? true,
    showColumnStripes: styleOptions.showColumnStripes ?? false,
  }
  if (operation.table !== undefined && operation.table !== null
    && operation.name !== undefined && operation.name !== null
    && operation.table !== operation.name) {
    fail('INVALID_OPERATION', 'table create received different values for table and name; pass one new table name (table, or name as an alias)')
  }
  const requestedName = operation.table ?? operation.name
  const name = requestedName === undefined || requestedName === null
    ? autoTableName(workbook)
    : validateTableName(workbook, requestedName, undefined)

  const sheetTables = listTables(workbook, sheet)
  for (const existing of sheetTables) {
    if (rangesOverlap(existing.range, range)) {
      fail(
        'TABLE_RANGE_OVERLAP',
        `table range ${formatRange(range.r1, range.c1, range.r2, range.c2)} overlaps existing table "${existing.displayName}" (${formatRange(existing.range.r1, existing.range.c1, existing.range.r2, existing.range.c2)}) on "${sheet.name}"`,
        'A worksheet table cannot overlap another table; choose a disjoint range or resize the existing table.',
      )
    }
  }
  const headerRows = showHeader ? 1 : 0
  const totalsRows = showTotals ? 1 : 0
  validateTotalsHeight(range, headerRows, totalsRows)
  const width = rangeWidth(range)
  const columnNames = showHeader
    ? readHeaderNames(workbook, root, sheet, range)
    : Array.from({ length: width }, (_, index) => `Column${index + 1}`)
  let totalsEntries = []
  if (operation.totalsFunctions !== undefined) {
    if (!showTotals) {
      fail(
        'INVALID_OPERATION',
        'table totalsFunctions requires totals enabled (showTotals: true); the range must already include a totals row',
        'Pass showTotals: true and include the totals row in range.',
      )
    }
    totalsEntries = resolveTotalsFunctions(operation.totalsFunctions, columnNames, range)
  }

  const id = nextTableId(workbook)
  const partName = nextTablePartName(workbook)
  const doc = buildTableDoc(workbook, {
    id,
    name,
    range,
    columnNames,
    headerRows,
    totalsRows,
    totalsEntries,
    ...style,
  })
  const tableRoot = doc.children.find(node => node.type === 'element')
  const relationshipId = workbook.nextRelationshipId(sheet.partName)
  const target = posix.relative(posix.dirname(sheet.partName), partName)
  workbook.addXmlPart(partName, doc)
  workbook.setContentType(partName, CT_TABLE)
  workbook.addRelationship(sheet.partName, relationshipId, tableRelationshipType(workbook), target)
  appendTablePart(root, workbook, relationshipId)
  workbook.markSheetDirty(sheet, root)
  const table = {
    partName,
    relation: { id: relationshipId, type: tableRelationshipType(workbook), target, external: false, partName },
    doc,
    root: tableRoot,
    displayName: name,
    range,
    columns: children(child(tableRoot, 'tableColumns'), 'tableColumn').map((element, index) => ({
      element,
      name: attr(element, 'name') ?? `Column${index + 1}`,
      id: Number(attr(element, 'id') ?? index + 1),
    })),
  }
  return { changed: true, action: 'create', sheet: sheet.name, table: describeTable(table) }
}

function applyUpdate(workbook, sheet, root, operation) {
  const table = resolveTable(workbook, sheet, operation, 'update')
  const hasRange = operation.range !== undefined && operation.range !== null
  const range = hasRange ? requireRange(operation, sheet, 'update') : { ...table.range }
  if (hasRange) {
    if (rangeHeight(range) !== rangeHeight(table.range) || rangeWidth(range) !== rangeWidth(table.range)) {
      fail(
        'INVALID_OPERATION',
        `table update cannot change the range size (was ${formatRange(table.range.r1, table.range.c1, table.range.r2, table.range.c2)}, got ${formatRange(range.r1, range.c1, range.r2, range.c2)}); use action "resize"`,
      )
    }
    for (const existing of listTables(workbook, sheet)) {
      if (existing.partName === table.partName) continue
      if (!rangesOverlap(existing.range, range)) continue
      fail(
        'TABLE_RANGE_OVERLAP',
        `table range ${formatRange(range.r1, range.c1, range.r2, range.c2)} overlaps existing table "${existing.displayName}" (${formatRange(existing.range.r1, existing.range.c1, existing.range.r2, existing.range.c2)}) on "${sheet.name}"`,
      )
    }
  }
  const showHeaderOption = parseBooleanOption(operation, 'showHeader', undefined)
  const showTotalsOption = parseBooleanOption(operation, 'showTotals', undefined)
  const styleOptions = parseStyleOptions(operation)
  const existingHeaderRows = effectiveHeaderRows(table.root)
  const nextHeaderRows = showHeaderOption === undefined ? existingHeaderRows : (showHeaderOption ? 1 : 0)
  const existingTotalsRows = effectiveTotalsRows(table.root)
  const nextTotalsRows = showTotalsOption === undefined ? existingTotalsRows : (showTotalsOption ? 1 : 0)
  validateTotalsHeight(range, nextHeaderRows, nextTotalsRows)
  if (showHeaderOption === true && existingHeaderRows === 0) readHeaderNames(workbook, root, sheet, range)
  const columnNames = table.columns.map(column => column.name)
  let totalsEntries = []
  if (operation.totalsFunctions !== undefined) {
    if (nextTotalsRows === 0) {
      fail(
        'INVALID_OPERATION',
        'table totalsFunctions requires totals enabled (showTotals: true); the range must already include a totals row',
      )
    }
    totalsEntries = resolveTotalsFunctions(operation.totalsFunctions, columnNames, range)
  }
  const newName = operation.name === undefined || operation.name === null
    ? undefined
    : validateTableName(workbook, operation.name, table.partName)

  const beforeXml = serializeXml(table.root)
  if (nextHeaderRows !== existingHeaderRows) setHeaderRowCount(table.root, nextHeaderRows)
  if (showTotalsOption !== undefined) setTotalsAttrs(table.root, showTotalsOption, 1)
  if (totalsEntries.length > 0) {
    const columns = table.columns.map(column => ({ element: column.element }))
    applyTotalsFunctions(columns, totalsEntries)
  }
  const reference = formatRange(range.r1, range.c1, range.r2, range.c2)
  if (attr(table.root, 'ref') !== reference) setAttr(table.root, 'ref', reference)
  syncAutoFilter(table.root, range, nextTotalsRows)
  applyStyleUpdate(table.root, styleOptions)
  if (newName !== undefined) {
    setAttr(table.root, 'name', newName)
    setAttr(table.root, 'displayName', newName)
  }
  const changed = serializeXml(table.root) !== beforeXml
  if (changed) saveTable(workbook, table)
  return { changed, action: 'update', sheet: sheet.name, table: describeTable(table) }
}

function applyResize(workbook, sheet, root, operation) {
  const table = resolveTable(workbook, sheet, operation, 'resize')
  if (operation.range === undefined || operation.range === null) {
    fail('INVALID_OPERATION', 'table resize requires range as an A1 range string such as "A1:C6"')
  }
  const range = requireRange(operation, sheet, 'resize')
  for (const existing of listTables(workbook, sheet)) {
    if (existing.partName === table.partName) continue
    if (!rangesOverlap(existing.range, range)) continue
    fail(
      'TABLE_RANGE_OVERLAP',
      `table range ${formatRange(range.r1, range.c1, range.r2, range.c2)} overlaps existing table "${existing.displayName}" (${formatRange(existing.range.r1, existing.range.c1, existing.range.r2, existing.range.c2)}) on "${sheet.name}"`,
    )
  }
  const showHeaderOption = parseBooleanOption(operation, 'showHeader', undefined)
  const showTotalsOption = parseBooleanOption(operation, 'showTotals', undefined)
  const styleOptions = parseStyleOptions(operation)
  const existingHeaderRows = effectiveHeaderRows(table.root)
  const nextHeaderRows = showHeaderOption === undefined ? existingHeaderRows : (showHeaderOption ? 1 : 0)
  const existingTotalsRows = effectiveTotalsRows(table.root)
  const nextTotalsRows = showTotalsOption === undefined ? existingTotalsRows : (showTotalsOption ? 1 : 0)
  validateTotalsHeight(range, nextHeaderRows, nextTotalsRows)
  const headerNames = nextHeaderRows > 0 ? readHeaderNames(workbook, root, sheet, range) : null
  const width = rangeWidth(range)
  const planned = planResizedColumns(table.columns, headerNames, width)
  const columnNames = planned.map(column => column.name)
  let totalsEntries = []
  if (operation.totalsFunctions !== undefined) {
    if (nextTotalsRows === 0) {
      fail(
        'INVALID_OPERATION',
        'table totalsFunctions requires totals enabled (showTotals: true); the range must already include a totals row',
      )
    }
    totalsEntries = resolveTotalsFunctions(operation.totalsFunctions, columnNames, range)
  }
  const newName = operation.name === undefined || operation.name === null
    ? undefined
    : validateTableName(workbook, operation.name, table.partName)

  const beforeXml = serializeXml(table.root)
  if (nextHeaderRows !== existingHeaderRows) setHeaderRowCount(table.root, nextHeaderRows)
  if (showTotalsOption !== undefined) setTotalsAttrs(table.root, showTotalsOption, 1)
  let columnsElement = child(table.root, 'tableColumns')
  if (columnsElement === undefined) {
    columnsElement = el('tableColumns', { count: '0' })
    insertTableChild(table.root, columnsElement)
  }
  for (const column of planned) {
    if (!column.reuse) continue
    setAttr(column.element, 'id', String(column.id))
    setAttr(column.element, 'name', column.name)
  }
  columnsElement.children = planned.map(column => column.element)
  columnsElement.selfClosing = false
  setAttr(columnsElement, 'count', String(planned.length))
  applyTotalsFunctions(planned, totalsEntries)
  const reference = formatRange(range.r1, range.c1, range.r2, range.c2)
  if (attr(table.root, 'ref') !== reference) setAttr(table.root, 'ref', reference)
  syncAutoFilter(table.root, range, nextTotalsRows)
  applyStyleUpdate(table.root, styleOptions)
  if (newName !== undefined) {
    setAttr(table.root, 'name', newName)
    setAttr(table.root, 'displayName', newName)
  }
  const changed = serializeXml(table.root) !== beforeXml
  if (changed) saveTable(workbook, table)
  return { changed, action: 'resize', sheet: sheet.name, table: describeTable(table) }
}

function applyRename(workbook, sheet, operation) {
  const table = resolveTable(workbook, sheet, operation, 'rename')
  if (operation.name === undefined || operation.name === null) {
    fail('INVALID_OPERATION', 'table rename requires name (the new table name)')
  }
  const newName = validateTableName(workbook, operation.name, table.partName)
  const beforeXml = serializeXml(table.root)
  setAttr(table.root, 'name', newName)
  setAttr(table.root, 'displayName', newName)
  const changed = serializeXml(table.root) !== beforeXml
  if (changed) saveTable(workbook, table)
  return { changed, action: 'rename', sheet: sheet.name, table: describeTable(table) }
}

function applyDelete(workbook, sheet, root, operation) {
  const table = resolveTable(workbook, sheet, operation, 'delete')
  const before = describeTable(table)
  const relation = table.relation
  const partName = table.partName
  const rootChanged = removeTablePartEntry(root, relation.id)
  workbook.removeRelationship(sheet.partName, relation.id)
  workbook.deletePart(partName)
  workbook.removeContentType(partName)
  const relsPart = relsPathFor(partName)
  if (workbook.hasPart(relsPart)) workbook.deletePart(relsPart)
  if (rootChanged) workbook.markSheetDirty(sheet, root)
  return {
    changed: true,
    action: 'delete',
    sheet: sheet.name,
    table: before,
    removed: { partName, relationshipId: relation.id },
  }
}

/**
 * Apply one native table operation.
 *
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet worksheet record from `workbook.findSheet`
 * @param {any} root worksheet `<worksheet>` root element
 * @param {any} operation
 * @returns {{changed: boolean, action: string, sheet: string, table: any, removed?: {partName: string, relationshipId: string}}}
 */
export function applyTableOperation(workbook, sheet, root, operation) {
  if (!isRecord(operation)) fail('INVALID_OPERATION', 'table operation must be an object')
  if (workbook === undefined || workbook === null) fail('INVALID_OPERATION', 'table operation needs an open workbook')
  if (sheet === undefined || sheet === null || typeof sheet !== 'object') fail('INVALID_OPERATION', 'table operation needs a worksheet')
  if (root === undefined || root === null || root.type !== 'element') fail('INVALID_OPERATION', 'table operation needs the worksheet root element')
  const action = operation.action === undefined ? 'create' : operation.action
  if (!ACTIONS.has(action)) {
    fail('INVALID_OPERATION', `table action must be create, update, resize, rename or delete, got ${JSON.stringify(action)}`)
  }
  switch (action) {
    case 'create': return applyCreate(workbook, sheet, root, operation)
    case 'update': return applyUpdate(workbook, sheet, root, operation)
    case 'resize': return applyResize(workbook, sheet, root, operation)
    case 'rename': return applyRename(workbook, sheet, operation)
    case 'delete': return applyDelete(workbook, sheet, root, operation)
    default: fail('INVALID_OPERATION', `unknown table action ${JSON.stringify(action)}`)
  }
}
