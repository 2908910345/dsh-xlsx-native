/**
 * ListObject (Excel table) helpers shared by append, sort/dedupe and the
 * structural edit path.
 */

import { fail } from './errors.js'
import { attr, child, children, localName, setAttr } from './xml.js'
import { formatRange, parseRange } from './refs.js'

/**
 * @typedef {{
 *   partName: string, relation: any, doc: any, root: any,
 *   displayName: string, range: {r1:number,c1:number,r2:number,c2:number},
 *   columns: {element: any, name: string, id: number}[]
 * }} TableRef
 */

/**
 * Load every table attached to one worksheet.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 * @returns {TableRef[]}
 */
export function listTables(workbook, sheet) {
  const rels = workbook.loadRels(sheet.partName)
  const output = []
  for (const relation of rels.map.values()) {
    if (relation.external || !relation.type.endsWith('/table')) continue
    if (!workbook.hasPart(relation.partName)) continue
    let doc
    try {
      doc = workbook.xmlDirty.get(relation.partName) ?? workbook.parsePart(relation.partName)
    } catch {
      continue
    }
    const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'table')
    if (root === undefined) continue
    const reference = attr(root, 'ref')
    if (reference === undefined) continue
    let range
    try {
      range = parseRange(reference)
    } catch {
      continue
    }
    const columns = children(child(root, 'tableColumns') ?? { children: [] }, 'tableColumn').map((element, index) => ({
      element,
      name: attr(element, 'name') ?? `Column${index + 1}`,
      id: Number(attr(element, 'id') ?? index + 1),
    }))
    output.push({
      partName: relation.partName,
      relation,
      doc,
      root,
      displayName: attr(root, 'displayName') ?? attr(root, 'name') ?? '',
      range,
      columns,
    })
  }
  return output
}

/**
 * Find one table by display name (case-insensitive) or the first table.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 * @param {string|boolean|undefined} selector
 * @returns {TableRef|undefined}
 */
export function findTable(workbook, sheet, selector) {
  const tables = listTables(workbook, sheet)
  if (selector === undefined || selector === null) return undefined
  if (selector === true) return tables[0]
  if (typeof selector !== 'string') fail('INVALID_OPERATION', 'table must be a table name or true')
  const found = tables.find(table => table.displayName.toLowerCase() === selector.toLowerCase())
  if (found === undefined) {
    fail('TABLE_NOT_FOUND', `no table named "${selector}" on "${sheet.name}"; available: ${tables.map(table => table.displayName).join(', ') || '(none)'}`)
  }
  return found
}

/**
 * Change a table's range and keep its auto filter in sync.
 * @param {TableRef} table
 * @param {{r1:number,c1:number,r2:number,c2:number}} range
 */
export function setTableRange(table, range) {
  const reference = formatRange(range.r1, range.c1, range.r2, range.c2)
  setAttr(table.root, 'ref', reference)
  table.range = range
  const filter = child(table.root, 'autoFilter')
  if (filter !== undefined) setAttr(filter, 'ref', reference)
}

/** Persist a table document after mutations. */
export function saveTable(workbook, table) {
  workbook.markXmlDirty(table.partName, table.doc)
}

/**
 * Header names of a table, in order.
 * @param {TableRef} table
 */
export function tableColumnNames(table) {
  return table.columns.map(column => column.name)
}
