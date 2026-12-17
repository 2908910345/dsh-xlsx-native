/**
 * Structural worksheet edits: insert and delete rows or columns.
 *
 * Moving cells is the easy part. What makes a structural edit safe is the
 * bookkeeping around it:
 *  - row/column definitions travel with their content (heights, hidden flags,
 *    styles, merged ranges, auto filters);
 *  - every formula that points at the edited sheet is translated, in every
 *    worksheet, in defined names, tables, conditional formats, validations,
 *    hyperlinks, charts and pivot-cache sources;
 *  - anything that cannot be translated faithfully is reported instead of
 *    being silently corrupted (array formulas, pivot tables, drawing anchors).
 *
 * The pure coordinate math lives in `shift.js`; this module applies it to the
 * package parts.
 */

import { fail } from './errors.js'
import { attr, child, children, getText, localName, removeAttr, removeChild, setAttr, text } from './xml.js'
import { MAX_COLUMN, MAX_ROW, columnLabel, columnToIndex, formatRange } from './refs.js'
import {
  arrayFormulaRangesOf, ensureSheetData, expandSharedFormulaGroup, invalidateSheetCaches,
  loadSheetRoot, updateDimension,
} from './sheet.js'
import { editCutsRange, rewriteStructuralReferences, shiftRange, shiftSpan } from './shift.js'

/**
 * Apply one structural edit to a workbook in memory.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet target worksheet record
 * @param {import('./shift.js').StructuralEdit} edit
 * @returns {{
 *   refs: number, parts: string[], warnings: string[], removed: number, moved: number,
 *   impact: Record<string, number>, refErrors: number, risk: {hasRefErrors: boolean}
 * }}
 */
export function applyStructuralEdit(workbook, sheet, edit) {
  const { root } = loadSheetRoot(workbook, sheet)
  const limit = edit.axis === 'row' ? MAX_ROW : MAX_COLUMN
  if (edit.mode === 'insert' && edit.start + edit.count - 1 > limit) {
    fail('RANGE_LIMIT', `cannot insert ${edit.count} ${edit.axis === 'row' ? 'rows' : 'columns'} at ${edit.start}: the worksheet limit is ${limit}`)
  }
  if (edit.mode === 'delete' && edit.end > limit) {
    fail('RANGE_LIMIT', `cannot delete up to ${edit.end}: the worksheet limit is ${limit}`)
  }
  assertNoArrayFormulaCut(root, sheet.name, edit)

  const warnings = []
  const stats = {
    refs: 0,
    parts: [],
    warnings,
    removed: 0,
    moved: 0,
    impact: {
      formulas: 0,
      definedNames: 0,
      tables: 0,
      charts: 0,
      pivotCaches: 0,
      comments: 0,
      validations: 0,
      conditionalFormats: 0,
      hyperlinks: 0,
      merges: 0,
      filters: 0,
    },
    refErrors: 0,
    risk: { hasRefErrors: false },
  }
  const expandShared = expandSharedFormulas(root, sheet.name)
  if (expandShared > 0) {
    warnings.push(`expanded ${expandShared} shared formula cell(s) on "${sheet.name}" so their references stay correct`)
  }

  if (edit.axis === 'row') stats.removed = restructureRows(root, edit)
  else stats.removed = restructureColumns(root, edit)
  rewriteSheetStructures(root, sheet.name, edit, stats)
  invalidateSheetCaches(root)
  updateDimension(root)

  const touched = new Set()
  // The edited sheet owns its unqualified references; other sheets only need
  // rewriting when they contain a reference qualified with this sheet name.
  for (const item of workbook.listSheets()) {
    if (item.kind !== 'worksheet' || !workbook.hasPart(item.partName)) continue
    if (item === sheet) {
      const doc = workbook.getSheetDoc(item)
      const count = rewriteFormulas(doc, sheet.name, edit, true, stats)
      if (count > 0) {
        workbook.markSheetDirty(item, doc)
        touched.add(item.partName)
      }
      stats.refs += count
      continue
    }
    const raw = workbook.getPart(item.partName)
    if (raw === undefined || !raw.toString('utf8').toLowerCase().includes(sheet.name.toLowerCase())) continue
    const doc = workbook.getSheetDoc(item)
    const count = rewriteFormulas(doc, sheet.name, edit, false, stats)
    if (count > 0) {
      workbook.markSheetDirty(item, doc)
      touched.add(item.partName)
    }
    stats.refs += count
  }

  stats.refs += rewriteDefinedNames(workbook, sheet, edit, touched, stats)
  stats.refs += rewriteTables(workbook, sheet, root, edit, touched, warnings, stats)
  stats.refs += rewriteCharts(workbook, sheet.name, edit, touched, stats)
  const pivotRefs = rewritePivotCaches(workbook, sheet.name, edit, touched, stats)
  stats.refs += pivotRefs
  if (pivotRefs > 0) {
    warnings.push(`adjusted ${pivotRefs} pivot-cache source range(s); refresh the pivot tables in Excel/WPS`)
  }
  stats.refs += rewriteComments(workbook, sheet, root, edit, touched, stats)
  if (child(root, 'drawing') !== undefined) {
    warnings.push(`drawing/image anchors on "${sheet.name}" were not moved; reposition them in Excel/WPS if needed`)
  }
  if (stats.refs > 0) {
    warnings.push(`translated ${stats.refs} reference(s) in ${[...touched].length} package part(s)`)
  }
  stats.parts = [...touched]
  stats.risk.hasRefErrors = stats.refErrors > 0
  return stats
}

/* ------------------------------------------------------------------ */
/* worksheet structure                                                 */
/* ------------------------------------------------------------------ */

/** @param {any} root @param {import('./shift.js').StructuralEdit} edit */
function restructureRows(root, edit) {
  const sheetData = ensureSheetData(root)
  const limit = MAX_ROW
  const start = edit.start
  const end = edit.start + edit.count - 1
  if (edit.mode === 'delete' && end < 1) fail('INVALID_OPERATION', 'nothing to delete')
  const rows = []
  let last = 0
  for (const row of children(sheetData, 'row')) {
    const declared = Number(attr(row, 'r') ?? last + 1)
    const number = Number.isInteger(declared) && declared >= 1 ? declared : last + 1
    last = number
    rows.push({ number, node: row })
  }
  const kept = []
  let removed = 0
  for (const item of rows) {
    if (edit.mode === 'delete' && item.number >= start && item.number <= end) {
      removed++
      continue
    }
    let number = item.number
    if (edit.mode === 'insert' && number >= start) number += edit.count
    if (edit.mode === 'delete' && number > end) number -= edit.count
    if (number > limit) fail('RANGE_LIMIT', `row ${number} would exceed the worksheet limit ${limit}`)
    kept.push({ number, node: item.node })
  }
  kept.sort((a, b) => a.number - b.number)
  sheetData.children = kept.map(item => item.node)
  sheetData.selfClosing = false
  for (const item of kept) {
    setAttr(item.node, 'r', String(item.number))
    removeAttr(item.node, 'spans')
    let lastColumn = 0
    for (const cell of children(item.node, 'c')) {
      const reference = attr(cell, 'r')
      let column = lastColumn + 1
      if (reference !== undefined) {
        const match = /^([A-Za-z]{1,3})\d+$/u.exec(reference)
        if (match !== null) column = columnToIndex(match[1])
      }
      lastColumn = column
      setAttr(cell, 'r', `${columnLabel(column)}${item.number}`)
    }
  }
  return removed
}

/** @param {any} root @param {import('./shift.js').StructuralEdit} edit */
function restructureColumns(root, edit) {
  const sheetData = ensureSheetData(root)
  const start = edit.start
  const end = edit.start + edit.count - 1
  let removed = 0
  for (const row of children(sheetData, 'row')) {
    const rowNumber = Number(attr(row, 'r') ?? 0)
    const cells = []
    let last = 0
    for (const cell of children(row, 'c')) {
      const reference = attr(cell, 'r')
      let column = last + 1
      if (reference !== undefined) {
        const match = /^([A-Za-z]{1,3})\d+$/u.exec(reference)
        if (match !== null) column = columnToIndex(match[1])
      }
      last = column
      cells.push({ column, cell })
    }
    const kept = []
    for (const item of cells) {
      if (edit.mode === 'delete' && item.column >= start && item.column <= end) {
        removed++
        continue
      }
      let column = item.column
      if (edit.mode === 'insert' && column >= start) column += edit.count
      if (edit.mode === 'delete' && column > end) column -= edit.count
      if (column > MAX_COLUMN) fail('RANGE_LIMIT', `column ${columnLabel(column)} would exceed the worksheet limit`)
      kept.push({ column, cell: item.cell })
    }
    kept.sort((a, b) => a.column - b.column)
    row.children = kept.map(item => item.cell)
    row.selfClosing = kept.length === 0
    for (const item of kept) {
      setAttr(item.cell, 'r', `${columnLabel(item.column)}${rowNumber}`)
    }
  }
  restructureCols(root, edit)
  return removed
}

/** Shift the `<cols>` width/hidden/style entries after a column edit. */
function restructureCols(root, edit) {
  const colsElement = child(root, 'cols')
  if (colsElement === undefined) return
  const entries = []
  for (const element of children(colsElement, 'col')) {
    const min = Number(attr(element, 'min') ?? 0)
    const max = Number(attr(element, 'max') ?? min)
    if (!Number.isFinite(min) || !Number.isFinite(max)) continue
    const span = shiftSpan(min, max, edit)
    if (span === null) continue
    entries.push({ min: span[0], max: span[1], element })
  }
  entries.sort((a, b) => a.min - b.min)
  colsElement.children = entries.map(entry => {
    setAttr(entry.element, 'min', String(entry.min))
    setAttr(entry.element, 'max', String(entry.max))
    return entry.element
  })
  colsElement.selfClosing = entries.length === 0
  if (entries.length === 0) removeChild(root, colsElement)
}

/** Refuse a structural edit that would split or partially delete an array formula. */
function assertNoArrayFormulaCut(root, sheetName, edit) {
  for (const range of arrayFormulaRangesOf(root)) {
    if (!editCutsRange(range, edit)) continue
    fail(
      'ARRAY_FORMULA',
      `cannot ${edit.mode} ${edit.axis === 'row' ? 'rows' : 'columns'} at ${edit.start}: it would cut the array formula range ${formatRange(range.r1, range.c1, range.r2, range.c2)} on "${sheetName}"`,
      'Remove or move the array formula in Excel/WPS first, or choose a range outside it.',
    )
  }
}

/** Expand every shared-formula group on the edited sheet. */
function expandSharedFormulas(root, sheetName) {
  const sheetData = child(root, 'sheetData')
  if (sheetData === undefined) return 0
  const masters = new Map()
  for (const row of children(sheetData, 'row')) {
    for (const cell of children(row, 'c')) {
      const formula = child(cell, 'f')
      if (formula === undefined) continue
      const si = attr(formula, 'si')
      if (si === undefined) continue
      if (getText(formula) !== '') masters.set(si, cell)
    }
  }
  let total = 0
  for (const cell of masters.values()) {
    try {
      total += expandSharedFormulaGroup(root, cell)
    } catch {
      fail('SHARED_FORMULA', `cannot expand a shared formula group on "${sheetName}"; edit the sheet in Excel/WPS instead`)
    }
  }
  return total
}

/* ------------------------------------------------------------------ */
/* sheet-level structures                                              */
/* ------------------------------------------------------------------ */

/** Rewrite merges, filters, validations, hyperlinks and panes. */
function rewriteSheetStructures(root, sheetName, edit, stats) {
  rewriteMerges(root, edit, stats)
  rewriteFilter(root, edit, stats)
  rewriteConditionalFormats(root, edit, sheetName, stats)
  rewriteValidations(root, edit, sheetName, stats)
  rewriteHyperlinks(root, edit, sheetName, stats)
  rewritePanes(root, edit, sheetName)
  rewriteBreaks(root, edit)
}

function rewriteMerges(root, edit, stats) {
  const mergeCells = child(root, 'mergeCells')
  if (mergeCells === undefined) return
  let changed = false
  for (const element of [...children(mergeCells, 'mergeCell')]) {
    const reference = attr(element, 'ref')
    if (reference === undefined) continue
    const shifted = shiftReferenceText(reference, edit, '')
    if (shifted === null) {
      removeChild(mergeCells, element)
      changed = true
      stats.impact.merges++
      stats.refErrors++
      continue
    }
    if (shifted.r1 === shifted.r2 && shifted.c1 === shifted.c2) {
      removeChild(mergeCells, element)
      changed = true
      stats.impact.merges++
      continue
    }
    const next = formatRange(shifted.r1, shifted.c1, shifted.r2, shifted.c2)
    if (next !== reference) {
      setAttr(element, 'ref', next)
      changed = true
      stats.impact.merges++
    }
  }
  const remaining = children(mergeCells, 'mergeCell').length
  if (remaining === 0) removeChild(root, mergeCells)
  else if (changed) setAttr(mergeCells, 'count', String(remaining))
}

function rewriteFilter(root, edit, stats) {
  const filter = child(root, 'autoFilter')
  if (filter === undefined) return
  const reference = attr(filter, 'ref')
  if (reference === undefined) return
  const shifted = shiftReferenceText(reference, edit, '')
  if (shifted === null) {
    removeChild(root, filter)
    stats.impact.filters++
    stats.refErrors++
  } else {
    const next = formatRange(shifted.r1, shifted.c1, shifted.r2, shifted.c2)
    setAttr(filter, 'ref', next)
    if (next !== reference) stats.impact.filters++
  }
}

function rewriteConditionalFormats(root, edit, sheetName, stats) {
  for (const element of [...children(root, 'conditionalFormatting')]) {
    const sqref = attr(element, 'sqref')
    if (sqref === undefined) continue
    const result = rewriteStructuralReferences(sqref, edit, { sheetName, owned: true })
    if (result.count === 0) continue
    recordImpact(stats, 'conditionalFormats', result.count, result.refErrors)
    const next = pruneRefList(result.text)
    if (next === '') removeChild(root, element)
    else setAttr(element, 'sqref', next)
  }
}

function rewriteValidations(root, edit, sheetName, stats) {
  const validations = child(root, 'dataValidations')
  if (validations === undefined) return
  for (const element of [...children(validations, 'dataValidation')]) {
    const sqref = attr(element, 'sqref')
    if (sqref !== undefined) {
      const result = rewriteStructuralReferences(sqref, edit, { sheetName, owned: true })
      if (result.count > 0) {
        recordImpact(stats, 'validations', result.count, result.refErrors)
        const next = pruneRefList(result.text)
        if (next === '') removeChild(validations, element)
        else setAttr(element, 'sqref', next)
      }
    }
    for (const name of ['formula1', 'formula2']) {
      const value = attr(element, name)
      if (value === undefined) continue
      const result = rewriteStructuralReferences(value, edit, { sheetName, owned: true })
      if (result.count > 0) {
        setAttr(element, name, result.text)
        recordImpact(stats, 'validations', result.count, result.refErrors)
      }
    }
  }
}

/** Drop `#REF!` members from a space-separated reference list. */
function pruneRefList(value) {
  return value.split(/\s+/u).filter(item => item !== '' && item !== '#REF!').join(' ')
}

function rewriteHyperlinks(root, edit, sheetName, stats) {
  const hyperlinks = child(root, 'hyperlinks')
  if (hyperlinks === undefined) return
  for (const element of [...children(hyperlinks, 'hyperlink')]) {
    const reference = attr(element, 'ref')
    if (reference !== undefined) {
      const shifted = shiftReferenceText(reference, edit, '')
      if (shifted === null) {
        removeChild(hyperlinks, element)
        stats.impact.hyperlinks++
        stats.refErrors++
        continue
      }
      const next = formatRange(shifted.r1, shifted.c1, shifted.r2, shifted.c2)
      setAttr(element, 'ref', next)
      if (next !== reference) stats.impact.hyperlinks++
    }
    const location = attr(element, 'location')
    if (location !== undefined) {
      const result = rewriteStructuralReferences(location, edit, { sheetName, owned: true })
      if (result.count > 0) {
        setAttr(element, 'location', result.text)
        recordImpact(stats, 'hyperlinks', result.count, result.refErrors)
      }
    }
  }
  if (children(hyperlinks, 'hyperlink').length === 0) removeChild(root, hyperlinks)
}

function rewritePanes(root, edit) {
  const sheetViews = child(root, 'sheetViews')
  if (sheetViews === undefined) return
  for (const sheetView of children(sheetViews, 'sheetView')) {
    const pane = child(sheetView, 'pane')
    if (pane === undefined) continue
    let rows = Number(attr(pane, 'ySplit') ?? 0)
    let cols = Number(attr(pane, 'xSplit') ?? 0)
    if (!Number.isFinite(rows) || rows < 0) rows = 0
    if (!Number.isFinite(cols) || cols < 0) cols = 0
    // `ySplit`/`xSplit` are frozen row/column counts: they only move when the
    // edit reaches into the frozen band, not when a row below it is inserted.
    if (edit.axis === 'row' && rows > 0) {
      const span = shiftSpan(1, rows, edit)
      rows = span === null ? 0 : span[1]
      if (rows === 0) removeAttr(pane, 'ySplit')
      else setAttr(pane, 'ySplit', String(rows))
    }
    if (edit.axis === 'col' && cols > 0) {
      const span = shiftSpan(1, cols, edit)
      cols = span === null ? 0 : span[1]
      if (cols === 0) removeAttr(pane, 'xSplit')
      else setAttr(pane, 'xSplit', String(cols))
    }
    if (rows === 0 && cols === 0) {
      removeChild(sheetView, pane)
      for (const selection of [...children(sheetView, 'selection')]) {
        if (attr(selection, 'pane') !== undefined) removeChild(sheetView, selection)
      }
      continue
    }
    setAttr(pane, 'topLeftCell', `${columnLabel(cols + 1)}${rows + 1}`)
    const active = rows > 0 && cols > 0 ? 'bottomRight' : rows > 0 ? 'bottomLeft' : 'topRight'
    setAttr(pane, 'activePane', active)
    const selection = child(sheetView, 'selection')
    if (selection !== undefined && attr(selection, 'pane') !== undefined) setAttr(selection, 'pane', active)
  }
}

function rewriteBreaks(root, edit) {
  const container = edit.axis === 'row' ? 'rowBreaks' : 'colBreaks'
  const breaks = child(root, container)
  if (breaks === undefined) return
  for (const element of [...children(breaks, 'brk')]) {
    const id = Number(attr(element, 'id') ?? 0)
    if (!Number.isFinite(id) || id < 1) continue
    const span = shiftSpan(id, id, edit)
    if (span === null) removeChild(breaks, element)
    else setAttr(element, 'id', String(span[0]))
  }
}

/** Shift a plain range attribute; returns `null` when the range is gone. */
function shiftReferenceText(reference, edit) {
  const range = parsePlainRange(reference)
  if (range === null) return null
  return shiftRange(range, edit)
}

/* ------------------------------------------------------------------ */
/* formulas, names, tables, charts, pivots, comments                    */
/* ------------------------------------------------------------------ */

function rewriteFormulas(doc, sheetName, edit, owned, stats) {
  let count = 0
  const visit = (element, parentTag) => {
    const tag = localName(element.name)
    if (tag === 'f' || tag === 'formula' || tag === 'calculatedColumnFormula' || tag === 'totalsRowFormula') {
      const current = getText(element)
      if (current !== '') {
        const result = rewriteStructuralReferences(current, edit, { sheetName, owned })
        if (result.count > 0) {
          element.children = [text(result.text)]
          element.selfClosing = false
          count += result.count
          const category = tag === 'formula' && parentTag === 'cfRule'
            ? 'conditionalFormats'
            : tag === 'calculatedColumnFormula' || tag === 'totalsRowFormula'
              ? 'tables'
              : 'formulas'
          recordImpact(stats, category, result.count, result.refErrors)
        }
      }
    } else if (tag === 'hyperlink') {
      const location = attr(element, 'location')
      if (location !== undefined) {
        const result = rewriteStructuralReferences(location, edit, { sheetName, owned })
        if (result.count > 0) {
          setAttr(element, 'location', result.text)
          count += result.count
          // The edited sheet's hyperlinks were already accounted for by
          // rewriteHyperlinks; other sheets only pass through here.
          if (!owned) recordImpact(stats, 'hyperlinks', result.count, result.refErrors)
        }
      }
    } else if (tag === 'dataValidation') {
      for (const name of ['formula1', 'formula2']) {
        const value = attr(element, name)
        if (value === undefined) continue
        const result = rewriteStructuralReferences(value, edit, { sheetName, owned })
        if (result.count > 0) {
          setAttr(element, name, result.text)
          count += result.count
          if (!owned) recordImpact(stats, 'validations', result.count, result.refErrors)
        }
      }
    }
    for (const item of element.children) {
      if (item.type === 'element') visit(item, tag)
    }
  }
  for (const node of doc.children) {
    if (node.type === 'element') visit(node, undefined)
  }
  return count
}

function rewriteDefinedNames(workbook, sheet, edit, touched, stats) {
  let count = 0
  for (const item of workbook.getDefinedNames()) {
    const owned = item.localSheetId === sheet.index
    const result = rewriteStructuralReferences(item.text, edit, { sheetName: sheet.name, owned })
    if (result.count === 0) continue
    item.element.children = [text(result.text)]
    item.element.selfClosing = false
    count += result.count
    recordImpact(stats, 'definedNames', result.count, result.refErrors)
    workbook.markXmlDirty(workbook.workbookPath, workbook.workbookDoc)
    touched.add(workbook.workbookPath)
  }
  return count
}

function rewriteTables(workbook, sheet, root, edit, touched, warnings, stats) {
  const rels = workbook.loadRels(sheet.partName)
  let count = 0
  for (const relation of [...rels.map.values()]) {
    if (!relation.type.endsWith('/table')) continue
    const partName = relation.partName
    const pending = workbook.xmlDirty.get(partName)
    let doc
    try {
      doc = pending ?? workbook.parsePart(partName)
    } catch {
      continue
    }
    const table = doc.children.find(node => node.type === 'element' && localName(node.name) === 'table')
    if (table === undefined) continue
    const reference = attr(table, 'ref')
    if (reference === undefined) continue
    const range = parsePlainRange(reference)
    if (range === null) continue
    const shifted = shiftRange(range, edit)
    if (shifted === null || shifted.r2 - shifted.r1 + 1 < 2) {
      removeTable(workbook, sheet, root, relation, partName)
      warnings.push(`removed the table at ${reference} on "${sheet.name}" because the edit left it without a data row`)
      stats.impact.tables++
      stats.refErrors++
      continue
    }
    const next = formatRange(shifted.r1, shifted.c1, shifted.r2, shifted.c2)
    if (next !== reference) {
      setAttr(table, 'ref', next)
      count++
      stats.impact.tables++
    }
    const filter = child(table, 'autoFilter')
    if (filter !== undefined) {
      const filterRef = attr(filter, 'ref')
      const filterRange = filterRef === undefined ? null : parsePlainRange(filterRef)
      const shiftedFilter = filterRange === null ? null : shiftRange(filterRange, edit)
      if (shiftedFilter !== null) {
        const nextFilter = formatRange(shiftedFilter.r1, shiftedFilter.c1, shiftedFilter.r2, shiftedFilter.c2)
        setAttr(filter, 'ref', nextFilter)
        if (filterRef !== nextFilter) stats.impact.filters++
      } else if (filterRange !== null) {
        stats.impact.filters++
        stats.refErrors++
      }
    }
    if (edit.axis === 'col') adjustTableColumns(table, range, edit)
    workbook.markXmlDirty(partName, doc)
    touched.add(partName)
  }
  return count
}

/** Insert or remove `<tableColumn>` entries after a column edit. */
function adjustTableColumns(table, before, edit) {
  const columnsElement = child(table, 'tableColumns')
  if (columnsElement === undefined) return
  const columns = children(columnsElement, 'tableColumn').slice()
  if (edit.mode === 'insert') {
    const position = edit.start - before.c1
    if (position > 0 && position < columns.length) {
      for (let index = 0; index < edit.count; index++) {
        columns.splice(position, 0, { type: 'element', name: 'tableColumn', attrs: [], children: [], selfClosing: true })
      }
    }
  } else {
    const from = Math.max(0, edit.start - before.c1)
    const to = Math.min(columns.length - 1, edit.start + edit.count - 1 - before.c1)
    if (from <= to) columns.splice(from, to - from + 1)
  }
  columnsElement.children = columns
  columnsElement.selfClosing = columns.length === 0
  const used = new Set()
  columns.forEach((element, index) => {
    let name = attr(element, 'name') ?? `Column${index + 1}`
    let suffix = 2
    while (used.has(name.toLowerCase())) {
      name = `Column${index + 1}_${suffix}`
      suffix++
    }
    used.add(name.toLowerCase())
    setAttr(element, 'id', String(index + 1))
    setAttr(element, 'name', name)
  })
  setAttr(columnsElement, 'count', String(columns.length))
}

function removeTable(workbook, sheet, root, relation, partName) {
  const tableParts = child(root, 'tableParts')
  if (tableParts !== undefined) {
    for (const element of [...children(tableParts, 'tablePart')]) {
      const id = relationshipIdOf(element)
      if (id !== relation.id) continue
      removeChild(tableParts, element)
    }
    const remaining = children(tableParts, 'tablePart').length
    if (remaining === 0) removeChild(root, tableParts)
    else setAttr(tableParts, 'count', String(remaining))
  }
  workbook.removeRelationship(sheet.partName, relation.id)
  workbook.deletePart(partName)
  workbook.removeContentType(partName)
}

function relationshipIdOf(element) {
  for (const attribute of element.attrs) {
    if (localName(attribute.name) === 'id') return attribute.value
  }
  return undefined
}

function rewriteCharts(workbook, sheetName, edit, touched, stats) {
  let count = 0
  for (const partName of workbook.entries.keys()) {
    if (!/^xl\/charts\/[^/]+\.xml$/u.test(partName)) continue
    const pending = workbook.xmlDirty.get(partName)
    let doc
    try {
      doc = pending ?? workbook.parsePart(partName)
    } catch {
      continue
    }
    let local = 0
    const visit = element => {
      if (localName(element.name) === 'f') {
        const current = getText(element)
        const result = rewriteStructuralReferences(current, edit, { sheetName, owned: false })
        if (result.count > 0) {
          element.children = [text(result.text)]
          element.selfClosing = false
          local += result.count
          recordImpact(stats, 'charts', result.count, result.refErrors)
        }
      }
      for (const item of element.children) {
        if (item.type === 'element') visit(item)
      }
    }
    for (const node of doc.children) {
      if (node.type === 'element') visit(node)
    }
    if (local > 0) {
      workbook.markXmlDirty(partName, doc)
      touched.add(partName)
      count += local
    }
  }
  return count
}

function rewritePivotCaches(workbook, sheetName, edit, touched, stats) {
  let count = 0
  for (const partName of workbook.entries.keys()) {
    if (!/^xl\/pivotCache\/[^/]+\.xml$/u.test(partName)) continue
    let doc
    try {
      doc = workbook.xmlDirty.get(partName) ?? workbook.parsePart(partName)
    } catch {
      continue
    }
    let local = 0
    const visit = element => {
      if (localName(element.name) === 'worksheetSource') {
        const sheet = attr(element, 'sheet')
        const reference = attr(element, 'ref')
        if (sheet !== undefined && reference !== undefined && sheet.toLowerCase() === sheetName.toLowerCase()) {
          const range = parsePlainRange(reference)
          const shifted = range === null ? null : shiftRange(range, edit)
          if (shifted !== null) {
            const next = formatRange(shifted.r1, shifted.c1, shifted.r2, shifted.c2)
            setAttr(element, 'ref', next)
            local++
            if (next !== reference) stats.impact.pivotCaches++
          } else if (range !== null) {
            stats.impact.pivotCaches++
            stats.refErrors++
          }
        }
      }
      for (const item of element.children) {
        if (item.type === 'element') visit(item)
      }
    }
    for (const node of doc.children) {
      if (node.type === 'element') visit(node)
    }
    if (local > 0) {
      workbook.markXmlDirty(partName, doc)
      touched.add(partName)
      count += local
    }
  }
  return count
}

function rewriteComments(workbook, sheet, root, edit, touched, stats) {
  const rels = workbook.loadRels(sheet.partName)
  let count = 0
  for (const relation of rels.map.values()) {
    if (!relation.type.endsWith('/comments')) continue
    let doc
    try {
      doc = workbook.xmlDirty.get(relation.partName) ?? workbook.parsePart(relation.partName)
    } catch {
      continue
    }
    const container = doc.children.find(node => node.type === 'element' && localName(node.name) === 'comments')
    if (container === undefined) continue
    let local = 0
    for (const element of [...children(container, 'comment')]) {
      const reference = attr(element, 'ref')
      if (reference === undefined) continue
      const range = parsePlainRange(reference)
      const shifted = range === null ? null : shiftRange(range, edit)
      if (shifted === null) {
        removeChild(container, element)
        local++
        stats.impact.comments++
        stats.refErrors++
        continue
      }
      const next = formatRange(shifted.r1, shifted.c1, shifted.r2, shifted.c2)
      if (next !== reference) {
        setAttr(element, 'ref', next)
        local++
        stats.impact.comments++
      }
    }
    if (local > 0) {
      workbook.markXmlDirty(relation.partName, doc)
      touched.add(relation.partName)
      count += local
    }
  }
  return count
}

/* ------------------------------------------------------------------ */
/* helpers                                                             */
/* ------------------------------------------------------------------ */

/** Add a structural rewrite site's count to the impact summary. */
function recordImpact(stats, category, count, refErrors = 0) {
  if (count > 0) stats.impact[category] += count
  if (refErrors > 0) stats.refErrors += refErrors
}

function parsePlainRange(reference) {
  const text = String(reference).replaceAll('$', '')
  const match = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/u.exec(text)
  if (match === null) return null
  const r1 = Number(match[2])
  const c1 = columnToIndex(match[1])
  const r2 = match[4] === undefined ? r1 : Number(match[4])
  const c2 = match[3] === undefined ? c1 : columnToIndex(match[3])
  if (r1 < 1 || c1 < 1 || r2 < r1 || c2 < c1) return null
  return { r1, c1, r2, c2 }
}
