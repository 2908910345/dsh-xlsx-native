import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyOperations, validatePackage } from '../src/excel/edit.js'
import { applyTableOperation } from '../src/excel/table-ops.js'
import { listTables } from '../src/excel/tables.js'
import { readWorkbookRange } from '../src/excel/read.js'
import { emptyWorkbookBuffer } from '../src/excel/create.js'
import { loadSheetRoot } from '../src/excel/sheet.js'
import { attr, child, children, el, serializeXml } from '../src/excel/xml.js'

const outputDir = new URL('./output/', import.meta.url)
fs.mkdirSync(outputDir, { recursive: true })
const TABLE_PART_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'

function openEmpty(sheetName = 'Data') {
  return openWorkbook(emptyWorkbookBuffer(sheetName), { filePath: 'mem.xlsx' })
}

function seededWorkbook() {
  const workbook = openEmpty('Data')
  applyOperations(workbook, [{
    op: 'set',
    sheet: 'Data',
    range: 'A1:D6',
    values: [
      ['Name', 'Qty', 'Price', 'Note'],
      ['Alpha', 2, 1.5, 'x'],
      ['Beta', 3, 2.5, 'y'],
      ['Gamma', 4, 3.5, 'z'],
      ['Delta', 5, 4.5, 'w'],
      ['Epsilon', 6, 5.5, 'v'],
    ],
  }])
  return workbook
}

function applyTable(workbook, sheetName, operation) {
  const sheet = workbook.requireWorksheet(sheetName)
  const { root } = loadSheetRoot(workbook, sheet)
  return applyTableOperation(workbook, sheet, root, operation)
}

function saveAndReopen(workbook, sheets = []) {
  const saved = workbook.save()
  const reopened = validatePackage(saved.buffer, sheets)
  return { saved, reopened }
}

function read(workbook, sheet, range, include = ['formulas', 'layout', 'tables']) {
  return readWorkbookRange(workbook, { sheet, range, include }, { path: 'mem.xlsx', bytes: 1, version: 'v' })
}

function tableRootOf(workbook, partName) {
  const doc = workbook.parsePart(partName)
  return doc.children.find(node => node.type === 'element')
}

function tableColumnsOf(root) {
  return children(child(root, 'tableColumns'), 'tableColumn').map(column => ({
    id: attr(column, 'id'),
    name: attr(column, 'name'),
    totalsRowFunction: attr(column, 'totalsRowFunction'),
  }))
}

function contentOverrides(workbook) {
  return children(workbook.contentTypesRoot, 'Override')
    .map(element => ({ partName: attr(element, 'PartName'), contentType: attr(element, 'ContentType') }))
}

function relationshipsOf(workbook, sheet) {
  return [...workbook.loadRels(sheet.partName).map.values()]
    .map(relation => ({ id: relation.id, type: relation.type, target: relation.target, partName: relation.partName }))
    .sort((left, right) => left.id.localeCompare(right.id))
}

function assertNoMutation(workbook, sheetName, before) {
  const sheet = workbook.requireWorksheet(sheetName)
  const { root } = loadSheetRoot(workbook, sheet)
  const tables = listTables(workbook, sheet)
  const tableParts = child(root, 'tableParts')
  const after = {
    entries: [...workbook.entries.keys()].sort(),
    overrides: contentOverrides(workbook).map(item => `${item.partName}=${item.contentType}`).sort(),
    relationships: relationshipsOf(workbook, sheet),
    tableParts: tableParts === undefined ? null : serializeXml(tableParts),
    tables: tables.map(table => ({ partName: table.partName, displayName: table.displayName, xml: serializeXml(table.root) })),
    sheetXml: serializeXml(root),
  }
  assert.deepEqual(after, before)
  return after
}

function snapshot(workbook, sheetName) {
  const sheet = workbook.requireWorksheet(sheetName)
  const { root } = loadSheetRoot(workbook, sheet)
  const tables = listTables(workbook, sheet)
  const tableParts = child(root, 'tableParts')
  return {
    entries: [...workbook.entries.keys()].sort(),
    overrides: contentOverrides(workbook).map(item => `${item.partName}=${item.contentType}`).sort(),
    relationships: relationshipsOf(workbook, sheet),
    tableParts: tableParts === undefined ? null : serializeXml(tableParts),
    tables: tables.map(table => ({ partName: table.partName, displayName: table.displayName, xml: serializeXml(table.root) })),
    sheetXml: serializeXml(root),
  }
}

/* create on a new workbook, with an extLst to check tableParts order ------ */
{
  const workbook = seededWorkbook()
  const sheet = workbook.requireWorksheet('Data')
  const { root } = loadSheetRoot(workbook, sheet)
  root.children.push(el('extLst'))
  const outcome = applyTableOperation(workbook, sheet, root, {
    action: 'create',
    range: 'A1:C4',
    table: 'SalesTable',
  })
  assert.equal(outcome.changed, true)
  assert.equal(outcome.action, 'create')
  assert.equal(outcome.table.name, 'SalesTable')
  assert.equal(outcome.table.xmlName, 'SalesTable')
  assert.equal(outcome.table.displayName, 'SalesTable')
  assert.equal(outcome.table.id, 1)
  assert.equal(outcome.table.partName, 'xl/tables/table1.xml')
  assert.equal(outcome.table.range, 'A1:C4')
  assert.deepEqual(outcome.table.columns, ['Name', 'Qty', 'Price'])
  assert.deepEqual(outcome.table.columnDetails.map(column => [column.id, column.name]), [[1, 'Name'], [2, 'Qty'], [3, 'Price']])
  assert.equal(outcome.table.style, 'TableStyleMedium9')
  assert.equal(outcome.table.showRowStripes, true)
  assert.equal(outcome.table.showFirstColumn, false)
  assert.equal(outcome.table.showHeader, true)
  assert.equal(outcome.table.showTotals, false)
  assert.equal(outcome.table.autoFilter, 'A1:C4')

  const { saved, reopened } = saveAndReopen(workbook, ['Data'])
  assert.equal(reopened.hasPart('xl/tables/table1.xml'), true)
  assert.ok(contentOverrides(reopened).some(item => item.partName === '/xl/tables/table1.xml' && item.contentType === TABLE_PART_TYPE))

  const reopenedSheet = reopened.requireWorksheet('Data')
  const relations = relationshipsOf(reopened, reopenedSheet)
  assert.equal(relations.length, 1)
  assert.equal(relations[0].type, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table')
  assert.equal(relations[0].target, '../tables/table1.xml')
  assert.equal(relations[0].partName, 'xl/tables/table1.xml')

  const reopenedSheetDoc = reopened.parsePart(reopenedSheet.partName)
  const reopenedSheetRoot = reopenedSheetDoc.children.find(node => node.type === 'element')
  const tableParts = child(reopenedSheetRoot, 'tableParts')
  assert.ok(tableParts !== undefined)
  assert.equal(attr(tableParts, 'count'), '1')
  const tablePart = child(tableParts, 'tablePart')
  assert.equal(attr(tablePart, 'r:id'), relations[0].id)
  const sheetXml = serializeXml(reopenedSheetRoot)
  assert.ok(sheetXml.indexOf('<tableParts') !== -1)
  assert.ok(sheetXml.indexOf('<extLst') !== -1)
  assert.ok(sheetXml.indexOf('<tableParts') < sheetXml.indexOf('<extLst'), 'tableParts must precede extLst')

  const tableRoot = tableRootOf(reopened, 'xl/tables/table1.xml')
  assert.equal(attr(tableRoot, 'id'), '1')
  assert.equal(attr(tableRoot, 'name'), 'SalesTable')
  assert.equal(attr(tableRoot, 'displayName'), 'SalesTable')
  assert.equal(attr(tableRoot, 'ref'), 'A1:C4')
  assert.equal(attr(tableRoot, 'headerRowCount'), '1')
  assert.equal(attr(tableRoot, 'totalsRowShown'), '0')
  assert.equal(attr(tableRoot, 'totalsRowCount'), undefined)
  assert.equal(attr(child(tableRoot, 'autoFilter'), 'ref'), 'A1:C4')
  assert.equal(attr(child(tableRoot, 'tableColumns'), 'count'), '3')
  assert.deepEqual(tableColumnsOf(tableRoot), [
    { id: '1', name: 'Name', totalsRowFunction: undefined },
    { id: '2', name: 'Qty', totalsRowFunction: undefined },
    { id: '3', name: 'Price', totalsRowFunction: undefined },
  ])
  const styleInfo = child(tableRoot, 'tableStyleInfo')
  assert.equal(attr(styleInfo, 'name'), 'TableStyleMedium9')
  assert.equal(attr(styleInfo, 'showFirstColumn'), '0')
  assert.equal(attr(styleInfo, 'showLastColumn'), '0')
  assert.equal(attr(styleInfo, 'showRowStripes'), '1')
  assert.equal(attr(styleInfo, 'showColumnStripes'), '0')

  const data = read(reopened, 'Data', 'A1:D6')
  assert.deepEqual(data.values, [
    ['Name', 'Qty', 'Price', 'Note'],
    ['Alpha', 2, 1.5, 'x'],
    ['Beta', 3, 2.5, 'y'],
    ['Gamma', 4, 3.5, 'z'],
    ['Delta', 5, 4.5, 'w'],
    ['Epsilon', 6, 5.5, 'v'],
  ])
  assert.equal(data.tables.length, 1)
  assert.equal(data.tables[0].name, 'SalesTable')
  assert.equal(data.tables[0].range, 'A1:C4')
  assert.deepEqual(data.tables[0].columns, ['Name', 'Qty', 'Price'])
  assert.equal(data.tables[0].style, 'TableStyleMedium9')
  assert.equal(listTables(reopened, reopenedSheet).length, 1)
  fs.writeFileSync(new URL('tables-created.xlsx', outputDir), saved.buffer)
}

/* auto name, explicit style/bands, and headerless table ------------------ */
{
  const workbook = seededWorkbook()
  applyOperations(workbook, [{
    op: 'set',
    sheet: 'Data',
    range: 'F1:G3',
    values: [['Region', 'Code'], ['North', 'N1'], ['South', 'S2']],
  }])
  const second = applyTable(workbook, 'Data', {
    range: 'F1:G3',
    style: 'TableStyleLight1',
    showFirstColumn: true,
    showLastColumn: true,
    showRowStripes: false,
    showColumnStripes: true,
  })
  assert.equal(second.changed, true)
  assert.equal(second.table.name, 'Table1')
  assert.equal(second.table.partName, 'xl/tables/table1.xml')
  assert.equal(second.table.id, 1)
  assert.equal(second.table.style, 'TableStyleLight1')
  assert.equal(second.table.showFirstColumn, true)
  assert.equal(second.table.showLastColumn, true)
  assert.equal(second.table.showRowStripes, false)
  assert.equal(second.table.showColumnStripes, true)
  const { reopened } = saveAndReopen(workbook, ['Data'])
  const styleInfo = child(tableRootOf(reopened, 'xl/tables/table1.xml'), 'tableStyleInfo')
  assert.equal(attr(styleInfo, 'name'), 'TableStyleLight1')
  assert.equal(attr(styleInfo, 'showFirstColumn'), '1')
  assert.equal(attr(styleInfo, 'showLastColumn'), '1')
  assert.equal(attr(styleInfo, 'showRowStripes'), '0')
  assert.equal(attr(styleInfo, 'showColumnStripes'), '1')

  const headerlessWorkbook = openEmpty('Data')
  applyOperations(headerlessWorkbook, [{
    op: 'set', sheet: 'Data', range: 'A1:B2', values: [[1, 2], [3, 4]],
  }])
  const headerless = applyTable(headerlessWorkbook, 'Data', { range: 'A1:B2', showHeader: false })
  assert.equal(headerless.table.name, 'Table1')
  assert.equal(headerless.table.showHeader, false)
  assert.equal(headerless.table.headerRowCount, 0)
  assert.deepEqual(headerless.table.columns, ['Column1', 'Column2'])
  assert.equal(headerless.table.autoFilter, 'A1:B2')
  const reopenedHeaderless = saveAndReopen(headerlessWorkbook, ['Data']).reopened
  const headerlessRoot = tableRootOf(reopenedHeaderless, 'xl/tables/table1.xml')
  assert.equal(attr(headerlessRoot, 'headerRowCount'), '0')
  assert.deepEqual(tableColumnsOf(headerlessRoot).map(column => column.name), ['Column1', 'Column2'])
  const cells = read(reopenedHeaderless, 'Data', 'A1:B2')
  assert.deepEqual(cells.values, [[1, 2], [3, 4]])
}

/* update style and bands, no-op update reports changed=false ------------ */
{
  const workbook = seededWorkbook()
  applyTable(workbook, 'Data', { range: 'A1:C4', table: 'SalesTable' })
  const update = {
    action: 'update',
    table: 'SalesTable',
    style: 'TableStyleMedium10',
    showFirstColumn: true,
    showLastColumn: true,
    showRowStripes: false,
    showColumnStripes: true,
  }
  const outcome = applyTable(workbook, 'Data', update)
  assert.equal(outcome.changed, true)
  assert.equal(outcome.table.range, 'A1:C4')
  assert.deepEqual(outcome.table.columns, ['Name', 'Qty', 'Price'])
  assert.equal(outcome.table.autoFilter, 'A1:C4')
  const beforeSecond = serializeXml(tableRootOf(workbook, 'xl/tables/table1.xml'))
  const second = applyTable(workbook, 'Data', update)
  assert.equal(second.changed, false)
  assert.equal(serializeXml(tableRootOf(workbook, 'xl/tables/table1.xml')), beforeSecond)

  const { reopened } = saveAndReopen(workbook, ['Data'])
  const tableRoot = tableRootOf(reopened, 'xl/tables/table1.xml')
  assert.equal(attr(tableRoot, 'ref'), 'A1:C4')
  assert.equal(attr(child(tableRoot, 'autoFilter'), 'ref'), 'A1:C4')
  assert.deepEqual(tableColumnsOf(tableRoot).map(column => column.name), ['Name', 'Qty', 'Price'])
  const styleInfo = child(tableRoot, 'tableStyleInfo')
  assert.equal(attr(styleInfo, 'name'), 'TableStyleMedium10')
  assert.equal(attr(styleInfo, 'showFirstColumn'), '1')
  assert.equal(attr(styleInfo, 'showLastColumn'), '1')
  assert.equal(attr(styleInfo, 'showRowStripes'), '0')
  assert.equal(attr(styleInfo, 'showColumnStripes'), '1')
  const reopenedSheet = reopened.requireWorksheet('Data')
  assert.equal(relationshipsOf(reopened, reopenedSheet).length, 1)
  const reopenedSheetRoot = reopened.getSheetDoc(reopenedSheet).children.find(node => node.type === 'element')
  assert.equal(attr(child(reopenedSheetRoot, 'tableParts'), 'count'), '1')
  assert.equal(read(reopened, 'Data', 'A1:C4').values[0][0], 'Name')
}

/* showTotals + totalsFunctions are metadata only ------------------------- */
{
  const workbook = seededWorkbook()
  applyOperations(workbook, [
    { op: 'clear', sheet: 'Data', range: 'A5:C5' },
    {
    op: 'set',
    sheet: 'Data',
    range: 'A5:C5',
    values: [['Total', null, null]],
    },
  ])
  const outcome = applyTable(workbook, 'Data', {
    range: 'A1:C5',
    table: 'TotalsTable',
    showTotals: true,
    totalsFunctions: { Qty: 'sum', C: 'average' },
  })
  assert.equal(outcome.changed, true)
  assert.equal(outcome.table.showTotals, true)
  assert.equal(outcome.table.totalsRowCount, 1)
  assert.equal(outcome.table.autoFilter, 'A1:C4')
  assert.deepEqual(outcome.table.totalsFunctions, { Qty: 'sum', Price: 'average' })
  assert.deepEqual(outcome.table.columnDetails.map(column => column.totalsRowFunction), [undefined, 'sum', 'average'])

  const { saved, reopened } = saveAndReopen(workbook, ['Data'])
  const tableRoot = tableRootOf(reopened, 'xl/tables/table1.xml')
  assert.equal(attr(tableRoot, 'totalsRowCount'), '1')
  assert.equal(attr(tableRoot, 'totalsRowShown'), undefined)
  assert.equal(attr(child(tableRoot, 'autoFilter'), 'ref'), 'A1:C4')
  assert.deepEqual(tableColumnsOf(tableRoot), [
    { id: '1', name: 'Name', totalsRowFunction: undefined },
    { id: '2', name: 'Qty', totalsRowFunction: 'sum' },
    { id: '3', name: 'Price', totalsRowFunction: 'average' },
  ])
  const cells = read(reopened, 'Data', 'A1:C5')
  assert.deepEqual(cells.values, [
    ['Name', 'Qty', 'Price'],
    ['Alpha', 2, 1.5],
    ['Beta', 3, 2.5],
    ['Gamma', 4, 3.5],
    ['Total', null, null],
  ])
  assert.deepEqual(cells.formulas ?? {}, {}, 'totals metadata never writes totals formulas or cells')
  assert.equal(cells.tables[0].range, 'A1:C5')
  fs.writeFileSync(new URL('tables-totals.xlsx', outputDir), saved.buffer)

  const toggled = applyTable(workbook, 'Data', {
    action: 'update',
    table: 'TotalsTable',
    showTotals: false,
  })
  // work on a fresh workbook for the update path below
  assert.equal(toggled.action, 'update')

  const updateWorkbook = seededWorkbook()
  applyTable(updateWorkbook, 'Data', { range: 'A1:C5', table: 'TotalsTable' })
  const beforeUpdate = readWorkbookRange(updateWorkbook, {
    sheet: 'Data', range: 'A1:C5', include: ['formulas', 'tables'],
  }, { path: 'x', bytes: 1, version: 'v' })
  const updated = applyTable(updateWorkbook, 'Data', {
    action: 'update',
    table: 'TotalsTable',
    showTotals: true,
    totalsFunctions: { Qty: 'max', C: 'min' },
  })
  assert.equal(updated.changed, true)
  assert.equal(updated.table.autoFilter, 'A1:C4')
  assert.deepEqual(updated.table.totalsFunctions, { Qty: 'max', Price: 'min' })
  const reopenedUpdated = saveAndReopen(updateWorkbook, ['Data']).reopened
  const updatedRoot = tableRootOf(reopenedUpdated, 'xl/tables/table1.xml')
  assert.equal(attr(updatedRoot, 'totalsRowCount'), '1')
  assert.equal(attr(child(updatedRoot, 'autoFilter'), 'ref'), 'A1:C4')
  assert.deepEqual(tableColumnsOf(updatedRoot).map(column => column.totalsRowFunction), [undefined, 'max', 'min'])
  const afterUpdate = readWorkbookRange(reopenedUpdated, {
    sheet: 'Data', range: 'A1:C5', include: ['formulas', 'tables'],
  }, { path: 'x', bytes: 1, version: 'v' })
  assert.deepEqual(afterUpdate.values, beforeUpdate.values)
  assert.deepEqual(afterUpdate.formulas, beforeUpdate.formulas)

  const disabled = applyTable(updateWorkbook, 'Data', {
    action: 'update',
    table: 'TotalsTable',
    showTotals: false,
  })
  assert.equal(disabled.table.showTotals, false)
  assert.equal(disabled.table.autoFilter, 'A1:C5')
}

/* resize: rebuild columns, preserve IDs, change rows/columns ------------ */
{
  const workbook = seededWorkbook()
  applyTable(workbook, 'Data', { range: 'A1:C4', table: 'SalesTable' })
  const grow = applyTable(workbook, 'Data', {
    action: 'resize',
    table: 'SalesTable',
    range: 'A1:D6',
  })
  assert.equal(grow.changed, true)
  assert.equal(grow.table.range, 'A1:D6')
  assert.equal(grow.table.autoFilter, 'A1:D6')
  assert.deepEqual(grow.table.columns, ['Name', 'Qty', 'Price', 'Note'])
  assert.deepEqual(grow.table.columnDetails.map(column => [column.id, column.name]), [
    [1, 'Name'], [2, 'Qty'], [3, 'Price'], [4, 'Note'],
  ])
  const { saved, reopened } = saveAndReopen(workbook, ['Data'])
  let tableRoot = tableRootOf(reopened, 'xl/tables/table1.xml')
  assert.equal(attr(tableRoot, 'ref'), 'A1:D6')
  assert.equal(attr(child(tableRoot, 'autoFilter'), 'ref'), 'A1:D6')
  assert.equal(attr(child(tableRoot, 'tableColumns'), 'count'), '4')
  assert.deepEqual(tableColumnsOf(tableRoot).map(column => [column.id, column.name]), [
    ['1', 'Name'], ['2', 'Qty'], ['3', 'Price'], ['4', 'Note'],
  ])
  fs.writeFileSync(new URL('tables-resized.xlsx', outputDir), saved.buffer)

  const shrink = applyTable(workbook, 'Data', {
    action: 'resize',
    table: 'SalesTable',
    range: 'A1:B3',
  })
  assert.equal(shrink.changed, true)
  assert.equal(shrink.table.range, 'A1:B3')
  assert.equal(shrink.table.autoFilter, 'A1:B3')
  assert.deepEqual(shrink.table.columnDetails.map(column => [column.id, column.name]), [
    [1, 'Name'], [2, 'Qty'],
  ])
  const reopenedShrink = saveAndReopen(workbook, ['Data']).reopened
  tableRoot = tableRootOf(reopenedShrink, 'xl/tables/table1.xml')
  assert.equal(attr(tableRoot, 'ref'), 'A1:B3')
  assert.equal(attr(child(tableRoot, 'tableColumns'), 'count'), '2')
  assert.deepEqual(tableColumnsOf(tableRoot).map(column => [column.id, column.name]), [
    ['1', 'Name'], ['2', 'Qty'],
  ])
  const cells = read(reopenedShrink, 'Data', 'A1:D6')
  assert.equal(cells.values[0][3], 'Note')
  assert.equal(cells.values[5][3], 'v')

  const totalsWorkbook = seededWorkbook()
  applyTable(totalsWorkbook, 'Data', {
    range: 'A1:C5', table: 'TotalsTable', showTotals: true, totalsFunctions: { Qty: 'sum' },
  })
  const growTotals = applyTable(totalsWorkbook, 'Data', {
    action: 'resize', table: 'TotalsTable', range: 'A1:C6',
  })
  assert.equal(growTotals.table.showTotals, true)
  assert.equal(growTotals.table.range, 'A1:C6')
  assert.equal(growTotals.table.autoFilter, 'A1:C5')
  assert.deepEqual(growTotals.table.totalsFunctions, { Qty: 'sum' })
}

/* rename: sync name/displayName, case-only and conflicts ---------------- */
{
  const workbook = seededWorkbook()
  applyOperations(workbook, [{
    op: 'set',
    sheet: 'Data',
    range: 'F1:G3',
    values: [['Region', 'Code'], ['North', 'N1'], ['South', 'S2']],
  }])
  applyTable(workbook, 'Data', { range: 'A1:C4', table: 'SalesTable' })
  applyTable(workbook, 'Data', { range: 'F1:G3', table: 'OtherTable' })
  const renamed = applyTable(workbook, 'Data', { action: 'rename', table: 'SalesTable', name: 'Sales_2024' })
  assert.equal(renamed.changed, true)
  assert.equal(renamed.table.name, 'Sales_2024')
  assert.equal(renamed.table.xmlName, 'Sales_2024')
  assert.equal(renamed.table.displayName, 'Sales_2024')
  assert.equal(renamed.table.partName, 'xl/tables/table1.xml')
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'rename', table: 'Sales_2024', name: 'othertable' }),
    error => error.code === 'TABLE_NAME_CONFLICT',
  )
  const caseOnly = applyTable(workbook, 'Data', { action: 'rename', table: 'Sales_2024', name: 'sales_2024' })
  assert.equal(caseOnly.changed, true)
  assert.equal(caseOnly.table.name, 'sales_2024')

  const { reopened } = saveAndReopen(workbook, ['Data'])
  const tableRoot = tableRootOf(reopened, 'xl/tables/table1.xml')
  assert.equal(attr(tableRoot, 'name'), 'sales_2024')
  assert.equal(attr(tableRoot, 'displayName'), 'sales_2024')
  assert.deepEqual(tableColumnsOf(tableRoot).map(column => column.name), ['Name', 'Qty', 'Price'])
  const reopenedSheet = reopened.requireWorksheet('Data')
  assert.equal(relationshipsOf(reopened, reopenedSheet).length, 2)
  assert.equal(relationshipsOf(reopened, reopenedSheet)[0].target, '../tables/table1.xml')
  assert.equal(listTables(reopened, reopenedSheet).map(table => table.displayName).sort().join(','), 'OtherTable,sales_2024')
}

/* delete: one of two tables, then the last table ------------------------- */
{
  const workbook = seededWorkbook()
  applyOperations(workbook, [{
    op: 'set',
    sheet: 'Data',
    range: 'F1:G3',
    values: [['Region', 'Code'], ['North', 'N1'], ['South', 'S2']],
  }])
  applyTable(workbook, 'Data', { range: 'A1:C4', table: 'SalesTable' })
  applyTable(workbook, 'Data', { range: 'F1:G3', table: 'OtherTable' })
  const first = saveAndReopen(workbook, ['Data'])
  fs.writeFileSync(new URL('tables-two.xlsx', outputDir), first.saved.buffer)

  const deleted = applyTable(workbook, 'Data', { action: 'delete', table: 'SalesTable' })
  assert.equal(deleted.changed, true)
  assert.equal(deleted.action, 'delete')
  assert.equal(deleted.table.name, 'SalesTable')
  assert.equal(deleted.removed.partName, 'xl/tables/table1.xml')
  const { saved, reopened } = saveAndReopen(workbook, ['Data'])
  assert.equal(reopened.hasPart('xl/tables/table1.xml'), false)
  assert.equal(reopened.hasPart('xl/tables/table2.xml'), true)
  assert.ok(contentOverrides(reopened).some(item => item.partName === '/xl/tables/table2.xml' && item.contentType === TABLE_PART_TYPE))
  assert.equal(contentOverrides(reopened).some(item => item.partName === '/xl/tables/table1.xml'), false)
  const reopenedSheet = reopened.requireWorksheet('Data')
  const relations = relationshipsOf(reopened, reopenedSheet)
  assert.equal(relations.length, 1)
  assert.equal(relations[0].partName, 'xl/tables/table2.xml')
  const sheetRoot = reopened.getSheetDoc(reopenedSheet).children.find(node => node.type === 'element')
  const tableParts = child(sheetRoot, 'tableParts')
  assert.equal(attr(tableParts, 'count'), '1')
  assert.equal(attr(child(tableParts, 'tablePart'), 'r:id'), relations[0].id)
  const remainingTables = listTables(reopened, reopenedSheet)
  assert.deepEqual(remainingTables.map(table => table.displayName), ['OtherTable'])
  assert.equal(attr(tableRootOf(reopened, 'xl/tables/table2.xml'), 'ref'), 'F1:G3')
  assert.equal((read(reopened, 'Data', 'A1:C4').tables ?? []).length, 0)
  assert.equal(read(reopened, 'Data', 'F1:G3').tables.length, 1)
  fs.writeFileSync(new URL('tables-deleted.xlsx', outputDir), saved.buffer)

  // Delete the last table on the sheet; tableParts disappears entirely.
  applyTable(workbook, 'Data', { action: 'delete', table: 'OtherTable' })
  const last = saveAndReopen(workbook, ['Data'])
  assert.equal(last.reopened.hasPart('xl/tables/table2.xml'), false)
  assert.equal(last.reopened.entries.size > 0, true)
  assert.equal(contentOverrides(last.reopened).some(item => item.contentType === TABLE_PART_TYPE), false)
  const lastSheet = last.reopened.requireWorksheet('Data')
  assert.equal(relationshipsOf(last.reopened, lastSheet).length, 0)
  const lastRoot = last.reopened.getSheetDoc(lastSheet).children.find(node => node.type === 'element')
  assert.equal(child(lastRoot, 'tableParts'), undefined)
  assert.equal(listTables(last.reopened, lastSheet).length, 0)
  assert.equal(last.reopened.featureCounts().tables, 0)
}

/* validation errors are atomic: original tables and package untouched ---- */
{
  const workbook = seededWorkbook()
  applyOperations(workbook, [{
    op: 'set',
    sheet: 'Data',
    range: 'F1:G3',
    values: [['Region', 'Code'], ['North', 'N1'], ['South', 'S2']],
  }])
  applyTable(workbook, 'Data', { range: 'A1:C4', table: 'SalesTable' })
  applyTable(workbook, 'Data', { range: 'F1:G3', table: 'OtherTable' })
  let before = snapshot(workbook, 'Data')

  // overlap with an existing table
  assert.throws(
    () => applyTable(workbook, 'Data', { range: 'C2:E5', table: 'NewTable' }),
    error => error.code === 'TABLE_RANGE_OVERLAP',
  )
  assertNoMutation(workbook, 'Data', before)

  // case-insensitive duplicate name (same sheet, and globally via another sheet)
  assert.throws(
    () => applyTable(workbook, 'Data', { range: 'A8:B9', table: 'salestable' }),
    error => error.code === 'TABLE_NAME_CONFLICT',
  )
  assertNoMutation(workbook, 'Data', before)
  const secondSheet = workbook.addSheet('Second', 1)
  applyOperations(workbook, [{
    op: 'set', sheet: 'Second', range: 'A1:B2', values: [['Key', 'Value'], ['k', 'v']],
  }])
  const secondTable = applyTable(workbook, 'Second', { range: 'A1:B2', table: 'SecondTable' })
  assert.equal(secondTable.changed, true)
  before = snapshot(workbook, 'Data')
  assert.throws(
    () => applyTable(workbook, 'Data', { range: 'A8:B9', table: 'secondtable' }),
    error => error.code === 'TABLE_NAME_CONFLICT',
  )
  assertNoMutation(workbook, 'Data', before)
  void secondSheet

  // invalid table names
  for (const name of ['1Table', 'My Table', 'A1', 'R1C1', 'R', 'C', '', 'Bad-Name']) {
    assert.throws(
      () => applyTable(workbook, 'Data', { range: 'A8:B9', table: name }),
      error => error.code === 'INVALID_TABLE_NAME',
      `name ${JSON.stringify(name)} should be rejected`,
    )
    assertNoMutation(workbook, 'Data', before)
  }

  // invalid ranges
  for (const range of ['A:B', '1:2', 'not-a-range', 'Second!A1:B2']) {
    assert.throws(
      () => applyTable(workbook, 'Data', { range, table: 'NewTable' }),
      error => error.code === 'INVALID_RANGE',
      `range ${JSON.stringify(range)} should be rejected`,
    )
    assertNoMutation(workbook, 'Data', before)
  }
  assert.throws(
    () => applyTable(workbook, 'Data', { table: 'NewTable' }),
    error => error.code === 'INVALID_OPERATION',
  )
  assertNoMutation(workbook, 'Data', before)

  // empty / duplicate headers
  assert.throws(
    () => applyTable(workbook, 'Data', { range: 'A8:B9', table: 'NewTable' }),
    error => error.code === 'INVALID_TABLE_HEADER' && /empty/.test(error.message),
  )
  assertNoMutation(workbook, 'Data', before)
  applyOperations(workbook, [{
    op: 'set', sheet: 'Data', range: 'A8:B9', values: [['Name', 'name'], ['a', 1]],
  }])
  before = snapshot(workbook, 'Data')
  assert.throws(
    () => applyTable(workbook, 'Data', { range: 'A8:B9', table: 'NewTable' }),
    error => error.code === 'INVALID_TABLE_HEADER' && /duplicate/.test(error.message),
  )
  assertNoMutation(workbook, 'Data', before)

  // totalsFunctions without showTotals, and showTotals without a totals row
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'update', table: 'SalesTable', totalsFunctions: { Qty: 'sum' } }),
    error => error.code === 'INVALID_OPERATION',
  )
  assertNoMutation(workbook, 'Data', before)
  applyOperations(workbook, [{
    op: 'set', sheet: 'Data', range: 'A11:B11', values: [['OnlyHeader', 'Two']],
  }])
  before = snapshot(workbook, 'Data')
  assert.throws(
    () => applyTable(workbook, 'Data', { range: 'A11:B11', table: 'OneRow', showTotals: true }),
    error => error.code === 'INVALID_TABLE_RANGE',
  )
  assertNoMutation(workbook, 'Data', before)
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'update', table: 'SalesTable', range: 'A1:C6' }),
    error => error.code === 'INVALID_OPERATION',
  )
  assertNoMutation(workbook, 'Data', before)
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'resize', table: 'SalesTable' }),
    error => error.code === 'INVALID_OPERATION',
  )
  assertNoMutation(workbook, 'Data', before)

  // resize rejects duplicate/blank headers and overlapping tables atomically
  applyOperations(workbook, [{ op: 'set', sheet: 'Data', range: 'D1', values: [['Name']] }])
  before = snapshot(workbook, 'Data')
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'resize', table: 'SalesTable', range: 'A1:D4' }),
    error => error.code === 'INVALID_TABLE_HEADER' && /duplicate/.test(error.message),
  )
  assertNoMutation(workbook, 'Data', before)
  applyOperations(workbook, [{ op: 'clear', sheet: 'Data', range: 'D1' }])
  before = snapshot(workbook, 'Data')
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'resize', table: 'SalesTable', range: 'A1:D4' }),
    error => error.code === 'INVALID_TABLE_HEADER' && /empty/.test(error.message),
  )
  assertNoMutation(workbook, 'Data', before)
  applyOperations(workbook, [{ op: 'set', sheet: 'Data', range: 'D1', values: [['Note']] }])
  before = snapshot(workbook, 'Data')
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'resize', table: 'SalesTable', range: 'A1:G4' }),
    error => error.code === 'TABLE_RANGE_OVERLAP',
  )
  assertNoMutation(workbook, 'Data', before)

  // rename / delete validation errors leave both tables intact
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'rename', table: 'SalesTable', name: 'othertable' }),
    error => error.code === 'TABLE_NAME_CONFLICT',
  )
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'rename', table: 'SalesTable', name: 'Bad Name' }),
    error => error.code === 'INVALID_TABLE_NAME',
  )
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'rename', table: 'SalesTable' }),
    error => error.code === 'INVALID_OPERATION',
  )
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'rename', table: 'Missing', name: 'ValidName' }),
    error => error.code === 'TABLE_NOT_FOUND',
  )
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'delete', table: 'Missing' }),
    error => error.code === 'TABLE_NOT_FOUND',
  )
  assert.throws(
    () => applyTable(workbook, 'Data', { action: 'explode', table: 'SalesTable' }),
    error => error.code === 'INVALID_OPERATION',
  )
  assertNoMutation(workbook, 'Data', before)

  const { reopened } = saveAndReopen(workbook, ['Data', 'Second'])
  assert.equal(reopened.hasPart('xl/tables/table3.xml'), true, 'the table on Second survives')
  assert.equal(reopened.hasPart('xl/tables/table4.xml'), false, 'failed create attempts never allocate a part')
  assert.deepEqual(
    listTables(reopened, reopened.requireWorksheet('Data')).map(table => table.displayName).sort(),
    ['OtherTable', 'SalesTable'],
  )
  assert.equal(attr(tableRootOf(reopened, 'xl/tables/table1.xml'), 'name'), 'SalesTable')
}

/* fixture: update and delete an existing Excel-created table ------------- */
{
  const fixture = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
  const workbook = openWorkbook(fixture, { filePath: 'rich.xlsx' })
  const update = applyTable(workbook, 'Sales', {
    action: 'update',
    table: 'SalesTable',
    style: 'TableStyleLight1',
    showRowStripes: false,
    showColumnStripes: true,
  })
  assert.equal(update.changed, true)
  assert.equal(update.table.range, 'A2:G22')
  assert.deepEqual(update.table.columns, ['Region', 'Product', 'Units', 'Unit price', 'Total', 'Date', 'Share'])
  assert.equal(update.table.autoFilter, 'A2:G22')
  const updated = saveAndReopen(workbook, ['Sales'])
  assert.equal(updated.reopened.featureCounts().charts, 2)
  assert.equal(updated.reopened.featureCounts().comments, 2)
  assert.equal(updated.reopened.featureCounts().tables, 1)
  const salesTableRoot = tableRootOf(updated.reopened, 'xl/tables/table1.xml')
  assert.equal(attr(child(salesTableRoot, 'tableStyleInfo'), 'name'), 'TableStyleLight1')
  assert.equal(attr(child(salesTableRoot, 'tableStyleInfo'), 'showRowStripes'), '0')
  assert.equal(attr(child(salesTableRoot, 'tableStyleInfo'), 'showColumnStripes'), '1')
  const salesValues = read(updated.reopened, 'Sales', 'A2:G6')
  assert.equal(salesValues.values[0][0], 'Region')
  assert.equal(salesValues.layout.autoFilter, 'A2:G22')

  const deleting = openWorkbook(fixture, { filePath: 'rich.xlsx' })
  const deleted = applyTable(deleting, 'Sales', { action: 'delete', table: 'SalesTable' })
  assert.equal(deleted.changed, true)
  assert.equal(deleted.removed.partName, 'xl/tables/table1.xml')
  const result = saveAndReopen(deleting, ['Sales'])
  assert.equal(result.reopened.hasPart('xl/tables/table1.xml'), false)
  assert.equal(result.reopened.featureCounts().charts, 2)
  assert.equal(result.reopened.featureCounts().comments, 2)
  assert.equal(result.reopened.featureCounts().tables, 0)
  const salesSheet = result.reopened.requireWorksheet('Sales')
  const remainingTypes = new Set(relationshipsOf(result.reopened, salesSheet).map(relation => relation.type.split('/').pop()))
  assert.equal(remainingTypes.has('table'), false)
  assert.equal(remainingTypes.has('drawing'), true)
  assert.equal(remainingTypes.has('comments'), true)
  assert.equal(remainingTypes.has('hyperlink'), true)
  const salesRoot = result.reopened.getSheetDoc(salesSheet).children.find(node => node.type === 'element')
  assert.equal(child(salesRoot, 'tableParts'), undefined)
  assert.deepEqual(listTables(result.reopened, salesSheet), [])
  fs.writeFileSync(new URL('tables-fixture-deleted.xlsx', outputDir), result.saved.buffer)
}

console.log('advanced table operation tests passed')
