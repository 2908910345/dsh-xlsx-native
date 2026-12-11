/**
 * Regression tests for the silent-failure fixes:
 *
 * 1. writing a value into a merged range's hidden member is refused;
 * 2. clear:"all" together with a style keeps the style;
 * 3. unhiding a column that had no width/style really unhides it;
 * 4. renaming a sheet rewrites formulas, defined names, validation formulas,
 *    hyperlinks and chart series instead of leaving #REF! behind;
 * 5. changing a value marks the workbook for recalculation;
 * 6. comment counts are found in xl/comments1.xml;
 * 7. styleDetail:"full" returns an absolute descriptor;
 * 8. dryRun reports the current version, not the hypothetical one;
 * 9. a no-op operation does not rewrite the file;
 * 10. an empty formula is rejected instead of writing an empty <f/>;
 * 11. an oversized set block is refused instead of looping for minutes.
 */

import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { performEdit, applyOperations } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { child, removeChild } from '../src/excel/xml.js'
import { rewriteSheetReferences } from '../src/excel/refs.js'
import { inspectWorkbook, readWorkbookRange } from '../src/excel/read.js'
import { versionOf } from '../src/excel/fsutil.js'

const here = path.dirname(fileURLToPath(import.meta.url))
const output = path.join(here, 'output')
fs.mkdirSync(output, { recursive: true })

function fixture(name, target) {
  const destination = path.join(output, target)
  fs.copyFileSync(path.join(here, 'fixtures', name), destination)
  return destination
}

function open(filePath) {
  const buffer = fs.readFileSync(filePath)
  const workbook = openWorkbook(buffer, { filePath })
  const file = { path: filePath, bytes: buffer.length, version: versionOf(buffer), extension: 'xlsx' }
  return { workbook, file, buffer }
}

function readRange(filePath, args) {
  const { workbook, file } = open(filePath)
  return readWorkbookRange(workbook, args, file)
}

function sheetText(filePath, sheetName) {
  const { workbook } = open(filePath)
  const sheet = workbook.listSheets().find(item => item.name === sheetName)
  return workbook.sheetText(sheet)
}

function partText(filePath, partName) {
  const { workbook } = open(filePath)
  return workbook.getPart(partName).toString('utf8')
}

/* 1 — merged cells ---------------------------------------------------- */
{
  const file = fixture('rich.xlsx', 'fix-merge.xlsx')
  const before = fs.readFileSync(file)
  await assert.rejects(
    performEdit({
      filePath: file,
      backup: false,
      operations: [{ op: 'set', sheet: 'Sales', range: 'B1', values: [['hidden member']] }],
    }),
    /merged range/u,
  )
  assert.ok(fs.readFileSync(file).equals(before), 'a refused write must not touch the file')
  const anchored = await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'set', sheet: 'Sales', range: 'A1', values: [['Anchored title']] }],
  })
  assert.equal(anchored.ok, true)
  assert.equal(readRange(file, { sheet: 'Sales', range: 'A1' }).values[0][0], 'Anchored title')

  // A block that only fills the anchor is fine, and unmerging first unlocks the
  // other members.
  await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'set', sheet: 'Sales', range: 'A1:G1', values: [['Header', null, null, null, null, null, null]] }],
  })
  await performEdit({
    filePath: file,
    backup: false,
    operations: [
      { op: 'unmerge', sheet: 'Sales', range: 'A1:G1' },
      { op: 'set', sheet: 'Sales', range: 'B1', values: [['after unmerge']] },
    ],
  })
  assert.equal(readRange(file, { sheet: 'Sales', range: 'B1' }).values[0][0], 'after unmerge')
  console.log('merged-cell guard passed')
}

/* 2 — clear:"all" keeps a requested style ------------------------------ */
{
  const file = fixture('simple.xlsx', 'fix-clear.xlsx')
  await performEdit({
    filePath: file,
    backup: false,
    operations: [{
      op: 'set',
      sheet: 'Data',
      cells: [{ ref: 'A1', value: 'styled', clear: 'all', style: { bold: true, bgColor: '#FFFF00' } }],
    }],
  })
  const result = readRange(file, { sheet: 'Data', range: 'A1', styleDetail: 'compact' })
  assert.equal(result.values[0][0], 'styled')
  const description = Object.values(result.styleDefs ?? {})[0]
  assert.equal(description?.font?.bold, true, 'clear:"all" must not drop the requested style')
  assert.ok(description?.fill, 'clear:"all" must apply the requested fill')
  console.log('clear-all style passed')
}

/* 3 — unhiding a hidden-only column ------------------------------------ */
{
  const file = fixture('rich.xlsx', 'fix-columns.xlsx')
  await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'column', sheet: 'Sales', columns: 'F', hidden: true }],
  })
  assert.equal(readRange(file, { sheet: 'Sales', range: 'A1:F1' }).layout.columns.F.hidden, true)
  await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'column', sheet: 'Sales', columns: 'F', hidden: false }],
  })
  const layout = readRange(file, { sheet: 'Sales', range: 'A1:F1' }).layout
  assert.equal(layout.columns?.F?.hidden, undefined, 'unhiding must remove the hidden flag')
  console.log('column unhide passed')
}

/* 4 — rename rewrites references --------------------------------------- */
{
  // The rewriter is the core of the rename fix; pin its boundaries first.
  assert.equal(rewriteSheetReferences("'Sales'!A1", 'Sales', 'New Name'), "'New Name'!A1")
  assert.equal(rewriteSheetReferences('Sales!A1', 'Sales', 'Sales2'), 'Sales2!A1')
  assert.equal(rewriteSheetReferences('Sales2!A1', 'Sales', 'New Name'), 'Sales2!A1')
  assert.equal(rewriteSheetReferences('[book.xlsx]Sales!A1', 'Sales', 'New Name'), '[book.xlsx]Sales!A1')
  assert.equal(rewriteSheetReferences('"Sales!A1"&Sales!B1', 'Sales', 'Other'), '"Sales!A1"&Other!B1')
  assert.equal(rewriteSheetReferences('sales!A1', 'Sales', 'Other'), 'Other!A1')
  assert.equal(rewriteSheetReferences('Sales!A1', 'Sales', 'sales'), 'Sales!A1', 'a case-only rename keeps the text')

  const file = fixture('rich.xlsx', 'fix-rename.xlsx')
  await performEdit({
    filePath: file,
    backup: false,
    operations: [
      { op: 'set', sheet: 'Sales', cells: [{ ref: 'H2', formula: '=Sales!C3' }, { ref: 'H3', formula: '=SUM(Sales!C3:C4)' }] },
    ],
  })
  const renamed = await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'sheet', action: 'rename', name: 'Sales', newName: 'Sales 2026' }],
  })
  assert.equal(renamed.ok, true)
  assert.ok(renamed.warnings.some(warning => /rewrote \d+ reference/u.test(warning)))

  const formulas = readRange(file, { sheet: 'Sales 2026', range: 'H2:H3', include: ['formulas'] }).formulas
  assert.equal(formulas.H2, "='Sales 2026'!C3")
  assert.equal(formulas.H3, "=SUM('Sales 2026'!C3:C4)")

  const { workbook } = open(file)
  const names = Object.fromEntries(workbook.getDefinedNames().map(item => [item.name, item.text]))
  assert.equal(names.TotalSales, "'Sales 2026'!$E$3:$E$22")
  assert.equal(names.NorthOnly, "OFFSET('Sales 2026'!$A$3,0,0,20,7)")
  assert.equal(names['_xlnm._FilterDatabase'], "'Sales 2026'!$A$2:$G$22")
  assert.equal(names.LocalRate, "'Sales 2026'!$D$2")
  assert.equal(workbook.featureCounts().charts, 2, 'charts must survive a rename')

  const chart = partText(file, 'xl/charts/chart1.xml')
  assert.ok(chart.includes("'Sales 2026'!$B$3"), 'chart series must be repointed')
  assert.ok(chart.includes('Sales by row'), 'chart titles must not be rewritten')
  assert.ok(!chart.includes("'Sales'!"), 'no stale series reference may remain')
  // Reverting the name in the serialized chart must reproduce the original
  // bytes: the rename only rewrites formula text, it does not reshape charts.
  const originalChart = open(path.join(here, 'fixtures', 'rich.xlsx')).workbook.getPart('xl/charts/chart1.xml').toString('utf8')
  assert.equal(chart.replaceAll("'Sales 2026'", "'Sales'"), originalChart)
  console.log('rename rewrite passed')
}

/* 4b — rename followed by an edit in the same transaction ---------------- */
{
  const file = fixture('rich.xlsx', 'fix-rename-edit.xlsx')
  const applied = await performEdit({
    filePath: file,
    backup: false,
    operations: [
      { op: 'sheet', action: 'rename', name: 'Sales', newName: 'Renamed' },
      { op: 'set', sheet: 'Renamed', range: 'H5', values: [['after rename']] },
    ],
  })
  assert.equal(applied.ok, true)
  assert.equal(applied.diff[0].sheet, 'Renamed', 'the diff must use the final sheet name')
  assert.equal(readRange(file, { sheet: 'Renamed', range: 'H5' }).values[0][0], 'after rename')

  // Two renames in one transaction must chain: the second pass has to see the
  // document the first pass rewrote, not the original bytes.
  const chained = fixture('rich.xlsx', 'fix-rename-chain.xlsx')
  await performEdit({
    filePath: chained,
    backup: false,
    operations: [
      { op: 'sheet', action: 'rename', name: 'Sales', newName: 'S1' },
      { op: 'sheet', action: 'rename', name: 'S1', newName: 'S2' },
    ],
  })
  const chainedChart = partText(chained, 'xl/charts/chart1.xml')
  assert.ok(chainedChart.includes("'S2'!"), 'a chained rename must reach the chart series')
  assert.ok(!chainedChart.includes("'S1'!"), 'no intermediate name may survive')
  console.log('rename-then-edit passed')
}

/* 5 — value edits mark the workbook for recalculation ------------------ */
{
  // Every fixture ships with calcPr fullCalcOnLoad="1", so the flag has to be
  // removed first; otherwise the assertion would pass for free.
  const withoutCalcPr = () => {
    const workbook = openWorkbook(fs.readFileSync(path.join(here, 'fixtures', 'rich.xlsx')), { filePath: 'x.xlsx' })
    const calcPr = child(workbook.workbookRoot, 'calcPr')
    if (calcPr !== undefined) removeChild(workbook.workbookRoot, calcPr)
    workbook.markXmlDirty(workbook.workbookPath, workbook.workbookDoc)
    return workbook
  }
  const workbookXmlOf = workbook => openWorkbook(workbook.save().buffer, { filePath: 'saved.xlsx' })
    .getPart('xl/workbook.xml').toString('utf8')

  const valueWorkbook = withoutCalcPr()
  applyOperations(valueWorkbook, [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[13]] }], { recalc: true })
  const valueXml = workbookXmlOf(valueWorkbook)
  assert.match(valueXml, /fullCalcOnLoad="1"/u, 'changing a value must request a full recalculation')
  assert.match(valueXml, /forceFullCalc="1"/u)

  const styleWorkbook = withoutCalcPr()
  applyOperations(styleWorkbook, [{ op: 'style', sheet: 'Sales', range: 'C3', style: { numFmt: '0.00' } }], { recalc: true })
  assert.ok(
    !/fullCalcOnLoad/u.test(workbookXmlOf(styleWorkbook)),
    'a style-only edit must not request a recalculation',
  )
  console.log('recalculation flag passed')
}

/* 6 — comment counts ---------------------------------------------------- */
{
  const { workbook } = open(path.join(here, 'fixtures', 'rich.xlsx'))
  assert.equal(workbook.featureCounts().comments, 2, 'xl/comments1.xml must be counted')
  console.log('comment count passed')
}

/* 7 — styleDetail:"full" ------------------------------------------------ */
{
  const file = path.join(here, 'fixtures', 'rich.xlsx')
  const compact = readRange(file, { sheet: 'Sales', range: 'A1', styleDetail: 'compact' })
  const full = readRange(file, { sheet: 'Sales', range: 'A1', styleDetail: 'full' })
  const compactDescription = Object.values(compact.styleDefs)[0]
  const fullDescription = Object.values(full.styleDefs)[0]
  assert.equal(compactDescription.numFmt, undefined, 'a compact description omits defaults')
  assert.equal(typeof fullDescription.numFmt, 'string', 'a full description reports the number format')
  assert.equal(fullDescription.font.name, 'Arial')
  assert.equal(fullDescription.font.bold, true)
  assert.equal(fullDescription.align, 'center')
  assert.equal(fullDescription.valign, 'center')
  assert.equal(fullDescription.locked, true)
  assert.equal(fullDescription.wrap, false)
  console.log('styleDetail full passed')
}

/* 8 — dryRun version ---------------------------------------------------- */
{
  const file = fixture('rich.xlsx', 'fix-dryrun.xlsx')
  const before = fs.readFileSync(file)
  const current = versionOf(before)
  const dry = await performEdit({
    filePath: file,
    dryRun: true,
    operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[12]] }],
  })
  assert.equal(dry.dryRun, true)
  assert.equal(dry.version, current, 'dryRun must report the on-disk version')
  assert.equal(dry.bytes, before.length)
  assert.notEqual(dry.wouldBeVersion, current)
  assert.ok(fs.readFileSync(file).equals(before), 'dryRun must not write')

  const applied = await performEdit({
    filePath: file,
    backup: false,
    expectVersion: dry.version,
    operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[12]] }],
  })
  assert.equal(applied.ok, true)
  assert.equal(applied.version, dry.wouldBeVersion)
  console.log('dryRun version passed')
}

/* 9 — no-op operations ------------------------------------------------ */
{
  const file = fixture('rich.xlsx', 'fix-noop.xlsx')
  const before = fs.readFileSync(file)
  const freeze = await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'freeze', sheet: 'Sales', cell: 'B3' }],
  })
  assert.equal(freeze.unchanged, true, 'freezing an already frozen pane is a no-op')
  const same = await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'set', sheet: 'Sales', range: 'C3', values: [[10]] }],
  })
  assert.equal(same.unchanged, true, 'writing the value that is already there is a no-op')
  const filter = await performEdit({
    filePath: file,
    backup: false,
    operations: [{ op: 'autofilter', sheet: 'Sales', range: 'A2:G22' }],
  })
  assert.equal(filter.unchanged, true, 're-applying the same auto filter is a no-op')
  assert.ok(fs.readFileSync(file).equals(before), 'no-op edits must not rewrite the file')
  console.log('no-op detection passed')
}

/* 10/11 — rejected operations leave the file alone ---------------------- */
{
  const file = fixture('rich.xlsx', 'fix-guards.xlsx')
  const before = fs.readFileSync(file)
  await assert.rejects(
    performEdit({ filePath: file, backup: false, operations: [{ op: 'set', sheet: 'Sales', cells: [{ ref: 'C3', formula: '=' }] }] }),
    /empty after removing/u,
  )
  await assert.rejects(
    performEdit({
      filePath: file,
      backup: false,
      operations: [{ op: 'set', sheet: 'Sales', range: 'A1:XFD1048576', values: [['x']] }],
    }),
    /at most 200000 cells/u,
  )
  assert.ok(fs.readFileSync(file).equals(before), 'rejected operations must not touch the file')
  console.log('input guards passed')
}

console.log('fix regression tests passed')
