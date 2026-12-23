import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { performCreate } from '../src/excel/create.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { applyOperations } from '../src/excel/edit.js'
import { analyzeSheetLayout, recommendedColumnWidths, recommendedRowHeights } from '../src/excel/layout.js'
import { readLayout } from '../src/excel/sheet.js'
import { readWorkbookRange } from '../src/excel/read.js'
import { readPageSetup } from '../src/excel/page.js'
import { attr, child, children, setAttr } from '../src/excel/xml.js'
import { registerTools } from '../src/tools.js'

const workdir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-layout-wrap-'))
const longText = '这是一段比较长的中文说明，用来验证换行与行高的联动。'
function reopen(wb) {
  wb.getStyles().save()
  return openWorkbook(wb.save().buffer, { filePath: 'in-memory.xlsx' })
}
function layoutOf(wb, sheetName) {
  const sheet = wb.findSheet(sheetName)
  return readLayout(wb.sheetText(sheet), { r1: 1, c1: 1, r2: 10, c2: 10 })
}

try {
  /* 1. wrapClipped gets a row-height suggestion, not a column-width suggestion */
  const wrapFile = path.join(workdir, 'wrap.xlsx')
  await performCreate({
    filePath: wrapFile, sheets: ['Wrap'],
    operations: [
      { op: 'column', sheet: 'Wrap', columns: 'A', width: 18 },
      { op: 'set', sheet: 'Wrap', range: 'A1', values: [[longText]] },
      { op: 'style', sheet: 'Wrap', range: 'A1', style: { wrap: true, valign: 'top' } },
    ],
  })
  let wb = openWorkbook(fs.readFileSync(wrapFile), { filePath: wrapFile })
  let sheet = wb.findSheet('Wrap')
  let analysis = analyzeSheetLayout(wb, sheet, { printPlan: false })
  assert.equal(analysis.issueCounts.wrapClipped, 1)
  const wrapIssue = analysis.issues.find(issue => issue.type === 'wrapClipped')
  assert.equal(wrapIssue.cell, 'A1')
  assert.equal(wrapIssue.lines, 3)
  assert.equal(wrapIssue.requiredHeightPt, 45)
  assert.equal(wrapIssue.rowHeightPt, 15)
  assert.equal(wrapIssue.suggestedAction, 'increaseRowHeight')
  assert.deepEqual(recommendedColumnWidths(wb, sheet), [])
  assert.deepEqual(recommendedRowHeights(wb, sheet), [{ row: 1, currentHeightPt: 15, recommendedHeightPt: 45, issueCount: 1, deltaHeightPt: 30 }])
  applyOperations(wb, [{ op: 'autoFitColumns', sheet: 'Wrap' }, { op: 'autoFitRows', sheet: 'Wrap' }])
  wb = reopen(wb)
  analysis = analyzeSheetLayout(wb, wb.findSheet('Wrap'), { printPlan: false })
  assert.deepEqual(analysis.issueCounts, {})
  let layout = layoutOf(wb, 'Wrap')
  assert.equal(layout.columns.A.width, 18, 'autoFitColumns must not widen wrapped text')
  assert.equal(layout.rows[1].height, 45, 'autoFitRows gives the wrapped cell its required height')
  // An explicit auto height clears ht/customHeight and lets the diagnostic see the clip again.
  applyOperations(wb, [{ op: 'row', sheet: 'Wrap', rows: '1', height: 'auto' }])
  wb = reopen(wb)
  assert.equal(layoutOf(wb, 'Wrap').rows?.[1]?.height, undefined)
  assert.equal(analyzeSheetLayout(wb, wb.findSheet('Wrap'), { printPlan: false }).issueCounts.wrapClipped, 1)

  /* 2. autoFitRows sees a style written earlier in the same operations array */
  const inlineFile = path.join(workdir, 'inline.xlsx')
  await performCreate({
    filePath: inlineFile, sheets: ['Inline'],
    operations: [
      { op: 'column', sheet: 'Inline', columns: 'A', width: 18 },
      { op: 'set', sheet: 'Inline', range: 'A1', values: [[longText]] },
    ],
  })
  wb = openWorkbook(fs.readFileSync(inlineFile), { filePath: inlineFile })
  applyOperations(wb, [
    { op: 'style', sheet: 'Inline', range: 'A1', style: { wrap: true } },
    { op: 'autoFitRows', sheet: 'Inline', rows: '1' },
  ])
  wb = reopen(wb)
  assert.equal(layoutOf(wb, 'Inline').rows[1].height, 45)
  assert.deepEqual(analyzeSheetLayout(wb, wb.findSheet('Inline'), { printPlan: false }).issueCounts, {})
  // A fresh sheet still has dimension A1 until the transaction flushes. autoFitRows
  // must update it before analyzing data that starts farther down the sheet.
  const shiftedFile = path.join(workdir, 'shifted.xlsx')
  await performCreate({
    filePath: shiftedFile, sheets: ['Shifted'],
    operations: [
      { op: 'set', sheet: 'Shifted', range: 'A4', values: [[longText]] },
      { op: 'column', sheet: 'Shifted', columns: 'A', width: 18 },
      { op: 'style', sheet: 'Shifted', range: 'A4', style: { wrap: true } },
      { op: 'autoFitRows', sheet: 'Shifted', rows: '4' },
    ],
  })
  wb = openWorkbook(fs.readFileSync(shiftedFile), { filePath: shiftedFile })
  assert.equal(layoutOf(wb, 'Shifted').rows[4].height, 45)
  assert.deepEqual(analyzeSheetLayout(wb, wb.findSheet('Shifted'), { printPlan: false }).issueCounts, {})

  /* 3. width suggestions exclude overflow-only columns and wrapped text */
  const widthsFile = path.join(workdir, 'widths.xlsx')
  await performCreate({
    filePath: widthsFile, sheets: ['Widths'],
    operations: [
      { op: 'column', sheet: 'Widths', columns: 'A:C', width: 5 },
      { op: 'column', sheet: 'Widths', columns: 'D', width: 4 },
      { op: 'set', sheet: 'Widths', cells: [
        { ref: 'A1', value: '溢出到右边' },
        { ref: 'B3', value: '这是一段较长的文本' },
        { ref: 'C3', value: 'x' },
        { ref: 'D1', value: 1234567890123 },
      ] },
    ],
  })
  wb = openWorkbook(fs.readFileSync(widthsFile), { filePath: widthsFile })
  sheet = wb.findSheet('Widths')
  analysis = analyzeSheetLayout(wb, sheet, { printPlan: false })
  assert.equal(analysis.issueCounts.overflow, 1)
  assert.equal(analysis.issueCounts.truncated, 1)
  assert.equal(analysis.issueCounts.hash, 1)
  const widthColumns = recommendedColumnWidths(wb, sheet).map(entry => entry.column)
  assert.deepEqual(widthColumns, ['B', 'D'])
  assert.equal(analysis.widthSuggestions.some(entry => entry.column === 'A'), false)
  assert.equal(analysis.narrowColumns.some(entry => entry.column === 'A'), true, 'narrowColumns still lists every issue type')
  applyOperations(wb, [{ op: 'autoFitColumns', sheet: 'Widths' }])
  wb = reopen(wb)
  layout = layoutOf(wb, 'Widths')
  assert.equal(layout.columns.A.width, 5, 'overflow-only column stays untouched')
  assert.ok(layout.columns.B.width > 5, 'truncated column widens')
  assert.ok(layout.columns.D.width > 4, 'hash column widens')

  /* 4. merged rows, OOXML boolean spellings, style merge, validation, and centering */
  const diagFile = path.join(workdir, 'diagnostics.xlsx')
  await performCreate({
    filePath: diagFile, sheets: ['Merge', 'Bool'],
    operations: [
      { op: 'column', sheet: 'Merge', columns: 'A', width: 18 },
      { op: 'set', sheet: 'Merge', range: 'A1', values: [['这是一段需要换行的文本']] },
      { op: 'style', sheet: 'Merge', range: 'A1', style: { wrap: true } },
      { op: 'merge', sheet: 'Merge', range: 'A1:A2' },
      { op: 'column', sheet: 'Bool', columns: 'A', width: 18 },
      { op: 'set', sheet: 'Bool', range: 'A1', values: [[longText]] },
      { op: 'style', sheet: 'Bool', range: 'A1', style: { wrap: true } },
    ],
  })
  wb = openWorkbook(fs.readFileSync(diagFile), { filePath: diagFile })
  assert.equal(analyzeSheetLayout(wb, wb.findSheet('Merge'), { printPlan: false }).issueCounts.wrapClipped, undefined, 'two 15pt rows cover a two-line merged cell')
  const styleBook = wb.getStyles()
  for (const xf of children(child(styleBook.root, 'cellXfs'), 'xf')) {
    const alignment = child(xf, 'alignment')
    if (alignment !== undefined && attr(alignment, 'wrapText') === '1') setAttr(alignment, 'wrapText', 'true')
  }
  styleBook.save()
  wb = openWorkbook(wb.save().buffer, { filePath: 'bool.xlsx' })
  assert.equal(analyzeSheetLayout(wb, wb.findSheet('Bool'), { printPlan: false }).issueCounts.wrapClipped, 1)
  assert.equal(analyzeSheetLayout(wb, wb.findSheet('Bool'), { printPlan: false }).issueCounts.overflow, undefined)
  const boolRead = readWorkbookRange(wb, { sheet: 'Bool', range: 'A1' }, { path: 'x', bytes: 1, version: 'v' })
  assert.ok(Object.values(boolRead.styleDefs ?? {}).some(style => style.wrap === true))

  const richBytes = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
  wb = openWorkbook(richBytes)
  applyOperations(wb, [
    { op: 'sheet', action: 'add', name: 'StyleOps' },
    { op: 'column', sheet: 'StyleOps', columns: 'A', style: { bold: true } },
    { op: 'column', sheet: 'StyleOps', columns: 'A', style: { color: '#FF0000' } },
    { op: 'row', sheet: 'StyleOps', rows: '2', style: { italic: true } },
    { op: 'row', sheet: 'StyleOps', rows: '2', style: { size: 16 } },
    { op: 'column', sheet: 'StyleOps', columns: 'C', width: 10 },
    { op: 'set', sheet: 'StyleOps', range: 'C1', values: [['这是一段需要换行的文本']] },
    { op: 'column', sheet: 'StyleOps', columns: 'C', style: { wrap: true } },
  ])
  wb = reopen(wb)
  const opsSheet = wb.findSheet('StyleOps')
  layout = layoutOf(wb, 'StyleOps')
  const columnStyle = wb.getStyles().describe(layout.columns.A.style)
  assert.equal(columnStyle.font.bold, true, 'column style merge keeps an earlier bold')
  assert.equal(columnStyle.font.color, '#FF0000', 'column style merge applies the new color')
  const rowStyle = wb.getStyles().describe(layout.rows[2].style)
  assert.equal(rowStyle.font.italic, true, 'row style merge keeps an earlier italic')
  assert.equal(rowStyle.font.size, 16, 'row style merge applies the new size')
  assert.equal(analyzeSheetLayout(wb, opsSheet, { printPlan: false }).issueCounts.wrapClipped, 1, 'column-level wrap participates in diagnostics')
  const styledRead = readWorkbookRange(wb, { sheet: 'StyleOps', range: 'A1:C3', include: ['layout'] }, { path: 'x', bytes: 1, version: 'v' })
  for (const entry of [...Object.values(styledRead.layout.columns ?? {}), ...Object.values(styledRead.layout.rows ?? {})]) {
    if (Number.isInteger(entry.style)) assert.ok(styledRead.styleDefs?.[String(entry.style)], `style ${entry.style} referenced by layout must be described`)
  }
  applyOperations(wb, [{ op: 'column', sheet: 'StyleOps', columns: 'A', style: { italic: true }, mode: 'replace' }])
  wb = reopen(wb)
  const replaced = wb.getStyles().describe(layoutOf(wb, 'StyleOps').columns.A.style)
  assert.equal(replaced.font.italic, true)
  assert.equal(replaced.font.bold, undefined, 'replace mode starts from the default style')
  for (const style of [{ align: 'centre' }, { wrap: 'false' }, { bold: 'false' }, { borderColor: '#FF0000' }, { border: 'wiggly' }, { numFmt: 9999 }]) {
    assert.throws(
      () => applyOperations(openWorkbook(richBytes), [{ op: 'sheet', action: 'add', name: 'S' }, { op: 'style', sheet: 'S', range: 'A1', style }]),
      error => error?.code === 'INVALID_STYLE',
      `should reject ${JSON.stringify(style)}`,
    )
  }

  const centerFile = path.join(workdir, 'center.xlsx')
  await performCreate({ filePath: centerFile, sheets: ['Page'] })
  wb = openWorkbook(fs.readFileSync(centerFile), { filePath: centerFile })
  applyOperations(wb, [{ op: 'pageSetup', sheet: 'Page', centerHorizontally: true }])
  wb = reopen(wb)
  assert.equal(readPageSetup(wb, wb.findSheet('Page')).centerHorizontally, true, 'centerHorizontally works without other print flags')
  applyOperations(wb, [{ op: 'pageSetup', sheet: 'Page', centerVertically: true }])
  wb = reopen(wb)
  assert.equal(readPageSetup(wb, wb.findSheet('Page')).centerVertically, true)

  /* 5. tool-layer results carry layoutReview, and autoFitRows clears it */
  const registered = []
  const ctx = {
    tools: { register(definition) { registered.push(definition); return () => {} } },
    get(name) { return name === 'workingDirectory' ? { ensure: async () => workdir } : undefined },
  }
  registerTools(ctx, {})
  const exec = { signal: new AbortController().signal, agent: undefined, name: 'test' }
  const call = name => registered.find(definition => definition.name === name)
  const reviewFile = path.join(workdir, 'review.xlsx')
  const created = await call('xlsx_create').execute({
    path: reviewFile, sheets: ['Review'],
    operations: [
      { op: 'column', sheet: 'Review', columns: 'A', width: 18 },
      { op: 'set', sheet: 'Review', range: 'A1', values: [[longText]] },
      { op: 'style', sheet: 'Review', range: 'A1', style: { wrap: true } },
    ],
  }, exec)
  assert.equal(created.ok, true, JSON.stringify(created.error ?? {}))
  assert.equal(created.layoutReview.issueTotal, 1)
  assert.equal(created.layoutReview.issueCounts.wrapClipped, 1)
  assert.equal(created.layoutReview.sheets.find(entry => entry.sheet === 'Review').issues[0].suggestedAction, 'increaseRowHeight')
  const fitted = await call('xlsx_edit').execute({
    path: reviewFile, visual: false,
    operations: [{ op: 'autoFitRows', sheet: 'Review', rows: '1' }],
  }, exec)
  assert.equal(fitted.ok, true, JSON.stringify(fitted.error ?? {}))
  assert.equal(fitted.layoutReview.issueTotal, 0)
  const skipped = await call('xlsx_edit').execute({
    path: reviewFile, visual: false, layout: false,
    operations: [{ op: 'row', sheet: 'Review', rows: '1', height: 20 }],
  }, exec)
  assert.equal(skipped.ok, true)
  assert.equal(skipped.layoutReview, undefined)
  console.log('layout-wrap tests passed')
} finally {
  fs.rmSync(workdir, { recursive: true, force: true })
}
