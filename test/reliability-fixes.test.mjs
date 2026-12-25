import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { registerTools } from '../src/tools.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { evaluateWorkbook } from '../src/excel/evaluate.js'
import { applyOperations } from '../src/excel/edit.js'
import { emptyWorkbookBuffer } from '../src/excel/create.js'
import { qualityWorkbook } from '../src/excel/quality.js'
import { encodePng } from '../src/excel/png.js'
import { rewriteSheetMappings, rewriteSheetReferences } from '../src/excel/refs.js'

const workdir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-reliability-'))
let officeKit
const definitions = []
const ctx = {
  tools: { register(definition) { definitions.push(definition); return () => {} } },
  get(name) {
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    if (name === 'officeKit') return officeKit
    return undefined
  },
}
registerTools(ctx, { locale: 'en', visualMode: 'off', audit: false, backup: false })
const tool = name => definitions.find(item => item.name === name)
const exec = { signal: new AbortController().signal, name: 'test' }
const evaluateFile = file => evaluateWorkbook(openWorkbook(fs.readFileSync(file), { filePath: file }))
const valueOf = (file, sheet, ref) => {
  const evaluated = evaluateFile(file)
  return evaluated.calculated.find(entry => entry.sheet === sheet && entry.ref === ref)?.value
}

/* explicit write targeting and committed/staged semantics ------------------ */
{
  const file = path.join(workdir, 'target.xlsx')
  await tool('xlsx_create').execute({
    path: file,
    sheets: ['使用说明', '输入'],
    operations: [
      { op: 'set', sheet: '使用说明', range: 'A1', values: [['说明']] },
      { op: 'set', sheet: '输入', range: 'A1', values: [['输入']] },
    ],
  }, exec)
  const before = fs.readFileSync(file)
  const failed = await tool('xlsx_edit').execute({
    path: file,
    operations: [
      { op: 'set', sheet: '输入', range: 'B2', values: [[1]] },
      { op: 'set', range: 'B2', values: [[42]] },
    ],
  }, exec)
  assert.equal(failed.ok, false)
  assert.equal(failed.error.code, 'INVALID_OPERATION')
  assert.equal(failed.applied, false)
  assert.equal(failed.committed, false)
  assert.equal(failed.rolledBack, true)
  assert.equal(failed.executedOperations.length, 0)
  assert.equal(failed.stagedOperations.length, 1)
  assert.match(failed.error.message + (failed.error.detail ?? ''), /explicit sheet/i)
  assert.ok(fs.readFileSync(file).equals(before), 'a rejected target does not write anything')
  const topLevel = await tool('xlsx_edit').execute({
    path: file,
    sheet: '输入',
    operations: [{ op: 'set', sheet: '输入', range: 'B2', values: [[42]] }],
  }, exec)
  assert.equal(topLevel.ok, false)
  assert.equal(topLevel.error.code, 'INVALID_ARGUMENT')
  assert.match(topLevel.error.message, /top-level sheet/i)
  assert.equal(topLevel.committed, false)
  assert.equal(topLevel.rolledBack, false, 'nothing was staged before the preflight rejection')
  assert.equal(topLevel.phase, 'preflight')
  assert.ok(fs.readFileSync(file).equals(before))
  const missingFirst = await tool('xlsx_edit').execute({
    path: file,
    operations: [{ op: 'set', range: 'D4', values: [[1]] }],
  }, exec)
  assert.equal(missingFirst.ok, false)
  assert.equal(missingFirst.rolledBack, false)
  assert.equal(missingFirst.phase, 'preflight')
  assert.deepEqual(missingFirst.stagedOperations, [])
  assert.deepEqual(missingFirst.executedOperations, [])
  const staleVersion = await tool('xlsx_edit').execute({
    path: file,
    expectVersion: 'not-the-current-version',
    operations: [{ op: 'set', sheet: '输入', range: 'B2', values: [[1]] }],
  }, exec)
  assert.equal(staleVersion.ok, false)
  assert.equal(staleVersion.error.code, 'VERSION_CONFLICT')
  assert.equal(staleVersion.committed, false)
  assert.equal(staleVersion.rolledBack, false)
  assert.equal(staleVersion.phase, 'preflight')
  assert.ok(fs.readFileSync(file).equals(before))
  const committed = await tool('xlsx_edit').execute({
    path: file,
    operations: [{ op: 'set', sheet: '输入', range: 'B2', values: [[42]] }],
  }, exec)
  assert.equal(committed.ok, true)
  assert.equal(committed.applied, true)
  assert.equal(committed.committed, true)
  assert.equal(committed.executedOperations.length, 1)
  assert.equal(committed.executedOperations[0].sheet, '输入')
  assert.equal(committed.committedOperations.length, 1)
}

/* cross-sheet stale caches are invalidated; calculate covers the workbook -- */
{
  const file = path.join(workdir, 'cache.xlsx')
  await tool('xlsx_create').execute({
    path: file,
    sheets: ['Input', 'Calc'],
    operations: [
      { op: 'set', sheet: 'Input', range: 'A1', values: [[1]] },
      { op: 'set', sheet: 'Calc', range: 'A1:A2', formulas: [['=Input!A1*2'], ['=SUM(A1:A1)+1']] },
    ],
  }, exec)
  const warm = await tool('xlsx_edit').execute({
    path: file, calculateAll: true, operations: [{ op: 'set', sheet: 'Input', range: 'A1', values: [[1]] }],
  }, exec)
  assert.equal(warm.calculation.cached, 2)
  const invalidate = await tool('xlsx_edit').execute({
    path: file, operations: [{ op: 'set', sheet: 'Input', range: 'A1', values: [[5]] }],
  }, exec)
  assert.equal(invalidate.ok, true)
  assert.ok(invalidate.invalidatedFormulaCaches >= 2)
  const staleRead = await tool('xlsx_read').execute({ path: file, sheet: 'Calc', range: 'A1:A2', include: ['formulas', 'calculation'] }, exec)
  assert.deepEqual(staleRead.values, [[null], [null]], 'stale dependent caches are removed rather than served as current values')
  assert.deepEqual(staleRead.formulaCache.stale, [])
  assert.deepEqual(staleRead.formulaCache.missing.sort(), ['A1', 'A2'])
  const recalculated = await tool('xlsx_edit').execute({
    path: file, calculate: true, operations: [{ op: 'set', sheet: 'Input', range: 'A1', values: [[7]] }],
  }, exec)
  assert.equal(recalculated.ok, true)
  assert.equal(recalculated.calculation.cached, 2)
  assert.equal(recalculated.calculation.sheets.find(entry => entry.sheet === 'Calc').cached, 2)
  assert.equal(valueOf(file, 'Calc', 'A1'), 14)
  assert.equal(valueOf(file, 'Calc', 'A2'), 15)
  const fresh = await tool('xlsx_read').execute({ path: file, sheet: 'Calc', range: 'A1:A2', include: ['calculation'] }, exec)
  assert.deepEqual(fresh.values, [[14], [15]])
  assert.deepEqual(fresh.formulaCache.stale, [])
}

/* cache invalidation: nested names, structured refs and presentation-only edits */
{
  const nestedFile = path.join(workdir, 'nested-names.xlsx')
  await tool('xlsx_create').execute({
    path: nestedFile, sheets: ['Input', 'Calc'], operations: [
      { op: 'set', sheet: 'Input', range: 'A1', values: [[2]] },
      { op: 'set', sheet: 'Calc', range: 'B1', formulas: [['=Alias*1']] },
      { op: 'defineName', name: 'Base', refersTo: 'Input!$A$1' },
      { op: 'defineName', name: 'Alias', refersTo: 'Base' },
    ],
  }, exec)
  const nestedWarm = await tool('xlsx_edit').execute({
    path: nestedFile, calculateAll: true, operations: [{ op: 'set', sheet: 'Input', range: 'A1', values: [[2]] }],
  }, exec)
  assert.equal(nestedWarm.ok, true, JSON.stringify(nestedWarm.error ?? nestedWarm))
  assert.equal(nestedWarm.calculation.cached, 1)
  const nestedEdit = await tool('xlsx_edit').execute({
    path: nestedFile, operations: [{ op: 'set', sheet: 'Input', range: 'A1', values: [[5]] }],
  }, exec)
  assert.ok(nestedEdit.invalidatedFormulaCaches >= 1, 'a formula using a nested defined name is invalidated')
  const nestedRead = await tool('xlsx_read').execute({ path: nestedFile, sheet: 'Calc', range: 'B1' }, exec)
  assert.equal(nestedRead.values[0][0], null, 'stale cache behind a nested name is removed')
  const nestedCalc = await tool('xlsx_calc').execute({ path: nestedFile, engine: 'builtin' }, exec)
  assert.equal(nestedCalc.calculated.find(entry => entry.sheet === 'Calc' && entry.ref === 'B1')?.value, 5)

  const tableFile = path.join(workdir, 'structured-cache.xlsx')
  await tool('xlsx_create').execute({
    path: tableFile, sheets: ['Data'], operations: [
      { op: 'set', sheet: 'Data', range: 'A1:B3', values: [['Region', 'Amount'], ['East', 1], ['West', 2]] },
      { op: 'table', action: 'create', sheet: 'Data', name: 'SalesTable', range: 'A1:B3' },
      { op: 'set', sheet: 'Data', range: 'C1', formulas: [['=SUM(SalesTable[Amount])']] },
    ],
  }, exec)
  const tableWarm = await tool('xlsx_edit').execute({
    path: tableFile, calculateAll: true, operations: [{ op: 'set', sheet: 'Data', range: 'B2', values: [[1]] }],
  }, exec)
  assert.equal(tableWarm.ok, true, JSON.stringify(tableWarm.error ?? tableWarm))
  assert.equal(tableWarm.calculation.cached, 1)
  const tableEdit = await tool('xlsx_edit').execute({
    path: tableFile, operations: [{ op: 'set', sheet: 'Data', range: 'B2', values: [[10]] }],
  }, exec)
  assert.ok(tableEdit.invalidatedFormulaCaches >= 1, 'structured table references force conservative cache invalidation')
  const tableRead = await tool('xlsx_read').execute({ path: tableFile, sheet: 'Data', range: 'C1' }, exec)
  assert.equal(tableRead.values[0][0], null, 'stale cache behind a table reference is removed')
  const tableCalc = await tool('xlsx_calc').execute({ path: tableFile, engine: 'builtin' }, exec)
  assert.equal(tableCalc.calculated.find(entry => entry.sheet === 'Data' && entry.ref === 'C1')?.value, 12)

  const layoutFile = path.join(workdir, 'layout-cache.xlsx')
  await tool('xlsx_create').execute({
    path: layoutFile, sheets: ['S'], operations: [
      { op: 'set', sheet: 'S', range: 'A1', values: [[2]] },
      { op: 'set', sheet: 'S', range: 'B1', formulas: [['=A1*2']] },
    ],
  }, exec)
  const layoutWarm = await tool('xlsx_edit').execute({
    path: layoutFile, calculateAll: true, operations: [{ op: 'set', sheet: 'S', range: 'A1', values: [[2]] }],
  }, exec)
  assert.equal(layoutWarm.calculation.cached, 1)
  const widthOnly = await tool('xlsx_edit').execute({
    path: layoutFile, operations: [{ op: 'column', sheet: 'S', columns: 'A', width: 24 }],
  }, exec)
  assert.equal(widthOnly.ok, true)
  assert.equal(widthOnly.invalidatedFormulaCaches ?? 0, 0, 'changing column width must not invalidate formula caches')
  const layoutRead = await tool('xlsx_read').execute({ path: layoutFile, sheet: 'S', range: 'B1' }, exec)
  assert.equal(layoutRead.values[0][0], 4, 'a presentation-only change leaves valid cached results visible')
}

/* built-in array semantics and a deeper supported dependency chain --------- */
{
  const file = path.join(workdir, 'arrays.xlsx')
  await tool('xlsx_create').execute({
    path: file, sheets: ['Ops'], operations: [
      { op: 'set', sheet: 'Ops', range: 'A1:A4', values: [['x'], [2], [null], [4]] },
      { op: 'set', sheet: 'Ops', range: 'C1:C3', formulas: [
        ['=SUMPRODUCT(--(A1:A4<>""))'],
        ['=SUMPRODUCT(MAX(A1:A4))'],
        ['=SUMPRODUCT((A1:A4<>"")*1)'],
      ] },
    ],
  }, exec)
  const calc = await tool('xlsx_calc').execute({ path: file, engine: 'builtin', filter: 'calculated' }, exec)
  const value = ref => calc.calculated.find(entry => entry.ref === ref)?.value
  assert.equal(value('C1'), 3)
  assert.equal(value('C2'), 4)
  assert.equal(value('C3'), 3)
  const chain = openWorkbook(emptyWorkbookBuffer('Chain'), { filePath: 'chain.xlsx' })
  applyOperations(chain, [{ op: 'set', sheet: 'Chain', range: 'A1:A300', formulas: Array.from({ length: 300 }, (_, i) => [i === 299 ? '1' : `A${i + 2}+1`]) }], { recalc: false })
  const deep = evaluateWorkbook(chain)
  assert.equal(deep.unsupported.length, 0)
  assert.equal(deep.calculated.find(entry => entry.ref === 'A1')?.value, 300)

  const leak = openWorkbook(emptyWorkbookBuffer('Leak'), { filePath: 'leak.xlsx' })
  applyOperations(leak, [
    { op: 'set', sheet: 'Leak', range: 'A1:A3', values: [[1], [2], [3]] },
    { op: 'set', sheet: 'Leak', range: 'B1:B3', formulas: [
      ['=SUM(A1:A3*1)'], ['=SUM((A1:A3>1)*1)'], ['=A1:A3*1'],
    ] },
    { op: 'set', sheet: 'Leak', range: 'C1', formulas: [['=SUM(A1:A3)']] },
  ], { recalc: false })
  const leakEval = evaluateWorkbook(leak)
  assert.equal(leakEval.calculated.find(entry => entry.ref === 'C1')?.value, 6, 'ordinary aggregates still work')
  for (const ref of ['B1', 'B2', 'B3']) {
    const calculated = leakEval.calculated.find(entry => entry.ref === ref)
    const unsupported = leakEval.unsupported.find(entry => entry.ref === ref)
    assert.ok(calculated?.value?.error || unsupported, `${ref} must fail honestly, not return ${JSON.stringify(calculated?.value)}`)
    assert.notEqual(calculated?.value, 0)
    assert.notEqual(calculated?.value, null)
  }
}

/* 3-D references, structured reference reports and atomic swap ------------- */
{
  const file = path.join(workdir, 'rename.xlsx')
  await tool('xlsx_create').execute({
    path: file, sheets: ['A', 'B', 'C'], operations: [
      { op: 'set', sheet: 'A', range: 'A1', values: [[1]] },
      { op: 'set', sheet: 'B', range: 'A1', values: [[2]] },
      { op: 'set', sheet: 'C', range: 'A1', values: [[3]] },
      { op: 'set', sheet: 'C', range: 'B1', formulas: [['=SUM(A:C!A1)']] },
    ],
  }, exec)
  const first = await tool('xlsx_edit').execute({ path: file, operations: [{ op: 'sheet', action: 'rename', name: 'A', newName: 'Start' }] }, exec)
  assert.equal(first.ok, true)
  assert.equal(first.referenceChanges.length, 1)
  assert.deepEqual({ sheet: first.referenceChanges[0].sheet, ref: first.referenceChanges[0].ref, before: first.referenceChanges[0].before, after: first.referenceChanges[0].after }, { sheet: 'C', ref: 'B1', before: 'SUM(A:C!A1)', after: 'SUM(Start:C!A1)' })
  assert.equal(first.referenceChangeSummary.references, 1)
  const last = await tool('xlsx_edit').execute({ path: file, operations: [{ op: 'sheet', action: 'rename', name: 'C', newName: 'End' }] }, exec)
  assert.equal(last.ok, true)
  const lastRead = await tool('xlsx_read').execute({ path: file, sheet: 'End', range: 'B1', include: ['formulas'] }, exec)
  assert.equal(lastRead.formulas.B1, '=SUM(Start:End!A1)')
  const after = openWorkbook(fs.readFileSync(file), { filePath: file })
  const formula = after.sheetText(after.findSheet('End'))
  assert.match(formula, /SUM\(Start:End!A1\)/)

  const swapFile = path.join(workdir, 'swap.xlsx')
  await tool('xlsx_create').execute({
    path: swapFile, sheets: ['A', 'B'], operations: [
      { op: 'set', sheet: 'A', range: 'A1:C1', values: [[1, null, null]] },
      { op: 'set', sheet: 'B', range: 'A1', values: [[2]] },
      { op: 'set', sheet: 'A', range: 'C1', formulas: [['=B!A1']] },
      { op: 'set', sheet: 'B', range: 'C1', formulas: [['=A!A1']] },
    ],
  }, exec)
  const swapped = await tool('xlsx_edit').execute({ path: swapFile, operations: [{ op: 'sheet', action: 'swap', sheets: ['A', 'B'] }] }, exec)
  assert.equal(swapped.ok, true)
  assert.equal(swapped.referenceChanges.length, 2)
  assert.ok(swapped.warnings.some(warning => /swapping/u.test(warning)))
  assert.ok(swapped.referenceChanges.every(change => change.kind === 'cellFormula'))
  assert.equal(valueOf(swapFile, 'A', 'C1'), 1)
  assert.equal(valueOf(swapFile, 'B', 'C1'), 2)

  assert.equal(
    rewriteSheetReferences("SUM('Sheet A:Sheet C'!A1)", 'Sheet A', 'New A'),
    "SUM('New A:Sheet C'!A1)",
  )
  assert.equal(
    rewriteSheetReferences("SUM('Sheet A:Sheet C'!A1)", 'Sheet C', 'End'),
    "SUM('Sheet A:End'!A1)",
  )
  assert.equal(
    rewriteSheetReferences("SUM('Bob''s:Sheet C'!A1)", "Bob's", "Bob's 2"),
    "SUM('Bob''s 2:Sheet C'!A1)",
  )
  assert.equal(
    rewriteSheetReferences('SUM(A:C!A1)', 'A', 'New A'),
    "SUM('New A:C'!A1)",
  )
  assert.equal(
    rewriteSheetReferences("SUM('[Book.xlsx]Sheet A:Sheet C'!A1)", 'Sheet C', 'End'),
    "SUM('[Book.xlsx]Sheet A:Sheet C'!A1)",
    'external-workbook 3-D references are not local sheet references',
  )
  assert.equal(
    rewriteSheetMappings("SUM('Sheet A:Sheet C'!A1)", [{ oldName: 'Sheet A', newName: 'Sheet C' }, { oldName: 'Sheet C', newName: 'Sheet A' }]),
    "SUM('Sheet C:Sheet A'!A1)",
  )
}

/* null/formula-string semantics warnings ---------------------------------- */
{
  const file = path.join(workdir, 'semantics.xlsx')
  const created = await tool('xlsx_create').execute({
    path: file, sheets: ['S'], operations: [
      { op: 'set', sheet: 'S', range: 'A1:B1', values: [['=1+1', '=2+2']] },
      { op: 'set', sheet: 'S', range: 'C1', values: [['=3+3']], valueType: 'text' },
    ],
  }, exec)
  assert.equal(created.ok, true)
  assert.ok(created.warnings.some(warning => /starting with "=" were stored as text/u.test(warning)))
  const read = await tool('xlsx_read').execute({ path: file, sheet: 'S', range: 'A1:C1', include: ['formulas'] }, exec)
  assert.deepEqual(read.values[0], ['=1+1', '=2+2', '=3+3'])
  assert.equal(read.formulas, undefined)
  const nullFile = path.join(workdir, 'nulls.xlsx')
  await tool('xlsx_create').execute({ path: nullFile, sheets: ['S'], operations: [{ op: 'set', sheet: 'S', range: 'A1:B1', values: [['keep', 'keep']] }] }, exec)
  await tool('xlsx_edit').execute({ path: nullFile, operations: [{ op: 'set', sheet: 'S', cells: [{ ref: 'A1', value: null }] }] }, exec)
  await tool('xlsx_edit').execute({ path: nullFile, operations: [{ op: 'set', sheet: 'S', range: 'B1', values: [[null]] }] }, exec)
  const cells = await tool('xlsx_read').execute({ path: nullFile, sheet: 'S', range: 'A1:B1' }, exec)
  assert.deepEqual(cells.values, [[null, 'keep']])
}

/* advisory findings do not veto; unverified coverage still does ------------- */
{
  const wb = openWorkbook(emptyWorkbookBuffer('A'), { filePath: 'quality.xlsx' })
  applyOperations(wb, [
    { op: 'set', sheet: 'A', range: 'A1:A4', formulas: [['=B1*2'], ['=B2*2'], ['=B3*3'], ['=B4*2']] },
    { op: 'set', sheet: 'A', range: 'B1:B4', values: [[1], [2], [3], [4]] },
  ], { recalc: false })
  const quality = qualityWorkbook(wb)
  assert.equal(quality.findings.some(item => item.code === 'FORMULA_INCONSISTENCY' && item.gate === false), true)
  assert.equal(quality.summary.advisory > 0, true)
  assert.equal(quality.status, 'pass')
  assert.equal(quality.readyToDeliver, true, 'advisory outliers alone do not block delivery')
}

/* Office engine is authoritative; visual views are explicit and bounded --- */
{
  const file = path.join(workdir, 'office.xlsx')
  await tool('xlsx_create').execute({
    path: file, sheets: ['Data'], operations: [
      { op: 'set', sheet: 'Data', range: 'A1:A4', values: [[1], ['text'], [null], [4]] },
      { op: 'set', sheet: 'Data', range: 'C1', formulas: [['=SUMPRODUCT(IF(A1:A4>0,A1:A4,0))']] },
    ],
  }, exec)
  officeKit = undefined
  const builtin = await tool('xlsx_analyze').execute({ path: file, mode: 'delivery', engine: 'builtin' }, exec)
  assert.equal(builtin.ok, true)
  assert.equal(builtin.delivery.formulaEngine.used, 'builtin')
  assert.equal(builtin.delivery.checks.formulaErrors.engine, 'builtin')
  assert.equal(builtin.delivery.checks.formulaErrors.status, 'warn')
  assert.ok(builtin.delivery.findings.some(item => item.code === 'FORMULA_ERROR' && item.engine === 'builtin' && item.severity === 'warn' && item.gate === true))
  assert.equal(builtin.delivery.findings.some(item => item.code === 'FORMULA_ERROR' && item.severity === 'block'), false)
  assert.ok(builtin.delivery.notChecked.some(item => /unconfirmed/u.test(item)))
  const fallback = await tool('xlsx_analyze').execute({ path: file, mode: 'delivery' }, exec)
  assert.equal(fallback.delivery.formulaEngine.used, 'builtin')
  assert.ok(fallback.delivery.formulaEngine.fallbackReason)

  const pixels = new Uint8Array(8 * 6 * 4).fill(255)
  const png = encodePng({ width: 8, height: 6, data: pixels })
  let recalcCalls = 0
  let renderCalls = 0
  officeKit = {
    async recalculate() {
      recalcCalls++
      return { path: file, bytes: fs.statSync(file).size, missingFonts: [] }
    },
    async renderImages(request) {
      renderCalls++
      return { images: [{ png, width: 8, height: 6, sheet: request.sheet, range: request.range }], pageCount: 1, dpi: request.dpi ?? 120, missingFonts: [] }
    },
  }
  const auto = await tool('xlsx_analyze').execute({
    path: file, mode: 'delivery', visual: true,
    visualViews: [{ sheet: 'Data', range: 'A1:C4' }, { sheet: 'Data', range: 'C1:C1' }],
  }, exec)
  assert.equal(auto.ok, true, JSON.stringify(auto.error ?? auto))
  assert.equal(recalcCalls, 1)
  assert.equal(auto.delivery.formulaEngine.used, 'office', JSON.stringify(auto.delivery.formulaEngine))
  assert.equal(auto.delivery.checks.formulaErrors.engine, 'office')
  assert.equal(auto.delivery.checks.formulaErrors.status, 'pass')
  assert.equal(auto.delivery.findings.some(item => item.code === 'FORMULA_ERROR' && item.severity === 'block'), false)
  assert.notEqual(auto.delivery.status, 'block')
  assert.equal(auto.delivery.checks.visual.renderedViews, 2)
  assert.equal(auto.delivery.checks.visual.views.length, 2)
  assert.equal(renderCalls, 2)
}

console.log('reliability fixes tests passed')
