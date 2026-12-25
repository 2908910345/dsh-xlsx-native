import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { registerTools } from '../src/tools.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { scanSheetCells, usedRange, readLayout } from '../src/excel/sheet.js'
import { cleanNumber } from '../src/excel/values.js'
import { evaluateWorkbook } from '../src/excel/evaluate.js'

const workdir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-complete-'))
const calls = []
const ctx = {
  tools: { register(definition) { calls.push(definition); return () => {} } },
  get(name) { if (name === 'workingDirectory') return { ensure: async () => workdir }; return undefined },
}
registerTools(ctx, { locale: 'en', visualMode: 'off', audit: false, backup: true })
const tool = name => calls.find(item => item.name === name)
const exec = { signal: new AbortController().signal, agent: undefined, name: 'test' }
const hasNegativeZero = (value, seen = new Set()) => {
  if (typeof value === 'number') return Object.is(value, -0)
  if (value === null || typeof value !== 'object' || seen.has(value)) return false
  seen.add(value)
  if (Array.isArray(value)) return value.some(entry => hasNegativeZero(entry, seen))
  return Object.values(value).some(entry => hasNegativeZero(entry, seen))
}

/* 1. -0 cleanup --------------------------------------------------------- */
assert.equal(Object.is(cleanNumber(-0), -0), false, 'cleanNumber normalizes -0')
const minusZero = path.join(workdir, 'minus-zero.xlsx')
await tool('xlsx_create').execute({ path: minusZero, sheets: ['Calc'], operations: [
  { op: 'set', sheet: 'Calc', range: 'A1', values: [[1]] },
  { op: 'set', sheet: 'Calc', range: 'B1', formulas: [['=ROUND(-0.001,2)']] },
  { op: 'set', sheet: 'Calc', range: 'C1', formulas: [['=0/0']] },
] }, exec)
const calcZero = await tool('xlsx_calc').execute({ path: minusZero, engine: 'builtin' }, exec)
assert.equal(calcZero.ok, true)
const b1 = calcZero.calculated.find(entry => entry.sheet === 'Calc' && entry.ref === 'B1')
assert.equal(b1.value, 0)
assert.equal(Object.is(b1.value, -0), false, 'round result is +0')
assert.equal(hasNegativeZero(calcZero), false, 'tool output contains no -0')

/* 2. calculateAll, per-sheet status and cache-only recalc ---------------- */
const multi = path.join(workdir, 'multi.xlsx')
await tool('xlsx_create').execute({ path: multi, sheets: ['Input', 'Calc1', 'Calc2'], operations: [
  { op: 'set', sheet: 'Input', range: 'A1', values: [[5]] },
  { op: 'set', sheet: 'Calc1', range: 'A1', formulas: [['=Input!A1*2']] },
  { op: 'set', sheet: 'Calc2', range: 'A1', formulas: [['=Calc1!A1+1']] },
] }, exec)
const multiEdit = await tool('xlsx_edit').execute({ path: multi, calculateAll: true, operations: [
  { op: 'set', sheet: 'Input', range: 'A1', values: [[10]] },
] }, exec)
assert.equal(multiEdit.ok, true)
assert.equal(multiEdit.applied, true)
assert.equal(multiEdit.executedOperations.length, 1)
const statusFor = name => multiEdit.calculation.sheets.find(entry => entry.sheet === name)
assert.equal(statusFor('Calc1').checked, 1)
assert.equal(statusFor('Calc1').cached, 1)
assert.equal(statusFor('Calc1').failed, 0)
assert.equal(statusFor('Calc2').checked, 1)
assert.equal(statusFor('Calc2').cached, 1)
const multiRead = await tool('xlsx_read').execute({ path: multi, sheet: 'Calc2', range: 'A1', include: ['formulas', 'calculation'] }, exec)
assert.equal(multiRead.values[0][0], 21, 'dependent sheet cache is recalculated and persisted by calculateAll')
assert.deepEqual(multiRead.formulaCache.missing, [])

const cacheOnly = path.join(workdir, 'cache-only.xlsx')
await tool('xlsx_create').execute({ path: cacheOnly, sheets: ['A', 'B'], operations: [
  { op: 'set', sheet: 'A', range: 'A1', values: [[5]] },
  { op: 'set', sheet: 'B', range: 'A1', formulas: [['=A!A1*3']] },
] }, exec)
const cacheOnlyEdit = await tool('xlsx_edit').execute({ path: cacheOnly, calculateAll: true, operations: [
  { op: 'set', sheet: 'A', range: 'A1', values: [[5]] },
] }, exec)
assert.equal(cacheOnlyEdit.ok, true)
assert.equal(cacheOnlyEdit.applied, true, 'cache-only recalculation still writes the workbook')
const cacheOnlyRead = await tool('xlsx_read').execute({ path: cacheOnly, sheet: 'B', range: 'A1', include: ['formulas', 'calculation'] }, exec)
assert.equal(cacheOnlyRead.values[0][0], 15, 'no-op edit with calculateAll fills missing caches')

/* 3. Auto chunking, compact layout ops, autofilter removal, autoFit ----- */
const batch = path.join(workdir, 'batch.xlsx')
await tool('xlsx_create').execute({ path: batch, sheets: ['S'], operations: [
  { op: 'set', sheet: 'S', range: 'A1:B1', values: [['Long header text that widens column A', 1]] },
] }, exec)
const manyOps = []
for (let row = 2; row <= 221; row++) manyOps.push({ op: 'row', sheet: 'S', rows: String(row), height: 18 })
manyOps.push({ op: 'row', sheet: 'S', heights: { '230': 24, '231:232': 20 } })
manyOps.push({ op: 'column', sheet: 'S', widths: { 'A': 12, 'B:C': 10 } })
manyOps.push({ op: 'style', sheet: 'S', ranges: [
  { range: 'A1:B2', style: { border: 'thin' } },
  { range: 'C1:D2', style: { bold: true } },
] })
manyOps.push({ op: 'style', sheet: 'S', range: 'F1:Z1000', style: { bgColor: '#FFFF00' } })
const bigCells = []
for (let row = 1; row <= 20050; row++) bigCells.push({ ref: `C${row}`, value: row })
manyOps.push({ op: 'set', sheet: 'S', cells: bigCells })
const batchEdit = await tool('xlsx_edit').execute({ path: batch, operations: manyOps }, exec)
assert.equal(batchEdit.ok, true, JSON.stringify(batchEdit.error ?? {}))
assert.equal(batchEdit.changes.operations, manyOps.length)
assert.ok(batchEdit.changes.cells >= 20050, 'cells array accepts more than 20000 entries')
const batchBook = openWorkbook(fs.readFileSync(batch), { filePath: batch })
const batchSheet = batchBook.findSheet('S')
const batchLayout = readLayout(batchBook.sheetText(batchSheet), { r1: 1, c1: 1, r2: 300, c2: 26 })
assert.equal(batchLayout.rows[230].height, 24)
assert.equal(batchLayout.rows[231].height, 20)
assert.equal(batchLayout.columns.A.width, 12)
assert.equal(batchLayout.columns.C.width, 10)
const filterSet = await tool('xlsx_edit').execute({ path: batch, operations: [{ op: 'autofilter', sheet: 'S', range: 'A1:B2' }] }, exec)
assert.equal(filterSet.ok, true)
const filterRemoved = await tool('xlsx_edit').execute({ path: batch, operations: [{ op: 'autofilter', sheet: 'S', remove: true }] }, exec)
assert.equal(filterRemoved.ok, true)
assert.equal(openWorkbook(fs.readFileSync(batch), { filePath: batch }).sheetText(openWorkbook(fs.readFileSync(batch), { filePath: batch }).findSheet('S')).includes('<autoFilter'), false)
const fit = path.join(workdir, 'fit.xlsx')
await tool('xlsx_create').execute({ path: fit, sheets: ['F'], operations: [
  { op: 'set', sheet: 'F', range: 'A1:B1', values: [['A very long header that should widen the first column', 'blocker']] },
  { op: 'column', sheet: 'F', columns: 'B', width: 15 },
] }, exec)
const fitEdit = await tool('xlsx_edit').execute({ path: fit, operations: [{ op: 'autoFitColumns', sheet: 'F' }] }, exec)
assert.equal(fitEdit.ok, true, JSON.stringify(fitEdit.error ?? {}))
const fitLayout = readLayout(openWorkbook(fs.readFileSync(fit), { filePath: fit }).sheetText(openWorkbook(fs.readFileSync(fit), { filePath: fit }).findSheet('F')), { r1: 1, c1: 1, r2: 5, c2: 5 })
assert.ok(Number(fitLayout.columns.A.width) > 8.43, 'autoFitColumns widens narrow columns')

/* 4. applied/executedOperations and no partial write on failure ---------- */
const guard = path.join(workdir, 'guard.xlsx')
await tool('xlsx_create').execute({ path: guard, sheets: ['G'], operations: [{ op: 'set', sheet: 'G', range: 'A1', values: [[1]] }] }, exec)
const beforeGuard = fs.readFileSync(guard)
const failedEdit = await tool('xlsx_edit').execute({ path: guard, operations: [
  { op: 'set', sheet: 'G', range: 'B1', values: [[2]] },
  { op: 'style', sheet: 'G', range: 'B1', style: { size: 0 } },
] }, exec)
assert.equal(failedEdit.ok, false)
assert.equal(failedEdit.applied, false)
assert.equal(failedEdit.committed, false)
assert.equal(failedEdit.rolledBack, true)
assert.equal(failedEdit.executedOperations.length, 0, 'failed edits do not report staged operations as executed/committed')
assert.equal(failedEdit.stagedOperations.length, 1)
assert.equal(failedEdit.stagedOperations[0].op, 'set')
assert.equal(failedEdit.error.code, 'INVALID_STYLE')
assert.ok(fs.readFileSync(guard).equals(beforeGuard), 'failed edit writes nothing')
const okEdit = await tool('xlsx_edit').execute({ path: guard, operations: [{ op: 'set', sheet: 'G', range: 'B1', values: [[3]] }] }, exec)
assert.equal(okEdit.applied, true)
assert.equal(okEdit.committed, true)
assert.equal(okEdit.executedOperations.length, 1)
assert.equal(okEdit.committedOperations.length, 1)

/* 5. xlsx_calc persist/filter/maxEntries/job --------------------------- */
const calcBookPath = path.join(workdir, 'calc.xlsx')
await tool('xlsx_create').execute({ path: calcBookPath, sheets: ['One', 'Two'], operations: [
  { op: 'set', sheet: 'One', range: 'A1:A2', values: [[2], [3]] },
  { op: 'set', sheet: 'One', range: 'B1', formulas: [['=A1*3']] },
  { op: 'set', sheet: 'One', range: 'C1', formulas: [['=ROUND(-0.001,2)']] },
  { op: 'set', sheet: 'One', range: 'D1', formulas: [['=1/0']] },
  { op: 'set', sheet: 'Two', range: 'A1', formulas: [['=One!A1+1']] },
] }, exec)
const versionBeforeCalc = (await tool('xlsx_inspect').execute({ path: calcBookPath, include: ['summary'] }, exec)).file.version
const filtered = await tool('xlsx_calc').execute({ path: calcBookPath, filter: 'errors' }, exec)
assert.equal(filtered.ok, true)
assert.equal(filtered.calculated.length, 1)
assert.deepEqual(filtered.calculated[0].value, { error: '#DIV/0!' })
const limited = await tool('xlsx_calc').execute({ path: calcBookPath, filter: 'calculated', maxEntries: 1 }, exec)
assert.equal(limited.calculated.length, 1)
assert.ok(limited.calculatedTruncated >= 1)
const persisted = await tool('xlsx_calc').execute({ path: calcBookPath, persist: true }, exec)
assert.equal(persisted.ok, true, JSON.stringify(persisted.error ?? {}))
assert.equal(persisted.persisted, true)
assert.ok(persisted.persist.cached >= 4)
const afterPersist = await tool('xlsx_inspect').execute({ path: calcBookPath, include: ['summary'] }, exec)
assert.notEqual(afterPersist.file.version, versionBeforeCalc)
const persistedRead = await tool('xlsx_read').execute({ path: calcBookPath, sheet: 'Two', range: 'A1', include: ['formulas', 'calculation'] }, exec)
assert.equal(persistedRead.values[0][0], 3, 'xlsx_calc persist writes caches back to disk')
const whatIfPersist = await tool('xlsx_calc').execute({ path: calcBookPath, persist: true, overrides: [{ sheet: 'One', ref: 'A1', value: 5 }] }, exec)
assert.equal(whatIfPersist.ok, false)
assert.equal(whatIfPersist.error.code, 'INVALID_ARGUMENT')
const jobStart = await tool('xlsx_calc').execute({ path: calcBookPath, background: true }, exec)
assert.equal(jobStart.status, 'running')
assert.ok(jobStart.job_id)
const jobDone = await tool('xlsx_job').execute({ jobId: jobStart.job_id, waitMs: 10000 }, exec)
assert.equal(jobDone.status, 'done')
assert.equal(jobDone.ok, true)

/* 6. Formula lint / sample check / dependency check + date typing -------- */
const author = path.join(workdir, 'author.xlsx')
await tool('xlsx_create').execute({ path: author, sheets: ['D', 'Chk'], operations: [{ op: 'set', sheet: 'D', range: 'A1', values: [[1]] }] }, exec)
const authorEdit = await tool('xlsx_edit').execute({ path: author, formulaLint: true, sampleCheck: 5, dependencyCheck: true, operations: [
  { op: 'set', sheet: 'D', range: 'A2', values: [['2024-01-31']] },
  { op: 'set', sheet: 'D', range: 'B2', cells: [{ ref: 'B2', value: '2024-01-31', valueType: 'text' }] },
  { op: 'set', sheet: 'D', range: 'C2', cells: [{ ref: 'C2', value: '2024-02-29', valueType: 'date' }] },
  { op: 'set', sheet: 'Chk', range: 'A1', formulas: [['=FOO(1)']] },
  { op: 'set', sheet: 'Chk', range: 'B1', formulas: [['=EDATE(D!A2,1)']] },
] }, exec)
assert.equal(authorEdit.ok, true, JSON.stringify(authorEdit.error ?? {}))
assert.equal(authorEdit.dateValues.length, 2)
assert.ok(authorEdit.warnings.some(warning => /converted 2 ISO date/u.test(warning)))
assert.equal(authorEdit.formulaLint.ok, false)
assert.ok(authorEdit.formulaLint.unsupportedFunctions.includes('FOO'))
assert.equal(authorEdit.sampleCheck.ok, false)
assert.ok(authorEdit.dependencyCheck.unsupportedFunctions.includes('FOO'))
const authorBook = openWorkbook(fs.readFileSync(author), { filePath: author })
const authorSheet = authorBook.findSheet('D')
const authorScan = scanSheetCells(authorBook.sheetText(authorSheet), usedRange(authorBook.sheetText(authorSheet)), authorBook.getSharedStrings())
assert.equal(typeof authorScan.cells.get('A2').value, 'number', 'ISO date auto-converts to a serial date')
assert.equal(authorBook.getStyles().isDateStyle(authorScan.cells.get('A2').style), true, 'auto-converted ISO date gets a date number format')
assert.equal(typeof authorScan.cells.get('B2').value, 'string', 'valueType:text keeps the ISO string')
assert.equal(typeof authorScan.cells.get('C2').value, 'number', 'valueType:date converts to serial')
const addSheetError = await tool('xlsx_edit').execute({ path: author, operations: [{ op: 'sheet', action: 'add', sheet: 'Oops' }] }, exec)
assert.equal(addSheetError.ok, false)
assert.match(addSheetError.error.message, /"name"/u)
assert.match(addSheetError.error.message, /\{"op":"sheet","action":"add","name":"Summary"\}/u)

/* 7. Structural dry-run impact, analyze filters, visual validation ------- */
const fixture = path.resolve('test/fixtures/rich.xlsx')
const fixtureBefore = fs.readFileSync(fixture)
const structuralDry = await tool('xlsx_edit').execute({ path: fixture, dryRun: true, operations: [{ op: 'deleteColumns', sheet: 'Sales', columns: 'C' }] }, exec)
assert.equal(structuralDry.ok, true, JSON.stringify(structuralDry.error ?? {}))
assert.equal(structuralDry.dryRun, true)
assert.ok(structuralDry.structuralImpact.length === 1)
assert.ok(structuralDry.structuralImpact[0].impact.formulas > 0)
assert.ok(structuralDry.structuralImpact[0].refErrors > 0)
assert.ok(structuralDry.refErrors > 0)
assert.ok(fs.readFileSync(fixture).equals(fixtureBefore))
const analyzePath = path.join(workdir, 'analyze.xlsx')
await tool('xlsx_create').execute({ path: analyzePath, sheets: ['Analyze'], operations: [
  { op: 'set', sheet: 'Analyze', range: 'A1', values: [[1]] },
  { op: 'set', sheet: 'Analyze', range: 'B1', formulas: [['=A1*0.005']] },
  { op: 'set', sheet: 'Analyze', range: 'C1', formulas: [['=A1*1.05']] },
] }, exec)
const baselineAnalysis = await tool('xlsx_analyze').execute({ path: analyzePath, include: ['hardcoded'] }, exec)
assert.equal(baselineAnalysis.hardcoded.formulaConstantsCount, 2)
const exactIgnored = await tool('xlsx_analyze').execute({ path: analyzePath, include: ['hardcoded'], ignoreConstantValues: [0.005] }, exec)
assert.equal(exactIgnored.hardcoded.formulaConstantsCount, 1)
const belowIgnored = await tool('xlsx_analyze').execute({ path: analyzePath, include: ['hardcoded'], ignoreConstantBelow: 0.01 }, exec)
assert.equal(belowIgnored.hardcoded.formulaConstantsCount, 1)
const cellIgnored = await tool('xlsx_analyze').execute({ path: analyzePath, include: ['hardcoded'], ignoreConstantCells: ['Analyze!B1'] }, exec)
assert.equal(cellIgnored.hardcoded.formulaConstantsCount, 1)
const badVisual = await tool('xlsx_visual').execute({ path: analyzePath, action: 'render', scale: 5 }, exec)
assert.equal(badVisual.ok, false)
assert.equal(badVisual.error.code, 'INVALID_ARGUMENT')

console.log('feature completion tests passed')
