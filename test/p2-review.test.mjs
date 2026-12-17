import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { performCreate } from '../src/excel/create.js'
import { performEdit } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { analyzeWorkbook } from '../src/excel/analyze.js'
import { encodePng } from '../src/excel/png.js'
import { registerTools } from '../src/tools.js'
import { XlsxError } from '../src/excel/errors.js'

const workdir = await fs.mkdtemp(path.join(os.tmpdir(), 'xlsx-p2-review-'))

/* ------------------------------------------------------------------ */
/* build the analysis workbook                                         */
/* ------------------------------------------------------------------ */

const analysisFile = path.join(workdir, 'analysis.xlsx')
const manyRows = Array.from({ length: 70 }, (_, row) => Array.from({ length: 12 }, (_, column) => row * 12 + column + 1))
await performCreate({
  filePath: analysisFile,
  overwrite: true,
  sheets: ['数据', '汇总', '版式', '多页'],
  operations: [
    {
      op: 'set',
      sheet: '数据',
      range: 'A1:C5',
      values: [
        ['项', '值', '备注'],
        ['a', 10, 'x'],
        ['b', 20, 'y'],
        ['c', 30, 'z'],
        ['d', 40, 'w'],
      ],
    },
    { op: 'set', sheet: '数据', range: 'B6', formulas: [['=SUM(B2:B5)*1.05']] },
    {
      op: 'set',
      sheet: '汇总',
      cells: [
        { ref: 'A1', value: '项' }, { ref: 'B1', value: '值' }, { ref: 'C1', value: '公式' }, { ref: 'D1', value: '来源' },
        { ref: 'A2', value: 'a' }, { ref: 'A3', value: 'b' }, { ref: 'A4', value: 'c' }, { ref: 'A5', value: 'd' },
        { ref: 'B2', formula: '=数据!B2*1.1' },
        { ref: 'B3', formula: '=数据!B3*1.1' },
        { ref: 'B4', value: 25 },
        { ref: 'B5', formula: '=数据!B4*1.1' },
        { ref: 'C2', formula: '=XLOOKUP("a",数据!A2:A5,数据!B2:B5)' },
        { ref: 'C3', formula: "='数据'!B6*2" },
        { ref: 'C4', formula: '=Missing!A1' },
        { ref: 'C5', formula: '=B5*1.05' },
        { ref: 'D2', formula: '=B2*Rate' },
        { ref: 'D3', formula: '=1+2' },
        { ref: 'D4', formula: "='[Book1.xlsx]Sheet1'!A1" },
        { ref: 'D5', formula: '=SUM(' },
      ],
    },
    { op: 'defineName', name: 'Rate', refersTo: '=0.13' },
    {
      op: 'set',
      sheet: '版式',
      cells: [
        { ref: 'A1', value: '表头文字较长' },
        { ref: 'B1', value: '占位' },
        { ref: 'A2', value: '溢出到右侧的文本' },
        { ref: 'B3', value: 1234567890123 },
        { ref: 'C4', value: '这是一段需要换行的长文本' },
        { ref: 'D5', value: '短 Text' },
      ],
    },
    { op: 'style', sheet: '版式', range: 'C4', style: { wrap: true } },
    { op: 'row', sheet: '版式', rows: '4', height: 15 },
    { op: 'column', sheet: '版式', columns: 'A', width: 5 },
    { op: 'column', sheet: '版式', columns: 'B', width: 4 },
    { op: 'column', sheet: '版式', columns: 'C', width: 6 },
    { op: 'column', sheet: '版式', columns: 'D', width: 4 },
    { op: 'set', sheet: '多页', range: 'A1:L70', values: manyRows },
    { op: 'column', sheet: '多页', columns: 'A:L', width: 18 },
    { op: 'pageSetup', sheet: '多页', orientation: 'portrait', paperSize: 9, printArea: 'A1:L70' },
  ],
})

const analysisBytes = await fs.readFile(analysisFile)
const analysisWorkbook = openWorkbook(analysisBytes, { filePath: analysisFile })

/* ------------------------------------------------------------------ */
/* static analysis                                                     */
/* ------------------------------------------------------------------ */

const analysis = analyzeWorkbook(analysisWorkbook, { maxEntries: 50, maxIssues: 50 })
assert.equal(analysis.summary.formulaCells, 12)
assert.equal(analysis.summary.externalReferences >= 1, true)
assert.equal(analysis.summary.formulaConstants >= 3, true)
assert.equal(analysis.summary.hardcodedOverrides >= 1, true)
assert.equal(analysis.summary.unsupportedFunctions.includes('XLOOKUP'), true)
assert.equal(analysis.dependencies.functionUsage.SUM, 1)
assert.equal(analysis.dependencies.functionUsage.XLOOKUP, 1)

const b2 = analysis.dependencies.formulas.find(entry => entry.sheet === '汇总' && entry.ref === 'B2')
assert.ok(b2)
assert.deepEqual(b2.references, [{ sheet: '数据', ref: 'B2', kind: 'cell', crossSheet: true }])
assert.equal(b2.hasNumericConstant, true)
const d2 = analysis.dependencies.formulas.find(entry => entry.sheet === '汇总' && entry.ref === 'D2')
assert.ok(d2)
assert.deepEqual(d2.names, ['Rate'])
assert.equal(analysis.dependencies.names.some(entry => entry.name === 'Rate' && entry.uses === 1), true)
const rateName = analysis.dependencies.definedNames.find(entry => entry.name === 'Rate')
assert.equal(rateName.refersTo, '0.13')
const missingRef = analysis.dependencies.formulas.find(entry => entry.sheet === '汇总' && entry.ref === 'C4')
assert.equal(missingRef.references[0].sheet, 'Missing')
assert.equal(missingRef.references[0].missingSheet, true)
const b6 = analysis.dependencies.formulas.find(entry => entry.sheet === '数据' && entry.ref === 'B6')
assert.deepEqual(b6.references, [{ sheet: '数据', ref: 'B2:B5', kind: 'range', crossSheet: false }])
assert.equal(analysis.dependencies.functionsUsed === undefined, true)
assert.ok(analysis.dependencies.dependents.some(entry => entry.sheet === '数据' && entry.ref === 'B2'
  && entry.dependents.some(item => item.sheet === '汇总' && item.ref === 'B2')))
assert.ok(analysis.dependencies.externalReferences.some(entry => entry.sheet === '汇总' && entry.ref === 'D4'))
const externalEntry = analysis.dependencies.formulas.find(entry => entry.sheet === '汇总' && entry.ref === 'D4')
assert.equal(externalEntry.references[0].missingSheet, true)
assert.ok(analysis.dependencies.parseErrors.some(entry => entry.sheet === '汇总' && entry.ref === 'D5'))

const constant = analysis.hardcoded.formulaConstants.find(entry => entry.sheet === '数据' && entry.ref === 'B6')
assert.deepEqual(constant.constants, [1.05])
const override = analysis.hardcoded.overrides.find(entry => entry.sheet === '汇总' && entry.ref === 'B4')
assert.ok(override)
assert.equal(override.value, 25)
assert.equal(override.kind, 'column')
assert.ok(override.formulaNeighbors.includes('B3'))
assert.ok(override.formulaNeighbors.includes('B5'))
assert.ok(analysis.hardcoded.overrides.some(entry => entry.sheet === '汇总' && entry.ref === 'D3') === false)

const layoutSheet = analysis.layout.sheets.find(entry => entry.sheet === '版式')
assert.ok(layoutSheet.issueCounts.hash >= 1)
assert.ok(layoutSheet.issueCounts.truncated >= 1)
assert.ok(layoutSheet.issueCounts.overflow >= 1)
assert.ok(layoutSheet.issueCounts.wrapClipped >= 1)
const issueTypes = new Set(layoutSheet.issues.map(issue => issue.type))
for (const type of ['hash', 'truncated', 'overflow', 'wrapClipped']) assert.equal(issueTypes.has(type), true)
const hashIssue = layoutSheet.issues.find(issue => issue.type === 'hash')
assert.equal(hashIssue.cell, 'B3')
assert.ok(hashIssue.requiredWidthChars > hashIssue.columnWidthChars)
assert.ok(layoutSheet.narrowColumns.some(entry => entry.column === 'A' && entry.issueCount >= 2))
assert.equal(layoutSheet.estimated, true)
const manyLayout = analysis.layout.sheets.find(entry => entry.sheet === '多页')
assert.ok(manyLayout.printPlan.pageCount > 1)
assert.equal(analysis.layout.sheets.find(entry => entry.sheet === '数据').printPlan.pageCount, 1)
assert.equal(analysis.layout.totalPages >= 4, true)

const onlyDeps = analyzeWorkbook(analysisWorkbook, { include: ['dependencies'] })
assert.ok(onlyDeps.dependencies)
assert.equal(onlyDeps.hardcoded, undefined)
assert.equal(onlyDeps.layout, undefined)
const onlyLayout = analyzeWorkbook(analysisWorkbook, { include: ['layout'], sheet: '版式' })
assert.equal(onlyLayout.layout.sheets.length, 1)
assert.equal(onlyLayout.layout.sheets[0].sheet, '版式')
assert.equal(onlyLayout.layout.sheets[0].printPlan, undefined)
const onlyPrint = analyzeWorkbook(analysisWorkbook, { include: ['printPlan'], sheet: '多页' })
assert.equal(onlyPrint.layout.sheets[0].sheet, '多页')
assert.ok(onlyPrint.layout.sheets[0].printPlan.pageCount > 1)
assert.equal(onlyPrint.layout.sheets[0].issueCounts, undefined)

const ranged = analyzeWorkbook(analysisWorkbook, { sheet: '数据', range: 'A1:B2' })
assert.equal(ranged.summary.formulaCells, 0)
assert.equal(ranged.scope.range, 'A1:B2')
assert.throws(
  () => analyzeWorkbook(analysisWorkbook, { range: 'A1:B2' }),
  error => error instanceof XlsxError && error.code === 'INVALID_ARGUMENT',
)
const bounded = analyzeWorkbook(analysisWorkbook, { maxEntries: 1, maxIssues: 1 })
assert.equal(bounded.dependencies.formulas.length, 1)
assert.equal(bounded.dependencies.formulasTruncated, true)
assert.equal(bounded.hardcoded.formulaConstants.length, 1)
assert.equal(bounded.hardcoded.formulaConstantsTruncated, true)
const boundedLayout = analyzeWorkbook(analysisWorkbook, { include: ['layout'], sheet: '版式', maxIssues: 1 })
assert.equal(boundedLayout.layout.sheets[0].issues.length, 1)
assert.equal(boundedLayout.layout.sheets[0].issuesTruncated, true)

/* ------------------------------------------------------------------ */
/* fake Office kit and tools                                           */
/* ------------------------------------------------------------------ */

const calcFile = path.join(workdir, 'calc.xlsx')
await performCreate({
  filePath: calcFile,
  overwrite: true,
  sheets: ['数据', '汇总'],
  operations: [
    { op: 'set', sheet: '数据', range: 'A1:B4', values: [['项', '值'], ['a', 10], ['b', 20], ['c', 30]] },
    { op: 'set', sheet: '数据', range: 'B5', formulas: [['=SUM(B2:B4)']] },
    { op: 'set', sheet: '汇总', range: 'A1:B2', values: [['项', '值'], ['a', 0]] },
    { op: 'set', sheet: '汇总', cells: [
      { ref: 'B2', formula: '=数据!B2*2' },
      { ref: 'C2', formula: '=XLOOKUP("a",数据!A2:A4,数据!B2:B4)' },
    ] },
  ],
})

// A copy with cached values for the built-in-supported formulas, used as the
// fake LibreOffice recalculated result.
const recalcResult = path.join(workdir, 'recalc-result.xlsx')
await fs.copyFile(calcFile, recalcResult)
const recalcEdit = await performEdit({
  filePath: recalcResult,
  operations: [
    { op: 'set', sheet: '数据', range: 'D1', values: [['trigger']] },
    { op: 'set', sheet: '汇总', range: 'E1', values: [['trigger']] },
  ],
  calculate: true,
})
assert.equal(recalcEdit.ok, true)
assert.ok(recalcEdit.calculation.cached > 0)
const calcOriginalBytes = await fs.readFile(calcFile)

const pixels = new Uint8Array(8 * 6 * 4).fill(255)
const fakePng = encodePng({ width: 8, height: 6, data: pixels })
const calls = { convert: 0, convertTo: 0, recalculate: 0, renderImages: 0 }
const renderRequests = []
let badPdf = false
const fakeKit = {
  async convert(request) {
    calls.convert++
    assert.equal(request.extension, 'xlsx')
    assert.equal(request.priority, 'foreground')
    return {
      pdf: badPdf ? Buffer.from('not a pdf') : Buffer.from('%PDF-1.4\n%fake pdf\n'),
      missingFonts: ['FakeFont'],
    }
  },
  async recalculate(request) {
    calls.recalculate++
    assert.equal(request.format, 'xlsx')
    const source = await request.source.read(new AbortController().signal, 10 * 1024 * 1024)
    assert.ok(source.bytes.length > 1000)
    return { path: recalcResult, bytes: (await fs.stat(recalcResult)).size, missingFonts: [] }
  },
  async renderImages(request) {
    calls.renderImages++
    renderRequests.push(request)
    return {
      images: [{ png: fakePng, width: 8, height: 6, sheet: request.sheet, range: request.range }],
      pageCount: 1,
      dpi: request.dpi ?? 144,
      missingFonts: [],
    }
  },
}
const tools = {}
const ctx = {
  tools: { register(definition) { tools[definition.name] = definition; return () => {} } },
  get(name) {
    if (name === 'officeKit') return fakeKit
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    return undefined
  },
}
registerTools(ctx, {})
const exec = { signal: new AbortController().signal, name: 'xlsx' }

/* xlsx_calc builtin vs office --------------------------------------- */
const builtinCalc = await tools.xlsx_calc.execute({ path: calcFile }, exec)
assert.equal(builtinCalc.error, undefined)
assert.equal(builtinCalc.engine, 'builtin')
assert.equal(builtinCalc.checked >= 2, true)
assert.ok(builtinCalc.unsupportedCount >= 1)
assert.match(builtinCalc.hint, /engine:"office"/u)

const officeCalc = await tools.xlsx_calc.execute({ path: calcFile, engine: 'office' }, exec)
assert.equal(officeCalc.error, undefined)
assert.equal(officeCalc.engine, 'office')
assert.equal(calls.recalculate, 1)
assert.equal(officeCalc.checked, 3)
assert.equal(officeCalc.unsupportedCount, 0)
assert.ok(officeCalc.calculated.some(entry => entry.sheet === '数据' && entry.ref === 'B5' && entry.value === 60))
assert.ok(officeCalc.calculated.some(entry => entry.sheet === '汇总' && entry.ref === 'B2' && entry.value === 20))
assert.ok(officeCalc.mismatch.some(entry => entry.sheet === '数据' && entry.ref === 'B5' && entry.cached === null && entry.computed === 60))
assert.equal(officeCalc.changedCount >= 2, true)
assert.equal(officeCalc.truncated, false)
assert.deepEqual(officeCalc.missingFonts, [])
assert.ok((await fs.readFile(calcFile)).equals(calcOriginalBytes), 'calculation never modifies the source')

const whatIf = await tools.xlsx_calc.execute({
  path: calcFile,
  engine: 'office',
  overrides: [{ sheet: '数据', ref: 'B2', value: 100 }],
}, exec)
assert.equal(whatIf.error, undefined)
assert.equal(whatIf.whatIf.changedCells, 1)
assert.equal(whatIf.whatIf.persisted, false)
assert.deepEqual(whatIf.whatIf.overrides, [{ sheet: '数据', ref: 'B2', value: 100 }])
assert.ok((await fs.readFile(calcFile)).equals(calcOriginalBytes))
const builtinWhatIf = await tools.xlsx_calc.execute({
  path: calcFile,
  overrides: [{ sheet: '数据', ref: 'B2', value: 100 }],
}, exec)
assert.equal(builtinWhatIf.error, undefined)
assert.equal(builtinWhatIf.engine, 'builtin')
assert.ok(builtinWhatIf.calculated.some(entry => entry.ref === 'B5' && entry.value === 150))

/* xlsx_analyze tool -------------------------------------------------- */
const analyzeTool = await tools.xlsx_analyze.execute({
  path: analysisFile,
  include: ['dependencies', 'hardcoded', 'layout', 'printPlan'],
  maxEntries: 30,
  maxIssues: 20,
}, exec)
assert.equal(analyzeTool.ok, true)
assert.equal(analyzeTool.file.path, analysisFile)
assert.ok(analyzeTool.file.version)
assert.ok(analyzeTool.summary.formulaCells >= 10)
assert.ok(analyzeTool.dependencies.unsupportedFunctions.includes('XLOOKUP'))
assert.ok(analyzeTool.hardcoded.overrides.some(entry => entry.ref === 'B4'))
assert.ok(analyzeTool.layout.issueTotal >= 4)
const analyzeLayoutOnly = await tools.xlsx_analyze.execute({
  path: analysisFile,
  sheet: '版式',
  include: ['layout'],
}, exec)
assert.equal(analyzeLayoutOnly.ok, true)
assert.equal(analyzeLayoutOnly.scope.sheet, '版式')
assert.equal(analyzeLayoutOnly.layout.sheets.length, 1)
assert.equal(analyzeLayoutOnly.dependencies, undefined)

/* xlsx_export --------------------------------------------------------- */
const exported = await tools.xlsx_export.execute({ path: calcFile }, exec)
assert.equal(exported.ok, true)
assert.equal(calls.convert, 1)
assert.equal(exported.format, 'pdf')
assert.equal(exported.via, 'convert')
assert.equal(exported.output, path.join(workdir, 'calc.pdf'))
assert.deepEqual(exported.missingFonts, ['FakeFont'])
assert.equal((await fs.readFile(exported.output)).subarray(0, 5).toString(), '%PDF-')
assert.ok(exported.audit)
assert.ok((await fs.readFile(calcFile)).equals(calcOriginalBytes))
const audit = await tools.xlsx_audit.execute({ tool: 'xlsx_export' }, exec)
assert.ok(audit.entries.some(entry => entry.path === exported.output && entry.action === 'export'))

const exportAgain = await tools.xlsx_export.execute({ path: calcFile }, exec)
assert.equal(exportAgain.ok, false)
assert.equal(exportAgain.error.code, 'OUTPUT_EXISTS')
const exportOverwrite = await tools.xlsx_export.execute({ path: calcFile, overwrite: true }, exec)
assert.equal(exportOverwrite.ok, true)
assert.equal(exportOverwrite.overwrite, true)
assert.ok(exportOverwrite.backup)
assert.ok(await fs.stat(exportOverwrite.backup))
const badVersion = await tools.xlsx_export.execute({ path: calcFile, expectVersion: 'deadbeefdeadbeef' }, exec)
assert.equal(badVersion.ok, false)
assert.equal(badVersion.error.code, 'VERSION_CONFLICT')
const badFormat = await tools.xlsx_export.execute({ path: calcFile, format: 'png' }, exec)
assert.equal(badFormat.ok, false)
assert.equal(badFormat.error.code, 'INVALID_ARGUMENT')
const badDestination = await tools.xlsx_export.execute({ path: calcFile, output: path.join(workdir, 'out.txt') }, exec)
assert.equal(badDestination.ok, false)
assert.equal(badDestination.error.code, 'INVALID_ARGUMENT')

badPdf = true
const badSource = path.join(workdir, 'bad-export.pdf')
const failedExport = await tools.xlsx_export.execute({ path: calcFile, output: badSource }, exec)
assert.equal(failedExport.ok, false)
assert.equal(failedExport.error.code, 'EXPORT_FAILED')
await assert.rejects(fs.stat(badSource))
badPdf = false

// PDF export fallback through OfficeKit.convertTo.
const convertToTools = {}
const convertToOutput = path.join(workdir, 'convertto.pdf')
registerTools({
  tools: { register(definition) { convertToTools[definition.name] = definition; return () => {} } },
  get(name) {
    if (name === 'officeKit') {
      return {
        async convertTo(request) {
          calls.convertTo++
          assert.equal(request.format, 'pdf')
          await fs.writeFile(convertToOutput, Buffer.from('%PDF-1.7\n%converted\n'))
          return { path: convertToOutput, bytes: 20, missingFonts: [] }
        },
      }
    }
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    return undefined
  },
}, {})
const fallbackExport = await convertToTools.xlsx_export.execute({
  path: calcFile,
  output: path.join(workdir, 'fallback.pdf'),
}, exec)
assert.equal(fallbackExport.ok, true)
assert.equal(fallbackExport.via, 'convertTo')
assert.equal(calls.convertTo, 1)
assert.equal((await fs.readFile(fallbackExport.output)).subarray(0, 5).toString(), '%PDF-')

/* xlsx_visual layout diagnostics and paginated preview ---------------- */
const renderBefore = calls.renderImages
const rendered = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '版式', action: 'render', dpi: 96 }, exec)
assert.equal(rendered.ok, true)
assert.equal(rendered.action, 'render')
assert.equal(calls.renderImages, renderBefore + 1)
assert.ok(rendered.layout.issueCounts.hash >= 1)
assert.ok(rendered.layout.issueCounts.truncated >= 1)
assert.ok(rendered.layout.printPlan.pageCount >= 1)
assert.ok(await fs.stat(rendered.images.current))

const noLayout = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '版式', action: 'render', layout: false }, exec)
assert.equal(noLayout.ok, true)
assert.equal(noLayout.layout, undefined)
const rangeLayout = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '版式', range: 'A1:B2', action: 'render' }, exec)
assert.equal(rangeLayout.layout.skipped, true)

const renderBeforePages = calls.renderImages
const pages = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '多页', pages: true, maxPages: 2, dpi: 96 }, exec)
assert.equal(pages.ok, true)
assert.equal(pages.action, 'pages')
assert.equal(pages.sheet, '多页')
assert.equal(pages.pages.length, 2)
assert.equal(pages.truncated, true)
assert.ok(pages.printPlan.pageCount > 2)
assert.equal(pages.view.renderedPages, 2)
assert.equal(calls.renderImages - renderBeforePages, 2)
for (const page of pages.pages) {
  assert.ok(page.image)
  assert.ok(await fs.stat(page.image))
  assert.ok(page.range.length > 5)
  assert.equal(renderRequests.at(-2 + pages.pages.indexOf(page)).range, page.range)
}
assert.equal(pages.images.pages.length, 2)
assert.ok(pages.layout.issueCounts)

const pageTwo = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '多页', page: 2, dpi: 96 }, exec)
assert.equal(pageTwo.ok, true)
assert.equal(pageTwo.pages.length, 1)
assert.equal(pageTwo.pages[0].page, 2)
assert.equal(pageTwo.pages[0].range, pages.pages[1].range)

const badPage = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '多页', page: 9999 }, exec)
assert.equal(badPage.ok, false)
assert.equal(badPage.error.code, 'INVALID_ARGUMENT')
const zeroPage = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '多页', page: 0 }, exec)
assert.equal(zeroPage.ok, false)
assert.equal(zeroPage.error.code, 'INVALID_ARGUMENT')
const pageAndPages = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '多页', page: 1, pages: true }, exec)
assert.equal(pageAndPages.ok, false)
assert.equal(pageAndPages.error.code, 'INVALID_ARGUMENT')
const pagesAndRange = await tools.xlsx_visual.execute({ path: analysisFile, sheet: '多页', pages: true, range: 'A1:B2' }, exec)
assert.equal(pagesAndRange.ok, false)
assert.equal(pagesAndRange.error.code, 'INVALID_ARGUMENT')

/* missing Office engine ----------------------------------------------- */
const bareTools = {}
registerTools({
  tools: { register(definition) { bareTools[definition.name] = definition; return () => {} } },
  get(name) {
    if (name === 'workingDirectory') return { ensure: async () => workdir }
    return undefined
  },
}, {})
const noOfficeCalc = await bareTools.xlsx_calc.execute({ path: calcFile, engine: 'office' }, exec)
assert.equal(noOfficeCalc.ok, false)
assert.equal(noOfficeCalc.error.code, 'OFFICE_UNAVAILABLE')
const noOfficeExport = await bareTools.xlsx_export.execute({ path: calcFile, output: path.join(workdir, 'bare.pdf') }, exec)
assert.equal(noOfficeExport.ok, false)
assert.equal(noOfficeExport.error.code, 'OFFICE_UNAVAILABLE')

console.log('p2 review tests passed')
