import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { performCreate } from '../src/excel/create.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { analyzeWorkbook } from '../src/excel/analyze.js'
import { analyzeSheetLayout, recommendedColumnWidths } from '../src/excel/layout.js'

const workdir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-analyze-options-'))

const analysisFile = path.join(workdir, 'constants.xlsx')
await performCreate({
  filePath: analysisFile,
  overwrite: true,
  sheets: ['Data', '汇总', 'Narrow', 'Wide'],
  operations: [
    {
      op: 'set',
      sheet: 'Data',
      cells: [
        { ref: 'A1', value: 10 },
        { ref: 'B1', formula: '=A1*0.005' },
        { ref: 'B2', formula: '=A1*1.05' },
        { ref: 'B3', formula: '=A1*0.005+1.05' },
        { ref: 'B4', formula: '=A1+2' },
        { ref: 'B5', formula: '=A1*0.005' },
      ],
    },
    {
      op: 'set',
      sheet: '汇总',
      cells: [{ ref: 'B5', formula: '=Data!A1*1.05' }],
    },
    {
      op: 'set',
      sheet: 'Narrow',
      cells: [
        { ref: 'A1', value: 1234567890123 },
        { ref: 'B1', value: '这是一段需要更宽列的较长文本' },
      ],
    },
    {
      op: 'set',
      sheet: 'Wide',
      cells: [{ ref: 'A1', value: 1234567890123 }],
    },
    { op: 'column', sheet: 'Wide', columns: 'A', width: 40 },
  ],
})

const bytes = fs.readFileSync(analysisFile)
const workbook = openWorkbook(bytes, { filePath: analysisFile })

const findFormula = (analysis, sheet, ref) => analysis.dependencies.formulas.find(entry => entry.sheet === sheet && entry.ref === ref)
const findConstant = (analysis, sheet, ref) => analysis.hardcoded.formulaConstants.find(entry => entry.sheet === sheet && entry.ref === ref)

/* 1. Default: all formula literals are reported --------------------------- */
const baseline = analyzeWorkbook(workbook, { maxEntries: 50, maxIssues: 50 })
assert.equal(baseline.summary.formulaCells, 6)
assert.equal(baseline.summary.formulaConstants, 6)
assert.equal(baseline.summary.numericLiteralCount, 7)
assert.equal(baseline.summary.ignoredFormulaConstants, 0)
assert.equal(baseline.summary.ignoredNumericLiteralCount, 0)
assert.equal(baseline.hardcoded.formulaConstants.length, 6)
assert.equal(baseline.hardcoded.formulaConstantsCount, 6)
assert.equal(baseline.hardcoded.ignoredFormulaConstants, 0)
assert.equal(baseline.hardcoded.ignoredNumericLiteralCount, 0)
assert.deepEqual(baseline.constantFilter, { ignoreConstantValues: [], ignoreConstantBelow: null, ignoreConstantCells: [] })
assert.deepEqual(findConstant(baseline, 'Data', 'B1').constants, [0.005])
assert.deepEqual(findConstant(baseline, 'Data', 'B2').constants, [1.05])
assert.deepEqual(findConstant(baseline, 'Data', 'B3').constants, [0.005, 1.05])
assert.deepEqual(findConstant(baseline, 'Data', 'B4').constants, [2])
assert.deepEqual(findConstant(baseline, 'Data', 'B5').constants, [0.005])
assert.deepEqual(findConstant(baseline, '汇总', 'B5').constants, [1.05])
assert.equal(findFormula(baseline, 'Data', 'B1').hasNumericConstant, true)

/* 2. ignoreConstantValues ignores only exact literal values --------------- */
const byValue = analyzeWorkbook(workbook, { maxEntries: 50, maxIssues: 50, ignoreConstantValues: [0.005] })
assert.deepEqual(byValue.constantFilter, { ignoreConstantValues: [0.005], ignoreConstantBelow: null, ignoreConstantCells: [] })
assert.equal(byValue.summary.formulaConstants, 4)
assert.equal(byValue.summary.numericLiteralCount, 4)
assert.equal(byValue.summary.ignoredFormulaConstants, 3)
assert.equal(byValue.summary.ignoredNumericLiteralCount, 3)
assert.equal(byValue.hardcoded.formulaConstantsCount, 4)
assert.equal(byValue.hardcoded.ignoredFormulaConstants, 3)
assert.equal(byValue.hardcoded.ignoredNumericLiteralCount, 3)
assert.equal(byValue.hardcoded.formulaConstants.length, byValue.summary.formulaConstants)
assert.equal(byValue.hardcoded.formulaConstants.some(entry => entry.sheet === 'Data' && entry.ref === 'B1'), false)
assert.equal(byValue.hardcoded.formulaConstants.some(entry => entry.sheet === 'Data' && entry.ref === 'B5'), false)
assert.deepEqual(findConstant(byValue, 'Data', 'B2').constants, [1.05])
assert.deepEqual(findConstant(byValue, 'Data', 'B3').constants, [1.05])
assert.deepEqual(findConstant(byValue, 'Data', 'B4').constants, [2])
assert.deepEqual(findConstant(byValue, '汇总', 'B5').constants, [1.05])
const valueIgnoredB1 = findFormula(byValue, 'Data', 'B1')
assert.equal(valueIgnoredB1.hasNumericConstant, undefined, 'fully ignored formula is not flagged')
assert.deepEqual(valueIgnoredB1.references, [{ sheet: 'Data', ref: 'A1', kind: 'cell', crossSheet: false }], 'references are unchanged')
assert.equal(findFormula(byValue, 'Data', 'B3').hasNumericConstant, true)
assert.equal(byValue.dependencies.referenceCount, baseline.dependencies.referenceCount)
assert.equal(byValue.dependencies.crossSheetReferenceCount, baseline.dependencies.crossSheetReferenceCount)
assert.deepEqual(byValue.dependencies.functionUsage, baseline.dependencies.functionUsage)
assert.deepEqual(byValue.dependencies.dependents, baseline.dependencies.dependents)
assert.deepEqual(byValue.layout, baseline.layout)

/* 3. ignoreConstantBelow ignores literals below the absolute threshold ---- */
const byBelow = analyzeWorkbook(workbook, { maxEntries: 50, maxIssues: 50, ignoreConstantBelow: 0.01 })
assert.deepEqual(byBelow.constantFilter, { ignoreConstantValues: [], ignoreConstantBelow: 0.01, ignoreConstantCells: [] })
assert.equal(byBelow.summary.formulaConstants, 4)
assert.equal(byBelow.summary.numericLiteralCount, 4)
assert.equal(byBelow.summary.ignoredFormulaConstants, 3)
assert.equal(byBelow.summary.ignoredNumericLiteralCount, 3)
assert.equal(byBelow.hardcoded.formulaConstantsCount, 4)
assert.equal(byBelow.hardcoded.ignoredFormulaConstants, 3)
assert.equal(byBelow.hardcoded.ignoredNumericLiteralCount, 3)
assert.equal(findConstant(byBelow, 'Data', 'B1'), undefined)
assert.deepEqual(findConstant(byBelow, 'Data', 'B3').constants, [1.05])
assert.deepEqual(findConstant(byBelow, 'Data', 'B2').constants, [1.05])
assert.deepEqual(findConstant(byBelow, 'Data', 'B4').constants, [2])
assert.deepEqual(findConstant(byBelow, '汇总', 'B5').constants, [1.05])
assert.equal(findFormula(byBelow, 'Data', 'B1').hasNumericConstant, undefined)
const belowTiny = analyzeWorkbook(workbook, { maxEntries: 50, ignoreConstantBelow: 0.001 })
assert.equal(belowTiny.summary.formulaConstants, baseline.summary.formulaConstants)
assert.equal(belowTiny.summary.numericLiteralCount, baseline.summary.numericLiteralCount)
assert.equal(belowTiny.hardcoded.ignoredFormulaConstants, 0)
assert.equal(belowTiny.hardcoded.ignoredNumericLiteralCount, 0)

/* 4. ignoreConstantCells excludes cell formulas (sheet optional) ---------- */
const bySheetCell = analyzeWorkbook(workbook, { maxEntries: 50, maxIssues: 50, ignoreConstantCells: ['汇总!B5'] })
assert.deepEqual(bySheetCell.constantFilter, { ignoreConstantValues: [], ignoreConstantBelow: null, ignoreConstantCells: ['汇总!B5'] })
assert.equal(bySheetCell.summary.formulaConstants, 5)
assert.equal(bySheetCell.summary.numericLiteralCount, 6)
assert.equal(bySheetCell.summary.ignoredFormulaConstants, 1)
assert.equal(bySheetCell.summary.ignoredNumericLiteralCount, 1)
assert.equal(bySheetCell.hardcoded.formulaConstantsCount, 5)
assert.equal(bySheetCell.hardcoded.ignoredFormulaConstants, 1)
assert.equal(bySheetCell.hardcoded.ignoredNumericLiteralCount, 1)
assert.equal(findConstant(bySheetCell, '汇总', 'B5'), undefined)
assert.ok(findConstant(bySheetCell, 'Data', 'B5'), 'other sheets are unaffected by a sheet-qualified whitelist')
const ignoredSummaryB5 = findFormula(bySheetCell, '汇总', 'B5')
assert.ok(ignoredSummaryB5)
assert.equal(ignoredSummaryB5.hasNumericConstant, undefined)
assert.deepEqual(ignoredSummaryB5.references, [{ sheet: 'Data', ref: 'A1', kind: 'cell', crossSheet: true }])
assert.equal(bySheetCell.dependencies.referenceCount, baseline.dependencies.referenceCount)
assert.equal(bySheetCell.dependencies.crossSheetReferenceCount, baseline.dependencies.crossSheetReferenceCount)
assert.deepEqual(bySheetCell.layout, baseline.layout)

const byAnySheet = analyzeWorkbook(workbook, { maxEntries: 50, ignoreConstantCells: ['B5'] })
assert.equal(byAnySheet.summary.formulaConstants, 4)
assert.equal(byAnySheet.summary.numericLiteralCount, 5)
assert.equal(byAnySheet.summary.ignoredFormulaConstants, 2)
assert.equal(byAnySheet.summary.ignoredNumericLiteralCount, 2)
assert.equal(findConstant(byAnySheet, 'Data', 'B5'), undefined)
assert.equal(findConstant(byAnySheet, '汇总', 'B5'), undefined)
assert.ok(findConstant(byAnySheet, 'Data', 'B1'))
assert.equal(findFormula(byAnySheet, 'Data', 'B5').hasNumericConstant, undefined)
assert.equal(findFormula(byAnySheet, '汇总', 'B5').hasNumericConstant, undefined)

const caseInsensitive = analyzeWorkbook(workbook, { maxEntries: 50, ignoreConstantCells: ['data!b1'] })
assert.equal(caseInsensitive.summary.formulaConstants, 5)
assert.equal(caseInsensitive.summary.numericLiteralCount, 6)
assert.equal(caseInsensitive.hardcoded.ignoredFormulaConstants, 1)
assert.equal(caseInsensitive.hardcoded.ignoredNumericLiteralCount, 1)
assert.equal(findFormula(caseInsensitive, 'Data', 'B1').hasNumericConstant, undefined)

/* 5. recommendedColumnWidths --------------------------------------------- */
const narrow = recommendedColumnWidths(workbook, 'Narrow')
const layoutNarrow = analyzeSheetLayout(workbook, workbook.findSheet('Narrow'), { printPlan: false })
assert.equal(layoutNarrow.sheet, 'Narrow')
assert.ok(layoutNarrow.narrowColumns.length > 0, 'analyzeSheetLayout keeps narrowColumns (backward compatible)')
for (const entry of layoutNarrow.narrowColumns) {
  assert.equal(typeof entry.widthChars, 'number')
  assert.equal(typeof entry.recommendedWidthChars, 'number')
  assert.equal(typeof entry.issueCount, 'number')
}
assert.ok(Array.isArray(narrow))
assert.ok(narrow.length > 0, 'narrow columns are reported')
assert.ok(narrow.some(entry => entry.column === 'A'))
assert.equal(narrow.some(entry => entry.column === 'B'), false, 'overflow-only columns are informational and are not auto-widened')
assert.ok(layoutNarrow.narrowColumns.some(entry => entry.column === 'B'), 'narrowColumns keeps all issue types for backward compatibility')
for (const entry of narrow) {
  assert.equal(typeof entry.column, 'string')
  assert.ok(entry.recommendedWidthChars > entry.currentWidthChars, 'recommended width exceeds current width')
  assert.ok(entry.issueCount >= 1)
  assert.equal(entry.deltaWidthChars, Math.round((entry.recommendedWidthChars - entry.currentWidthChars) * 100) / 100)
  const source = layoutNarrow.narrowColumns.find(item => item.column === entry.column)
  assert.ok(source)
  assert.equal(entry.currentWidthChars, source.widthChars)
  assert.equal(entry.recommendedWidthChars, source.recommendedWidthChars)
  assert.equal(entry.issueCount, source.issueCount)
}
assert.deepEqual(recommendedColumnWidths(workbook, workbook.findSheet('Narrow')), narrow, 'sheet objects are accepted')
assert.deepEqual(recommendedColumnWidths(workbook, 'Wide'), [], 'wide-enough sheet returns []')
const wideLayout = analyzeSheetLayout(workbook, workbook.findSheet('Wide'), { printPlan: false })
assert.equal(wideLayout.narrowColumns.length, 0)

fs.rmSync(workdir, { recursive: true, force: true })
console.log('analyze options tests passed', { baselineConstants: baseline.summary.formulaConstants, narrowColumns: narrow })
