import assert from 'node:assert/strict'
import { writeZip } from '../src/excel/zip.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { evaluateWorkbook } from '../src/excel/evaluate.js'
import { isoToSerial } from '../src/excel/values.js'

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
const CT_WORKBOOK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
const REL_OFFICE_DOCUMENT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
const REL_WORKSHEET = `${NS_R}/worksheet`
const REL_STYLES = `${NS_R}/styles`

function escapeXml(text) {
  return String(text)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}

/**
 * Build a minimal xlsx package in memory: content types, package rels, a
 * workbook with worksheets (plus optional defined names) and a minimal style
 * sheet. Cells are written as raw `<c>` XML so a test can control `<f>` and the
 * cached `<v>` independently.
 */
function makeWorkbook({ sheets, definedNames = [] }) {
  const names = Object.keys(sheets)
  const entries = new Map()
  const order = []
  const add = (name, text) => {
    entries.set(name, { name, data: Buffer.from(text, 'utf8'), method: 8, externalAttrs: 0 })
    order.push(name)
  }

  const overrides = [
    `<Override PartName="/xl/workbook.xml" ContentType="${CT_WORKBOOK}"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="${CT_STYLES}"/>`,
    ...names.map((name, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="${CT_WORKSHEET}"/>`),
  ]
  add('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`)

  add('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}"><Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="xl/workbook.xml"/></Relationships>`)

  const sheetElements = names.map((name, index) =>
    `<sheet name="${escapeXml(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')
  const definedElements = definedNames.map(entry =>
    `<definedName name="${escapeXml(entry.name)}"${entry.localSheetId === undefined ? '' : ` localSheetId="${entry.localSheetId}"`}>${escapeXml(entry.text)}</definedName>`)
  const definedSection = definedElements.length === 0 ? '' : `<definedNames>${definedElements.join('')}</definedNames>`

  add('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><sheets>${sheetElements}</sheets>${definedSection}<calcPr fullCalcOnLoad="1"/></workbook>`)

  const relationships = names.map((name, index) =>
    `<Relationship Id="rId${index + 1}" Type="${REL_WORKSHEET}" Target="worksheets/sheet${index + 1}.xml"/>`).join('')
  add('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">${relationships}<Relationship Id="rIdStyles" Type="${REL_STYLES}" Target="styles.xml"/></Relationships>`)

  add('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS_MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`)

  for (const [index, name] of names.entries()) {
    add(`xl/worksheets/sheet${index + 1}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>${sheets[name]}</sheetData></worksheet>`)
  }

  return openWorkbook(writeZip({ entries, order }), { filePath: 'evaluate.xlsx' })
}

/* ------------------------------------------------------------------ */
/* cell builders                                                       */
/* ------------------------------------------------------------------ */

function row(number, cells) {
  return `<row r="${number}">${cells.join('')}</row>`
}

function numberCell(ref, value) {
  return `<c r="${ref}"><v>${value}</v></c>`
}

function textCell(ref, value) {
  return `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`
}

function formulaCell(ref, expression, options = {}) {
  const type = options.cachedType === undefined ? '' : ` t="${options.cachedType}"`
  const cached = options.cached === undefined ? '' : `<v>${escapeXml(options.cached)}</v>`
  return `<c r="${ref}"${type}><f>${escapeXml(expression)}</f>${cached}</c>`
}

/* ------------------------------------------------------------------ */
/* fixture                                                             */
/* ------------------------------------------------------------------ */

const dataSheet = [
  row(1, [numberCell('A1', 10), numberCell('B1', 20), textCell('C1', 'A')]),
  row(2, [numberCell('A2', 5), numberCell('B2', 15), textCell('C2', 'B')]),
  row(3, [textCell('A3', 'text'), textCell('C3', 'C')]),
  row(4, [numberCell('A4', 2), textCell('C4', 'D')]),
].join('')

const lookupSheet = [
  row(1, [textCell('A1', 'A'), numberCell('B1', 10)]),
  row(2, [textCell('A2', 'B'), numberCell('B2', 20)]),
  row(3, [textCell('A3', 'C'), numberCell('B3', 30)]),
  row(4, [textCell('A4', 'D'), numberCell('B4', 40)]),
  row(6, [textCell('A6', 'X'), textCell('B6', 'Y'), textCell('C6', 'Z')]),
  row(7, [numberCell('A7', 1), numberCell('B7', 2), numberCell('C7', 3)]),
  row(9, [numberCell('A9', 10), textCell('B9', 'ten')]),
  row(10, [numberCell('A10', 20), textCell('B10', 'twenty')]),
  row(11, [numberCell('A11', 30), textCell('B11', 'thirty')]),
].join('')

const helperSheet = [
  row(1, [numberCell('A1', 7), textCell('B1', 'cat')]),
  row(2, [numberCell('A2', 8)]),
].join('')

const calcSheet = [
  row(1, [
    formulaCell('A1', '2+3*4^2'),
    formulaCell('B1', '1/0'),
    formulaCell('C1', '1+1', { cached: 3 }),
    formulaCell('D1', '1/0', { cachedType: 'e', cached: '#DIV/0!' }),
  ]),
  row(2, [
    formulaCell('A2', '-3^2'),
    formulaCell('B2', 'VLOOKUP("Z",Lookup!A1:B4,2)'),
    formulaCell('C2', '1+1', { cached: 2 }),
    formulaCell('D2', '1/0', { cached: 5 }),
  ]),
  row(3, [
    formulaCell('A3', '10%'),
    formulaCell('B3', 'FOO(1)'),
    formulaCell('C3', 'DATE(2024,1,15)'),
  ]),
  row(4, [
    formulaCell('A4', '(2+3)*4'),
    formulaCell('B4', '1+'),
    formulaCell('C4', 'TEXT(1234.5,"#,##0.00")'),
  ]),
  row(5, [
    formulaCell('A5', '"a"&"b"&1'),
    formulaCell('B5', 'B6'),
    formulaCell('C5', '1/3', { cached: 0.333333333333 }),
  ]),
  row(6, [
    formulaCell('A6', 'SUM(Data!A1:A4)'),
    formulaCell('B6', 'B5'),
    formulaCell('C6', '1/3', { cached: 0.5 }),
  ]),
  row(7, [
    formulaCell('A7', 'AVERAGE(Data!A1:A4)'),
    formulaCell('B7', 'Rate*2'),
    formulaCell('C7', 'SUM(Data!A1:A4)', { cached: 17 }),
  ]),
  row(8, [
    formulaCell('A8', 'MIN(Data!A1:A4)'),
    formulaCell('B8', 'SUM(RateRange)'),
    formulaCell('C8', 'COUNTIF(Data!A1:A4,"<>0")'),
  ]),
  row(9, [
    formulaCell('A9', 'MAX(Data!A1:A4)'),
    formulaCell('B9', 'Nope!A1'),
    formulaCell('C9', 'LEFT("Hello",5)', { cachedType: 'str', cached: 'Hello' }),
  ]),
  row(10, [
    formulaCell('A10', 'COUNT(Data!A1:A4)'),
    formulaCell('B10', 'IF(FALSE,1,2)'),
    formulaCell('C10', '1=1', { cachedType: 'b', cached: 1 }),
  ]),
  row(11, [
    formulaCell('A11', 'COUNTA(Data!A1:A4)'),
    formulaCell('B11', 'OR(FALSE,TRUE)'),
    formulaCell('C11', '1=1', { cachedType: 'b', cached: 0 }),
  ]),
  row(12, [
    formulaCell('A12', 'SUM(Data!A:A)'),
    formulaCell('B12', 'AND(TRUE,1)'),
  ]),
  row(13, [
    formulaCell('A13', "'My Sheet'!A1+'My Sheet'!A2"),
    formulaCell('B13', 'ISBLANK(Data!B3)'),
  ]),
  row(14, [
    formulaCell('A14', 'IF(TRUE,1,1/0)'),
    formulaCell('B14', 'ISNUMBER(Data!A3)'),
  ]),
  row(15, [
    formulaCell('A15', 'IFERROR(1/0,"x")'),
    formulaCell('B15', 'DAY(DATE(2024,1,15))'),
  ]),
  row(16, [
    formulaCell('A16', 'IFNA(1/0,"x")'),
    formulaCell('B16', 'YEAR(DATE(2024,1,15))'),
  ]),
  row(17, [
    formulaCell('A17', 'VLOOKUP("B",Lookup!A1:B4,2,FALSE)'),
    formulaCell('B17', 'MONTH(DATE(2024,1,15))'),
  ]),
  row(18, [
    formulaCell('A18', 'VLOOKUP("B",Lookup!A1:B4,2)'),
    formulaCell('B18', 'AVERAGEIF(Data!A1:A4,">2")'),
  ]),
  row(19, [
    formulaCell('A19', 'INDEX(Lookup!B1:B4,3)'),
    formulaCell('B19', 'ROUNDDOWN(1.9,0)'),
  ]),
  row(20, [
    formulaCell('A20', 'MATCH("C",Lookup!A1:A4,0)'),
    formulaCell('B20', 'REPLACE("abcdef",2,3,"X")'),
  ]),
  row(21, [
    formulaCell('A21', 'COUNTIF(Data!A1:A4,">2")'),
    formulaCell('B21', 'POWER(2,10)'),
  ]),
  row(22, [
    formulaCell('A22', 'COUNTIF(Data!C1:C4,"a*")'),
    formulaCell('B22', 'SQRT(9)'),
  ]),
  row(23, [
    formulaCell('A23', 'SUMIF(Data!A1:A4,">2",Data!B1:B4)'),
    formulaCell('B23', 'INT(-1.5)'),
  ]),
  row(24, [
    formulaCell('A24', 'COUNTIFS(Data!A1:A4,">2",Data!B1:B4,"<18")'),
    formulaCell('B24', 'ABS(-5)'),
  ]),
  row(25, [
    formulaCell('A25', 'SUMIFS(Data!B1:B4,Data!A1:A4,">2")'),
    formulaCell('B25', 'NOT(TRUE)'),
  ]),
  row(26, [formulaCell('A26', 'LEFT("Hello",2)')]),
  row(27, [formulaCell('A27', 'RIGHT("Hello",3)')]),
  row(28, [formulaCell('A28', 'MID("Hello",2,3)')]),
  row(29, [formulaCell('A29', 'SUBSTITUTE("a-b-c","-","+")')]),
  row(30, [formulaCell('A30', 'TEXTJOIN("-",TRUE,"a","","b")')]),
  row(31, [formulaCell('A31', 'LEN("Hello")')]),
  row(32, [formulaCell('A32', '1=1')]),
  row(33, [formulaCell('A33', '2<>2')]),
  row(34, [formulaCell('A34', 'COUNTBLANK(Data!B1:B4)')]),
  row(35, [formulaCell('A35', 'SUM(Data!1:1)')]),
  row(36, [formulaCell('A36', 'ROUND(2.675,2)')]),
  row(37, [formulaCell('A37', 'ROUNDUP(1.1,0)')]),
  row(38, [formulaCell('A38', 'MOD(7,3)')]),
  row(39, [formulaCell('A39', 'CONCAT("a",1)')]),
  row(40, [formulaCell('A40', 'HLOOKUP("Y",Lookup!A6:C7,2,FALSE)')]),
  row(41, [formulaCell('A41', 'VALUE("1,234.5")')]),
  row(42, [formulaCell('A42', 'TEXT(DATE(2024,1,15),"yyyy-mm-dd")')]),
  row(43, [formulaCell('A43', 'EXACT("a","A")')]),
  row(44, [formulaCell('A44', 'UPPER(TRIM("  hi  "))')]),
  row(45, [formulaCell('A45', 'IFERROR(B1,"fallback")')]),
  row(46, [formulaCell('A46', 'B1+1')]),
  row(47, [formulaCell('A47', 'VLOOKUP(25,Lookup!A9:B11,2,TRUE)')]),
  row(48, [formulaCell('A48', 'VLOOKUP(20,Lookup!A9:B11,2,-1)')]),
  row(49, [formulaCell('A49', '50%*10')]),
  row(50, [formulaCell('A50', '#REF!+1')]),
  row(51, [formulaCell('A51', '_xlfn.CONCAT("a","b")')]),
].join('')

const workbook = makeWorkbook({
  sheets: {
    Data: dataSheet,
    Lookup: lookupSheet,
    'My Sheet': helperSheet,
    Calc: calcSheet,
  },
  definedNames: [
    { name: 'Rate', text: 'Lookup!$B$2' },
    { name: 'RateRange', text: 'Lookup!$B$1:$B$4' },
  ],
})

const result = evaluateWorkbook(workbook)

/* ------------------------------------------------------------------ */
/* shape and helpers                                                   */
/* ------------------------------------------------------------------ */

assert.deepEqual(Object.keys(result).sort(), ['calculated', 'checked', 'mismatch', 'truncated', 'unsupported'])
assert.equal(result.truncated, false)
assert.equal(result.checked, result.calculated.length + result.unsupported.length)

const computed = new Map(result.calculated.map(entry => [`${entry.sheet}!${entry.ref}`, entry.value]))
const formulas = new Map(result.calculated.map(entry => [`${entry.sheet}!${entry.ref}`, entry.formula]))
const unsupported = new Map(result.unsupported.map(entry => [`${entry.sheet}!${entry.ref}`, entry.reason]))
const mismatched = new Map(result.mismatch.map(entry => [`${entry.sheet}!${entry.ref}`, entry]))

function valueOf(sheet, ref) {
  const key = `${sheet}!${ref}`
  assert.ok(computed.has(key), `expected a calculated value for ${key}`)
  return computed.get(key)
}

function assertClose(actual, expected, label) {
  assert.equal(typeof actual, 'number', `${label} should be a number, got ${JSON.stringify(actual)}`)
  assert.ok(
    Math.abs(actual - expected) <= 1e-9 * Math.max(1, Math.abs(expected)),
    `${label}: ${actual} is not within tolerance of ${expected}`,
  )
}

/* ------------------------------------------------------------------ */
/* 1. arithmetic, precedence, unary, percent, concatenation           */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A1'), 50)
assert.equal(valueOf('Calc', 'A2'), 9)
assert.equal(valueOf('Calc', 'A3'), 0.1)
assert.equal(valueOf('Calc', 'A4'), 20)
assert.equal(valueOf('Calc', 'A5'), 'ab1')
assert.equal(valueOf('Calc', 'A49'), 5)
assert.equal(valueOf('Calc', 'B10'), 2)
assert.equal(valueOf('Calc', 'A32'), true)
assert.equal(valueOf('Calc', 'A33'), false)
assert.equal(formulas.get('Calc!A1'), '=2+3*4^2')

/* ------------------------------------------------------------------ */
/* 2. aggregations over a mixed range                                 */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A6'), 17)
assertClose(valueOf('Calc', 'A7'), 17 / 3, 'AVERAGE')
assert.equal(valueOf('Calc', 'A8'), 2)
assert.equal(valueOf('Calc', 'A9'), 10)
assert.equal(valueOf('Calc', 'A10'), 3)
assert.equal(valueOf('Calc', 'A11'), 4)
assert.equal(valueOf('Calc', 'A34'), 2)
assert.equal(valueOf('Calc', 'A35'), 30)

/* ------------------------------------------------------------------ */
/* 3. cross-sheet and quoted sheet references, whole columns           */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A12'), 17)
assert.equal(valueOf('Calc', 'A13'), 15)

/* ------------------------------------------------------------------ */
/* 4. IF / IFERROR / IFNA short-circuiting                            */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A14'), 1)
assert.equal(valueOf('Calc', 'A15'), 'x')
assert.deepEqual(valueOf('Calc', 'A16'), { error: '#DIV/0!' })
assert.equal(valueOf('Calc', 'A45'), 'fallback')

/* ------------------------------------------------------------------ */
/* 5. VLOOKUP (exact + approximate), HLOOKUP, INDEX/MATCH             */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A17'), 20)
assert.equal(valueOf('Calc', 'A18'), 20)
assert.equal(valueOf('Calc', 'A19'), 30)
assert.equal(valueOf('Calc', 'A20'), 3)
assert.equal(valueOf('Calc', 'A40'), 2)
assert.equal(valueOf('Calc', 'A47'), 'twenty')
assert.equal(valueOf('Calc', 'A48'), 'twenty')

/* ------------------------------------------------------------------ */
/* 6. COUNTIF / SUMIF / AVERAGEIF / COUNTIFS / SUMIFS                 */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A21'), 2)
assert.equal(valueOf('Calc', 'A22'), 1)
assert.equal(valueOf('Calc', 'A23'), 35)
assert.equal(valueOf('Calc', 'A24'), 1)
assert.equal(valueOf('Calc', 'A25'), 35)
assert.equal(valueOf('Calc', 'B18'), 7.5)
assert.equal(valueOf('Calc', 'C8'), 4)

/* ------------------------------------------------------------------ */
/* 7. text functions and boolean comparisons                          */
/* ------------------------------------------------------------------ */

assert.equal(valueOf('Calc', 'A26'), 'He')
assert.equal(valueOf('Calc', 'A27'), 'llo')
assert.equal(valueOf('Calc', 'A28'), 'ell')
assert.equal(valueOf('Calc', 'A29'), 'a+b+c')
assert.equal(valueOf('Calc', 'A30'), 'a-b')
assert.equal(valueOf('Calc', 'A31'), 5)
assert.equal(valueOf('Calc', 'A43'), false)
assert.equal(valueOf('Calc', 'A44'), 'HI')
assert.equal(valueOf('Calc', 'B24'), 5)
assert.equal(valueOf('Calc', 'B25'), false)
assert.equal(valueOf('Calc', 'B11'), true)
assert.equal(valueOf('Calc', 'B12'), true)

/* ------------------------------------------------------------------ */
/* 8. errors, unknown functions and parse failures                    */
/* ------------------------------------------------------------------ */

assert.deepEqual(valueOf('Calc', 'B1'), { error: '#DIV/0!' })
// VLOOKUP without its 4th argument uses approximate matching, like Excel.
assert.equal(valueOf('Calc', 'B2'), 40)
assert.deepEqual(valueOf('Calc', 'B9'), { error: '#REF!' })
assert.deepEqual(valueOf('Calc', 'A50'), { error: '#REF!' })
assert.equal(valueOf('Calc', 'A51'), 'ab')
assert.deepEqual(valueOf('Calc', 'A46'), { error: '#DIV/0!' })
assert.equal(unsupported.get('Calc!B3'), 'unknown function FOO')
assert.equal(unsupported.get('Calc!B4'), 'parse error')

/* ------------------------------------------------------------------ */
/* 9. cached-value comparison                                         */
/* ------------------------------------------------------------------ */

assert.deepEqual([...mismatched.keys()].sort(), ['Calc!C1', 'Calc!C11', 'Calc!C6', 'Calc!D2'])
assert.equal(mismatched.get('Calc!C1').cached, 3)
assert.equal(mismatched.get('Calc!C1').computed, 2)
assert.equal(mismatched.get('Calc!C6').cached, 0.5)
assertClose(mismatched.get('Calc!C6').computed, 1 / 3, 'computed 1/3')
assert.equal(mismatched.get('Calc!C11').cached, false)
assert.equal(mismatched.get('Calc!C11').computed, true)
assert.equal(mismatched.get('Calc!D2').computed.error, '#DIV/0!')
assert.equal(mismatched.get('Calc!D2').cached, 5)
// Correct caches (exact, tolerance, text, boolean and matching errors) are not
// reported.
assert.ok(!mismatched.has('Calc!C2'))
assert.ok(!mismatched.has('Calc!C3'))
assert.ok(!mismatched.has('Calc!C4'))
assert.ok(!mismatched.has('Calc!C5'))
assert.ok(!mismatched.has('Calc!C7'))
assert.ok(!mismatched.has('Calc!C9'))
assert.ok(!mismatched.has('Calc!C10'))
assert.ok(!mismatched.has('Calc!D1'))

/* ------------------------------------------------------------------ */
/* 10. circular references are reported, not hung                     */
/* ------------------------------------------------------------------ */

assert.equal(unsupported.get('Calc!B5'), 'circular reference')
assert.equal(unsupported.get('Calc!B6'), 'circular reference')
assert.ok(!computed.has('Calc!B5'))
assert.ok(!computed.has('Calc!B6'))

/* ------------------------------------------------------------------ */
/* 11. dates, TEXT formatting, defined names, misc numeric functions  */
/* ------------------------------------------------------------------ */

assertClose(valueOf('Calc', 'C3'), isoToSerial('2024-01-15', false), 'DATE serial')
assert.equal(valueOf('Calc', 'C4'), '1,234.50')
assert.equal(valueOf('Calc', 'A42'), '2024-01-15')
assert.equal(valueOf('Calc', 'B7'), 40)
assert.equal(valueOf('Calc', 'B8'), 100)
assert.equal(valueOf('Calc', 'B15'), 15)
assert.equal(valueOf('Calc', 'B16'), 2024)
assert.equal(valueOf('Calc', 'B17'), 1)
assert.equal(valueOf('Calc', 'A36'), 2.68)
assert.equal(valueOf('Calc', 'A37'), 2)
assert.equal(valueOf('Calc', 'A38'), 1)
assert.equal(valueOf('Calc', 'A39'), 'a1')
assert.equal(valueOf('Calc', 'A41'), 1234.5)
assert.equal(valueOf('Calc', 'B19'), 1)
assert.equal(valueOf('Calc', 'B20'), 'aXef')
assert.equal(valueOf('Calc', 'B21'), 1024)
assert.equal(valueOf('Calc', 'B22'), 3)
assert.equal(valueOf('Calc', 'B23'), -2)
assert.equal(valueOf('Calc', 'B13'), true)
assert.equal(valueOf('Calc', 'B14'), false)

/* ------------------------------------------------------------------ */
/* 12. scope options: sheet + range, sheets, maxCells                 */
/* ------------------------------------------------------------------ */

const ranged = evaluateWorkbook(workbook, { sheet: 'Calc', range: 'A1:A5' })
assert.equal(ranged.checked, 5)
assert.equal(ranged.calculated.length, 5)
assert.equal(ranged.mismatch.length, 0)
assert.deepEqual(ranged.calculated.map(entry => entry.ref), ['A1', 'A2', 'A3', 'A4', 'A5'])

const singleSheet = evaluateWorkbook(workbook, { sheets: ['Data'] })
assert.equal(singleSheet.checked, 0)
assert.deepEqual(singleSheet.calculated, [])
assert.deepEqual(singleSheet.unsupported, [])

const narrow = evaluateWorkbook(workbook, { sheet: 'Calc', range: 'C1:C2' })
assert.equal(narrow.checked, 2)
assert.equal(narrow.mismatch.length, 1)
assert.equal(narrow.mismatch[0].ref, 'C1')

const byIndex = evaluateWorkbook(workbook, { sheet: 3, range: 'C1:C2' })
assert.equal(byIndex.mismatch.length, 1)

const capped = evaluateWorkbook(workbook, { sheet: 'Calc', maxCells: 5 })
assert.equal(capped.truncated, true)
assert.ok(capped.checked <= 5)

const unknownSheet = evaluateWorkbook(workbook, { sheet: 'Nope' })
assert.equal(unknownSheet.checked, 0)

// A reference to a missing worksheet evaluates to #REF! instead of throwing.
const refWorkbook = makeWorkbook({
  sheets: {
    Only: row(1, [formulaCell('A1', 'Missing!B2+1')]),
  },
})
const refResult = evaluateWorkbook(refWorkbook)
assert.deepEqual(refResult.calculated[0].value, { error: '#REF!' })

// The evaluator never mutates the package.
const serializedBefore = workbook.entries.get('xl/worksheets/sheet4.xml').data.toString('utf8')
evaluateWorkbook(workbook)
assert.equal(workbook.entries.get('xl/worksheets/sheet4.xml').data.toString('utf8'), serializedBefore)

/* ------------------------------------------------------------------ */
/* 13. performance: 50k literal cells plus a few hundred formulas     */
/* ------------------------------------------------------------------ */

const bulkRows = []
for (let rowNumber = 1; rowNumber <= 10_000; rowNumber++) {
  const cells = [1, 2, 3, 4, 5].map(column =>
    `<c r="${'ABCDE'[column - 1]}${rowNumber}"><v>${rowNumber * column}</v></c>`).join('')
  bulkRows.push(`<row r="${rowNumber}">${cells}</row>`)
}
for (let index = 1; index <= 300; index++) {
  const rowNumber = 10_000 + index
  bulkRows.push(`<row r="${rowNumber}"><c r="F${rowNumber}"><f>SUM(A${index}:E${index})</f></c></row>`)
}
const bulkWorkbook = makeWorkbook({ sheets: { Bulk: bulkRows.join('') } })
const startedAt = Date.now()
const bulk = evaluateWorkbook(bulkWorkbook)
const elapsed = Date.now() - startedAt
assert.equal(bulk.truncated, false)
assert.equal(bulk.checked, 300)
assert.equal(bulk.calculated.length, 300)
assert.deepEqual(bulk.mismatch, [])
assert.equal(bulk.calculated[0].value, 15)
assert.equal(bulk.calculated[299].value, 15 * 300)
assert.ok(elapsed < 5000, `bulk evaluation took ${elapsed}ms`)

console.log('evaluate tests passed', {
  checked: result.checked,
  calculated: result.calculated.length,
  mismatch: result.mismatch.map(entry => `${entry.sheet}!${entry.ref}`),
  unsupported: result.unsupported.map(entry => `${entry.sheet}!${entry.ref} (${entry.reason})`),
  bulkCells: 50_300,
  bulkMilliseconds: elapsed,
})
