import assert from 'node:assert/strict'
import { writeZip } from '../src/excel/zip.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { evaluateWorkbook, supportedFunctions } from '../src/excel/evaluate.js'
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

/** Build a minimal xlsx package in memory, matching test/evaluate.test.mjs. */
function makeWorkbook({ sheets, definedNames = [], date1904 = false }) {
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
  const workbookPr = date1904 ? '<workbookPr date1904="1"/>' : ''

  add('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}">${workbookPr}<sheets>${sheetElements}</sheets>${definedSection}<calcPr fullCalcOnLoad="1"/></workbook>`)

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

  return openWorkbook(writeZip({ entries, order }), { filePath: 'functions-extra.xlsx' })
}

function row(number, cells) {
  return `<row r="${number}">${cells.join('')}</row>`
}

function numberCell(ref, value) {
  return `<c r="${ref}"><v>${value}</v></c>`
}

function textCell(ref, value) {
  return `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`
}

function formulaCell(ref, expression) {
  return `<c r="${ref}"><f>${escapeXml(expression)}</f></c>`
}

function valueMap(result) {
  return new Map(result.calculated.map(entry => [`${entry.sheet}!${entry.ref}`, entry.value]))
}

/* ------------------------------------------------------------------ */
/* supported function registry                                        */
/* ------------------------------------------------------------------ */

const supported = new Set(supportedFunctions())
for (const name of ['ROW', 'ROWS', 'COLUMN', 'COLUMNS', 'EDATE', 'EOMONTH', 'DATEDIF', 'SUMPRODUCT']) {
  assert.ok(supported.has(name), `supportedFunctions() should include ${name}`)
}

/* ------------------------------------------------------------------ */
/* fixture: 1900 date system                                          */
/* ------------------------------------------------------------------ */

const dataSheet = [
  row(1, [numberCell('A1', 1), numberCell('B1', 10), numberCell('C1', 5), numberCell('D1', 2), numberCell('E1', 1)]),
  row(2, [numberCell('A2', 2), numberCell('B2', 20), textCell('C2', 'text'), numberCell('D2', 2), formulaCell('E2', '1/0')]),
  row(3, [numberCell('A3', 3), numberCell('B3', 30), numberCell('C3', 7), numberCell('D3', 2)]),
  row(4, [numberCell('A4', 4), numberCell('B4', 40), numberCell('D4', 2)]),
].join('')

const calcSheet = [
  row(1, [
    formulaCell('A1', 'ROW(B7)'),
    formulaCell('B1', 'ROW(A3:C9)'),
    formulaCell('C1', 'ROW(Data!B4)'),
    formulaCell('D1', 'COLUMN()'),
    formulaCell('E1', 'COLUMN(C2:E4)'),
    formulaCell('F1', 'ROWS(Data!A1:B4)'),
    formulaCell('G1', 'COLUMNS(Data!A1:B4)'),
    formulaCell('H1', 'ROWS(Data!A1)'),
    formulaCell('I1', 'ROWS(Data!A:A)'),
    formulaCell('J1', 'COLUMNS(Data!1:1)'),
    formulaCell('K1', 'ROW(RowRef)'),
  ]),
  row(5, [
    formulaCell('A5', 'ROW()'),
    formulaCell('B5', 'ROW(B5)'),
    formulaCell('C5', 'ROW(C5:D8)'),
    formulaCell('D5', 'ROW(Data!B4)'),
    formulaCell('E5', 'ROW()'),
    numberCell('F5', 1),
  ]),
  row(8, [formulaCell('A8', 'SUM(E5:F5)')]),
  row(10, [
    formulaCell('A10', 'EDATE("2024-01-31",1)'),
    formulaCell('B10', 'EOMONTH("2024-01-31",1)'),
    formulaCell('C10', 'EDATE("2023-01-31",1)'),
    formulaCell('D10', 'EDATE("2024-02-29",12)'),
    formulaCell('E10', 'EOMONTH("2024-02-10",0)'),
    formulaCell('F10', 'EDATE("2024-03-31",-1)'),
    formulaCell('G10', 'EOMONTH("2024-01-15",-1)'),
    formulaCell('H10', 'EDATE("2024-11-30",3)'),
  ]),
  row(11, [
    formulaCell('A11', 'EDATE("2024-01-15",1.9)'),
    formulaCell('B11', 'EDATE("2024-01-15",-1.9)'),
    formulaCell('C11', 'EDATE("not-a-date",1)'),
    formulaCell('D11', 'EOMONTH("2024-01-15","abc")'),
    formulaCell('E11', 'EDATE("2024-01-15",-2000)'),
    formulaCell('F11', 'EDATE("2024-01-15")'),
    formulaCell('G11', 'EOMONTH("2024-01-15")'),
    formulaCell('H11', 'EDATE(DATE(2024,1,31),1)'),
  ]),
  row(13, [
    formulaCell('A13', 'DATEDIF("2024-01-15","2025-03-20","Y")'),
    formulaCell('B13', 'DATEDIF("2024-01-15","2025-03-20","M")'),
    formulaCell('C13', 'DATEDIF("2024-01-15","2025-03-20","D")'),
    formulaCell('D13', 'DATEDIF("2024-01-15","2025-03-20","MD")'),
    formulaCell('E13', 'DATEDIF("2024-01-15","2025-03-20","YM")'),
    formulaCell('F13', 'DATEDIF("2024-01-15","2025-03-20","YD")'),
    formulaCell('G13', 'DATEDIF("2024-01-15","2025-03-20","y")'),
  ]),
  row(14, [
    formulaCell('A14', 'DATEDIF("2024-02-28","2024-03-01","D")'),
    formulaCell('B14', 'DATEDIF("2024-02-01","2024-03-01","D")'),
    formulaCell('C14', 'DATEDIF("2023-02-01","2023-03-01","D")'),
    formulaCell('D14', 'DATEDIF("2024-01-20","2024-02-05","MD")'),
    formulaCell('E14', 'DATEDIF("2024-01-20","2025-03-05","YM")'),
    formulaCell('F14', 'DATEDIF("2024-01-20","2025-03-05","MD")'),
    formulaCell('G14', 'DATEDIF("2024-01-20","2025-03-05","M")'),
    formulaCell('H14', 'DATEDIF("2024-01-20","2025-03-05","Y")'),
  ]),
  row(15, [
    formulaCell('A15', 'DATEDIF("2024-05-01","2024-04-01","D")'),
    formulaCell('B15', 'DATEDIF("2024-01-01","2024-02-01","Q")'),
    formulaCell('C15', 'DATEDIF("nope","2024-02-01","D")'),
    formulaCell('D15', 'DATEDIF("2024-01-01","2024-02-01")'),
  ]),
  row(17, [
    formulaCell('A17', 'SUMPRODUCT(Data!A1:A4,Data!B1:B4)'),
    formulaCell('B17', 'SUMPRODUCT(Data!A1:A4,Data!C1:C4)'),
    formulaCell('C17', 'SUMPRODUCT(Data!A1:A4)'),
    formulaCell('D17', 'SUMPRODUCT(Data!A1:A4,Data!B1:B4,Data!D1:D4)'),
    formulaCell('E17', 'SUMPRODUCT(Data!A1:B2,Data!A1:B2)'),
    formulaCell('F17', 'SUMPRODUCT(2,3)'),
    formulaCell('G17', 'SUMPRODUCT(Data!A1:A3,Data!B1:B3)'),
    formulaCell('H17', 'SUMPRODUCT(Data!E1:E2,Data!A1:A2)'),
  ]),
  row(18, [
    formulaCell('A18', 'SUMPRODUCT(Data!A1:A4,Data!B1:B3)'),
    formulaCell('B18', 'SUMPRODUCT(Data!A1:A4,2)'),
    formulaCell('C18', 'SUMPRODUCT()'),
    formulaCell('D18', 'SUMPRODUCT(Data!A1:A4,Data!A1:A4,Data!B1:B3)'),
  ]),
].join('')

const workbook = makeWorkbook({
  sheets: { Data: dataSheet, Calc: calcSheet },
  definedNames: [{ name: 'RowRef', text: 'Data!$B$4' }],
})
const result = evaluateWorkbook(workbook)

/* Result shape is unchanged and every formula is supported. */
assert.deepEqual(Object.keys(result).sort(), ['calculated', 'checked', 'mismatch', 'truncated', 'unsupported'])
assert.equal(result.truncated, false)
assert.equal(result.checked, result.calculated.length + result.unsupported.length)
assert.deepEqual(result.unsupported, [])
assert.deepEqual(result.mismatch, [])

const computed = valueMap(result)
function valueOf(sheet, ref) {
  const key = `${sheet}!${ref}`
  assert.ok(computed.has(key), `expected a calculated value for ${key}`)
  return computed.get(key)
}

/* 1. ROW / COLUMN / ROWS / COLUMNS --------------------------------- */
assert.equal(valueOf('Calc', 'A1'), 7)
assert.equal(valueOf('Calc', 'B1'), 3)
assert.equal(valueOf('Calc', 'C1'), 4)
assert.equal(valueOf('Calc', 'D1'), 4)
assert.equal(valueOf('Calc', 'E1'), 3)
assert.equal(valueOf('Calc', 'F1'), 4)
assert.equal(valueOf('Calc', 'G1'), 2)
assert.equal(valueOf('Calc', 'H1'), 1)
assert.equal(valueOf('Calc', 'I1'), 1_048_576)
assert.equal(valueOf('Calc', 'J1'), 16_384)
assert.equal(valueOf('Calc', 'K1'), 4, 'ROW resolves a defined name reference')
assert.equal(valueOf('Calc', 'A5'), 5, 'ROW() with no argument uses the cell being evaluated')
assert.equal(valueOf('Calc', 'B5'), 5, 'ROW(B5) does not evaluate its own cell value')
assert.equal(valueOf('Calc', 'C5'), 5, 'ROW(range) returns the top row')
assert.equal(valueOf('Calc', 'D5'), 4)
assert.equal(valueOf('Calc', 'E5'), 5)
assert.equal(valueOf('Calc', 'A8'), 6, 'a formula cell evaluated through a range keeps its own ROW() context')

/* 2. EDATE / EOMONTH ----------------------------------------------- */
const serial = (iso) => isoToSerial(iso, false)
assert.equal(valueOf('Calc', 'A10'), serial('2024-02-29'), 'EDATE clamps Jan 31 + 1 month to leap February')
assert.equal(valueOf('Calc', 'B10'), serial('2024-02-29'), 'EOMONTH returns end of target month')
assert.equal(valueOf('Calc', 'C10'), serial('2023-02-28'), 'EDATE clamps to non-leap February')
assert.equal(valueOf('Calc', 'D10'), serial('2025-02-28'), 'EDATE from Feb 29 clamps one year later')
assert.equal(valueOf('Calc', 'E10'), serial('2024-02-29'), 'EOMONTH of a leap February')
assert.equal(valueOf('Calc', 'F10'), serial('2024-02-29'), 'EDATE handles negative months')
assert.equal(valueOf('Calc', 'G10'), serial('2023-12-31'), 'EOMONTH handles negative months and year rollover')
assert.equal(valueOf('Calc', 'H10'), serial('2025-02-28'), 'EDATE rolls over the year and clamps')
assert.equal(valueOf('Calc', 'A11'), serial('2024-02-15'), 'EDATE truncates positive fractional months')
assert.equal(valueOf('Calc', 'B11'), serial('2023-12-15'), 'EDATE truncates negative fractional months toward zero')
assert.deepEqual(valueOf('Calc', 'C11'), { error: '#VALUE!' })
assert.deepEqual(valueOf('Calc', 'D11'), { error: '#VALUE!' })
assert.deepEqual(valueOf('Calc', 'E11'), { error: '#NUM!' })
assert.deepEqual(valueOf('Calc', 'F11'), { error: '#VALUE!' })
assert.deepEqual(valueOf('Calc', 'G11'), { error: '#VALUE!' })
assert.equal(valueOf('Calc', 'H11'), serial('2024-02-29'))

/* 3. DATEDIF -------------------------------------------------------- */
assert.equal(valueOf('Calc', 'A13'), 1)
assert.equal(valueOf('Calc', 'B13'), 14)
assert.equal(valueOf('Calc', 'C13'), 430)
assert.equal(valueOf('Calc', 'D13'), 5)
assert.equal(valueOf('Calc', 'E13'), 2)
assert.equal(valueOf('Calc', 'F13'), 64)
assert.equal(valueOf('Calc', 'G13'), 1, 'DATEDIF units are case-insensitive')
assert.equal(valueOf('Calc', 'A14'), 2, 'leap day is counted')
assert.equal(valueOf('Calc', 'B14'), 29, 'leap February has 29 days')
assert.equal(valueOf('Calc', 'C14'), 28, 'non-leap February has 28 days')
assert.equal(valueOf('Calc', 'D14'), 16)
assert.equal(valueOf('Calc', 'E14'), 1)
assert.equal(valueOf('Calc', 'F14'), 13)
assert.equal(valueOf('Calc', 'G14'), 13)
assert.equal(valueOf('Calc', 'H14'), 1)
assert.deepEqual(valueOf('Calc', 'A15'), { error: '#NUM!' }, 'start date after end date')
assert.deepEqual(valueOf('Calc', 'B15'), { error: '#NUM!' }, 'unknown unit')
assert.deepEqual(valueOf('Calc', 'C15'), { error: '#VALUE!' }, 'invalid start date')
assert.deepEqual(valueOf('Calc', 'D15'), { error: '#VALUE!' }, 'missing unit')

/* 4. SUMPRODUCT ---------------------------------------------------- */
assert.equal(valueOf('Calc', 'A17'), 300)
assert.equal(valueOf('Calc', 'B17'), 26, 'text and blank entries count as zero')
assert.equal(valueOf('Calc', 'C17'), 10, 'single array sums its numeric entries')
assert.equal(valueOf('Calc', 'D17'), 600)
assert.equal(valueOf('Calc', 'E17'), 505, 'two-dimensional arrays iterate row by row')
assert.equal(valueOf('Calc', 'F17'), 6)
assert.equal(valueOf('Calc', 'G17'), 140)
assert.deepEqual(valueOf('Calc', 'H17'), { error: '#DIV/0!' }, 'errors inside an array propagate')
assert.deepEqual(valueOf('Calc', 'A18'), { error: '#VALUE!' }, 'mismatched array sizes')
assert.deepEqual(valueOf('Calc', 'B18'), { error: '#VALUE!' }, 'scalar size mismatch')
assert.deepEqual(valueOf('Calc', 'C18'), { error: '#VALUE!' }, 'no arrays supplied')
assert.deepEqual(valueOf('Calc', 'D18'), { error: '#VALUE!' }, 'one mismatched array among several')

/* ------------------------------------------------------------------ */
/* fixture: 1904 date system                                          */
/* ------------------------------------------------------------------ */

const book1904 = makeWorkbook({
  date1904: true,
  sheets: {
    Calc1904: row(1, [
      formulaCell('A1', 'EDATE("2024-01-31",1)'),
      formulaCell('B1', 'EOMONTH("2024-01-31",1)'),
      formulaCell('C1', 'EDATE("2024-02-29",12)'),
      formulaCell('D1', 'EOMONTH("2024-02-10",0)'),
      formulaCell('E1', 'DATEDIF("2024-01-15","2025-03-20","D")'),
      formulaCell('F1', 'DATEDIF("2024-01-15","2025-03-20","M")'),
      formulaCell('G1', 'SUMPRODUCT(1,2)'),
      formulaCell('H1', 'ROW()'),
      formulaCell('I1', 'EDATE("1904-01-31",1)'),
      formulaCell('J1', 'EDATE("1904-01-15",-1)'),
      formulaCell('K1', 'EOMONTH("1904-01-15",0)'),
    ]),
  },
})
const result1904 = evaluateWorkbook(book1904)
assert.deepEqual(result1904.unsupported, [])
assert.deepEqual(result1904.mismatch, [])
const computed1904 = valueMap(result1904)
function value1904(ref) {
  const key = `Calc1904!${ref}`
  assert.ok(computed1904.has(key), `expected a calculated value for ${key}`)
  return computed1904.get(key)
}
const serial1904 = (iso) => isoToSerial(iso, true)
assert.equal(value1904('A1'), serial1904('2024-02-29'))
assert.equal(value1904('B1'), serial1904('2024-02-29'))
assert.equal(value1904('C1'), serial1904('2025-02-28'))
assert.equal(value1904('D1'), serial1904('2024-02-29'))
assert.equal(value1904('E1'), 430)
assert.equal(value1904('F1'), 14)
assert.equal(value1904('G1'), 2)
assert.equal(value1904('H1'), 1)
assert.equal(value1904('I1'), serial1904('1904-02-29'), '1904 is a leap year')
assert.deepEqual(value1904('J1'), { error: '#NUM!' }, 'date before the 1904 epoch')
assert.equal(value1904('K1'), serial1904('1904-01-31'))

console.log('extra function tests passed', {
  checked: result.checked,
  calculated: result.calculated.length,
  checked1904: result1904.checked,
  calculated1904: result1904.calculated.length,
})
