import assert from 'node:assert/strict'
import { writeZip } from '../src/excel/zip.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { evaluateWorkbook, parseFormulaAst } from '../src/excel/evaluate.js'
import { analyzeWorkbook } from '../src/excel/analyze.js'
import { translateFormula } from '../src/excel/formula.js'

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
const CT_WORKBOOK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
const CT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
const REL_OFFICE_DOCUMENT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
const REL_WORKSHEET = `${NS_R}/worksheet`
const REL_STYLES = `${NS_R}/styles`
const REL_TABLE = `${NS_R}/table`

function escapeXml(text) {
  return String(text)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}

/**
 * Build a minimal workbook with real worksheet -> table relationships. The
 * table XML uses the same shape as Excel: a ref that includes the header and
 * totals rows, headerRowCount/totalsRowCount attributes and tableColumns.
 */
function makeWorkbook({ sheets, tables = [] }) {
  const names = Object.keys(sheets)
  const entries = new Map()
  const order = []
  const add = (name, text) => {
    entries.set(name, { name, data: Buffer.from(text, 'utf8'), method: 8, externalAttrs: 0 })
    order.push(name)
  }
  const tableRecords = tables.map((table, index) => ({
    ...table, id: index + 1, partName: `xl/tables/table${index + 1}.xml`,
  }))

  const overrides = [
    `<Override PartName="/xl/workbook.xml" ContentType="${CT_WORKBOOK}"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="${CT_STYLES}"/>`,
    ...names.map((name, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="${CT_WORKSHEET}"/>`),
    ...tableRecords.map(table => `<Override PartName="/${table.partName}" ContentType="${CT_TABLE}"/>`),
  ]
  add('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`)
  add('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}"><Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="xl/workbook.xml"/></Relationships>`)

  const sheetElements = names.map((name, index) =>
    `<sheet name="${escapeXml(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')
  add('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><sheets>${sheetElements}</sheets><calcPr fullCalcOnLoad="1"/></workbook>`)

  const relationships = names.map((name, index) =>
    `<Relationship Id="rId${index + 1}" Type="${REL_WORKSHEET}" Target="worksheets/sheet${index + 1}.xml"/>`).join('')
  add('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">${relationships}<Relationship Id="rIdStyles" Type="${REL_STYLES}" Target="styles.xml"/></Relationships>`)

  add('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS_MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`)

  for (const [index, name] of names.entries()) {
    const sheetTables = tableRecords.filter(table => table.sheet === name)
    const tableParts = sheetTables.length === 0 ? '' : `<tableParts count="${sheetTables.length}">${sheetTables.map(table => `<tablePart r:id="rIdT${table.id}"/>`).join('')}</tableParts>`
    add(`xl/worksheets/sheet${index + 1}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>${sheets[name]}</sheetData>${tableParts}</worksheet>`)
    if (sheetTables.length > 0) {
      const rels = sheetTables.map(table => `<Relationship Id="rIdT${table.id}" Type="${REL_TABLE}" Target="../tables/table${table.id}.xml"/>`).join('')
      add(`xl/worksheets/_rels/sheet${index + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">${rels}</Relationships>`)
    }
  }

  for (const table of tableRecords) {
    const headerCount = table.headerRowCount ?? 1
    const totalsCount = table.totalsRowCount ?? 0
    const attrs = [
      `id="${table.id}"`, `name="${escapeXml(table.name)}"`, `displayName="${escapeXml(table.name)}"`, `ref="${table.ref}"`,
    ]
    if (headerCount !== 1) attrs.push(`headerRowCount="${headerCount}"`)
    if (totalsCount !== 0) attrs.push(`totalsRowCount="${totalsCount}"`)
    const columns = table.columns.map((column, index) => `<tableColumn id="${index + 1}" name="${escapeXml(column)}"/>`).join('')
    add(table.partName, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="${NS_MAIN}" ${attrs.join(' ')}><tableColumns count="${table.columns.length}">${columns}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`)
  }

  return openWorkbook(writeZip({ entries, order }), { filePath: 'structured-refs.xlsx' })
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

function formulaCell(ref, expression) {
  return `<c r="${ref}"><f>${escapeXml(expression)}</f></c>`
}

function sharedMasterCell(ref, expression, si, span) {
  return `<c r="${ref}"><f t="shared" ref="${span}" si="${si}">${escapeXml(expression)}</f></c>`
}

function sharedCell(ref, si) {
  return `<c r="${ref}"><f t="shared" si="${si}"/></c>`
}

/* ------------------------------------------------------------------ */
/* fixture                                                             */
/* ------------------------------------------------------------------ */

const salesSheet = [
  row(1, [
    textCell('A1', 'Region'), textCell('B1', 'Product'), textCell('C1', 'Units'),
    textCell('D1', 'Unit price'), textCell('E1', 'Amount'),
  ]),
  row(2, [
    textCell('A2', 'North'), textCell('B2', 'Widget'), numberCell('C2', 10), numberCell('D2', 12.5), numberCell('E2', 100),
    formulaCell('G2', 'SUM(SalesTable[Amount])'), formulaCell('H2', 'SalesTable[Missing]'),
  ]),
  row(3, [
    textCell('A3', 'South'), textCell('B3', 'Gadget'), numberCell('C3', 20), numberCell('D3', 15), numberCell('E3', 200),
    formulaCell('G3', 'SalesTable[@Amount]'), formulaCell('H3', 'NoSuchTable[Amount]'),
  ]),
  row(4, [
    textCell('A4', 'North'), textCell('B4', 'Gizmo'), numberCell('C4', 30), numberCell('D4', 17.5), numberCell('E4', 300),
    formulaCell('G4', 'SalesTable[[#Totals],[Amount]]'), formulaCell('H4', 'SalesTable[[#Headers],[Unit price]]'),
  ]),
  row(5, [
    formulaCell('A5', 'SUM([Amount])'), textCell('B5', 'Total'), numberCell('C5', 60), numberCell('D5', 45), numberCell('E5', 700),
    formulaCell('G5', 'SUM(SalesTable[[#All],[Amount]])'), formulaCell('H5', 'SUM(SalesTable[[Units]:[Amount]])'),
  ]),
  row(10, [textCell('A10', 'Qty'), textCell('B10', 'Amount')]),
  row(11, [numberCell('A11', 5), numberCell('B11', 30)]),
  row(12, [numberCell('A12', 7), numberCell('B12', 40)]),
].join('')

const calcSheet = [
  row(10, [textCell('A10', 'Base'), textCell('B10', 'Double')]),
  row(11, [numberCell('A11', 1), sharedMasterCell('B11', '[@Base]*2', 0, 'B11:B13')]),
  row(12, [numberCell('A12', 2), sharedCell('B12', 0)]),
  row(13, [numberCell('A13', 3), sharedCell('B13', 0)]),
  row(14, [formulaCell('A14', 'SUM([Base])'), formulaCell('B14', 'SUM([Double])')]),
].join('')

const reportFormulas = new Map([
  ['A1', 'SUM(SalesTable[Amount])'],
  ['A2', 'SalesTable[[#Headers],[Amount]]'],
  ['A3', 'SUM(SalesTable[[#Data],[Amount]])'],
  ['A4', 'SUM(SalesTable[[#Totals],[Amount]])'],
  ['A5', 'SUM(SalesTable[[#All],[Amount]])'],
  ['A6', 'SUM(SalesTable[[Units]:[Amount]])'],
  ['A7', 'INDEX(SalesTable[Amount],2)'],
  ['A8', 'MATCH(200,SalesTable[Amount],0)'],
  ['A9', 'SUMIF(SalesTable[Region],"North",SalesTable[Amount])'],
  ['A10', 'SUMIFS(SalesTable[Amount],SalesTable[Region],"North")'],
  ['A11', 'IF(SalesTable[[#Totals],[Units]]=60,"ok","bad")'],
  ['A12', 'SUM(SmallTable[Amount])'],
  ['A13', 'SUM(SmallTable[[#Totals],[Amount]])'],
  ['A14', 'SUM([Amount])'],
  ['A15', '[@Amount]'],
  ['A16', 'SalesTable[[#Bogus],[Amount]]'],
  ['A17', 'SalesTable[[Amount],[Units]]'],
  ['A18', 'SUM(SalesTable[@Amount])'],
  ['A19', 'SUM(SalesTable[Amount],10)'],
  ['A20', 'COUNT(SalesTable[Amount])'],
  ['A21', 'SUM(Sales!SalesTable[Amount])'],
  ['A22', "SUM('Sales'!SalesTable[Amount])"],
  ['A23', 'SUM(Nope!SalesTable[Amount])'],
  ['A24', 'SUM(Sales!SmallTable[Amount])'],
  ['A25', 'ROWS(SalesTable[#Data])'],
  ['A26', 'COLUMNS(SalesTable[#Headers])'],
  ['A27', 'ROWS(SalesTable[#Totals])'],
  ['A28', 'SUM(SalesTable[#All])'],
])
const reportSheet = [...reportFormulas.entries()]
  .map(([ref, formula]) => `<row r="${ref.slice(1)}">${formulaCell(ref, formula)}</row>`)
  .join('')

function makeFixture() {
  return makeWorkbook({
    sheets: { Sales: salesSheet, Calc: calcSheet, Report: reportSheet },
    tables: [
      {
        sheet: 'Sales', name: 'SalesTable', ref: 'A1:E5',
        columns: ['Region', 'Product', 'Units', 'Unit price', 'Amount'],
        headerRowCount: 1, totalsRowCount: 1,
      },
      { sheet: 'Sales', name: 'SmallTable', ref: 'A10:B12', columns: ['Qty', 'Amount'] },
      {
        sheet: 'Calc', name: 'CalcTable', ref: 'A10:B14',
        columns: ['Base', 'Double'], headerRowCount: 1, totalsRowCount: 1,
      },
    ],
  })
}

/* ------------------------------------------------------------------ */
/* AST / tokenizer                                                     */
/* ------------------------------------------------------------------ */

assert.deepEqual(parseFormulaAst('SUM(SalesTable[Amount])').args[0], {
  type: 'tableRef', table: 'SalesTable', scope: 'data', currentRow: false, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('SalesTable[[#Headers],[Unit price]]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'headers', currentRow: false, column: 'Unit price',
})
assert.deepEqual(parseFormulaAst('SalesTable[[#Data],[Amount]]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'data', currentRow: false, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('SalesTable[[#Totals],[Amount]]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'totals', currentRow: false, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('SalesTable[[#All],[Amount]]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'all', currentRow: false, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('SalesTable[@Amount]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'data', currentRow: true, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('[@Amount]'), {
  type: 'tableRef', table: null, scope: 'data', currentRow: true, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('[Amount]'), {
  type: 'tableRef', table: null, scope: 'data', currentRow: false, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('SalesTable[[Units]:[Amount]]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'data', currentRow: false, column: 'Units', columnEnd: 'Amount',
})
assert.deepEqual(parseFormulaAst('SalesTable[#All]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'all', currentRow: false,
})
assert.deepEqual(parseFormulaAst('SalesTable[[#This Row],[Amount]]'), {
  type: 'tableRef', table: 'SalesTable', scope: 'thisRow', currentRow: true, column: 'Amount',
})
assert.deepEqual(parseFormulaAst('SUM(Sales!SalesTable[Amount])').args[0], {
  type: 'tableRef', table: 'SalesTable', sheet: 'Sales', scope: 'data', currentRow: false, column: 'Amount',
})
assert.deepEqual(parseFormulaAst("SUM('Sales'!SalesTable[Amount])").args[0], {
  type: 'tableRef', table: 'SalesTable', sheet: 'Sales', scope: 'data', currentRow: false, column: 'Amount',
})
assert.equal(parseFormulaAst('[@[Unit price]]').column, 'Unit price')
assert.equal(parseFormulaAst("SalesTable[[#Headers],[Odd']]]").column, 'Odd]')

for (const bad of [
  'SalesTable[[#Bogus],[Amount]]',
  'SalesTable[[Amount],[Units]]',
  'SalesTable[]',
  'SalesTable[Amount',
]) {
  assert.throws(() => parseFormulaAst(bad), /structured reference/u, `expected an explicit error for ${bad}`)
}

/* ------------------------------------------------------------------ */
/* evaluation                                                          */
/* ------------------------------------------------------------------ */

const workbook = makeFixture()
const result = evaluateWorkbook(workbook)
const values = new Map(result.calculated.map(entry => [`${entry.sheet}!${entry.ref}`, entry.value]))
const unsupported = new Map(result.unsupported.map(entry => [`${entry.sheet}!${entry.ref}`, entry.reason]))

// Plain aggregation and the region specifiers.
assert.equal(values.get('Sales!G2'), 600)
assert.equal(values.get('Report!A1'), 600)
assert.equal(values.get('Report!A2'), 'Amount')
assert.equal(values.get('Report!A3'), 600)
assert.equal(values.get('Report!A4'), 700)
assert.equal(values.get('Report!A5'), 1300)
assert.equal(values.get('Sales!H4'), 'Unit price')

// Column ranges, lookup and criteria functions.
assert.equal(values.get('Report!A6'), 705)
assert.equal(values.get('Report!A7'), 200)
assert.equal(values.get('Report!A8'), 2)
assert.equal(values.get('Report!A9'), 400)
assert.equal(values.get('Report!A10'), 400)
assert.equal(values.get('Report!A11'), 'ok')
assert.equal(values.get('Report!A12'), 70)
assert.equal(values.get('Report!A19'), 610)
assert.equal(values.get('Report!A20'), 3)
assert.equal(values.get('Report!A21'), 600)
assert.equal(values.get('Report!A22'), 600)
assert.equal(values.get('Report!A24'), 70)
assert.equal(values.get('Report!A25'), 3)
assert.equal(values.get('Report!A26'), 5)
assert.equal(values.get('Report!A27'), 1)
assert.equal(values.get('Report!A28'), 2110)

// Current-row references: named (@Column) and bare [Column] via totals rows.
assert.equal(values.get('Sales!G3'), 200)
assert.equal(values.get('Sales!A5'), 600)
assert.equal(values.get('Calc!B11'), 2)
assert.equal(values.get('Calc!B12'), 4)
assert.equal(values.get('Calc!B13'), 6)
assert.equal(values.get('Calc!A14'), 6)
assert.equal(values.get('Calc!B14'), 12)

// Readable Excel errors instead of thrown exceptions.
assert.deepEqual(values.get('Sales!H2'), { error: '#REF!' })
assert.deepEqual(values.get('Sales!H3'), { error: '#NAME?' })
assert.deepEqual(values.get('Report!A13'), { error: '#REF!' })
assert.deepEqual(values.get('Report!A14'), { error: '#NAME?' })
assert.deepEqual(values.get('Report!A15'), { error: '#NAME?' })
assert.deepEqual(values.get('Report!A18'), { error: '#REF!' })
assert.deepEqual(values.get('Report!A23'), { error: '#REF!' })
assert.equal(unsupported.get('Report!A16'), 'parse error')
assert.equal(unsupported.get('Report!A17'), 'parse error')
assert.equal(unsupported.has('Sales!G2'), false)
assert.equal(result.mismatch.length, 0)

// No cached results: everything with a formula is either calculated or
// explicitly unsupported, and unsupported count matches the two bad refs.
assert.equal(result.checked, result.calculated.length + result.unsupported.length)
assert.equal(result.unsupported.length, 2)

/* ------------------------------------------------------------------ */
/* shared formulas / analysis / translation                            */
/* ------------------------------------------------------------------ */

// Sheet.js stores [@Base]*2 in a shared-formula group; translation leaves the
// structured reference alone and the evaluator still resolves each member.
assert.equal(workbook.findSheet('Calc').name, 'Calc')
const analysis = analyzeWorkbook(workbook, { include: ['dependencies'], maxCells: 5000 })
assert.ok(analysis !== undefined)

// Common structured references survive translateFormula unchanged; no table
// or column text is rewritten while A1 references outside them still shift.
const translatedSource = 'SUM(SalesTable[[#Data],[Amount]])+SalesTable[@Amount]+SalesTable[[#Headers],[Unit price]]'
assert.equal(translateFormula(translatedSource, { row: 2, col: 7 }, { row: 5, col: 9 }), translatedSource)
assert.equal(translateFormula('SalesTable[Amount]+A1', { row: 2, col: 7 }, { row: 5, col: 9 }), 'SalesTable[Amount]+C4')
assert.equal(
  translateFormula('SalesTable[[#Headers],[Q1]]+Q1', { row: 2, col: 2 }, { row: 4, col: 3 }),
  'SalesTable[[#Headers],[Q1]]+R3',
)
assert.equal(translateFormula('SalesTable[A1]+SUM([@A1])', { row: 2, col: 2 }, { row: 4, col: 3 }), 'SalesTable[A1]+SUM([@A1])')

console.log('structured reference tests passed', {
  checked: result.checked,
  calculated: result.calculated.length,
  unsupported: result.unsupported.map(entry => `${entry.sheet}!${entry.ref} (${entry.reason})`),
  mismatch: result.mismatch.length,
})
