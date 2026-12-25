import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { writeZip } from '../src/excel/zip.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { evaluateWorkbook } from '../src/excel/evaluate.js'
import { performCreate } from '../src/excel/create.js'
import { performEdit } from '../src/excel/edit.js'
import { readWorkbookRange } from '../src/excel/read.js'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NR = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
const esc = s => String(s).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;')

function makeWorkbook(sheets) {
  const names = Object.keys(sheets)
  const entries = new Map(); const order = []
  const add = (name, text) => { entries.set(name, { name, data: Buffer.from(text, 'utf8'), method: 8, externalAttrs: 0 }); order.push(name) }
  add('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`)
  add('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="${NR}"><Relationship Id="rId1" Type="${NSR}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  add('xl/workbook.xml', `<?xml version="1.0"?><workbook xmlns="${NS}" xmlns:r="${NSR}"><sheets>${names.map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`)
  add('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="${NR}">${names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${NSR}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rIdStyles" Type="${NSR}/styles" Target="styles.xml"/></Relationships>`)
  add('xl/styles.xml', `<?xml version="1.0"?><styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`)
  for (const [i, name] of names.entries()) add(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>${sheets[name]}</sheetData></worksheet>`)
  return openWorkbook(writeZip({ entries, order }), { filePath: 'audit.xlsx' })
}
const row = (n, cells) => `<row r="${n}">${cells.join('')}</row>`
const num = (ref, v) => `<c r="${ref}"><v>${v}</v></c>`
const str = (ref, v) => `<c r="${ref}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`
const f = (ref, expr) => `<c r="${ref}"><f>${esc(expr)}</f></c>`

/* 1. Unicode unquoted sheet names, VLOOKUP default, cross-sheet SUMIF ------- */
const calcBook = makeWorkbook({
  Lookup: [
    row(1, [num('A1', 10), str('B1', 'ten')]),
    row(2, [num('A2', 20), str('B2', 'twenty')]),
    row(3, [num('A3', 30), str('B3', 'thirty')]),
  ],
  数据: [
    row(1, [str('A1', '是'), num('B1', 5)]),
    row(2, [str('A2', '否'), num('B2', 7)]),
  ],
  计算: [
    row(1, [
      f('A1', 'VLOOKUP(25,Lookup!A1:B3,2)'),
      f('B1', 'VLOOKUP(25,Lookup!A1:B3,2,TRUE)'),
      f('C1', 'SUMIF(数据!A1:A2,"是",数据!B1:B2)'),
      f('D1', "SUMIF('数据'!A1:A2,\"是\",'数据'!B1:B2)"),
    ]),
  ],
})
const calcResult = evaluateWorkbook(calcBook)
const calcValues = new Map(calcResult.calculated.map(entry => [entry.ref, entry.value]))
assert.equal(calcValues.get('A1'), 'twenty', 'VLOOKUP defaults to approximate matching')
assert.equal(calcValues.get('B1'), 'twenty')
assert.equal(calcValues.get('C1'), 5, 'unquoted Unicode sheet names are parsed')
assert.equal(calcValues.get('D1'), 5)
assert.deepEqual(calcResult.unsupported, [])

/* 2. Deep dependency chains are unsupported, never fabricated #NUM! -------- */
const chainRows = []
for (let r = 1; r <= 1100; r++) chainRows.push(row(r, [f(`A${r}`, r === 1100 ? '1' : `A${r + 1}+1`)]))
const deep = makeWorkbook({ Chain: chainRows.join('') })
const deepResult = evaluateWorkbook(deep)
const fabricated = deepResult.calculated.filter(entry => entry.value && typeof entry.value === 'object' && entry.value.error)
assert.equal(fabricated.length, 0, 'no calculated cell may contain a depth-limit #NUM!')
assert.ok(deepResult.unsupported.length > 0)
assert.ok(deepResult.unsupported.some(entry => entry.reason.includes('evaluation depth exceeded')))

/* 3. calculate:true persists cached formula values ------------------------- */
const workdir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-audit-'))
const file = path.join(workdir, 'cache.xlsx')
await performCreate({
  filePath: file, overwrite: true, sheets: ['Calc'],
  operations: [
    { op: 'set', sheet: 'Calc', range: 'A1:B1', values: [[2, 3]] },
    { op: 'set', sheet: 'Calc', range: 'C1', formulas: [['=A1*B1']] },
  ],
})
const edited = await performEdit({
  filePath: file,
  calculate: true,
  operations: [
    { op: 'set', sheet: 'Calc', range: 'A1', values: [[5]] },
    { op: 'set', sheet: 'Calc', range: 'D1', formulas: [['=C1+1']] },
  ],
})
assert.equal(edited.calculation.cached, 2, 'both calculated formulas are persisted')
const bytes = fs.readFileSync(file)
const reopened = openWorkbook(bytes, { filePath: file })
const cacheXml = reopened.textPart('xl/worksheets/sheet1.xml')
assert.match(cacheXml, /<c r="C1"[^>]*><f>A1\*B1<\/f><v>15<\/v><\/c>/u)
assert.match(cacheXml, /<c r="D1"[^>]*><f>C1\+1<\/f><v>16<\/v><\/c>/u)
const read = readWorkbookRange(reopened, { sheet: 'Calc', range: 'A1:D1', include: ['formulas', 'calculation'] }, {
  path: file, bytes: bytes.length, version: edited.version,
})
assert.equal(read.values[0][2], 15)
assert.equal(read.values[0][3], 16)
assert.deepEqual(read.formulaCache.missing, [])
assert.deepEqual(read.formulaCache.stale, [])

/* 4. Structured style errors carry operation, sheet and cell ---------------- */
await assert.rejects(
  () => performEdit({
    filePath: file,
    dryRun: true,
    operations: [
      { op: 'set', sheet: 'Calc', range: 'A2', values: [[1]] },
      { op: 'style', sheet: 'Calc', range: 'A1', style: { size: 0 } },
    ],
  }),
  error => {
    assert.equal(error.code, 'INVALID_STYLE')
    assert.match(error.message, /operation 2:/u)
    assert.match(error.message, /Calc!A1/u)
    return true
  },
)
await assert.rejects(
  () => performEdit({
    filePath: file,
    dryRun: true,
    operations: [{ op: 'style', sheet: 'Calc', range: 'A1', style: { bold: true, bogusField: 1 } }],
  }),
  error => {
    assert.equal(error.code, 'INVALID_STYLE')
    assert.match(error.message, /unknown style field "bogusField"/u)
    return true
  },
)

/* 5. Large formula fills stay linear (regression for the old O(n^2) check) -- */
const bigFile = path.join(workdir, 'big.xlsx')
const rowCount = 5000
await performCreate({
  filePath: bigFile, overwrite: true, sheets: ['Big'],
  operations: [{ op: 'set', sheet: 'Big', range: `A1:A${rowCount}`, values: Array.from({ length: rowCount }, (_, i) => [i + 1]) }],
})
const started = Date.now()
const bigEdit = await performEdit({
  filePath: bigFile,
  operations: [{ op: 'set', sheet: 'Big', range: `B1:B${rowCount}`, formulas: Array.from({ length: rowCount }, (_, i) => [`=A${i + 1}*2`]) }],
})
const elapsed = Date.now() - started
assert.equal(bigEdit.changes.cells, rowCount)
assert.ok(elapsed < 30_000, `5000 formula writes took ${elapsed}ms; validation must not rescan the sheet per cell`)

fs.rmSync(workdir, { recursive: true, force: true })
console.log('audit fix tests passed', { cached: edited.calculation.cached, deepUnsupported: deepResult.unsupported.length, bigEditMs: elapsed })
