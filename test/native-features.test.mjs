import assert from 'node:assert/strict'
import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { performCreate } from '../src/excel/create.js'
import { performEdit } from '../src/excel/edit.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { readWorkbookRange, inspectWorkbook } from '../src/excel/read.js'

const workdir = await fs.mkdtemp(path.join(os.tmpdir(), 'xlsx-native-features-'))
const file = path.join(workdir, 'features.xlsx')
await performCreate({
  filePath: file,
  overwrite: true,
  sheets: ['报价'],
  operations: [
    { op: 'set', sheet: '报价', range: 'A1:B3', values: [['是启用', 1], ['否', 2], ['是', 3]] },
  ],
})

const edited = await performEdit({
  filePath: file,
  operations: [
    {
      op: 'dataValidation',
      sheet: '报价',
      range: 'A1:A3',
      type: 'list',
      list: ['是', '否'],
      allowBlank: false,
      promptTitle: '是否启用',
      prompt: '请选择是或否',
      errorTitle: '输入无效',
      error: '只能选择是或否',
      errorStyle: 'stop',
    },
    {
      op: 'dataValidation',
      sheet: '报价',
      range: 'B1:B3',
      type: 'decimal',
      operator: 'between',
      formula1: '0',
      formula2: '3',
      error: '请输入 0 到 3',
    },
    {
      op: 'conditionalFormat',
      sheet: '报价',
      range: 'A1:A3',
      type: 'expression',
      formula1: '=$A1="是"',
      style: { color: '#006100', bold: true, bgColor: '#C6EFCE' },
    },
    {
      op: 'conditionalFormat',
      sheet: '报价',
      range: 'B1:B3',
      type: 'cellIs',
      operator: 'greaterThan',
      formula1: '2',
      style: { color: '#9C0006', bgColor: '#FFC7CE' },
    },
    {
      op: 'conditionalFormat',
      sheet: '报价',
      range: 'B1:B3',
      type: 'colorScale',
      colors: ['#63BE7B', '#FFEB84', '#F8696B'],
    },
    {
      op: 'conditionalFormat',
      sheet: '报价',
      range: 'B1:B3',
      type: 'dataBar',
      colors: ['#638EC6'],
    },
    {
      op: 'conditionalFormat',
      sheet: '报价',
      range: 'B1:B3',
      type: 'iconSet',
      iconSet: '3TrafficLights1',
    },
    {
      op: 'protect',
      sheet: '报价',
      password: 'fin2026',
      allow: ['sort', 'autoFilter', 'selectLockedCells', 'selectUnlockedCells'],
    },
  ],
})
assert.equal(edited.ok, true)
assert.ok(edited.changes.structural >= 8)

const bytes = await fs.readFile(file)
const workbook = openWorkbook(bytes, { filePath: file })
const xml = workbook.textPart('xl/worksheets/sheet1.xml')
assert.match(xml, /<dataValidations count="2">/u)
assert.match(xml, /<dataValidation type="list" sqref="A1:A3"[^>]*promptTitle="是否启用"[^>]*>/u)
assert.match(xml, /<formula1>"是,否"<\/formula1>/u)
assert.match(xml, /<dataValidation type="decimal" sqref="B1:B3"[^>]*operator="between"[^>]*>/u)
assert.match(xml, /<conditionalFormatting sqref="A1:A3">/u)
assert.match(xml, /<cfRule type="expression"[^>]*dxfId="0"[^>]*>/u)
assert.match(xml, /<formula>\$A1="是"<\/formula>/u)
assert.match(xml, /<cfRule type="cellIs"[^>]*operator="greaterThan"[^>]*>/u)
assert.match(xml, /<colorScale><cfvo type="min"\/><cfvo type="percent" val="50"\/><cfvo type="max"\/>/u)
assert.match(xml, /<dataBar><cfvo type="min"\/><cfvo type="max"\/><color rgb="FF638EC6"\/><\/dataBar>/u)
assert.match(xml, /<iconSet iconSet="3TrafficLights1"><cfvo type="percent" val="0"\/>/u)
assert.match(xml, /<sheetProtection sheet="1"[^>]*sort="0"[^>]*autoFilter="0"[^>]*\/>/u)
assert.match(xml, /<sheetProtection[^>]*password="[0-9A-F]{4}"/u)
const stylesXml = workbook.textPart('xl/styles.xml')
assert.match(stylesXml, /<dxfs count="2">/u)
assert.match(stylesXml, /<dxf><font><b\/><color rgb="FF006100"\/><\/font><fill><patternFill patternType="solid">/u)

const read = readWorkbookRange(workbook, {
  sheet: '报价',
  range: 'A1:B3',
  include: ['validation', 'conditionalFormats', 'calculation'],
}, { path: file, bytes: bytes.length, version: edited.version })
assert.equal(read.validation.length, 2)
assert.equal(read.validation[0].type, 'list')
assert.equal(read.validation[0].ranges, 'A1:A3')
assert.equal(read.validation[0].formula1, '"是,否"')
assert.equal(read.conditionalFormats.length, 2)
assert.ok(read.conditionalFormats[0].rules.some(rule => rule.type === 'expression'))
assert.ok(read.conditionalFormats[1].rules.length >= 4)
const inspected = inspectWorkbook(workbook, { include: ['sheets', 'summary'] }, { path: file, bytes: bytes.length, version: edited.version, extension: 'xlsx' })
assert.equal(inspected.sheets[0].protected, true)

// Removing protection works, and contextual errors mention the operation.
await performEdit({ filePath: file, operations: [{ op: 'protect', sheet: '报价', enabled: false }] })
const unprotected = openWorkbook(await fs.readFile(file), { filePath: file })
assert.ok(!/<sheetProtection\b/u.test(unprotected.textPart('xl/worksheets/sheet1.xml')))

await assert.rejects(
  () => performEdit({
    filePath: file,
    dryRun: true,
    operations: [
      { op: 'conditionalFormat', sheet: '报价', range: 'A1', type: 'expression', formula1: '=TRUE' },
    ],
  }),
  error => {
    assert.equal(error.code, 'INVALID_OPERATION')
    assert.match(error.message, /operation 1:/u)
    assert.match(error.message, /needs style/u)
    return true
  },
)
await assert.rejects(
  () => performEdit({
    filePath: file,
    dryRun: true,
    operations: [{ op: 'dataValidation', sheet: '报价', range: 'A1', type: 'bogus' }],
  }),
  error => {
    assert.equal(error.code, 'INVALID_OPERATION')
    assert.match(error.message, /operation 1:/u)
    assert.match(error.message, /unsupported dataValidation type/u)
    return true
  },
)

/* fillDown / fillRight translate relative formulas and copy styles --------- */
const fillFile = path.join(workdir, 'fill.xlsx')
await performCreate({
  filePath: fillFile,
  overwrite: true,
  sheets: ['F'],
  operations: [
    { op: 'set', sheet: 'F', range: 'A1:B1', values: [[2, null]], styles: [[{ bold: true, bgColor: '#FFF2CC' }, null]] },
    { op: 'set', sheet: 'F', range: 'B1', formulas: [['=A1*2']] },
    { op: 'set', sheet: 'F', range: 'D1', values: [[7]] },
  ],
})
await performEdit({
  filePath: fillFile,
  operations: [
    { op: 'fillDown', sheet: 'F', range: 'A1:B3' },
    { op: 'fillRight', sheet: 'F', range: 'D1:F1' },
  ],
})
const filled = openWorkbook(await fs.readFile(fillFile), { filePath: fillFile })
const filledRead = readWorkbookRange(filled, { sheet: 'F', range: 'A1:F3', styleDetail: 'compact' }, {
  path: fillFile, bytes: 0, version: 'v',
})
assert.equal(filledRead.values[1][0], 2)
assert.equal(filledRead.values[2][0], 2)
assert.equal(filledRead.formulas.B2, '=A2*2')
assert.equal(filledRead.formulas.B3, '=A3*2')
assert.equal(filledRead.values[0][3], 7)
assert.equal(filledRead.values[0][4], 7)
assert.equal(filledRead.values[0][5], 7)
assert.ok(filledRead.cellStyles.A2 !== undefined, 'fillDown copies the source style')

/* hyperlink: internal navigation and external URL -------------------------- */
const linkFile = path.join(workdir, 'links.xlsx')
await performCreate({
  filePath: linkFile,
  overwrite: true,
  sheets: ['目录', '报价'],
  operations: [{ op: 'set', sheet: '报价', range: 'A1:B1', values: [['返回', '官网']] }],
})
await performEdit({
  filePath: linkFile,
  operations: [
    { op: 'hyperlink', sheet: '报价', ref: 'A1', location: "'目录'!A1", display: '返回目录', tooltip: '回到目录' },
    { op: 'hyperlink', sheet: '报价', ref: 'B1', url: 'https://example.com', tooltip: '打开官网' },
  ],
})
const linkBook = openWorkbook(await fs.readFile(linkFile), { filePath: linkFile })
const linkRead = readWorkbookRange(linkBook, { sheet: '报价', range: 'A1:B1', include: ['hyperlinks'] }, {
  path: linkFile, bytes: 0, version: 'v',
})
assert.equal(linkRead.hyperlinks.length, 2)
assert.equal(linkRead.hyperlinks[0].location ?? linkRead.hyperlinks[0].target, "'目录'!A1")
assert.equal(linkRead.hyperlinks[1].target, 'https://example.com')
assert.equal(linkRead.hyperlinks[1].tooltip, '打开官网')

await fs.rm(workdir, { recursive: true, force: true })
console.log('native features tests passed', { validations: read.validation.length, cfGroups: read.conditionalFormats.length })
