import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { performCreate } from '../src/excel/create.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { readWorkbookRange } from '../src/excel/read.js'

const outputDir = path.join(process.cwd(), 'test', 'output', 'create')
// `fs.rmSync` is a no-op on this host's filesystem, so remove the tree by hand.
function removeTree(directory) {
  if (!fs.existsSync(directory)) return
  for (const name of fs.readdirSync(directory)) {
    const target = path.join(directory, name)
    if (fs.statSync(target).isDirectory()) removeTree(target)
    else fs.unlinkSync(target)
  }
  fs.rmdirSync(directory)
}
removeTree(outputDir)
fs.mkdirSync(outputDir, { recursive: true })
const target = path.join(outputDir, 'report.xlsx')

const created = await performCreate({
  filePath: target,
  sheets: ['Report', 'Data'],
  operations: [
    { op: 'set', sheet: 'Report', range: 'A1:C1', values: [['Region', 'Units', 'Total']] },
    { op: 'style', sheet: 'Report', range: 'A1:C1', style: { bold: true, color: '#FFFFFF', bgColor: '#1F6FEB', align: 'center' } },
    { op: 'set', sheet: 'Report', range: 'A2:C4', values: [['North', 10, null], ['South', 12, null], ['East', 8, null]] },
    { op: 'set', sheet: 'Report', range: 'C2', formulas: [['=B2*2']] },
    { op: 'column', sheet: 'Report', columns: 'A:C', width: 18 },
    { op: 'row', sheet: 'Report', rows: '1', height: 24 },
    { op: 'freeze', sheet: 'Report', cell: 'A2' },
    { op: 'autofilter', sheet: 'Report', range: 'A1:C4' },
    { op: 'defineName', name: 'Units', refersTo: 'Report!$B$2:$B$4' },
    { op: 'set', sheet: 'Data', range: 'A1', values: [['raw']] },
  ],
})
assert.equal(created.ok, true)
assert.deepEqual(created.sheets, ['Report', 'Data'])
assert.ok(fs.existsSync(target))

const workbook = openWorkbook(fs.readFileSync(target), { filePath: target })
const report = readWorkbookRange(workbook, { sheet: 'Report', range: 'A1:C4', include: ['formulas', 'layout'] }, { path: target, bytes: created.bytes, version: created.version })
assert.equal(report.values[0][0], 'Region')
assert.equal(report.values[1][0], 'North')
assert.equal(report.formulas.C2, '=B2*2')
assert.equal(report.layout.freeze.cell, 'A2')
assert.equal(report.layout.autoFilter, 'A1:C4')
assert.equal(workbook.getDefinedNames().find(item => item.name === 'Units').text, 'Report!$B$2:$B$4')
assert.equal(workbook.listSheets().map(sheet => sheet.name).join(','), 'Report,Data')

/* overwrite guard + backup --------------------------------------------- */
await assert.rejects(
  () => performCreate({ filePath: target }),
  /already exists/u,
)
const replaced = await performCreate({
  filePath: target,
  overwrite: true,
  operations: [{ op: 'set', sheet: 'Report', range: 'A10', values: [['after overwrite']] }],
})
assert.ok(replaced.backup !== null && fs.existsSync(replaced.backup), 'overwriting keeps a backup of the previous file')

/* dry run --------------------------------------------------------------- */
const dryTarget = path.join(outputDir, 'dry.xlsx')
const dry = await performCreate({ filePath: dryTarget, dryRun: true, sheets: ['Report'], operations: [{ op: 'set', sheet: 'Report', range: 'A1', values: [['x']] }] })
assert.equal(dry.dryRun, true)
assert.equal(fs.existsSync(dryTarget), false, 'a dry run writes nothing')
assert.equal(dry.exists, false)

/* template copy keeps every byte --------------------------------------- */
const template = path.join(process.cwd(), 'test', 'fixtures', 'rich.xlsx')
const copyTarget = path.join(outputDir, 'template-copy.xlsx')
const copy = await performCreate({ filePath: copyTarget, template })
assert.equal(copy.bytes, fs.statSync(template).size)
assert.deepEqual(fs.readFileSync(copyTarget), fs.readFileSync(template))
assert.equal(copy.sheets.length, 5)

/* template + operations ------------------------------------------------ */
const editedCopy = path.join(outputDir, 'template-edited.xlsx')
const edited = await performCreate({
  filePath: editedCopy,
  template,
  operations: [{ op: 'set', sheet: 'Sales', range: 'A1', values: [['Quarterly sales report 2027']] }],
})
assert.equal(edited.changes.cells, 1)
const editedWorkbook = openWorkbook(fs.readFileSync(editedCopy), { filePath: editedCopy })
assert.equal(readWorkbookRange(editedWorkbook, { sheet: 'Sales', range: 'A1' }, { path: 'x', bytes: 1, version: 'v' }).values[0][0], 'Quarterly sales report 2027')
assert.equal(editedWorkbook.featureCounts().charts, 2)

await assert.rejects(
  () => performCreate({ filePath: path.join(outputDir, 'x.xlsm') }),
  /xlsx/u,
)

console.log('create tests passed', { bytes: created.bytes, sheets: created.sheets })
