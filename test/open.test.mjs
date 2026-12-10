import assert from 'node:assert/strict'
import fs from 'node:fs'
import { openWorkbook } from '../src/excel/workbook.js'

const buffer = fs.readFileSync(new URL('./fixtures/rich.xlsx', import.meta.url))
const wb = openWorkbook(buffer, { filePath: 'rich.xlsx' })
assert.deepEqual(wb.listSheets().map(sheet => [sheet.name, sheet.kind, sheet.state]), [
  ['Sales', 'worksheet', 'visible'],
  ['Styled', 'worksheet', 'visible'],
  ['Dashboard', 'worksheet', 'visible'],
  ['Data', 'worksheet', 'hidden'],
  ['SalesChart', 'chartsheet', 'visible'],
])
assert.equal(wb.strict, false)
assert.equal(wb.hasMacros, false)
assert.equal(wb.date1904, false)
const styles = wb.getStyles()
assert.ok(styles.cellXfCount >= 30)
assert.equal(styles.numberFormatCode(5), '"$"#,##0.00')
assert.equal(styles.isDateStyle(7), true)
assert.equal(styles.isDateStyle(6), false)
const headerStyle = styles.describe(3)
assert.equal(headerStyle.font.bold, true)
assert.equal(headerStyle.fill, '#DCE6F1')
assert.equal(headerStyle.numFmt, undefined)
assert.equal(headerStyle.wrap, true)
assert.equal(headerStyle.align, 'center')
const dateStyle = styles.describe(7)
assert.equal(dateStyle.numFmt, 'yyyy-mm-dd')
const percentStyle = styles.describe(8)
assert.equal(percentStyle.numFmt, '0.0%')
const named = wb.getDefinedNames()
assert.deepEqual(named.map(item => item.name).sort(), ['LocalRate', 'NorthOnly', 'TotalSales', '_xlnm._FilterDatabase'])
assert.equal(wb.getSharedStrings().length, 0)

const resolved = styles.resolve({ bold: true, bgColor: '#FFF2CC', numFmt: '0.00%', align: 'center', wrap: true })
assert.equal(typeof resolved.index, 'number')
const description = styles.describe(resolved.index)
assert.equal(description.font.bold, true)
assert.equal(description.fill, '#FFF2CC')
assert.equal(description.numFmt, '0.00%')
assert.equal(description.align, 'center')
assert.equal(description.wrap, true)
const repeated = styles.resolve({ bold: true, bgColor: '#FFF2CC', numFmt: '0.00%', align: 'center', wrap: true })
assert.equal(repeated.index, resolved.index)
assert.equal(repeated.created, false)

// Save without structural changes and reopen.
const saved = wb.save()
const reopened = openWorkbook(saved.buffer, { filePath: 'saved.xlsx' })
assert.deepEqual(reopened.listSheets().map(sheet => sheet.name), ['Sales', 'Styled', 'Dashboard', 'Data', 'SalesChart'])
assert.equal(reopened.getStyles().numberFormatCode(5), '"$"#,##0.00')
console.log('workbook + styles smoke tests passed', { changed: saved.changedParts.length, bytes: saved.buffer.length })
