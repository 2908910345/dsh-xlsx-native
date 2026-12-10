import assert from 'node:assert/strict'
import { readZip, writeZip } from '../src/excel/zip.js'
import { parseXml, serializeXml, attr, child, setAttr } from '../src/excel/xml.js'
import { parseRange, parseCellRef, columnLabel, parseLineSelection } from '../src/excel/refs.js'

// ZIP round trip ------------------------------------------------------------
const entries = new Map()
const order = []
for (const [name, value] of [['hello.txt', 'hello world'], ['dir/数据.xml', '<a>1</a>'], ['empty.bin', '']]) {
  const data = Buffer.from(value, 'utf8')
  entries.set(name, { name, data })
  order.push(name)
}
const zipped = writeZip({ entries, order })
const reopened = readZip(zipped)
assert.deepEqual(reopened.order, order)
assert.equal(reopened.entries.get('hello.txt').data.toString(), 'hello world')
assert.equal(reopened.entries.get('dir/数据.xml').data.toString(), '<a>1</a>')
assert.equal(reopened.entries.get('empty.bin').data.length, 0)

// XML round trip ------------------------------------------------------------
const source = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:B2"/>
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="2"/></row>
  </sheetData>
  <!-- keep me -->
  <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
  <extLst><ext uri="{X}"><x:foo xmlns:x="urn:x" value="a&amp;b"/></ext></extLst>
</worksheet>`
const doc = parseXml(source)
const root = doc.children.find(node => node.type === 'element')
assert.equal(root.name, 'worksheet')
assert.equal(attr(root, 'xmlns:r'), 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
const sheetData = child(root, 'sheetData')
assert.equal(sheetData.children.filter(node => node.type === 'element').length, 1)
setAttr(root, 'newAttr', 'x&y"z')
const serialized = serializeXml(doc)
const reparsed = parseXml(serialized)
const root2 = reparsed.children.find(node => node.type === 'element')
assert.equal(attr(root2, 'newAttr'), 'x&y"z')
assert.equal(serializeXml(reparsed), serialized)
assert.ok(!serialized.includes('<!-- keep me -->') === false)

// Entity preservation
const entityDoc = parseXml('<t xml:space="preserve">  a &lt; b &amp; c &#65;  </t>')
const entityRoot = entityDoc.children.find(node => node.type === 'element')
assert.equal(entityRoot.children[0].value, '  a < b & c A  ')
assert.equal(serializeXml(entityDoc), '<t xml:space="preserve">  a &lt; b &amp; c A  </t>')

// References ----------------------------------------------------------------
assert.deepEqual(parseCellRef('$B$10'), { row: 10, col: 2, absRow: true, absCol: true, ref: 'B10' })
assert.equal(columnLabel(16384), 'XFD')
assert.deepEqual(parseRange('A1:B2'), { sheet: undefined, r1: 1, c1: 1, r2: 2, c2: 2, ref: 'A1:B2' })
assert.deepEqual(parseRange("'My Sheet'!C3"), { sheet: 'My Sheet', r1: 3, c1: 3, r2: 3, c2: 3, ref: 'C3' })
assert.equal(parseRange('A:C').r2, 1048576)
assert.deepEqual(parseLineSelection(['2:3', '7'], 'row'), [{ start: 2, end: 3 }, { start: 7, end: 7 }])
console.log('kernel smoke tests passed')
