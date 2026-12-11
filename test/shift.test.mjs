import assert from 'node:assert/strict'
import { rewriteStructuralReferences, shiftRange, shiftSpan, editCutsRange } from '../src/excel/shift.js'

const insertRow = (start, count = 1) => ({ axis: 'row', mode: 'insert', start, count })
const delRow = (start, count) => ({ axis: 'row', mode: 'delete', start, count })
const insertCol = (start, count = 1) => ({ axis: 'col', mode: 'insert', start, count })
const delCol = (start, count) => ({ axis: 'col', mode: 'delete', start, count })

/* spans ---------------------------------------------------------------- */
assert.deepEqual(shiftSpan(5, 5, insertRow(1)), [6, 6])
assert.deepEqual(shiftSpan(1, 3, insertRow(5)), [1, 3])
assert.deepEqual(shiftSpan(1, 10, insertRow(5)), [1, 11])
assert.deepEqual(shiftSpan(5, 10, insertRow(3)), [6, 11])
assert.deepEqual(shiftSpan(1, 3, delRow(5, 2)), [1, 3])
assert.deepEqual(shiftSpan(8, 9, delRow(5, 2)), [6, 7])
assert.deepEqual(shiftSpan(6, 6, delRow(5, 2)), null)
assert.deepEqual(shiftSpan(4, 6, delRow(5, 2)), [4, 4])
assert.deepEqual(shiftSpan(5, 9, delRow(5, 2)), [5, 7])
assert.deepEqual(shiftSpan(1, 9, delRow(5, 2)), [1, 7])
assert.throws(() => shiftSpan(1, 1, { axis: 'row', mode: 'insert', start: 1_048_576, count: 5 }), /exceeds/u)

assert.deepEqual(shiftRange({ r1: 2, c1: 1, r2: 4, c2: 3 }, delRow(3, 5)), { r1: 2, c1: 1, r2: 2, c2: 3 })
assert.equal(shiftRange({ r1: 3, c1: 1, r2: 4, c2: 3 }, delRow(3, 5)), null)

assert.equal(editCutsRange({ r1: 3, c1: 1, r2: 7, c2: 2 }, insertRow(4)), true)
assert.equal(editCutsRange({ r1: 3, c1: 1, r2: 7, c2: 2 }, insertRow(3)), false)
assert.equal(editCutsRange({ r1: 3, c1: 1, r2: 7, c2: 2 }, delRow(7, 1)), true)
assert.equal(editCutsRange({ r1: 3, c1: 1, r2: 7, c2: 2 }, delRow(8, 1)), false)

/* text rewriting -------------------------------------------------------- */
const rewrite = (text, edit, sheetName = 'Sales', owned = true) =>
  rewriteStructuralReferences(text, edit, { sheetName, owned })

assert.equal(rewrite('A5', insertRow(3)).text, 'A6')
assert.equal(rewrite('A5+B5', insertRow(5)).text, 'A6+B6')
assert.equal(rewrite('SUM(A1:A10)', insertRow(5)).text, 'SUM(A1:A11)')
assert.equal(rewrite('SUM(A1:A10)', delRow(3, 2)).text, 'SUM(A1:A8)')
assert.equal(rewrite('SUM(A1:A10)', delRow(1, 10)).text, 'SUM(#REF!)')
assert.equal(rewrite('$A$5', insertRow(1)).text, '$A$6')
assert.equal(rewrite('A1+A1', insertRow(2)).count, 2)
assert.equal(rewrite('"A1"&A1', insertRow(1)).text, '"A1"&A2')

// Sheet-qualified references only move for the edited sheet.
assert.equal(rewrite("'Sales Data'!A5", insertRow(1), 'Sales Data').text, "'Sales Data'!A6")
assert.equal(rewrite('Sales!A5', insertRow(1)).text, 'Sales!A6')
assert.equal(rewrite('Other!A5', insertRow(1)).text, 'Other!A5')
assert.equal(rewrite('Other!A5', insertRow(1), 'Sales', false).text, 'Other!A5')
assert.equal(rewrite('Sales!A5', insertRow(1), 'Sales', false).text, 'Sales!A6')
assert.equal(rewrite('[1]Sales!A5', insertRow(1)).text, '[1]Sales!A5')
assert.equal(rewrite("[Book.xlsx]'Sales'!A5", insertRow(1)).text, "[Book.xlsx]'Sales'!A5")

// Unqualified references are only moved when the formula lives on the sheet.
assert.equal(rewrite('A5', insertRow(1), 'Sales', false).text, 'A5')

// Function names that look like cell addresses are left alone.
assert.equal(rewrite('LOG10(A2)', insertRow(1)).text, 'LOG10(A3)')
assert.equal(rewrite('Table1[Sales]', insertRow(1)).text, 'Table1[Sales]')
assert.equal(rewrite('SUM(Sales!A1:A3)', insertRow(1)).text, 'SUM(Sales!A2:A4)')

// Whole columns and whole rows keep their notation.
assert.equal(rewrite('SUM(A:A)', insertCol(1)).text, 'SUM(B:B)')
assert.equal(rewrite('SUM($A:$C)', insertCol(2)).text, 'SUM($A:$D)')
assert.equal(rewrite('SUM(A:C)', delCol(2, 1)).text, 'SUM(A:B)')
assert.equal(rewrite('SUM(5:5)', insertRow(1)).text, 'SUM(6:6)')
assert.equal(rewrite('SUM(5:9)', insertRow(7)).text, 'SUM(5:10)')

// Deleting a row that a single cell points at yields #REF!.
assert.equal(rewrite('A5', delRow(5, 1)).text, '#REF!')
assert.equal(rewrite('A5', delRow(4, 2)).text, '#REF!')
assert.equal(rewrite('A5', delCol(1, 1)).text, '#REF!')
assert.equal(rewrite('B5', delCol(1, 1)).text, 'A5')

// Space-separated sqref lists are rewritten one by one.
assert.equal(rewrite('A1:B2 C3 A10', insertRow(1)).text, 'A2:B3 C4 A11')

// Defined-name style text with a name prefix and a sheet qualifier.
assert.equal(
  rewrite('Sales!$A$1:$B$2', insertRow(2), 'Sales').text,
  'Sales!$A$1:$B$3',
)

// Parenthesised ranges, functions and percentages keep working.
assert.equal(rewrite('(A1+A2)*10%', insertRow(1)).text, '(A2+A3)*10%')

console.log('shift tests passed')
