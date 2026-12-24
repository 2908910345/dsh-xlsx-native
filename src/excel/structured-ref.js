/**
 * Structured table reference scanner and range resolver.
 *
 * Excel writes a structured reference as an optional table name followed by a
 * bracketed specifier, for example `Sales[Amount]`, `Sales[[#Headers],[Amount]]`
 * or `Sales[@Amount]`. This module turns that syntax into a small descriptor;
 * the evaluator looks up the table through tables.js and wraps the resolved
 * rectangle in its own RangeValue.
 *
 * Supported forms:
 *   [Column]                       current table, data rows
 *   [@Column] and [@]             current row of the current table
 *   Table[Column]                  data rows of one column
 *   Table[@Column]                 current row of one column
 *   Table[[#Headers|#Data|#Totals|#All],[Column]]
 *   Table[#Headers|#Data|#Totals|#All]        all columns of that region
 *   Table[[First]:[Last]] and Table[[#Data],[First]:[Last]]
 *   Table[[#This Row],[Column]]    same row as the formula
 *
 * Unknown specifiers, extra column specifiers and unterminated brackets raise
 * a StructuredReferenceError so the tokenizer can report an explicit parse
 * error instead of silently treating the text as a defined name.
 */

import { attr } from './xml.js'

export class StructuredReferenceError extends Error {
  constructor(message) {
    super(message)
    this.name = 'StructuredReferenceError'
  }
}

const SCOPE_BY_KEY = new Map([
  ['all', 'all'],
  ['data', 'data'],
  ['headers', 'headers'],
  ['totals', 'totals'],
  ['thisrow', 'thisRow'],
])

const ESCAPABLE = new Set(['[', ']', '#', '@', "'"])

function skipSpaces(source, index) {
  let cursor = index
  while (cursor < source.length && /\s/u.test(source[cursor])) cursor++
  return cursor
}

/**
 * Read the content of a bracketed item, unescaping Excel's apostrophe escapes
 * (`'[`, `']`, `'#`, `'@` and `''`) and stopping at the matching `]`.
 * @returns {{text: string, next: number, escaped: boolean}}
 */
function readBracketed(source, start) {
  let cursor = start
  let text = ''
  let escaped = false
  while (cursor < source.length) {
    const character = source[cursor]
    if (character === "'") {
      const next = source[cursor + 1]
      if (next !== undefined && ESCAPABLE.has(next)) {
        escaped = true
        text += next
        cursor += 2
        continue
      }
      text += character
      cursor++
      continue
    }
    if (character === ']') return { text, next: cursor + 1, escaped }
    if (character === '[') {
      throw new StructuredReferenceError('nested "[" must be escaped with an apostrophe in a structured reference')
    }
    text += character
    cursor++
  }
  throw new StructuredReferenceError('unterminated structured reference: missing "]"')
}

function scopeOf(text) {
  const key = text.slice(1).replace(/\s+/gu, '').toLowerCase()
  const scope = SCOPE_BY_KEY.get(key)
  if (scope === undefined) throw new StructuredReferenceError(`unknown structured reference specifier "${text}"`)
  return scope
}

function columnNameOf(text, context) {
  const name = text.trim()
  if (name === '') throw new StructuredReferenceError(`${context}: column name is empty`)
  if (name.startsWith('#')) throw new StructuredReferenceError(`${context}: "${name}" is not a column name`)
  return name
}

function expectClose(source, start) {
  const cursor = skipSpaces(source, start)
  if (source[cursor] === ']') return cursor + 1
  if (cursor >= source.length) throw new StructuredReferenceError('unterminated structured reference: missing "]"')
  throw new StructuredReferenceError(`expected "]" in structured reference, found "${source[cursor]}"`)
}

/** Read `[Column]` or `[Column]:[Column]` after an `@` alias. */
function readAtColumnRange(source, start, specifier) {
  const first = readBracketed(source, start + 1)
  specifier.column = columnNameOf(first.text, 'structured reference')
  let cursor = skipSpaces(source, first.next)
  if (source[cursor] === ':') {
    cursor = skipSpaces(source, cursor + 1)
    if (source[cursor] !== '[') throw new StructuredReferenceError('a structured reference column range needs a "[" after ":"')
    const second = readBracketed(source, cursor + 1)
    specifier.columnEnd = columnNameOf(second.text, 'structured reference column range')
    cursor = second.next
  }
  return cursor
}

/** Read the `[ ... ], [ ... ]` body after the outer `[` of a compound reference. */
function readCompound(source, start, specifier) {
  let cursor = start
  let sawColumn = false
  let sawScope = false
  while (true) {
    cursor = skipSpaces(source, cursor)
    if (source[cursor] !== '[') throw new StructuredReferenceError('expected "[" in structured reference')
    const item = readBracketed(source, cursor + 1)
    cursor = item.next
    let text = item.text.trim()
    if (text === '') throw new StructuredReferenceError('empty specifier in structured reference')
    if (text.startsWith('#') && !item.escaped) {
      if (sawScope) throw new StructuredReferenceError('multiple structured reference specifiers are not supported')
      const scope = scopeOf(text)
      specifier.scope = scope
      if (scope === 'thisRow') specifier.currentRow = true
      sawScope = true
    } else {
      if (sawColumn) {
        throw new StructuredReferenceError('multiple structured reference columns are not supported; use [[First]:[Last]] for a range')
      }
      if (text.startsWith('@')) {
        specifier.currentRow = true
        text = text.slice(1).trim()
        if (text.startsWith('[') && text.endsWith(']')) text = text.slice(1, -1).trim()
        if (text !== '') specifier.column = columnNameOf(text, 'structured reference column')
      } else {
        specifier.column = columnNameOf(text, 'structured reference column')
      }
      sawColumn = true
      cursor = skipSpaces(source, cursor)
      if (source[cursor] === ':') {
        cursor = skipSpaces(source, cursor + 1)
        if (source[cursor] !== '[') throw new StructuredReferenceError('a structured reference column range needs a "[" after ":"')
        const endItem = readBracketed(source, cursor + 1)
        specifier.columnEnd = columnNameOf(endItem.text, 'structured reference column range')
        cursor = endItem.next
      }
    }
    cursor = skipSpaces(source, cursor)
    if (source[cursor] === ',') {
      cursor++
      continue
    }
    if (source[cursor] === ']') return cursor + 1
    if (cursor >= source.length) throw new StructuredReferenceError('unterminated structured reference: missing "]"')
    throw new StructuredReferenceError(`expected "," or "]" in structured reference, found "${source[cursor]}"`)
  }
}

/**
 * Read one bracketed structured reference starting at `start`.
 * @param {string} source
 * @param {number} start index of the opening `[`
 * @returns {{specifier: {column?: string, columnEnd?: string, scope: string, currentRow: boolean}, length: number}}
 */
export function scanStructuredReference(source, start) {
  if (source[start] !== '[') throw new StructuredReferenceError('a structured reference must start with "["')
  const specifier = { column: undefined, columnEnd: undefined, scope: 'data', currentRow: false }
  let cursor = skipSpaces(source, start + 1)

  if (source[cursor] === '[') {
    cursor = readCompound(source, cursor, specifier)
  } else if (source[cursor] === '@') {
    specifier.currentRow = true
    cursor = skipSpaces(source, cursor + 1)
    if (source[cursor] === '[') {
      cursor = readAtColumnRange(source, cursor, specifier)
      cursor = expectClose(source, cursor)
    } else if (source[cursor] === ']') {
      cursor++
    } else {
      const item = readBracketed(source, cursor)
      if (item.text.trim() !== '') specifier.column = item.text.trim()
      cursor = item.next
    }
  } else {
    const item = readBracketed(source, cursor)
    const text = item.text.trim()
    if (text === '') throw new StructuredReferenceError('empty structured reference "[]"')
    if (text.startsWith('#') && !item.escaped) {
      const scope = scopeOf(text)
      specifier.scope = scope
      if (scope === 'thisRow') specifier.currentRow = true
    } else {
      specifier.column = text
    }
    cursor = item.next
  }

  if (specifier.columnEnd !== undefined && specifier.column === undefined) {
    throw new StructuredReferenceError('a structured reference column range needs a starting column')
  }
  return { specifier, length: cursor - start }
}

/**
 * Parse a complete structured reference, including an optional table name.
 * @param {string} text
 */
export function parseStructuredReference(text) {
  const source = String(text ?? '').trim()
  const start = source.indexOf('[')
  if (start < 0) throw new StructuredReferenceError(`"${source}" is not a structured reference`)
  let table = null
  if (start > 0) {
    table = source.slice(0, start).trim()
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(table)) {
      throw new StructuredReferenceError(`invalid table name "${table}" in structured reference`)
    }
  }
  const scanned = scanStructuredReference(source, start)
  if (start + scanned.length !== source.length) {
    throw new StructuredReferenceError(`unexpected text after structured reference: "${source.slice(start + scanned.length)}"`)
  }
  return { table, ...scanned.specifier }
}

function rowCount(table, name, fallback) {
  const raw = attr(table.root, name)
  if (raw === undefined) return fallback
  const value = Number(raw)
  return Number.isInteger(value) && value >= 0 ? value : null
}

/**
 * Resolve a structured reference against a TableRef from tables.js.
 *
 * `currentRow` is the 1-based row of the formula cell (context.cell.row). It is
 * only needed for `@` / `#This Row` references; other forms ignore it. The
 * return value is either `{range}` or an Excel error string in `{error}`.
 *
 * @param {{range: {r1:number,c1:number,r2:number,c2:number}, root: any, columns: {name: string}[]}} table
 * @param {{column?: string, columnEnd?: string, scope?: string, currentRow?: boolean}} specifier
 * @param {number|undefined} currentRow
 * @returns {{range: {r1:number,c1:number,r2:number,c2:number}}|{error: string}}
 */
export function resolveStructuredReference(table, specifier, currentRow) {
  if (table === undefined || table === null || table.range === undefined) return { error: '#REF!' }
  const range = table.range
  const headerCount = rowCount(table, 'headerRowCount', 1)
  const totalsCount = rowCount(table, 'totalsRowCount', 0)
  if (headerCount === null || totalsCount === null) return { error: '#REF!' }
  if (headerCount + totalsCount > range.r2 - range.r1 + 1) return { error: '#REF!' }

  const dataR1 = range.r1 + headerCount
  const dataR2 = range.r2 - totalsCount
  const scope = specifier.scope ?? 'data'
  let r1
  let r2

  if (specifier.currentRow === true || scope === 'thisRow') {
    if (currentRow === undefined || currentRow === null || !Number.isInteger(currentRow)) return { error: '#VALUE!' }
    if (currentRow < range.r1 || currentRow > range.r2) return { error: '#REF!' }
    r1 = currentRow
    r2 = currentRow
  } else if (scope === 'headers') {
    if (headerCount === 0) return { error: '#REF!' }
    r1 = range.r1
    r2 = range.r1 + headerCount - 1
  } else if (scope === 'totals') {
    if (totalsCount === 0) return { error: '#REF!' }
    r1 = dataR2 + 1
    r2 = range.r2
  } else if (scope === 'all') {
    r1 = range.r1
    r2 = range.r2
  } else if (scope === 'data') {
    if (dataR1 > dataR2) return { error: '#REF!' }
    r1 = dataR1
    r2 = dataR2
  } else {
    return { error: '#REF!' }
  }

  const columns = Array.isArray(table.columns) ? table.columns : []
  const width = range.c2 - range.c1 + 1
  const findColumn = name => {
    if (name === undefined || name === null) return undefined
    const wanted = String(name).trim().toLowerCase()
    const limit = Math.min(columns.length, width)
    for (let index = 0; index < limit; index++) {
      if (String(columns[index].name ?? '').trim().toLowerCase() === wanted) return index
    }
    return -1
  }

  let c1 = range.c1
  let c2 = range.c2
  if (specifier.column !== undefined) {
    const startIndex = findColumn(specifier.column)
    if (startIndex === -1) return { error: '#REF!' }
    if (specifier.columnEnd !== undefined) {
      const endIndex = findColumn(specifier.columnEnd)
      if (endIndex === -1) return { error: '#REF!' }
      c1 = range.c1 + Math.min(startIndex, endIndex)
      c2 = range.c1 + Math.max(startIndex, endIndex)
    } else {
      c1 = range.c1 + startIndex
      c2 = c1
    }
  } else if (specifier.columnEnd !== undefined) {
    return { error: '#REF!' }
  }

  return { range: { r1, c1, r2, c2 } }
}
