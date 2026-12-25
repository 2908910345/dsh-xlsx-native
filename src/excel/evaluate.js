/**
 * Formula evaluation against the workbook's current cell values.
 *
 * The plugin never recalculates a workbook in place: Excel/WPS owns the cached
 * `<v>` results. This module is a small, dependency-free calculator that reads
 * the cells the package actually contains (formulas and stored values), parses
 * the subset of the formula language that appears in practice, and returns the
 * result Excel would show. It exists so a caller can compare a computed result
 * with the cache and report a stale workbook.
 *
 * Design constraints:
 *  - zero runtime dependencies, pure ESM;
 *  - evaluation must never mutate the package or throw for a bad formula: every
 *    failure becomes an Excel error value or an `unsupported` entry;
 *  - the parser is a hand-written tokenizer + precedence-climbing parser, and
 *    the function library is an explicit table so unsupported features are
 *    reported instead of guessed;
 *  - cell evaluation is memoized per (sheet, reference) and cycle-detecting, so
 *    a circular reference is reported instead of hanging.
 *
 * Deliberate limitations: no array/CSE formulas, no implicit intersection (a
 * multi-cell range used as a scalar is `#VALUE!`), no locale-specific TEXT
 * patterns, no volatile functions and no external workbook references. Common
 * Excel table structured references are supported; see structured-ref.js.
 */

import { MAX_COLUMN, MAX_ROW, columnToIndex, formatCellRef, parseCellRef, parseRange } from './refs.js'
import { scanSheetCells } from './sheet.js'
import { cleanNumber, isIsoDateString, isoToSerial, serialToIso } from './values.js'
import { listTables } from './tables.js'
import {
  StructuredReferenceError, resolveStructuredReference, scanStructuredReference,
} from './structured-ref.js'

const DEFAULT_MAX_CELLS = 200_000
const DEFAULT_TOLERANCE = 1e-9
const MAX_DEPTH = 512
const MAX_RANGE_CELLS = 1_000_000
const MS_PER_DAY = 86_400_000

const ERR_DIV0 = '#DIV/0!'
const ERR_VALUE = '#VALUE!'
const ERR_NA = '#N/A'
const ERR_NAME = '#NAME?'
const ERR_REF = '#REF!'
const ERR_NUM = '#NUM!'

/* ------------------------------------------------------------------ */
/* scalar helpers                                                      */
/* ------------------------------------------------------------------ */

/** @param {string} text */
function errorValue(text) {
  return { error: text }
}

/** @param {any} value */
function isErrorValue(value) {
  return value !== null && typeof value === 'object'
    && (typeof value.error === 'string' || typeof value.uncomputed === 'string')
}

/** A value that could not be computed; dependents propagate it as unsupported. */
function uncomputedValue(reason) {
  return { uncomputed: reason }
}

/** @param {any} value */
function isUncomputed(value) {
  return value !== null && typeof value === 'object' && typeof value.uncomputed === 'string'
}

/** @param {any} value */
function isBlank(value) {
  return value === null || value === undefined
}

/** Excel "General" number text, trimmed to 15 significant digits. */
function formatGeneral(value) {
  if (!Number.isFinite(value)) return String(value)
  return String(cleanNumber(value))
}

/** Convert a scalar to its Excel text form. Errors are handled by callers. */
function coerceText(value) {
  if (isErrorValue(value)) return value.error
  if (isBlank(value)) return ''
  if (typeof value === 'string') return value
  if (typeof value === 'number') return formatGeneral(value)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return String(value)
}

/** Parse a numeric string the way Excel coerces text ("5", "1,200", "50%"). */
function parseNumericText(text) {
  if (typeof text !== 'string') return null
  let candidate = text.trim()
  if (candidate === '') return null
  let percent = false
  if (candidate.endsWith('%')) {
    percent = true
    candidate = candidate.slice(0, -1).trim()
  }
  if (candidate === '') return null
  const plain = candidate.replaceAll(',', '')
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(plain)) return null
  const value = Number(plain)
  if (!Number.isFinite(value)) return null
  return percent ? value / 100 : value
}

/** Convert a scalar to a number, or an error value. */
function coerceNumber(value) {
  if (isErrorValue(value)) return value
  if (isBlank(value)) return 0
  if (typeof value === 'number') return value
  if (typeof value === 'boolean') return value ? 1 : 0
  if (typeof value === 'string') {
    const trimmed = value.trim()
    if (trimmed === '') return 0
    const parsed = parseNumericText(trimmed)
    return parsed === null ? errorValue(ERR_VALUE) : parsed
  }
  return errorValue(ERR_VALUE)
}

/** Convert a scalar to a boolean, or an error value. */
function coerceBoolean(value) {
  if (isErrorValue(value)) return value
  if (isBlank(value)) return false
  if (typeof value === 'boolean') return value
  if (typeof value === 'number') return value !== 0
  if (typeof value === 'string') {
    const text = value.trim().toLowerCase()
    if (text === 'true') return true
    if (text === 'false') return false
    if (text === '') return false
    return errorValue(ERR_VALUE)
  }
  return errorValue(ERR_VALUE)
}

/** Fill a blank operand with the neutral value of the other operand's type. */
function blankLike(value, other) {
  if (!isBlank(value)) return value
  if (typeof other === 'number') return 0
  if (typeof other === 'string') return ''
  if (typeof other === 'boolean') return false
  return 0
}

function valueRank(value) {
  if (typeof value === 'number') return 0
  if (typeof value === 'string') return 1
  if (typeof value === 'boolean') return 2
  return 3
}

/**
 * Compare two scalars with Excel's type ordering (numbers < text < FALSE <
 * TRUE) and its case-insensitive text collation.
 * @returns {number} negative, zero or positive
 */
function compareScalars(left, right) {
  const a = blankLike(left, right)
  const b = blankLike(right, left)
  const rankA = valueRank(a)
  const rankB = valueRank(b)
  if (rankA !== rankB) return rankA < rankB ? -1 : 1
  if (typeof a === 'number') return a === b ? 0 : a < b ? -1 : 1
  if (typeof a === 'string') {
    const foldedA = a.toLowerCase()
    const foldedB = b.toLowerCase()
    return foldedA === foldedB ? 0 : foldedA < foldedB ? -1 : 1
  }
  if (typeof a === 'boolean') return a === b ? 0 : a ? 1 : -1
  return 0
}

/** Excel wildcard match (`*` any run, `?` one character), case-insensitive. */
function wildcardMatch(text, pattern) {
  let source = '^'
  for (const character of pattern) {
    if (character === '*') source += '[\\s\\S]*'
    else if (character === '?') source += '[\\s\\S]'
    else source += character.replace(/[.*+?^${}()|[\]\\]/u, '\\$&')
  }
  source += '$'
  try {
    return new RegExp(source, 'iu').test(text)
  } catch {
    return false
  }
}

/** Serial number of a UTC millisecond timestamp in the workbook's epoch. */
function serialFromUtc(milliseconds, date1904) {
  if (date1904) return (milliseconds - Date.UTC(1904, 0, 1)) / MS_PER_DAY
  const days = (milliseconds - Date.UTC(1899, 11, 30)) / MS_PER_DAY
  // Excel pretends 1900 was a leap year: dates before 1900-03-01 are shifted.
  return days < 61 ? days - 1 : days
}

/** Serial number of a numeric value, or null for text/booleans. */
function numericValueOf(value, date1904) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null
  if (typeof value === 'string') {
    const trimmed = value.trim()
    if (isIsoDateString(trimmed)) {
      try {
        return isoToSerial(trimmed, date1904)
      } catch {
        return null
      }
    }
    return parseNumericText(trimmed)
  }
  return null
}

/** Year/month/day parts of a serial number, ISO string or numeric date value. */
function datePartsOf(value, date1904) {
  if (isErrorValue(value)) return value
  const serial = numericValueOf(value, date1904)
  if (serial === null) return errorValue(ERR_VALUE)
  if (serial < 0) return errorValue(ERR_NUM)
  const iso = serialToIso(serial, date1904)
  const match = /^(\d{4})-(\d{2})-(\d{2})/u.exec(iso)
  if (match === null) return errorValue(ERR_VALUE)
  return { year: Number(match[1]), month: Number(match[2]), day: Number(match[3]) }
}

/* ------------------------------------------------------------------ */
/* ranges                                                              */
/* ------------------------------------------------------------------ */

/**
 * A rectangular reference, or a single scalar wrapped as a 1x1 range so a
 * function that requires a range argument still accepts a plain value.
 */
class RangeValue {
  constructor(sheet, r1, c1, r2, c2, options = {}) {
    this.sheet = sheet
    this.r1 = r1
    this.c1 = c1
    this.r2 = r2
    this.c2 = c2
    this.wholeColumn = options.wholeColumn === true
    this.wholeRow = options.wholeRow === true
    this.hasFixed = options.hasFixed === true
    this.fixed = options.fixed
  }

  static ofScalar(sheet, value) {
    return new RangeValue(sheet, 1, 1, 1, 1, { hasFixed: true, fixed: value })
  }
}

/** A computed rectangular array produced by element-wise operators over ranges. */
class ArrayValue {
  constructor(rows, columns, values) {
    this.rows = rows
    this.columns = columns
    this.values = values
  }
}

/* ------------------------------------------------------------------ */
/* tokenizer                                                           */
/* ------------------------------------------------------------------ */

class ParseError extends Error {}

/** Column index or null when the label is not a legal column. */
function columnIndexOrNull(label) {
  try {
    return columnToIndex(label)
  } catch {
    return null
  }
}

/**
 * Read an area, whole-column, whole-row or single-cell reference at `start`.
 * @returns {{r1:number,c1:number,r2:number,c2:number,wholeColumn:boolean,wholeRow:boolean,length:number}|null}
 */
function readReference(source, start) {
  const rest = source.slice(start)

  const rows = /^(\d{1,7}):(\d{1,7})(?![A-Za-z0-9_.])/u.exec(rest)
  if (rows !== null) {
    const r1 = Number(rows[1])
    const r2 = Number(rows[2])
    if (!validRow(r1) || !validRow(r2)) return null
    return { ...normalizeRect(r1, 1, r2, MAX_COLUMN), wholeColumn: false, wholeRow: true, length: rows[0].length }
  }

  const area = /^\$?([A-Za-z]{1,3})\$?(\d{1,7}):\$?([A-Za-z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_.(])/u.exec(rest)
  if (area !== null) {
    const c1 = columnIndexOrNull(area[1])
    const c2 = columnIndexOrNull(area[3])
    const r1 = Number(area[2])
    const r2 = Number(area[4])
    if (c1 === null || c2 === null || !validRow(r1) || !validRow(r2)) return null
    return { ...normalizeRect(r1, c1, r2, c2), wholeColumn: false, wholeRow: false, length: area[0].length }
  }

  const columns = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_.(])/u.exec(rest)
  if (columns !== null) {
    const c1 = columnIndexOrNull(columns[1])
    const c2 = columnIndexOrNull(columns[2])
    if (c1 === null || c2 === null) return null
    return { ...normalizeRect(1, c1, MAX_ROW, c2), wholeColumn: true, wholeRow: false, length: columns[0].length }
  }

  const cell = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_.(])/u.exec(rest)
  if (cell !== null) {
    const column = columnIndexOrNull(cell[1])
    const row = Number(cell[2])
    if (column === null || !validRow(row)) return null
    return { ...normalizeRect(row, column, row, column), wholeColumn: false, wholeRow: false, length: cell[0].length }
  }

  return null
}

function validRow(row) {
  return Number.isInteger(row) && row >= 1 && row <= MAX_ROW
}

function normalizeRect(r1, c1, r2, c2) {
  return {
    r1: Math.min(r1, r2), c1: Math.min(c1, c2),
    r2: Math.max(r1, r2), c2: Math.max(c1, c2),
  }
}

function isDigit(character) {
  return character >= '0' && character <= '9'
}

function isLetter(character) {
  return (character >= 'A' && character <= 'Z') || (character >= 'a' && character <= 'z')
}

const NAME_START = /[\p{L}_\\]/u
const NAME_PART = /[\p{L}\p{N}_.\\]/u

/**
 * Read a bracketed structured reference and wrap it as a token. Scanner errors
 * become parse errors so a malformed reference is reported as unsupported
 * instead of leaking an exception out of the evaluator.
 */
function readStructuredToken(source, start, table, sheet) {
  let scanned
  try {
    scanned = scanStructuredReference(source, start)
  } catch (error) {
    if (error instanceof StructuredReferenceError) throw new ParseError(error.message)
    throw error
  }
  return {
    token: { type: 'structured', table, ...(sheet === undefined ? {} : { sheet }), ...scanned.specifier },
    length: scanned.length,
  }
}

/** Read `Table[Column]` after a sheet qualifier such as `Sales!` or `'Sales Data'!`. */
function readQualifiedStructuredToken(source, start, sheet) {
  const identifier = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u.exec(source.slice(start))
  if (identifier === null) return null
  const table = identifier[0]
  let bracket = start + table.length
  while (bracket < source.length && /\s/u.test(source[bracket])) bracket++
  if (source[bracket] !== '[') return null
  const { token, length: structuredLength } = readStructuredToken(source, bracket, table, sheet)
  return { token, end: bracket + structuredLength }
}

/**
 * Tokenize a formula body. Produces literals, references with an optional sheet
 * prefix, structured table references, defined names, function names and
 * operators.
 * @param {string} source
 */
function tokenize(source) {
  const tokens = []
  const length = source.length
  let index = 0

  const skipSpaces = () => {
    while (index < length && (source[index] === ' ' || source[index] === '\t' || source[index] === '\r' || source[index] === '\n')) index++
  }

  while (index < length) {
    skipSpaces()
    if (index >= length) break
    const character = source[index]

    if (character === '"') {
      let value = ''
      index++
      let closed = false
      while (index < length) {
        const current = source[index]
        if (current === '"') {
          if (source[index + 1] === '"') {
            value += '"'
            index += 2
            continue
          }
          index++
          closed = true
          break
        }
        value += current
        index++
      }
      if (!closed) throw new ParseError('unterminated string literal')
      tokens.push({ type: 'string', value })
      continue
    }

    if (character === "'") {
      let name = ''
      index++
      let closed = false
      while (index < length) {
        const current = source[index]
        if (current === "'") {
          if (source[index + 1] === "'") {
            name += "'"
            index += 2
            continue
          }
          index++
          closed = true
          break
        }
        name += current
        index++
      }
      if (!closed) throw new ParseError('unterminated quoted sheet name')
      skipSpaces()
      if (source[index] !== '!') throw new ParseError('quoted sheet name is not followed by "!"')
      index++
      skipSpaces()
      const reference = readReference(source, index)
      if (reference !== null) {
        index += reference.length
        tokens.push({ type: 'ref', sheet: name, ...reference })
        continue
      }
      const structured = readQualifiedStructuredToken(source, index, name)
      if (structured !== null) {
        index = structured.end
        tokens.push(structured.token)
        continue
      }
      throw new ParseError('quoted sheet name is not followed by a reference')
    }

    if (character === '#') {
      // Excel stores a deleted reference (or a literal error) as "#REF!" and
      // friends inside the formula body; keep it as an error value.
      const literal = /^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!)/iu.exec(source.slice(index))
      if (literal === null) throw new ParseError('unexpected character "#"')
      tokens.push({ type: 'error', value: errorValue(`#${literal[1].toUpperCase()}`) })
      index += literal[0].length
      continue
    }

    if (character === '[') {
      // A bare structured reference applies to the table containing the formula.
      const { token, length: structuredLength } = readStructuredToken(source, index, null)
      tokens.push(token)
      index += structuredLength
      continue
    }

    if (character === '(' || character === ')' || character === ',' || character === ';' || character === '%') {
      tokens.push({ type: 'op', value: character })
      index++
      continue
    }

    if (character === '+' || character === '-' || character === '*' || character === '/' || character === '^' || character === '&') {
      tokens.push({ type: 'op', value: character })
      index++
      continue
    }

    if (character === '=' || character === '<' || character === '>') {
      const next = source[index + 1]
      if (character === '<' && next === '>') {
        tokens.push({ type: 'op', value: '<>' })
        index += 2
        continue
      }
      if (next === '=') {
        tokens.push({ type: 'op', value: `${character}=` })
        index += 2
        continue
      }
      tokens.push({ type: 'op', value: character })
      index++
      continue
    }

    if (isDigit(character) || (character === '.' && isDigit(source[index + 1] ?? ''))) {
      const reference = isDigit(character) ? readReference(source, index) : null
      if (reference !== null) {
        index += reference.length
        tokens.push({ type: 'ref', ...reference })
        continue
      }
      const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/u.exec(source.slice(index))
      if (number === null) throw new ParseError(`unexpected character "${character}"`)
      tokens.push({ type: 'number', value: Number(number[0]) })
      index += number[0].length
      continue
    }

    if (character === '$' || isLetter(character) || NAME_START.test(character)) {
      const prefixed = /^([\p{L}_\\][\p{L}\p{N}_.\\]*)\s*!/u.exec(source.slice(index))
      if (prefixed !== null) {
        index += prefixed[0].length
        skipSpaces()
        const reference = readReference(source, index)
        if (reference !== null) {
          index += reference.length
          tokens.push({ type: 'ref', sheet: prefixed[1], ...reference })
          continue
        }
        const structured = readQualifiedStructuredToken(source, index, prefixed[1])
        if (structured !== null) {
          index = structured.end
          tokens.push(structured.token)
          continue
        }
        throw new ParseError('sheet name is not followed by a reference')
      }
      const reference = readReference(source, index)
      if (reference !== null) {
        index += reference.length
        tokens.push({ type: 'ref', ...reference })
        continue
      }
      const identifier = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u.exec(source.slice(index))
      if (identifier === null) throw new ParseError(`unexpected character "${character}"`)
      const name = identifier[0]
      index += name.length
      let structuredStart = index
      while (structuredStart < length
        && (source[structuredStart] === ' ' || source[structuredStart] === '\t' || source[structuredStart] === '\r' || source[structuredStart] === '\n')) {
        structuredStart++
      }
      if (source[structuredStart] === '[') {
        // Table names are workbook-global in Excel, so "SalesTable[Amount]" is
        // enough even when the table lives on another sheet.
        const { token, length: structuredLength } = readStructuredToken(source, structuredStart, name)
        tokens.push(token)
        index = structuredStart + structuredLength
        continue
      }
      if (source[index] === '(') {
        // Excel prefixes functions added after 2007 with "_xlfn."; the stored
        // formula text keeps the prefix even though the function is normal.
        tokens.push({ type: 'func', name: name.toUpperCase().replace(/^_XL(?:FN|WS)\./u, '') })
        continue
      }
      if (/^true$/iu.test(name)) {
        tokens.push({ type: 'boolean', value: true })
        continue
      }
      if (/^false$/iu.test(name)) {
        tokens.push({ type: 'boolean', value: false })
        continue
      }
      tokens.push({ type: 'name', name })
      continue
    }

    throw new ParseError(`unexpected character "${character}"`)
  }

  return tokens
}

/* ------------------------------------------------------------------ */
/* parser                                                              */
/* ------------------------------------------------------------------ */

class TokenParser {
  constructor(tokens) {
    this.tokens = tokens
    this.index = 0
  }

  peek() {
    return this.tokens[this.index]
  }

  isOperator(value) {
    const token = this.peek()
    return token !== undefined && token.type === 'op' && token.value === value
  }

  expectOperator(value) {
    if (!this.isOperator(value)) throw new ParseError(`expected "${value}"`)
    this.index++
  }

  parseExpression() {
    return this.parseComparison()
  }

  parseComparison() {
    let left = this.parseConcat()
    while (true) {
      const token = this.peek()
      if (token === undefined || token.type !== 'op') break
      if (token.value !== '=' && token.value !== '<>' && token.value !== '<' && token.value !== '<=' && token.value !== '>' && token.value !== '>=') break
      this.index++
      left = { type: 'binary', op: token.value, left, right: this.parseConcat() }
    }
    return left
  }

  parseConcat() {
    let left = this.parseAdditive()
    while (this.isOperator('&')) {
      this.index++
      left = { type: 'binary', op: '&', left, right: this.parseAdditive() }
    }
    return left
  }

  parseAdditive() {
    let left = this.parseMultiplicative()
    while (this.isOperator('+') || this.isOperator('-')) {
      const operator = this.peek().value
      this.index++
      left = { type: 'binary', op: operator, left, right: this.parseMultiplicative() }
    }
    return left
  }

  parseMultiplicative() {
    let left = this.parsePower()
    while (this.isOperator('*') || this.isOperator('/')) {
      const operator = this.peek().value
      this.index++
      left = { type: 'binary', op: operator, left, right: this.parsePower() }
    }
    return left
  }

  parsePower() {
    let left = this.parseUnary()
    while (this.isOperator('^')) {
      this.index++
      left = { type: 'binary', op: '^', left, right: this.parseUnary() }
    }
    return left
  }

  parseUnary() {
    if (this.isOperator('-') || this.isOperator('+')) {
      const operator = this.peek().value
      this.index++
      return { type: 'unary', op: operator, operand: this.parseUnary() }
    }
    return this.parsePercent()
  }

  parsePercent() {
    let node = this.parsePrimary()
    while (this.isOperator('%')) {
      this.index++
      node = { type: 'percent', operand: node }
    }
    return node
  }

  parsePrimary() {
    const token = this.peek()
    if (token === undefined) throw new ParseError('unexpected end of formula')
    this.index++

    if (token.type === 'number' || token.type === 'string' || token.type === 'boolean' || token.type === 'error') {
      return { type: 'literal', value: token.value }
    }
    if (token.type === 'ref') {
      return {
        type: 'ref', sheet: token.sheet,
        r1: token.r1, c1: token.c1, r2: token.r2, c2: token.c2,
        wholeColumn: token.wholeColumn === true, wholeRow: token.wholeRow === true,
      }
    }
    if (token.type === 'structured') {
      const node = {
        type: 'tableRef',
        table: token.table,
        scope: token.scope,
        currentRow: token.currentRow === true,
      }
      if (token.sheet !== undefined) node.sheet = token.sheet
      if (token.column !== undefined) node.column = token.column
      if (token.columnEnd !== undefined) node.columnEnd = token.columnEnd
      return node
    }
    if (token.type === 'name') return { type: 'name', name: token.name }
    if (token.type === 'func') {
      this.expectOperator('(')
      const args = []
      while (!this.isOperator(')')) {
        if (this.isOperator(',') || this.isOperator(';')) {
          args.push({ type: 'literal', value: null })
          this.index++
          continue
        }
        args.push(this.parseExpression())
        if (this.isOperator(',') || this.isOperator(';')) {
          this.index++
          continue
        }
        break
      }
      this.expectOperator(')')
      return { type: 'call', name: token.name, args }
    }
    if (token.type === 'op' && token.value === '(') {
      const inner = this.parseExpression()
      this.expectOperator(')')
      return inner
    }
    throw new ParseError(`unexpected "${token.value ?? token.type}"`)
  }
}

/**
 * Parse a formula body into an AST.
 * @param {string} source
 */
function parseFormula(source) {
  const text = String(source ?? '').trim().replace(/^=/u, '')
  if (text === '') throw new ParseError('empty formula')
  const parser = new TokenParser(tokenize(text))
  const ast = parser.parseExpression()
  if (parser.peek() !== undefined) throw new ParseError('unexpected trailing token')
  return ast
}

/* ------------------------------------------------------------------ */
/* evaluation engine                                                   */
/* ------------------------------------------------------------------ */

class Evaluator {
  constructor(workbook, options) {
    this.workbook = workbook
    this.options = options
    this.maxCells = Number.isFinite(Number(options.maxCells)) && Number(options.maxCells) > 0
      ? Math.floor(Number(options.maxCells))
      : DEFAULT_MAX_CELLS
    this.tolerance = Number.isFinite(Number(options.tolerance)) && Number(options.tolerance) >= 0
      ? Number(options.tolerance)
      : DEFAULT_TOLERANCE

    this.sheetIndex = new Map()
    for (const sheet of workbook.listSheets()) {
      if (sheet.kind === 'worksheet') this.sheetIndex.set(sheet.name.toLowerCase(), sheet)
    }

    try {
      this.sharedStrings = workbook.getSharedStrings()
    } catch {
      this.sharedStrings = []
    }
    try {
      this.definedNames = workbook.getDefinedNames()
    } catch {
      this.definedNames = []
    }
    this.nameIndex = null
    this.sheetTables = new Map()
    this.tablesByName = null

    this.stores = new Map()
    this.values = new Map()
    this.parsed = new Map()
    this.stack = []
    this.inProgress = new Map()
    this.circularKeys = new Set()
    this.depthReasons = new Map()
    this.parseFailureKeys = new Set()
    this.unknownFunctionKeys = new Map()
    this.evaluationErrors = new Map()
  }

  /* -------------------------------------------------------------- */
  /* package access                                                */
  /* -------------------------------------------------------------- */

  findSheet(name) {
    if (name === undefined || name === null) return undefined
    return this.sheetIndex.get(String(name).toLowerCase())
  }

  /** Tables on one worksheet, loaded lazily and cached for this evaluation. */
  tablesOnSheet(sheet) {
    const cached = this.sheetTables.get(sheet.partName)
    if (cached !== undefined) return cached
    let tables = []
    try {
      tables = listTables(this.workbook, sheet)
    } catch {
      tables = []
    }
    this.sheetTables.set(sheet.partName, tables)
    return tables
  }

  /** Workbook-wide table index keyed by case-insensitive display name. */
  tableIndex() {
    if (this.tablesByName !== null) return this.tablesByName
    const index = new Map()
    for (const sheet of this.workbook.listSheets()) {
      if (sheet.kind !== 'worksheet') continue
      for (const table of this.tablesOnSheet(sheet)) {
        const name = String(table.displayName ?? '').trim().toLowerCase()
        if (name !== '' && !index.has(name)) index.set(name, { sheet, table })
      }
    }
    this.tablesByName = index
    return index
  }

  findTableRecord(name) {
    return this.tableIndex().get(String(name).trim().toLowerCase())
  }

  findTableOnSheet(sheet, name) {
    const wanted = String(name).trim().toLowerCase()
    return this.tablesOnSheet(sheet).find(table => String(table.displayName ?? '').trim().toLowerCase() === wanted)
  }

  findCurrentTableRecord(sheet, cell) {
    if (cell === undefined || cell === null) return undefined
    for (const table of this.tablesOnSheet(sheet)) {
      const range = table.range
      if (cell.row >= range.r1 && cell.row <= range.r2 && cell.col >= range.c1 && cell.col <= range.c2) {
        return { sheet, table }
      }
    }
    return undefined
  }

  store(sheet) {
    let store = this.stores.get(sheet.partName)
    if (store !== undefined) return store
    const xml = this.workbook.sheetText(sheet)
    const scan = scanSheetCells(xml, { r1: 1, c1: 1, r2: MAX_ROW, c2: MAX_COLUMN }, this.sharedStrings)
    store = {
      sheet,
      cells: scan.cells,
      bounds: { r1: scan.minRow, c1: scan.minCol, r2: scan.maxRow, c2: scan.maxCol },
    }
    this.stores.set(sheet.partName, store)
    return store
  }

  /* -------------------------------------------------------------- */
  /* cell values                                                   */
  /* -------------------------------------------------------------- */

  cellValue(sheet, reference) {
    const store = this.store(sheet)
    const cell = store.cells.get(reference)
    if (cell === undefined) return null
    if (cell.error === true) return errorValue(String(cell.value ?? ERR_VALUE))
    if (cell.formula === undefined || cell.formula === '') {
      return cell.value === undefined ? null : cell.value
    }
    return this.formulaValue(sheet, reference, cell.formula)
  }

  formulaValue(sheet, reference, formula) {
    const key = `${sheet.index}\u0000${reference}`
    if (this.values.has(key)) return this.values.get(key)

    if (this.inProgress.has(key)) {
      const start = this.inProgress.get(key)
      for (let index = start; index < this.stack.length; index++) this.circularKeys.add(this.stack[index])
      this.circularKeys.add(key)
      return errorValue(ERR_REF)
    }
    if (this.stack.length >= MAX_DEPTH) {
      const reason = `evaluation depth exceeded (${MAX_DEPTH})`
      this.depthReasons.set(key, reason)
      return uncomputedValue(reason)
    }

    this.inProgress.set(key, this.stack.length)
    this.stack.push(key)
    let value
    try {
      const ast = this.parseFormula(formula)
      value = this.evaluate(ast, { sheet, names: new Set(), cell: parseCellRef(reference) })
    } catch (error) {
      if (error instanceof ParseError) {
        this.parseFailureKeys.add(key)
        value = errorValue(ERR_VALUE)
      } else if (error instanceof RangeError && /call stack/iu.test(error.message)) {
        const reason = `evaluation depth exceeded (call stack reached before the ${MAX_DEPTH}-cell dependency guard)`
        this.depthReasons.set(key, reason)
        value = uncomputedValue(reason)
      } else {
        this.evaluationErrors.set(key, String(error?.message ?? error))
        value = errorValue(ERR_VALUE)
      }
    } finally {
      this.stack.pop()
      this.inProgress.delete(key)
    }

    if (isUncomputed(value)) this.depthReasons.set(key, value.uncomputed)
    if (value instanceof RangeValue) value = this.toScalar(value)
    if (isBlank(value)) value = null
    this.values.set(key, value)
    return value
  }

  parseFormula(text) {
    const cached = this.parsed.get(text)
    if (cached !== undefined) {
      if (cached.error !== undefined) throw cached.error
      return cached.ast
    }
    try {
      const ast = parseFormula(text)
      this.parsed.set(text, { ast })
      return ast
    } catch (error) {
      const wrapped = error instanceof ParseError ? error : new ParseError(String(error?.message ?? error))
      this.parsed.set(text, { error: wrapped })
      throw wrapped
    }
  }

  /* -------------------------------------------------------------- */
  /* AST evaluation                                                */
  /* -------------------------------------------------------------- */

  evaluate(node, context) {
    switch (node.type) {
      case 'literal':
        return node.value
      case 'ref':
        return this.evaluateReference(node, context)
      case 'tableRef':
        return this.evaluateTableReference(node, context)
      case 'name':
        return this.evaluateName(node, context)
      case 'unary': {
        return this.evaluateUnary(node, context)
      }
      case 'percent': {
        return this.evaluatePercent(node, context)
      }
      case 'binary':
        return this.evaluateBinary(node, context)
      case 'call':
        return this.callFunction(node, context)
      default:
        return errorValue(ERR_VALUE)
    }
  }

  evaluateReference(node, context) {
    const sheet = node.sheet === undefined ? context.sheet : this.findSheet(node.sheet)
    if (sheet === undefined) return errorValue(ERR_REF)
    if (node.r1 === node.r2 && node.c1 === node.c2) {
      return this.cellValue(sheet, formatCellRef(node.r1, node.c1))
    }
    return new RangeValue(sheet, node.r1, node.c1, node.r2, node.c2, {
      wholeColumn: node.wholeColumn, wholeRow: node.wholeRow,
    })
  }

  evaluateTableReference(node, context) {
    let record
    if (node.sheet !== undefined) {
      // Sheet-qualified form: Sales!SalesTable[Amount]. The sheet must exist
      // and must own the named table.
      const sheet = this.findSheet(node.sheet)
      if (sheet === undefined) return errorValue(ERR_REF)
      if (node.table !== undefined && node.table !== null) {
        const table = this.findTableOnSheet(sheet, node.table)
        if (table !== undefined) record = { sheet, table }
      }
    } else {
      record = node.table === undefined || node.table === null
        ? this.findCurrentTableRecord(context.sheet, context.cell)
        : this.findTableRecord(node.table)
    }
    // A deleted/renamed table behaves like an unknown defined name. A column
    // that is missing from an existing table is a bad reference (#REF!).
    if (record === undefined) return errorValue(ERR_NAME)

    const resolved = resolveStructuredReference(record.table, {
      column: node.column,
      columnEnd: node.columnEnd,
      scope: node.scope ?? 'data',
      currentRow: node.currentRow === true,
    }, context.cell === undefined || context.cell === null ? undefined : context.cell.row)
    if (resolved.error !== undefined) return errorValue(resolved.error)

    const range = resolved.range
    return new RangeValue(record.sheet, range.r1, range.c1, range.r2, range.c2)
  }

  evaluateName(node, context) {
    const folded = node.name.toLowerCase()
    if (context.names.has(folded)) return errorValue(ERR_REF)
    const entry = this.resolveDefinedName(node.name, context.sheet.index)
    if (entry === undefined) return errorValue(ERR_NAME)
    const target = entry.localSheetId === undefined ? context.sheet : this.workbook.sheets[entry.localSheetId]
    if (target === undefined || target.kind !== 'worksheet') return errorValue(ERR_REF)
    const names = new Set(context.names)
    names.add(folded)
    const text = String(entry.text ?? '').trim()
    if (text === '') return errorValue(ERR_NAME)
    try {
      return this.evaluate(this.parseFormula(text), { sheet: target, names, cell: context.cell })
    } catch (error) {
      return error instanceof ParseError ? errorValue(ERR_NAME) : errorValue(ERR_VALUE)
    }
  }

  resolveDefinedName(name, sheetIndex) {
    if (this.nameIndex === null) {
      const index = new Map()
      for (const entry of this.definedNames) {
        const folded = String(entry.name ?? '').toLowerCase()
        if (folded === '') continue
        let record = index.get(folded)
        if (record === undefined) {
          record = { global: undefined, locals: new Map() }
          index.set(folded, record)
        }
        if (entry.localSheetId === undefined) {
          if (record.global === undefined) record.global = entry
        } else if (!record.locals.has(entry.localSheetId)) {
          record.locals.set(entry.localSheetId, entry)
        }
      }
      this.nameIndex = index
    }
    const record = this.nameIndex.get(String(name).toLowerCase())
    if (record === undefined) return undefined
    return record.locals.get(sheetIndex) ?? record.global
  }

  evaluateUnary(node, context) {
    const raw = this.evaluate(node.operand, context)
    if (context.arrayMode !== true || !this.isMultiArray(raw)) {
      const value = this.toScalar(raw)
      if (isErrorValue(value)) return value
      const number = coerceNumber(value)
      if (isErrorValue(number)) return number
      return node.op === '-' ? -number : number
    }
    const array = this.toArrayValue(raw, context)
    return new ArrayValue(array.rows, array.columns, array.values.map(row => row.map(value => {
      if (isErrorValue(value)) return value
      const number = coerceNumber(value)
      if (isErrorValue(number)) return number
      return node.op === '-' ? -number : number
    })))
  }

  evaluatePercent(node, context) {
    const raw = this.evaluate(node.operand, context)
    if (context.arrayMode !== true || !this.isMultiArray(raw)) {
      const value = this.toScalar(raw)
      if (isErrorValue(value)) return value
      const number = coerceNumber(value)
      if (isErrorValue(number)) return number
      return number / 100
    }
    const array = this.toArrayValue(raw, context)
    return new ArrayValue(array.rows, array.columns, array.values.map(row => row.map(value => {
      if (isErrorValue(value)) return value
      const number = coerceNumber(value)
      return isErrorValue(number) ? number : number / 100
    })))
  }

  evaluateBinary(node, context) {
    const rawLeft = this.evaluate(node.left, context)
    const rawRight = this.evaluate(node.right, context)
    if (context.arrayMode !== true || (!this.isMultiArray(rawLeft) && !this.isMultiArray(rawRight))) {
      return this.binaryScalar(node.op, this.toScalar(rawLeft), this.toScalar(rawRight))
    }
    const left = this.toArrayValue(rawLeft, context)
    const right = this.toArrayValue(rawRight, context)
    let rows
    let columns
    if (left.rows === 1 && left.columns === 1) {
      rows = right.rows
      columns = right.columns
    } else if (right.rows === 1 && right.columns === 1) {
      rows = left.rows
      columns = left.columns
    } else if (left.rows === right.rows && left.columns === right.columns) {
      rows = left.rows
      columns = left.columns
    } else {
      return errorValue(ERR_VALUE)
    }
    const values = []
    for (let row = 0; row < rows; row++) {
      const outputRow = []
      for (let column = 0; column < columns; column++) {
        const a = left.rows === 1 && left.columns === 1 ? left.values[0][0] : left.values[row][column]
        const b = right.rows === 1 && right.columns === 1 ? right.values[0][0] : right.values[row][column]
        outputRow.push(this.binaryScalar(node.op, a, b))
      }
      values.push(outputRow)
    }
    return new ArrayValue(rows, columns, values)
  }

  binaryScalar(op, left, right) {
    if (isErrorValue(left)) return left
    if (isErrorValue(right)) return right

    if (op === '&') return coerceText(left) + coerceText(right)
    if (op === '=' || op === '<>' || op === '<' || op === '<=' || op === '>' || op === '>=') {
      const order = compareScalars(left, right)
      if (op === '=') return order === 0
      if (op === '<>') return order !== 0
      if (op === '<') return order < 0
      if (op === '<=') return order <= 0
      if (op === '>') return order > 0
      return order >= 0
    }

    const a = coerceNumber(left)
    if (isErrorValue(a)) return a
    const b = coerceNumber(right)
    if (isErrorValue(b)) return b

    let result
    switch (op) {
      case '+': result = a + b; break
      case '-': result = a - b; break
      case '*': result = a * b; break
      case '/':
        if (b === 0) return errorValue(ERR_DIV0)
        result = a / b
        break
      case '^': result = Math.pow(a, b); break
      default: return errorValue(ERR_VALUE)
    }
    return Number.isFinite(result) ? result : errorValue(ERR_NUM)
  }

  callFunction(node, context) {
    const handler = FUNCTIONS.get(node.name)
    if (handler === undefined) {
      const key = this.stack[this.stack.length - 1]
      if (key !== undefined) this.unknownFunctionKeys.set(key, node.name)
      return errorValue(ERR_NAME)
    }
    if (String(node.name).toUpperCase() === 'SUMPRODUCT') return handler(this, node.args, context)
    // Array-lifting operators are only legal in SUMPRODUCT's own argument
    // expressions. Nested functions keep their normal scalar semantics; a
    // leaked ArrayValue used to make SUM/AVERAGE silently ignore their input.
    const innerContext = context.arrayMode === true ? { ...context, arrayMode: false } : context
    return handler(this, node.args, innerContext)
  }

  /* -------------------------------------------------------------- */
  /* argument helpers                                              */
  /* -------------------------------------------------------------- */

  toScalar(value) {
    if (value instanceof RangeValue) {
      if (value.hasFixed) return value.fixed
      if (value.r1 !== value.r2 || value.c1 !== value.c2) return errorValue(ERR_VALUE)
      return this.cellValue(value.sheet, formatCellRef(value.r1, value.c1))
    }
    if (value instanceof ArrayValue) {
      if (value.rows === 1 && value.columns === 1) return value.values[0][0]
      return errorValue(ERR_VALUE)
    }
    return value
  }

  isMultiArray(value) {
    if (value instanceof ArrayValue) return value.rows !== 1 || value.columns !== 1
    if (value instanceof RangeValue && !value.hasFixed) {
      const rect = this.effectiveRect(value)
      return rect.r1 !== rect.r2 || rect.c1 !== rect.c2
    }
    return false
  }

  toArrayValue(value, context) {
    if (value instanceof ArrayValue) return value
    if (value instanceof RangeValue) {
      if (value.hasFixed) return new ArrayValue(1, 1, [[value.fixed]])
      const rect = this.effectiveRect(value)
      const rows = rect.r2 - rect.r1 + 1
      const columns = rect.c2 - rect.c1 + 1
      const values = []
      for (let rowOffset = 0; rowOffset < rows; rowOffset++) {
        const outputRow = []
        for (let columnOffset = 0; columnOffset < columns; columnOffset++) {
          outputRow.push(this.cellValue(value.sheet, formatCellRef(rect.r1 + rowOffset, rect.c1 + columnOffset)))
        }
        values.push(outputRow)
      }
      return new ArrayValue(rows, columns, values)
    }
    return new ArrayValue(1, 1, [[value]])
  }

  arrayArgument(node, context) {
    const value = this.evaluate(node, context.arrayMode === true ? context : { ...context, arrayMode: true })
    if (isErrorValue(value)) return value
    return this.toArrayValue(value, context)
  }

  scalarArgument(node, context) {
    return this.toScalar(this.evaluate(node, context))
  }

  argumentRange(node, context) {
    const value = this.evaluate(node, context)
    if (isErrorValue(value)) return value
    if (value instanceof RangeValue) return value
    if (value instanceof ArrayValue) {
      return value.rows === 1 && value.columns === 1
        ? RangeValue.ofScalar(context.sheet, value.values[0][0])
        : errorValue(ERR_VALUE)
    }
    return RangeValue.ofScalar(context.sheet, value)
  }

  numberArgument(node, context, fallback) {
    if (node === undefined) return fallback
    const value = this.scalarArgument(node, context)
    if (isErrorValue(value)) return value
    return coerceNumber(value)
  }

  integerArgument(node, context, fallback) {
    const value = this.numberArgument(node, context, fallback)
    if (isErrorValue(value)) return value
    return Math.trunc(value)
  }

  textArgument(node, context, fallback) {
    if (node === undefined) return fallback
    const value = this.scalarArgument(node, context)
    if (isErrorValue(value)) return value
    return coerceText(value)
  }

  flattenArguments(nodes, context) {
    const output = []
    for (const node of nodes) {
      const value = this.evaluate(node, context)
      if (value instanceof RangeValue) this.forEachCell(value, cell => output.push(cell))
      else output.push(value)
    }
    return output
  }

  effectiveRect(range) {
    if (range.hasFixed) return { r1: 1, c1: 1, r2: 1, c2: 1 }
    const bounds = this.store(range.sheet).bounds
    let { r1, c1, r2, c2 } = range
    if (range.wholeColumn) {
      r1 = 1
      r2 = Math.min(r2, Math.max(1, bounds.r2))
    }
    if (range.wholeRow) {
      c1 = 1
      c2 = Math.min(c2, Math.max(1, bounds.c2))
    }
    const area = (r2 - r1 + 1) * (c2 - c1 + 1)
    if (area > MAX_RANGE_CELLS) {
      r2 = Math.min(r2, Math.max(r1, bounds.r2))
      c2 = Math.min(c2, Math.max(c1, bounds.c2))
    }
    return { r1, c1, r2, c2 }
  }

  forEachCell(range, callback) {
    if (range.hasFixed) {
      callback(range.fixed)
      return
    }
    const rect = this.effectiveRect(range)
    for (let row = rect.r1; row <= rect.r2; row++) {
      for (let column = rect.c1; column <= rect.c2; column++) {
        callback(this.cellValue(range.sheet, formatCellRef(row, column)))
      }
    }
  }

  cellAt(range, rect, rowOffset, columnOffset) {
    if (range.hasFixed) return rowOffset === 0 && columnOffset === 0 ? range.fixed : null
    const row = rect.r1 + rowOffset
    const column = rect.c1 + columnOffset
    if (row > rect.r2 || column > rect.c2) return null
    return this.cellValue(range.sheet, formatCellRef(row, column))
  }

  /* -------------------------------------------------------------- */
  /* workbook-level run                                            */
  /* -------------------------------------------------------------- */

  targets() {
    const options = this.options
    const worksheets = this.workbook.listSheets().filter(sheet => sheet.kind === 'worksheet')
    let selected
    if (options.sheet !== undefined && options.sheet !== null) {
      let found
      if (typeof options.sheet === 'number') {
        found = this.workbook.sheets[options.sheet]
      } else {
        found = this.findSheet(String(options.sheet))
      }
      selected = found !== undefined && found.kind === 'worksheet' ? [found] : []
    } else if (Array.isArray(options.sheets) && options.sheets.length > 0) {
      const wanted = new Set(options.sheets.map(name => String(name).toLowerCase()))
      selected = worksheets.filter(sheet => wanted.has(sheet.name.toLowerCase()))
    } else {
      selected = worksheets
    }

    let range = null
    if (options.range !== undefined && options.range !== null && String(options.range).trim() !== '') {
      try {
        const parsed = parseRange(String(options.range))
        range = { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
      } catch {
        range = null
      }
    }
    return selected.map(sheet => ({ sheet, range }))
  }

  run() {
    const result = {
      checked: 0,
      calculated: [],
      mismatch: [],
      unsupported: [],
      truncated: false,
    }
    let scanned = 0

    outer: for (const target of this.targets()) {
      const { sheet, range } = target
      let store
      try {
        store = this.store(sheet)
      } catch {
        continue
      }
      for (const cell of store.cells.values()) {
        if (range !== null && (cell.row < range.r1 || cell.row > range.r2 || cell.column < range.c1 || cell.column > range.c2)) continue
        scanned++
        if (scanned > this.maxCells) {
          result.truncated = true
          break outer
        }
        if (cell.formula === undefined || cell.formula === '') continue
        this.checkCell(sheet, cell, result)
      }
    }
    return result
  }

  checkCell(sheet, cell, result) {
    result.checked++
    const key = `${sheet.index}\u0000${cell.ref}`
    const formulaText = `=${cell.formula}`
    let computed
    try {
      computed = this.cellValue(sheet, cell.ref)
    } catch (error) {
      this.evaluationErrors.set(key, String(error?.message ?? error))
      computed = errorValue(ERR_VALUE)
    }

    if (this.parseFailureKeys.has(key)) {
      result.unsupported.push({ sheet: sheet.name, ref: cell.ref, formula: formulaText, reason: 'parse error' })
      return
    }
    if (this.circularKeys.has(key)) {
      result.unsupported.push({ sheet: sheet.name, ref: cell.ref, formula: formulaText, reason: 'circular reference' })
      return
    }
    if (this.depthReasons.has(key)) {
      result.unsupported.push({ sheet: sheet.name, ref: cell.ref, formula: formulaText, reason: this.depthReasons.get(key) })
      return
    }
    if (this.unknownFunctionKeys.has(key)) {
      result.unsupported.push({
        sheet: sheet.name, ref: cell.ref, formula: formulaText,
        reason: `unknown function ${this.unknownFunctionKeys.get(key)}`,
      })
      return
    }
    if (this.evaluationErrors.has(key)) {
      result.unsupported.push({
        sheet: sheet.name, ref: cell.ref, formula: formulaText,
        reason: `evaluation error: ${this.evaluationErrors.get(key)}`,
      })
      return
    }
    if (computed instanceof ArrayValue) {
      result.unsupported.push({
        sheet: sheet.name, ref: cell.ref, formula: formulaText,
        reason: 'array result is not supported in a scalar cell; use an aggregate such as SUMPRODUCT',
      })
      return
    }

    const value = toJsonValue(computed)
    result.calculated.push({ sheet: sheet.name, ref: cell.ref, formula: formulaText, value })

    const cached = cachedValueOf(cell)
    if (cached === null) return
    if (!valuesMatch(cached, value, this.tolerance)) {
      result.mismatch.push({ sheet: sheet.name, ref: cell.ref, formula: formulaText, cached, computed: value })
    }
  }
}

/* ------------------------------------------------------------------ */
/* output helpers                                                      */
/* ------------------------------------------------------------------ */

/** Normalize an evaluated value for the JSON-safe result shape. */
function toJsonValue(value) {
  if (isUncomputed(value)) return null
  if (value instanceof RangeValue) return null
  if (isErrorValue(value)) return { error: value.error }
  if (isBlank(value)) return null
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return { error: ERR_NUM }
    return cleanNumber(value)
  }
  if (typeof value === 'string' || typeof value === 'boolean') return value
  return null
}

/** Decode the cached `<v>` of a formula cell (null when there is no cache). */
function cachedValueOf(cell) {
  if (cell.error === true) return { error: String(cell.value ?? ERR_VALUE) }
  if (isBlank(cell.value)) return null
  if (typeof cell.value === 'number') return cleanNumber(cell.value)
  return cell.value
}

/** Whether a computed value equals the cached one within the tolerance. */
function valuesMatch(cached, computed, tolerance) {
  const cachedError = isErrorValue(cached)
  const computedError = isErrorValue(computed)
  if (cachedError || computedError) {
    return cachedError && computedError && cached.error === computed.error
  }
  if (computed === null) {
    // A formula can legitimately cache 0, FALSE or "" for a blank result.
    return cached === 0 || cached === false || cached === ''
  }
  if (typeof cached === 'number' && typeof computed === 'number') {
    if (cached === computed) return true
    const scale = Math.max(Math.abs(cached), Math.abs(computed))
    return Math.abs(cached - computed) <= tolerance * scale || Math.abs(cached - computed) <= 1e-12
  }
  if (typeof cached === 'string' && typeof computed === 'string') return cached === computed
  if (typeof cached === 'boolean' && typeof computed === 'boolean') return cached === computed
  return false
}

/* ------------------------------------------------------------------ */
/* criteria                                                            */
/* ------------------------------------------------------------------ */

/** @param {any} criteria */
function buildCriteria(criteria) {
  let operator = '='
  let operand = criteria
  if (typeof criteria === 'string') {
    const match = /^(<>|<=|>=|<|>|=)\s*([\s\S]*)$/u.exec(criteria)
    if (match !== null) {
      operator = match[1]
      operand = match[2]
    }
    if (typeof operand === 'string') {
      const trimmed = operand.trim()
      if (/^true$/iu.test(trimmed)) {
        operand = true
      } else if (/^false$/iu.test(trimmed)) {
        operand = false
      } else {
        const numeric = parseNumericText(trimmed)
        if (numeric !== null) operand = numeric
      }
    }
  }
  const wildcard = typeof operand === 'string' && (operand.includes('*') || operand.includes('?'))
  return { operator, operand, wildcard }
}

/**
 * Whether one cell value satisfies a parsed criterion.
 * @param {any} value
 * @param {{operator: string, operand: any, wildcard: boolean}} matcher
 */
function matchesCriteria(value, matcher) {
  const { operator, operand, wildcard } = matcher
  if (isBlank(value)) {
    if (operator === '=') return operand === ''
    if (operator === '<>') return operand !== ''
    return false
  }
  if (isErrorValue(value)) return false

  if (wildcard && typeof operand === 'string' && (operator === '=' || operator === '<>')) {
    const hit = wildcardMatch(coerceText(value), operand)
    return operator === '=' ? hit : !hit
  }

  // Excel orders comparisons only between values of the same type: a text cell
  // is never "greater than 2", but it is "not equal to 0".
  if ((operator === '<' || operator === '<=' || operator === '>' || operator === '>=') && typeof value !== typeof operand) {
    return false
  }

  const order = compareScalars(value, operand)
  if (operator === '=') return order === 0
  if (operator === '<>') return order !== 0
  if (operator === '<') return order < 0
  if (operator === '<=') return order <= 0
  if (operator === '>') return order > 0
  if (operator === '>=') return order >= 0
  return false
}

/* ------------------------------------------------------------------ */
/* function library                                                    */
/* ------------------------------------------------------------------ */

function isReferenceNode(node) {
  return node !== undefined && (node.type === 'ref' || node.type === 'name' || node.type === 'tableRef')
}

/**
 * Numeric arguments of an aggregation: numbers inside a range, numeric values
 * coerced from direct arguments. Text and blanks inside a range are ignored.
 */
function collectNumbers(engine, args, context) {
  const numbers = []
  let error
  const addScalar = (value, fromReference) => {
    if (error !== undefined) return
    if (isErrorValue(value)) {
      error = value
      return
    }
    if (isBlank(value)) return
    if (typeof value === 'number') {
      numbers.push(value)
      return
    }
    if (typeof value === 'boolean') {
      if (!fromReference) numbers.push(value ? 1 : 0)
      return
    }
    if (typeof value === 'string') {
      if (fromReference) return
      const parsed = parseNumericText(value)
      if (parsed === null) error = errorValue(ERR_VALUE)
      else numbers.push(parsed)
    }
  }
  for (const node of args) {
    const value = engine.evaluate(node, context)
    if (value instanceof RangeValue) {
      engine.forEachCell(value, cell => {
        if (error !== undefined) return
        if (isErrorValue(cell)) {
          error = cell
          return
        }
        if (typeof cell === 'number') numbers.push(cell)
      })
    } else {
      addScalar(value, isReferenceNode(node))
    }
  }
  return { numbers, error }
}

function fnSum(engine, args, context) {
  const { numbers, error } = collectNumbers(engine, args, context)
  if (error !== undefined) return error
  let total = 0
  for (const value of numbers) total += value
  return Number.isFinite(total) ? total : errorValue(ERR_NUM)
}

function fnAverage(engine, args, context) {
  const { numbers, error } = collectNumbers(engine, args, context)
  if (error !== undefined) return error
  if (numbers.length === 0) return errorValue(ERR_DIV0)
  let total = 0
  for (const value of numbers) total += value
  return total / numbers.length
}

function fnMin(engine, args, context) {
  const { numbers, error } = collectNumbers(engine, args, context)
  if (error !== undefined) return error
  if (numbers.length === 0) return 0
  return Math.min(...numbers)
}

function fnMax(engine, args, context) {
  const { numbers, error } = collectNumbers(engine, args, context)
  if (error !== undefined) return error
  if (numbers.length === 0) return 0
  return Math.max(...numbers)
}

function fnCount(engine, args, context) {
  let count = 0
  let error
  for (const node of args) {
    const value = engine.evaluate(node, context)
    if (value instanceof RangeValue) {
      engine.forEachCell(value, cell => {
        if (error !== undefined) return
        if (isErrorValue(cell)) error = cell
        else if (typeof cell === 'number') count++
      })
      continue
    }
    if (isErrorValue(value)) {
      error = value
      continue
    }
    if (typeof value === 'number') count++
    else if (typeof value === 'boolean') count++
    else if (typeof value === 'string' && parseNumericText(value) !== null) count++
  }
  return error ?? count
}

function fnCountA(engine, args, context) {
  let count = 0
  for (const node of args) {
    const value = engine.evaluate(node, context)
    if (value instanceof RangeValue) {
      engine.forEachCell(value, cell => {
        if (!isBlank(cell)) count++
      })
      continue
    }
    if (!isBlank(value)) count++
  }
  return count
}

function fnCountBlank(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const target = engine.argumentRange(args[0], context)
  if (isErrorValue(target)) return target
  let count = 0
  engine.forEachCell(target, cell => {
    if (isBlank(cell) || cell === '') count++
  })
  return count
}

/* --- numeric ---------------------------------------------------- */

function roundHalfAway(value, places) {
  if (!Number.isFinite(value)) return errorValue(ERR_NUM)
  if (places > 15) return value
  if (places < -308) return 0
  const factor = 10 ** places
  if (!Number.isFinite(factor) || factor === 0) return value
  const scaled = value * factor
  const magnitude = Math.abs(scaled)
  const rounded = Math.round(magnitude + magnitude * 1e-15)
  return (Math.sign(scaled) * rounded) / factor
}

function roundDirectional(value, places, awayFromZero) {
  if (!Number.isFinite(value)) return errorValue(ERR_NUM)
  if (places > 15) return value
  if (places < -308) return 0
  const factor = 10 ** places
  if (!Number.isFinite(factor) || factor === 0) return value
  const scaled = value * factor
  const magnitude = Math.abs(scaled)
  const tolerance = magnitude * 1e-12
  const rounded = awayFromZero ? Math.ceil(magnitude - tolerance) : Math.floor(magnitude + tolerance)
  return (Math.sign(scaled) * rounded) / factor
}

function fnRound(engine, args, context) {
  const value = engine.numberArgument(args[0], context)
  if (isErrorValue(value)) return value
  const places = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(places)) return places
  return roundHalfAway(value, places)
}

function fnRoundUp(engine, args, context) {
  const value = engine.numberArgument(args[0], context)
  if (isErrorValue(value)) return value
  const places = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(places)) return places
  return roundDirectional(value, places, true)
}

function fnRoundDown(engine, args, context) {
  const value = engine.numberArgument(args[0], context)
  if (isErrorValue(value)) return value
  const places = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(places)) return places
  return roundDirectional(value, places, false)
}

function fnAbs(engine, args, context) {
  const value = engine.numberArgument(args[0], context)
  if (isErrorValue(value)) return value
  return Math.abs(value)
}

function fnInt(engine, args, context) {
  const value = engine.numberArgument(args[0], context)
  if (isErrorValue(value)) return value
  return Math.floor(value)
}

function fnMod(engine, args, context) {
  const dividend = engine.numberArgument(args[0], context)
  if (isErrorValue(dividend)) return dividend
  const divisor = engine.numberArgument(args[1], context)
  if (isErrorValue(divisor)) return divisor
  if (divisor === 0) return errorValue(ERR_DIV0)
  return dividend - divisor * Math.floor(dividend / divisor)
}

function fnPower(engine, args, context) {
  const base = engine.numberArgument(args[0], context)
  if (isErrorValue(base)) return base
  const exponent = engine.numberArgument(args[1], context)
  if (isErrorValue(exponent)) return exponent
  if (base === 0 && exponent < 0) return errorValue(ERR_DIV0)
  const result = Math.pow(base, exponent)
  return Number.isFinite(result) ? result : errorValue(ERR_NUM)
}

function fnSqrt(engine, args, context) {
  const value = engine.numberArgument(args[0], context)
  if (isErrorValue(value)) return value
  if (value < 0) return errorValue(ERR_NUM)
  return Math.sqrt(value)
}

/* --- logic ------------------------------------------------------ */

function fnIf(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const condition = engine.scalarArgument(args[0], context)
  if (isErrorValue(condition)) return condition
  const decision = coerceBoolean(condition)
  if (isErrorValue(decision)) return decision
  if (decision) {
    return args[1] === undefined ? 0 : engine.scalarArgument(args[1], context)
  }
  return args[2] === undefined ? false : engine.scalarArgument(args[2], context)
}

function fnIfError(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const value = engine.scalarArgument(args[0], context)
  if (isUncomputed(value)) return value
  if (!isErrorValue(value)) return value
  return args[1] === undefined ? null : engine.scalarArgument(args[1], context)
}

function fnIfNa(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const value = engine.scalarArgument(args[0], context)
  if (isUncomputed(value)) return value
  if (!isErrorValue(value) || value.error !== ERR_NA) return value
  return args[1] === undefined ? null : engine.scalarArgument(args[1], context)
}

function logicalAggregate(engine, args, context, conjunction) {
  let result = conjunction
  for (const value of engine.flattenArguments(args, context)) {
    if (isBlank(value)) continue
    if (isErrorValue(value)) return value
    const flag = coerceBoolean(value)
    if (isErrorValue(flag)) return flag
    if (conjunction) result = result && flag
    else result = result || flag
  }
  return result
}

function fnAnd(engine, args, context) {
  return logicalAggregate(engine, args, context, true)
}

function fnOr(engine, args, context) {
  return logicalAggregate(engine, args, context, false)
}

function fnNot(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const value = engine.scalarArgument(args[0], context)
  if (isErrorValue(value)) return value
  const flag = coerceBoolean(value)
  if (isErrorValue(flag)) return flag
  return !flag
}

function fnTrue() {
  return true
}

function fnFalse() {
  return false
}

/* --- lookup ----------------------------------------------------- */

function lookupEqual(candidate, target) {
  if (typeof target === 'string' && (target.includes('*') || target.includes('?'))) {
    return typeof candidate === 'string' && wildcardMatch(candidate, target)
  }
  return compareScalars(candidate, target) === 0
}

function wantsApproximate(value) {
  if (isBlank(value)) return false
  if (typeof value === 'boolean') return value
  if (typeof value === 'number') return value > 0
  if (typeof value === 'string') {
    const text = value.trim().toLowerCase()
    if (text === 'true') return true
    if (text === 'false' || text === '') return false
    const numeric = parseNumericText(text)
    return numeric !== null && numeric > 0
  }
  return false
}

function fnVlookup(engine, args, context) {
  if (args.length < 3) return errorValue(ERR_VALUE)
  const lookup = engine.scalarArgument(args[0], context)
  if (isErrorValue(lookup)) return lookup
  const table = engine.argumentRange(args[1], context)
  if (isErrorValue(table)) return table
  const columnIndex = engine.integerArgument(args[2], context, 0)
  if (isErrorValue(columnIndex)) return columnIndex
  let approximate = true
  if (args[3] !== undefined) {
    const mode = engine.scalarArgument(args[3], context)
    if (isErrorValue(mode)) return mode
    approximate = wantsApproximate(mode)
  }

  const rect = engine.effectiveRect(table)
  const columns = rect.c2 - rect.c1 + 1
  if (columnIndex < 1) return errorValue(ERR_VALUE)
  if (columnIndex > columns) return errorValue(ERR_REF)

  let approximateRow = -1
  for (let offset = 0; offset < rect.r2 - rect.r1 + 1; offset++) {
    const candidate = engine.cellAt(table, rect, offset, 0)
    if (isBlank(candidate) || isErrorValue(candidate)) continue
    if (lookupEqual(candidate, lookup)) {
      const result = engine.cellAt(table, rect, offset, columnIndex - 1)
      if (isErrorValue(result)) return result
      return isBlank(result) ? 0 : result
    }
    if (approximate && compareScalars(candidate, lookup) <= 0) approximateRow = offset
  }
  if (approximate && approximateRow >= 0) {
    const result = engine.cellAt(table, rect, approximateRow, columnIndex - 1)
    if (isErrorValue(result)) return result
    return isBlank(result) ? 0 : result
  }
  return errorValue(ERR_NA)
}

function fnHlookup(engine, args, context) {
  if (args.length < 3) return errorValue(ERR_VALUE)
  const lookup = engine.scalarArgument(args[0], context)
  if (isErrorValue(lookup)) return lookup
  const table = engine.argumentRange(args[1], context)
  if (isErrorValue(table)) return table
  const rowIndex = engine.integerArgument(args[2], context, 0)
  if (isErrorValue(rowIndex)) return rowIndex
  let approximate = true
  if (args[3] !== undefined) {
    const mode = engine.scalarArgument(args[3], context)
    if (isErrorValue(mode)) return mode
    approximate = wantsApproximate(mode)
  }

  const rect = engine.effectiveRect(table)
  const rows = rect.r2 - rect.r1 + 1
  if (rowIndex < 1) return errorValue(ERR_VALUE)
  if (rowIndex > rows) return errorValue(ERR_REF)

  let approximateColumn = -1
  for (let offset = 0; offset < rect.c2 - rect.c1 + 1; offset++) {
    const candidate = engine.cellAt(table, rect, 0, offset)
    if (isBlank(candidate) || isErrorValue(candidate)) continue
    if (lookupEqual(candidate, lookup)) {
      const result = engine.cellAt(table, rect, rowIndex - 1, offset)
      if (isErrorValue(result)) return result
      return isBlank(result) ? 0 : result
    }
    if (approximate && compareScalars(candidate, lookup) <= 0) approximateColumn = offset
  }
  if (approximate && approximateColumn >= 0) {
    const result = engine.cellAt(table, rect, rowIndex - 1, approximateColumn)
    if (isErrorValue(result)) return result
    return isBlank(result) ? 0 : result
  }
  return errorValue(ERR_NA)
}

function fnIndex(engine, args, context) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const table = engine.argumentRange(args[0], context)
  if (isErrorValue(table)) return table
  const rowArgument = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(rowArgument)) return rowArgument

  const rect = engine.effectiveRect(table)
  const rows = rect.r2 - rect.r1 + 1
  const columns = rect.c2 - rect.c1 + 1
  let row = rowArgument
  let column = 1
  if (args.length > 2) {
    const columnArgument = engine.integerArgument(args[2], context, 1)
    if (isErrorValue(columnArgument)) return columnArgument
    column = columnArgument
  } else if (rows === 1 && columns > 1) {
    row = 1
    column = rowArgument
  }
  if (row < 1 || column < 1 || row > rows || column > columns) return errorValue(ERR_REF)
  const value = engine.cellAt(table, rect, row - 1, column - 1)
  if (isErrorValue(value)) return value
  return isBlank(value) ? 0 : value
}

function fnMatch(engine, args, context) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const lookup = engine.scalarArgument(args[0], context)
  if (isErrorValue(lookup)) return lookup
  const table = engine.argumentRange(args[1], context)
  if (isErrorValue(table)) return table
  const matchType = engine.numberArgument(args[2], context, 1)
  if (isErrorValue(matchType)) return matchType

  const rect = engine.effectiveRect(table)
  const rows = rect.r2 - rect.r1 + 1
  const columns = rect.c2 - rect.c1 + 1
  const vertical = rows >= columns
  const length = vertical ? rows : columns

  let exact = -1
  let approximate = -1
  for (let offset = 0; offset < length; offset++) {
    const value = vertical ? engine.cellAt(table, rect, offset, 0) : engine.cellAt(table, rect, 0, offset)
    if (isBlank(value) || isErrorValue(value)) continue
    if (exact < 0 && lookupEqual(value, lookup)) exact = offset + 1
    const order = compareScalars(value, lookup)
    if (matchType > 0 && order <= 0) approximate = offset + 1
    if (matchType < 0 && order >= 0) approximate = offset + 1
  }
  if (matchType === 0) return exact === -1 ? errorValue(ERR_NA) : exact
  return approximate === -1 ? errorValue(ERR_NA) : approximate
}

/* --- reference metadata (ROW / ROWS / COLUMN / COLUMNS) --------- */

/* --- reference metadata (ROW / ROWS / COLUMN / COLUMNS) --------- */

/**
 * Resolve an argument that must denote a reference to its rectangle. Single-cell
 * references evaluate to scalars in the evaluator, so the AST is inspected
 * before falling back to evaluation (defined names, range-returning names).
 */
function referenceRectOf(engine, node, context) {
  if (node === undefined) return null
  if (node.type === 'ref') {
    const sheet = node.sheet === undefined ? context.sheet : engine.findSheet(node.sheet)
    if (sheet === undefined) return errorValue(ERR_REF)
    return { r1: node.r1, c1: node.c1, r2: node.r2, c2: node.c2 }
  }
  if (node.type === 'name') {
    const folded = node.name.toLowerCase()
    if (context.names.has(folded)) return errorValue(ERR_REF)
    const entry = engine.resolveDefinedName(node.name, context.sheet.index)
    if (entry === undefined) return errorValue(ERR_NAME)
    const target = entry.localSheetId === undefined ? context.sheet : engine.workbook.sheets[entry.localSheetId]
    if (target === undefined || target.kind !== 'worksheet') return errorValue(ERR_REF)
    const names = new Set(context.names)
    names.add(folded)
    const text = String(entry.text ?? '').trim()
    if (text !== '') {
      try {
        const ast = engine.parseFormula(text)
        if (ast.type === 'ref' || ast.type === 'name') {
          const resolved = referenceRectOf(engine, ast, { sheet: target, names, cell: context.cell })
          if (!isErrorValue(resolved)) return resolved
        }
      } catch {
        // Fall through to ordinary evaluation below.
      }
    }
  }
  const value = engine.evaluate(node, context)
  if (isErrorValue(value)) return value
  if (value instanceof RangeValue) return { r1: value.r1, c1: value.c1, r2: value.r2, c2: value.c2 }
  return errorValue(ERR_VALUE)
}

function fnRow(engine, args, context) {
  if (args.length === 0) {
    if (context.cell === undefined) return errorValue(ERR_VALUE)
    return context.cell.row
  }
  const rect = referenceRectOf(engine, args[0], context)
  if (rect === null) return errorValue(ERR_VALUE)
  if (isErrorValue(rect)) return rect
  return rect.r1
}

function fnColumn(engine, args, context) {
  if (args.length === 0) {
    if (context.cell === undefined) return errorValue(ERR_VALUE)
    return context.cell.col
  }
  const rect = referenceRectOf(engine, args[0], context)
  if (rect === null) return errorValue(ERR_VALUE)
  if (isErrorValue(rect)) return rect
  return rect.c1
}

function fnRows(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const range = engine.argumentRange(args[0], context)
  if (isErrorValue(range)) return range
  return range.r2 - range.r1 + 1
}

function fnColumns(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const range = engine.argumentRange(args[0], context)
  if (isErrorValue(range)) return range
  return range.c2 - range.c1 + 1
}

/* --- text ------------------------------------------------------- */

function fnConcatenate(engine, args, context) {
  let output = ''
  for (const node of args) {
    const value = engine.textArgument(node, context, '')
    if (isErrorValue(value)) return value
    output += value
  }
  return output
}

function fnConcat(engine, args, context) {
  let output = ''
  for (const value of engine.flattenArguments(args, context)) {
    if (isErrorValue(value)) return value
    output += coerceText(value)
  }
  return output
}

function fnTextJoin(engine, args, context) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const delimiter = engine.textArgument(args[0], context, '')
  if (isErrorValue(delimiter)) return delimiter
  const ignoreEmpty = engine.scalarArgument(args[1], context)
  if (isErrorValue(ignoreEmpty)) return ignoreEmpty
  const skip = coerceBoolean(ignoreEmpty)
  if (isErrorValue(skip)) return skip
  const parts = []
  for (const value of engine.flattenArguments(args.slice(2), context)) {
    if (isErrorValue(value)) return value
    const text = coerceText(value)
    if (skip && text === '') continue
    parts.push(text)
  }
  return parts.join(delimiter)
}

function fnLeft(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  const count = engine.integerArgument(args[1], context, 1)
  if (isErrorValue(count)) return count
  if (count < 0) return errorValue(ERR_VALUE)
  return text.slice(0, count)
}

function fnRight(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  const count = engine.integerArgument(args[1], context, 1)
  if (isErrorValue(count)) return count
  if (count < 0) return errorValue(ERR_VALUE)
  if (count === 0) return ''
  return text.slice(-count)
}

function fnMid(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  const start = engine.integerArgument(args[1], context, 1)
  if (isErrorValue(start)) return start
  const count = engine.integerArgument(args[2], context, text.length)
  if (isErrorValue(count)) return count
  if (start < 1 || count < 0) return errorValue(ERR_VALUE)
  return text.slice(start - 1, start - 1 + count)
}

function fnLen(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  return text.length
}

function fnUpper(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  return text.toUpperCase()
}

function fnLower(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  return text.toLowerCase()
}

function fnTrim(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  return text.replace(/ +/gu, ' ').replace(/^ | $/gu, '')
}

function fnSubstitute(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  const search = engine.textArgument(args[1], context, '')
  if (isErrorValue(search)) return search
  const replacement = engine.textArgument(args[2], context, '')
  if (isErrorValue(replacement)) return replacement
  if (search === '') return text
  if (args[3] === undefined) return text.split(search).join(replacement)

  const instance = engine.integerArgument(args[3], context, 1)
  if (isErrorValue(instance)) return instance
  if (instance < 1) return errorValue(ERR_VALUE)
  let seen = 0
  let cursor = 0
  while (cursor <= text.length) {
    const found = text.indexOf(search, cursor)
    if (found === -1) break
    seen++
    if (seen === instance) {
      return text.slice(0, found) + replacement + text.slice(found + search.length)
    }
    cursor = found + search.length
  }
  return text
}

function fnReplace(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  const start = engine.integerArgument(args[1], context, 1)
  if (isErrorValue(start)) return start
  const count = engine.integerArgument(args[2], context, 0)
  if (isErrorValue(count)) return count
  const replacement = engine.textArgument(args[3], context, '')
  if (isErrorValue(replacement)) return replacement
  if (start < 1 || count < 0) return errorValue(ERR_VALUE)
  return text.slice(0, start - 1) + replacement + text.slice(start - 1 + count)
}

function fnValue(engine, args, context) {
  const text = engine.textArgument(args[0], context, '')
  if (isErrorValue(text)) return text
  const trimmed = text.trim()
  if (trimmed === '') return errorValue(ERR_VALUE)
  const numeric = numericValueOf(trimmed, engine.workbook.date1904)
  return numeric === null ? errorValue(ERR_VALUE) : numeric
}

function fnText(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const value = engine.scalarArgument(args[0], context)
  if (isErrorValue(value)) return value
  const format = engine.textArgument(args[1], context, '')
  if (isErrorValue(format)) return format
  return applyTextFormat(value, format, engine.workbook.date1904)
}

function fnExact(engine, args, context) {
  const left = engine.textArgument(args[0], context, '')
  if (isErrorValue(left)) return left
  const right = engine.textArgument(args[1], context, '')
  if (isErrorValue(right)) return right
  return left === right
}

/* --- conditional aggregation ------------------------------------ */

function fnCountIf(engine, args, context) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const range = engine.argumentRange(args[0], context)
  if (isErrorValue(range)) return range
  const criteria = engine.scalarArgument(args[1], context)
  if (isErrorValue(criteria)) return criteria
  const matcher = buildCriteria(criteria)
  let count = 0
  engine.forEachCell(range, cell => {
    if (matchesCriteria(cell, matcher)) count++
  })
  return count
}

function alignedCellAt(engine, range, rect, rowOffset, columnOffset) {
  if (range.hasFixed) return rowOffset === 0 && columnOffset === 0 ? range.fixed : null
  const row = rect.r1 + rowOffset
  const column = rect.c1 + columnOffset
  if (row > rect.r2 || column > rect.c2) return null
  return engine.cellValue(range.sheet, formatCellRef(row, column))
}

function conditionalSum(engine, args, context, average) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const range = engine.argumentRange(args[0], context)
  if (isErrorValue(range)) return range
  const criteria = engine.scalarArgument(args[1], context)
  if (isErrorValue(criteria)) return criteria
  const matcher = buildCriteria(criteria)

  const valueRange = args[2] === undefined ? range : engine.argumentRange(args[2], context)
  if (isErrorValue(valueRange)) return valueRange
  const valueRect = engine.effectiveRect(valueRange)
  const valueIsScalar = valueRange.hasFixed

  const rect = engine.effectiveRect(range)
  let total = 0
  let count = 0
  for (let rowOffset = 0; rowOffset < rect.r2 - rect.r1 + 1; rowOffset++) {
    for (let columnOffset = 0; columnOffset < rect.c2 - rect.c1 + 1; columnOffset++) {
      const cell = engine.cellAt(range, rect, rowOffset, columnOffset)
      if (!matchesCriteria(cell, matcher)) continue
      const value = valueIsScalar
        ? valueRange.fixed
        : alignedCellAt(engine, valueRange, valueRect, rowOffset, columnOffset)
      if (isErrorValue(value)) return value
      if (typeof value !== 'number') continue
      total += value
      count++
    }
  }
  if (average) return count === 0 ? errorValue(ERR_DIV0) : total / count
  return total
}

function fnSumIf(engine, args, context) {
  return conditionalSum(engine, args, context, false)
}

function fnAverageIf(engine, args, context) {
  return conditionalSum(engine, args, context, true)
}

/** Evaluate (range, criteria) pairs for COUNTIFS/SUMIFS. */
function criteriaPairs(engine, args, context, startIndex) {
  const pairs = []
  for (let index = startIndex; index < args.length; index += 2) {
    if (args[index + 1] === undefined) return errorValue(ERR_VALUE)
    const range = engine.argumentRange(args[index], context)
    if (isErrorValue(range)) return range
    const criteria = engine.scalarArgument(args[index + 1], context)
    if (isErrorValue(criteria)) return criteria
    pairs.push({ range, rect: engine.effectiveRect(range), matcher: buildCriteria(criteria) })
  }
  if (pairs.length === 0) return errorValue(ERR_VALUE)
  const base = pairs[0].rect
  const rows = base.r2 - base.r1 + 1
  const columns = base.c2 - base.c1 + 1
  for (const pair of pairs) {
    if (pair.rect.r2 - pair.rect.r1 + 1 !== rows || pair.rect.c2 - pair.rect.c1 + 1 !== columns) {
      return errorValue(ERR_VALUE)
    }
  }
  return { pairs, rows, columns }
}

function fnCountIfs(engine, args, context) {
  const prepared = criteriaPairs(engine, args, context, 0)
  if (isErrorValue(prepared)) return prepared
  const { pairs, rows, columns } = prepared
  let count = 0
  for (let rowOffset = 0; rowOffset < rows; rowOffset++) {
    for (let columnOffset = 0; columnOffset < columns; columnOffset++) {
      let matched = true
      for (const pair of pairs) {
        const value = engine.cellAt(pair.range, pair.rect, rowOffset, columnOffset)
        if (!matchesCriteria(value, pair.matcher)) {
          matched = false
          break
        }
      }
      if (matched) count++
    }
  }
  return count
}

function fnSumIfs(engine, args, context) {
  if (args.length < 3) return errorValue(ERR_VALUE)
  const sumRange = engine.argumentRange(args[0], context)
  if (isErrorValue(sumRange)) return sumRange
  const sumRect = engine.effectiveRect(sumRange)
  const prepared = criteriaPairs(engine, args, context, 1)
  if (isErrorValue(prepared)) return prepared
  const { pairs, rows, columns } = prepared

  let total = 0
  for (let rowOffset = 0; rowOffset < rows; rowOffset++) {
    for (let columnOffset = 0; columnOffset < columns; columnOffset++) {
      let matched = true
      for (const pair of pairs) {
        const value = engine.cellAt(pair.range, pair.rect, rowOffset, columnOffset)
        if (!matchesCriteria(value, pair.matcher)) {
          matched = false
          break
        }
      }
      if (!matched) continue
      const value = alignedCellAt(engine, sumRange, sumRect, rowOffset, columnOffset)
      if (isErrorValue(value)) return value
      if (typeof value === 'number') total += value
    }
  }
  return total
}

/* --- array arithmetic ------------------------------------------- */

function fnSumProduct(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const arrays = []
  let rows
  let columns
  for (const node of args) {
    const array = engine.arrayArgument(node, context)
    if (isErrorValue(array)) return array
    const rangeRows = array.rows
    const rangeColumns = array.columns
    if (rows === undefined) {
      rows = rangeRows
      columns = rangeColumns
    } else if (rangeRows !== rows || rangeColumns !== columns) {
      return errorValue(ERR_VALUE)
    }
    arrays.push(array)
  }

  let total = 0
  for (let rowOffset = 0; rowOffset < rows; rowOffset++) {
    for (let columnOffset = 0; columnOffset < columns; columnOffset++) {
      let product = 1
      for (const array of arrays) {
        const value = array.values[rowOffset][columnOffset]
        if (isErrorValue(value)) return value
        if (typeof value === 'number') product *= value
        else product = 0
      }
      total += product
      if (!Number.isFinite(total)) return errorValue(ERR_NUM)
    }
  }
  return total
}

/* --- information ------------------------------------------------ */

function fnIsBlank(engine, args, context) {
  const value = engine.scalarArgument(args[0], context)
  if (isErrorValue(value)) return false
  return isBlank(value)
}

function fnIsNumber(engine, args, context) {
  const value = engine.scalarArgument(args[0], context)
  return !isErrorValue(value) && typeof value === 'number'
}

function fnIsText(engine, args, context) {
  const value = engine.scalarArgument(args[0], context)
  return !isErrorValue(value) && typeof value === 'string'
}

function fnIsError(engine, args, context) {
  const value = engine.scalarArgument(args[0], context)
  return isUncomputed(value) ? value : isErrorValue(value)
}

function fnIsNa(engine, args, context) {
  const value = engine.scalarArgument(args[0], context)
  if (isUncomputed(value)) return value
  return isErrorValue(value) && value.error === ERR_NA
}

/* --- date ------------------------------------------------------- */

function fnDate(engine, args, context) {
  let year = engine.integerArgument(args[0], context, 0)
  if (isErrorValue(year)) return year
  const month = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(month)) return month
  const day = engine.integerArgument(args[2], context, 0)
  if (isErrorValue(day)) return day

  if (year < 0 || year > 9999) return errorValue(ERR_NUM)
  if (year < 1900) year += 1900
  const milliseconds = Date.UTC(year, month - 1, day)
  if (!Number.isFinite(milliseconds)) return errorValue(ERR_NUM)
  const serial = serialFromUtc(milliseconds, engine.workbook.date1904)
  if (!Number.isFinite(serial) || serial < 0) return errorValue(ERR_NUM)
  return serial
}

function dateComponent(engine, args, context) {
  if (args.length === 0) return errorValue(ERR_VALUE)
  const value = engine.scalarArgument(args[0], context)
  return datePartsOf(value, engine.workbook.date1904)
}

function fnYear(engine, args, context) {
  const parts = dateComponent(engine, args, context)
  return isErrorValue(parts) ? parts : parts.year
}

function fnMonth(engine, args, context) {
  const parts = dateComponent(engine, args, context)
  return isErrorValue(parts) ? parts : parts.month
}

function fnDay(engine, args, context) {
  const parts = dateComponent(engine, args, context)
  return isErrorValue(parts) ? parts : parts.day
}

function daysInMonth(year, month) {
  return new Date(Date.UTC(year, month, 0)).getUTCDate()
}

/** Shift a {year, month} pair by whole months; null when outside Excel's range. */
function shiftYearMonth(parts, months) {
  const total = parts.year * 12 + (parts.month - 1) + months
  if (!Number.isFinite(total)) return null
  const year = Math.floor(total / 12)
  if (!Number.isSafeInteger(year) || year < 1900 || year > 9999) return null
  return { year, month: total - year * 12 + 1 }
}

function dateSerialFromParts(engine, year, month, day) {
  if (!Number.isInteger(year) || year < 1900 || year > 9999) return errorValue(ERR_NUM)
  if (!Number.isInteger(month) || month < 1 || month > 12) return errorValue(ERR_NUM)
  if (!Number.isInteger(day) || day < 1 || day > daysInMonth(year, month)) return errorValue(ERR_NUM)
  const milliseconds = Date.UTC(year, month - 1, day)
  if (!Number.isFinite(milliseconds)) return errorValue(ERR_NUM)
  const serial = serialFromUtc(milliseconds, engine.workbook.date1904)
  if (!Number.isFinite(serial) || serial < 0) return errorValue(ERR_NUM)
  return serial
}

function fnEdate(engine, args, context) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const start = datePartsOf(engine.scalarArgument(args[0], context), engine.workbook.date1904)
  if (isErrorValue(start)) return start
  const months = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(months)) return months
  const target = shiftYearMonth(start, months)
  if (target === null) return errorValue(ERR_NUM)
  const day = Math.min(start.day, daysInMonth(target.year, target.month))
  return dateSerialFromParts(engine, target.year, target.month, day)
}

function fnEomonth(engine, args, context) {
  if (args.length < 2) return errorValue(ERR_VALUE)
  const start = datePartsOf(engine.scalarArgument(args[0], context), engine.workbook.date1904)
  if (isErrorValue(start)) return start
  const months = engine.integerArgument(args[1], context, 0)
  if (isErrorValue(months)) return months
  const target = shiftYearMonth(start, months)
  if (target === null) return errorValue(ERR_NUM)
  return dateSerialFromParts(engine, target.year, target.month, daysInMonth(target.year, target.month))
}

function fnDatedif(engine, args, context) {
  if (args.length < 3) return errorValue(ERR_VALUE)
  const date1904 = engine.workbook.date1904
  const start = datePartsOf(engine.scalarArgument(args[0], context), date1904)
  if (isErrorValue(start)) return start
  const end = datePartsOf(engine.scalarArgument(args[1], context), date1904)
  if (isErrorValue(end)) return end
  const unitValue = engine.scalarArgument(args[2], context)
  if (isErrorValue(unitValue)) return unitValue
  const unit = coerceText(unitValue).toUpperCase()

  const startSerial = serialFromUtc(Date.UTC(start.year, start.month - 1, start.day), date1904)
  const endSerial = serialFromUtc(Date.UTC(end.year, end.month - 1, end.day), date1904)
  if (endSerial < startSerial) return errorValue(ERR_NUM)

  let years = end.year - start.year
  let months = end.month - start.month
  let days = end.day - start.day
  if (days < 0) {
    months -= 1
    const previousYear = end.month === 1 ? end.year - 1 : end.year
    const previousMonth = end.month === 1 ? 12 : end.month - 1
    days += daysInMonth(previousYear, previousMonth)
  }
  if (months < 0) {
    years -= 1
    months += 12
  }

  switch (unit) {
    case 'Y': return years
    case 'M': return years * 12 + months
    case 'D': return Math.round(endSerial - startSerial)
    case 'MD': return days
    case 'YM': return months
    case 'YD': {
      let anniversary = Date.UTC(end.year, start.month - 1, start.day)
      let anniversarySerial = serialFromUtc(anniversary, date1904)
      if (anniversarySerial > endSerial) {
        anniversary = Date.UTC(end.year - 1, start.month - 1, start.day)
        anniversarySerial = serialFromUtc(anniversary, date1904)
      }
      return Math.round(endSerial - anniversarySerial)
    }
    default: return errorValue(ERR_NUM)
  }
}

/* --- TEXT formatting -------------------------------------------- */

function isDateFormat(format) {
  return /y{2,4}/iu.test(format) || (/[/:-]/u.test(format) && /[dhs]/iu.test(format))
}

function applyTextFormat(value, format, date1904) {
  if (format === '' || format === '@') return coerceText(value)
  const numeric = numericValueOf(value, date1904)
  if (numeric === null) return coerceText(value)
  if (isDateFormat(format)) {
    const formatted = formatSerialDate(numeric, format, date1904)
    if (formatted !== null) return formatted
  }
  return formatNumberPattern(numeric, format)
}

function formatNumberPattern(value, pattern) {
  const percent = pattern.includes('%')
  const dotIndex = pattern.indexOf('.')
  let decimals = 0
  if (dotIndex !== -1) {
    const tail = pattern.slice(dotIndex + 1)
    const zeros = /^[0#]+/u.exec(tail)
    decimals = zeros === null ? 0 : zeros[0].length
  }
  const thousands = /#,##|0,000/u.test(pattern)
  const number = percent ? value * 100 : value
  if (!Number.isFinite(number)) return coerceText(value)

  const negative = number < 0
  let text = Math.abs(number).toFixed(Math.min(decimals, 15))
  if (thousands) {
    const [integer, fraction] = text.split('.')
    const grouped = integer.replace(/\B(?=(\d{3})+(?!\d))/gu, ',')
    text = fraction === undefined ? grouped : `${grouped}.${fraction}`
  }
  return `${negative ? '-' : ''}${text}${percent ? '%' : ''}`
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

function formatSerialDate(serial, format, date1904) {
  const iso = serialToIso(serial, date1904)
  const match = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2}))?/u.exec(iso)
  if (match === null) return null
  const year = Number(match[1])
  const month = Number(match[2])
  const day = Number(match[3])
  const hour = Number(match[4] ?? 0)
  const minute = Number(match[5] ?? 0)
  const second = Number(match[6] ?? 0)
  const weekDay = new Date(Date.UTC(year, month - 1, day)).getUTCDay()
  const usesAmPm = /am\/pm/iu.test(format)
  const suffix = hour < 12 ? 'AM' : 'PM'
  const hour12 = hour % 12 === 0 ? 12 : hour % 12

  let output = ''
  let index = 0
  let lastToken = ''
  while (index < format.length) {
    const tokenMatch = /^(am\/pm|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s)/iu.exec(format.slice(index))
    if (tokenMatch === null) {
      output += format[index]
      index++
      continue
    }
    const token = tokenMatch[0].toLowerCase()
    index += tokenMatch[0].length
    switch (token) {
      case 'am/pm': output += suffix; break
      case 'yyyy': output += String(year).padStart(4, '0'); break
      case 'yy': output += String(year % 100).padStart(2, '0'); break
      case 'mmmm': output += MONTH_NAMES[month - 1] ?? ''; break
      case 'mmm': output += (MONTH_NAMES[month - 1] ?? '').slice(0, 3); break
      case 'dddd': output += DAY_NAMES[weekDay] ?? ''; break
      case 'ddd': output += (DAY_NAMES[weekDay] ?? '').slice(0, 3); break
      case 'dd': output += String(day).padStart(2, '0'); break
      case 'd': output += String(day); break
      case 'hh': output += String(usesAmPm ? hour12 : hour).padStart(2, '0'); break
      case 'h': output += String(usesAmPm ? hour12 : hour); break
      case 'ss': output += String(second).padStart(2, '0'); break
      case 's': output += String(second); break
      case 'mm':
      case 'm': {
        const minuteContext = lastToken === 'hh' || lastToken === 'h' || lastToken === 'mm' || format[index] === ':'
        const value = minuteContext ? minute : month
        output += token === 'mm' ? String(value).padStart(2, '0') : String(value)
        break
      }
      default: break
    }
    lastToken = token
  }
  return output
}

/* --- function registry ------------------------------------------ */

const FUNCTIONS = new Map([
  ['SUM', fnSum],
  ['SUMPRODUCT', fnSumProduct],
  ['AVERAGE', fnAverage],
  ['MIN', fnMin],
  ['MAX', fnMax],
  ['COUNT', fnCount],
  ['COUNTA', fnCountA],
  ['COUNTBLANK', fnCountBlank],
  ['ROUND', fnRound],
  ['ROUNDUP', fnRoundUp],
  ['ROUNDDOWN', fnRoundDown],
  ['ABS', fnAbs],
  ['INT', fnInt],
  ['MOD', fnMod],
  ['POWER', fnPower],
  ['SQRT', fnSqrt],
  ['IF', fnIf],
  ['IFERROR', fnIfError],
  ['IFNA', fnIfNa],
  ['AND', fnAnd],
  ['OR', fnOr],
  ['NOT', fnNot],
  ['TRUE', fnTrue],
  ['FALSE', fnFalse],
  ['VLOOKUP', fnVlookup],
  ['HLOOKUP', fnHlookup],
  ['INDEX', fnIndex],
  ['MATCH', fnMatch],
  ['ROW', fnRow],
  ['ROWS', fnRows],
  ['COLUMN', fnColumn],
  ['COLUMNS', fnColumns],
  ['CONCATENATE', fnConcatenate],
  ['CONCAT', fnConcat],
  ['TEXTJOIN', fnTextJoin],
  ['LEFT', fnLeft],
  ['RIGHT', fnRight],
  ['MID', fnMid],
  ['LEN', fnLen],
  ['UPPER', fnUpper],
  ['LOWER', fnLower],
  ['TRIM', fnTrim],
  ['SUBSTITUTE', fnSubstitute],
  ['REPLACE', fnReplace],
  ['VALUE', fnValue],
  ['TEXT', fnText],
  ['EXACT', fnExact],
  ['COUNTIF', fnCountIf],
  ['SUMIF', fnSumIf],
  ['AVERAGEIF', fnAverageIf],
  ['COUNTIFS', fnCountIfs],
  ['SUMIFS', fnSumIfs],
  ['ISBLANK', fnIsBlank],
  ['ISNUMBER', fnIsNumber],
  ['ISTEXT', fnIsText],
  ['ISERROR', fnIsError],
  ['ISNA', fnIsNa],
  ['DATE', fnDate],
  ['YEAR', fnYear],
  ['MONTH', fnMonth],
  ['DAY', fnDay],
  ['EDATE', fnEdate],
  ['EOMONTH', fnEomonth],
  ['DATEDIF', fnDatedif],
])

/* ------------------------------------------------------------------ */
/* public API                                                          */
/* ------------------------------------------------------------------ */

/**
 * Evaluate every formula cell in scope and compare the result with the cached
 * `<v>` the package stores.
 *
 * `checked` is the number of formula cells inspected, always equal to
 * `calculated.length + unsupported.length`; `truncated` is true when `maxCells`
 * stopped the scan before the scope was exhausted. Values are JSON-safe; a
 * blank result is `null` and an Excel error is `{ error: '#DIV/0!' }`.
 *
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{sheet?: string|number, sheets?: string[], range?: string, maxCells?: number, tolerance?: number}} [options]
 * @returns {{
 *   checked: number,
 *   calculated: Array<{sheet: string, ref: string, formula: string, value: any}>,
 *   mismatch: Array<{sheet: string, ref: string, formula: string, cached: any, computed: any}>,
 *   unsupported: Array<{sheet: string, ref: string, formula: string, reason: string}>,
 *   truncated: boolean
 * }}
 */
export function evaluateWorkbook(workbook, options = {}) {
  const evaluator = new Evaluator(workbook, options ?? {})
  return evaluator.run()
}

/**
 * Parse a formula body into the evaluator's AST. Exposed for static analysis
 * (dependency and hard-coded-constant audits) so those tools use the same
 * tokenizer/parser as the calculator.
 * @param {string} source
 */
export function parseFormulaAst(source) {
  try {
    return parseFormula(source)
  } catch (error) {
    throw new Error(error instanceof Error ? error.message : String(error), { cause: error })
  }
}

/** Names of the functions the built-in evaluator understands. */
export function supportedFunctions() {
  return [...FUNCTIONS.keys()]
}
