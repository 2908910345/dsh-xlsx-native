/**
 * Reference shifting for structural edits (insert/delete rows or columns).
 *
 * Excel does not just move cell contents when a row or column is inserted or
 * deleted: every formula, defined name, table range, auto filter, conditional
 * formatting range, validation, hyperlink, chart series and pivot-cache source
 * that points at the affected sheet has to be translated too. This module owns
 * the pure text/range math; `structure.js` applies it to the package parts.
 *
 * Two coordinate systems appear here:
 *  - a *range* object `{r1, c1, r2, c2}` (one-based), as returned by refs.js;
 *  - a *reference token* parsed out of a formula string, which also remembers
 *    the `$` markers and whether it was written as `A1:B2`, `A:B` or `1:2`.
 */

import { XlsxError } from './errors.js'
import { MAX_COLUMN, MAX_ROW, columnLabel, columnToIndex, formatCellRef } from './refs.js'

/**
 * A structural edit. `axis` selects rows or columns; `start` is one-based;
 * `count` is the number of rows/columns inserted or deleted.
 * @typedef {{axis: 'row'|'col', mode: 'insert'|'delete', start: number, count: number}} StructuralEdit
 */

/**
 * Shift one one-dimensional span `[first, last]` (inclusive, one-based).
 * Returns the shifted span, or `null` when the edit removes it entirely
 * (#REF!).
 * @param {number} first
 * @param {number} last
 * @param {StructuralEdit} edit
 * @returns {[number, number]|null}
 */
export function shiftSpan(first, last, edit) {
  const limit = edit.axis === 'row' ? MAX_ROW : MAX_COLUMN
  const start = edit.start
  const count = edit.count
  const from = Math.min(first, last)
  const to = Math.max(first, last)
  if (!Number.isInteger(start) || start < 1 || !Number.isInteger(count) || count < 1) {
    throw new XlsxError('INVALID_OPERATION', `invalid structural edit: start ${start}, count ${count}`)
  }
  if (edit.mode === 'insert') {
    if (start + count - 1 > limit) {
      throw new XlsxError('RANGE_LIMIT', `inserting ${count} ${edit.axis === 'row' ? 'row(s)' : 'column(s)'} at ${start} exceeds the Excel limit of ${limit}`)
    }
    if (from >= start) return [from + count, to + count]
    if (to >= start) return [from, to + count]
    return [from, to]
  }
  if (edit.mode !== 'delete') {
    throw new XlsxError('INVALID_OPERATION', `unknown structural mode "${edit.mode}"`)
  }
  const end = start + count - 1
  if (to < start) return [from, to]
  if (from > end) return [from - count, to - count]
  if (from >= start && to <= end) return null
  if (from < start && to <= end) return [from, start - 1]
  if (from >= start && to > end) return [start, to - count]
  return [from, to - count]
}

/**
 * Shift a rectangular range. Returns `null` when the whole range was deleted.
 * @param {{r1: number, c1: number, r2: number, c2: number}} range
 * @param {StructuralEdit} edit
 * @returns {{r1: number, c1: number, r2: number, c2: number}|null}
 */
export function shiftRange(range, edit) {
  if (edit.axis === 'row') {
    const span = shiftSpan(range.r1, range.r2, edit)
    if (span === null) return null
    return { r1: span[0], c1: range.c1, r2: span[1], c2: range.c2 }
  }
  const span = shiftSpan(range.c1, range.c2, edit)
  if (span === null) return null
  return { r1: range.r1, c1: span[0], r2: range.r2, c2: span[1] }
}

/**
 * Whether an edit touches any row/column inside a range (insertion point
 * strictly inside, or deletion overlapping). Used to refuse edits that would
 * split an array formula.
 * @param {{r1: number, c1: number, r2: number, c2: number}} range
 * @param {StructuralEdit} edit
 */
export function editCutsRange(range, edit) {
  if (edit.axis === 'row') {
    if (edit.mode === 'insert') return edit.start > range.r1 && edit.start <= range.r2
    return edit.start <= range.r2 && edit.start + edit.count - 1 >= range.r1
  }
  if (edit.mode === 'insert') return edit.start > range.c1 && edit.start <= range.c2
  return edit.start <= range.c2 && edit.start + edit.count - 1 >= range.c1
}

/* ------------------------------------------------------------------ */
/* reference tokens                                                     */
/* ------------------------------------------------------------------ */

/**
 * @typedef {{
 *   kind: 'cell'|'range'|'columns'|'rows',
 *   sheet: string|undefined,
 *   external: boolean,
 *   prefix: string,
 *   start: {row: number, col: number, absRow: boolean, absCol: boolean},
 *   end?: {row: number, col: number, absRow: boolean, absCol: boolean}
 * }} RefToken
 */

const IDENTIFIER = /[\p{L}\p{N}_.\\$]/u
const NAME_START = /[\p{L}_\\]/u
const NAME_PART = /[\p{L}\p{N}_.\\]/u

/**
 * Parse a reference token starting at `index`, or return `null` when the text
 * there is not a reference. Text such as `LOG10(` is rejected because a
 * function name is followed by an opening parenthesis.
 * @param {string} text
 * @param {number} index
 * @returns {{token: RefToken, end: number}|null}
 */
function matchRefAt(text, index) {
  let i = index
  let sheet
  let external = false
  let prefix = ''
  if (text[i] === "'") {
    const end = skipQuoted(text, i, "'")
    if (text[end] !== '!') return null
    const raw = text.slice(i + 1, end - 1).replaceAll("''", "'")
    if (raw.startsWith('[')) return null
    sheet = raw
    prefix = text.slice(i, end + 1)
    i = end + 1
  } else if (NAME_START.test(text[i])) {
    let j = i
    while (j < text.length && NAME_PART.test(text[j])) j++
    // `A5` also looks like a name; only consume it as a sheet prefix when the
    // following character is `!`, otherwise fall through to the ref matcher.
    if (text[j] === '!') {
      sheet = text.slice(i, j)
      if (sheet.startsWith('[')) return null
      prefix = text.slice(i, j + 1)
      i = j + 1
    }
  }

  const cell = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/u.exec(text.slice(i))
  if (cell !== null) {
    const after = text[i + cell[0].length]
    if (after !== undefined && (IDENTIFIER.test(after) || after === '(')) return null
    if (after === ':') {
      const rest = text.slice(i + cell[0].length + 1)
      const second = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/u.exec(rest)
      if (second === null) return null
      const afterSecond = rest[second[0].length]
      if (afterSecond !== undefined && IDENTIFIER.test(afterSecond)) return null
      const end = i + cell[0].length + 1 + second[0].length
      return {
        token: {
          kind: 'range', sheet, external, prefix,
          start: cellPoint(cell), end: cellPoint(second),
        },
        end,
      }
    }
    return { token: { kind: 'cell', sheet, external, prefix, start: cellPoint(cell) }, end: i + cell[0].length }
  }

  const columns = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/u.exec(text.slice(i))
  if (columns !== null) {
    const after = text[i + columns[0].length]
    if (after !== undefined && IDENTIFIER.test(after)) return null
    let c1, c2
    try {
      c1 = columnToIndex(columns[2])
      c2 = columnToIndex(columns[4])
    } catch {
      return null
    }
    return {
      token: {
        kind: 'columns', sheet, external, prefix,
        start: { row: 1, col: c1, absRow: false, absCol: columns[1] === '$' },
        end: { row: MAX_ROW, col: c2, absRow: false, absCol: columns[3] === '$' },
      },
      end: i + columns[0].length,
    }
  }

  const rows = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})/u.exec(text.slice(i))
  if (rows !== null) {
    const after = text[i + rows[0].length]
    if (after !== undefined && IDENTIFIER.test(after)) return null
    const r1 = Number(rows[2])
    const r2 = Number(rows[4])
    if (r1 < 1 || r2 < 1 || r1 > MAX_ROW || r2 > MAX_ROW) return null
    return {
      token: {
        kind: 'rows', sheet, external, prefix,
        start: { row: r1, col: 1, absRow: rows[1] === '$', absCol: false },
        end: { row: r2, col: MAX_COLUMN, absRow: rows[3] === '$', absCol: false },
      },
      end: i + rows[0].length,
    }
  }
  return null
}

function cellPoint(match) {
  return {
    col: columnToIndex(match[2]),
    row: Number(match[4]),
    absCol: match[1] === '$',
    absRow: match[3] === '$',
  }
}

/** Index just past a quoted segment, honouring doubled quote escapes. */
function skipQuoted(text, start, quote) {
  let cursor = start + 1
  while (cursor < text.length) {
    if (text[cursor] === quote) {
      if (text[cursor + 1] === quote) { cursor += 2; continue }
      return cursor + 1
    }
    cursor++
  }
  return text.length
}

/**
 * Skip an external workbook reference starting at `start` (`[1]Sheet!A1`,
 * `'[Book.xlsx]Sheet'!A1`). Returns the index just past it, or `-1`.
 * @param {string} text
 * @param {number} start
 */
function skipExternalRef(text, start) {
  let index = start
  if (text[index] === "'") {
    const end = skipQuoted(text, index, "'")
    if (!text.slice(index + 1, end - 1).startsWith('[')) return -1
    index = end
  } else if (text[index] === '[') {
    const close = text.indexOf(']', index + 1)
    if (close === -1) return -1
    index = close + 1
    if (text[index] === "'") {
      index = skipQuoted(text, index, "'")
    } else {
      let end = index
      while (end < text.length && NAME_PART.test(text[end])) end++
      index = end
    }
  } else {
    return -1
  }
  if (text[index] === '!') {
    index++
    const match = matchRefAt(text, index)
    if (match !== null) index = match.end
  }
  return index
}

function refText(point) {
  return `${point.absCol ? '$' : ''}${columnLabel(point.col)}${point.absRow ? '$' : ''}${point.row}`
}

/**
 * Format a shifted token, keeping its original style (cell, range, whole
 * columns or whole rows) and `$` markers.
 * @param {RefToken} token
 * @param {{r1:number,c1:number,r2:number,c2:number}|null} shifted
 * @returns {string}
 */
function formatToken(token, shifted) {
  if (shifted === null) return '#REF!'
  const { r1, c1, r2, c2 } = shifted
  if (token.kind === 'columns') {
    return `${token.start.absCol ? '$' : ''}${columnLabel(c1)}:${token.end.absCol ? '$' : ''}${columnLabel(c2)}`
  }
  if (token.kind === 'rows') {
    return `${token.start.absRow ? '$' : ''}${r1}:${token.end.absRow ? '$' : ''}${r2}`
  }
  const first = refText({ row: r1, col: c1, absRow: token.start.absRow, absCol: token.start.absCol })
  if (token.kind === 'cell') return first
  const lastPoint = token.end
  const last = refText({ row: r2, col: c2, absRow: lastPoint.absRow, absCol: lastPoint.absCol })
  return `${first}:${last}`
}

/**
 * Rewrite structural references inside one text fragment (a formula body, a
 * defined name, a list of `sqref` ranges, a chart series reference).
 *
 * A reference is rewritten when it is qualified with `sheetName`, or when it
 * has no sheet qualifier and `owned` is true (the text lives in that sheet, so
 * an unqualified reference means "here"). References to other sheets, external
 * workbook references (`[Book.xlsx]Sheet!A1`) and text inside `"…"` string
 * literals are left alone.
 *
 * @param {string} text
 * @param {StructuralEdit} edit
 * @param {{sheetName: string, owned?: boolean}} options
 * @returns {{text: string, count: number, refErrors: number}}
 */
export function rewriteStructuralReferences(text, edit, options) {
  if (typeof text !== 'string' || text.length === 0) return { text, count: 0, refErrors: 0 }
  const sheetName = String(options.sheetName ?? '')
  if (sheetName === '') return { text, count: 0, refErrors: 0 }
  const owned = options.owned === true
  const lowerName = sheetName.toLowerCase()
  let output = ''
  let index = 0
  let count = 0
  let refErrors = 0
  while (index < text.length) {
    const char = text[index]
    if (char === '"') {
      const end = skipQuoted(text, index, '"')
      output += text.slice(index, end)
      index = end
      continue
    }
    const previous = index === 0 ? '' : text[index - 1]
    // `]` marks an external workbook prefix (`[Book.xlsx]Sheet!A1`).
    const boundary = index === 0 || (!IDENTIFIER.test(previous) && previous !== "'" && previous !== ']')
    if (boundary) {
      if (char === '[' || (char === "'" && text[index + 1] === '[')) {
        // External workbook reference such as `[1]Sheet!A1` or
        // `'[Book.xlsx]Sheet'!A1`: the reference belongs to another workbook.
        const end = skipExternalRef(text, index)
        if (end > index) {
          output += text.slice(index, end)
          index = end
          continue
        }
      }
      if (char === "'" && text[index - 1] === ']') {
        // `[Book]'Sheet'!A1` is an external reference; skip the whole token.
        const end = skipQuoted(text, index, "'")
        output += text.slice(index, end)
        index = end
        continue
      }
      const match = matchRefAt(text, index)
      if (match !== null) {
        const { token, end } = match
        const applies = token.sheet !== undefined
          ? !token.external && token.sheet.toLowerCase() === lowerName
          : owned
        if (applies) {
          const shifted = shiftRange({
            r1: token.start.row, c1: token.start.col,
            r2: (token.end ?? token.start).row, c2: (token.end ?? token.start).col,
          }, edit)
          if (shifted === null) refErrors++
          output += token.prefix + formatToken(token, shifted)
          count++
          index = end
          continue
        }
        output += text.slice(index, end)
        index = end
        continue
      }
    }
    output += char
    index++
  }
  return { text: count === 0 ? text : output, count, refErrors }
}

/**
 * Format a parsed range back to A1 text (helper for tests and messages).
 * @param {{r1:number,c1:number,r2:number,c2:number}} range
 */
export function rangeText(range) {
  return range.r1 === range.r2 && range.c1 === range.c2
    ? formatCellRef(range.r1, range.c1)
    : `${formatCellRef(range.r1, range.c1)}:${formatCellRef(range.r2, range.c2)}`
}
