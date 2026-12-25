/**
 * A1 reference parsing and formatting.
 *
 * Excel coordinates are one-based (A1 is column 1, row 1) while arrays are
 * zero-based; keeping the conversion in one module avoids the classic
 * off-by-one when ranges cross sheet boundaries.
 */

import { XlsxError } from './errors.js'

export const MAX_ROW = 1_048_576
export const MAX_COLUMN = 16_384

/** @param {string} message */
function invalid(message) {
  throw new XlsxError('INVALID_RANGE', message)
}

/**
 * Convert a column label to its one-based index.
 * @param {string} label
 * @returns {number}
 */
export function columnToIndex(label) {
  const text = String(label).replaceAll('$', '').toUpperCase()
  if (!/^[A-Z]{1,3}$/.test(text)) invalid(`invalid column reference "${label}"`)
  let value = 0
  for (const char of text) value = value * 26 + (char.charCodeAt(0) - 64)
  if (value > MAX_COLUMN) invalid(`column "${label}" is beyond the Excel limit ${columnLabel(MAX_COLUMN)}`)
  return value
}

/**
 * Convert a one-based column index to its label.
 * @param {number} index
 * @returns {string}
 */
export function columnLabel(index) {
  if (!Number.isInteger(index) || index < 1 || index > MAX_COLUMN) invalid(`invalid column index ${index}`)
  let value = index
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return label
}

/**
 * Parse one cell reference like `A1`, `$B$2`, or `c10`.
 * @param {string} input
 * @returns {{row: number, col: number, absRow: boolean, absCol: boolean, ref: string}}
 */
export function parseCellRef(input) {
  const text = String(input).trim()
  const match = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/.exec(text)
  if (match === null) invalid(`invalid cell reference "${input}"`)
  const [, absColMark, colLabel, absRowMark, rowText] = match
  const col = columnToIndex(colLabel)
  const row = Number(rowText)
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) invalid(`row ${rowText} is outside 1..${MAX_ROW}`)
  return { row, col, absRow: absRowMark === '$', absCol: absColMark === '$', ref: formatCellRef(row, col) }
}

/** Format a one-based cell reference. */
export function formatCellRef(row, col) {
  return `${columnLabel(col)}${row}`
}

/**
 * Split an optional `'Sheet name'!` prefix from a reference.
 * @param {string} input
 * @returns {{sheet: string|undefined, ref: string}}
 */
export function splitSheetPrefix(input) {
  const text = String(input).trim()
  let quote = false
  let bang = -1
  for (let index = 0; index < text.length; index++) {
    const char = text[index]
    if (char === "'") {
      if (quote && text[index + 1] === "'") { index++; continue }
      quote = !quote
      continue
    }
    if (char === '!' && !quote) bang = index
  }
  if (bang === -1) return { sheet: undefined, ref: text }
  const rawSheet = text.slice(0, bang).trim()
  const ref = text.slice(bang + 1).trim()
  if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
    return { sheet: rawSheet.slice(1, -1).replaceAll("''", "'"), ref }
  }
  return { sheet: rawSheet, ref }
}

/**
 * Parse a rectangular area reference. Supports:
 *  - `A1`, `A1:B2`, `$A$1:$B$2`
 *  - `A:B` (whole columns), `1:2` (whole rows)
 *  - optional `'Sheet'!` prefix (returned separately)
 * @param {string} input
 * @returns {{sheet: string|undefined, r1: number, c1: number, r2: number, c2: number, ref: string}}
 */
export function parseRange(input) {
  const { sheet, ref } = splitSheetPrefix(input)
  const text = ref.replaceAll('$', '')
  if (text.length === 0) invalid('empty range reference')

  const range = /^([A-Za-z]{1,3})(\d{1,7})?:([A-Za-z]{1,3})(\d{1,7})?$/.exec(text)
  if (range !== null) {
    const [, col1, row1, col2, row2] = range
    const c1 = columnToIndex(col1)
    const r1 = row1 === undefined ? 1 : Number(row1)
    const c2 = columnToIndex(col2)
    const r2 = row2 === undefined ? MAX_ROW : Number(row2)
    return normalize(sheet, r1, c1, r2, c2)
  }

  const rows = /^(\d{1,7}):(\d{1,7})$/.exec(text)
  if (rows !== null) {
    return normalize(sheet, Number(rows[1]), 1, Number(rows[2]), MAX_COLUMN)
  }

  const columns = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(text)
  if (columns !== null) {
    return normalize(sheet, 1, columnToIndex(columns[1]), MAX_ROW, columnToIndex(columns[2]))
  }

  const cell = /^([A-Za-z]{1,3})(\d{1,7})$/.exec(text)
  if (cell !== null) {
    return normalize(sheet, Number(cell[2]), columnToIndex(cell[1]), Number(cell[2]), columnToIndex(cell[1]))
  }

  invalid(`invalid range reference "${input}"`)
}

/** @param {string|undefined} sheet @param {number} r1 @param {number} c1 @param {number} r2 @param {number} c2 */
function normalize(sheet, r1, c1, r2, c2) {
  if (r1 < 1 || r2 < 1 || c1 < 1 || c2 < 1) invalid('range rows and columns must be one-based')
  if (r1 > MAX_ROW || r2 > MAX_ROW) invalid(`range row is beyond ${MAX_ROW}`)
  if (c1 > MAX_COLUMN || c2 > MAX_COLUMN) invalid(`range column is beyond ${columnLabel(MAX_COLUMN)}`)
  const top = Math.min(r1, r2)
  const bottom = Math.max(r1, r2)
  const left = Math.min(c1, c2)
  const right = Math.max(c1, c2)
  return { sheet, r1: top, c1: left, r2: bottom, c2: right, ref: formatRange(top, left, bottom, right) }
}

/** Format an area reference. */
export function formatRange(r1, c1, r2, c2) {
  if (r1 === r2 && c1 === c2) return formatCellRef(r1, c1)
  return `${formatCellRef(r1, c1)}:${formatCellRef(r2, c2)}`
}

/** Number of cells in a parsed range. */
export function rangeCellCount(range) {
  return (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1)
}

/**
 * Trim a range to at most `maxCells`, keeping columns and reducing rows first.
 * @param {{r1:number,c1:number,r2:number,c2:number}} range
 * @param {number} maxCells
 */
export function clampRangeToCells(range, maxCells) {
  if (rangeCellCount(range) <= maxCells) return { ...range, truncated: false }
  const columns = range.c2 - range.c1 + 1
  const rows = Math.max(1, Math.floor(maxCells / columns))
  return { ...range, r2: Math.min(range.r2, range.r1 + rows - 1), truncated: true }
}

/** Whether two ranges overlap. */
export function rangesOverlap(a, b) {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2
}

/**
 * Parse a rows or columns selection used by the row/column operations.
 * Supports `2`, `2:5`, `A`, `A:C`, and arrays of those strings.
 * @param {string|string[]} selection
 * @param {'row'|'column'} kind
 * @returns {{start: number, end: number}[]}
 */
export function parseLineSelection(selection, kind) {
  const items = Array.isArray(selection) ? selection : [selection]
  const output = []
  for (const item of items) {
    const text = String(item).trim().replaceAll('$', '')
    if (kind === 'row') {
      const match = /^(\d{1,7})(?::(\d{1,7}))?$/.exec(text)
      if (match === null) invalid(`invalid row selection "${item}"`)
      const start = Number(match[1])
      const end = match[2] === undefined ? start : Number(match[2])
      if (start < 1 || end < 1 || start > MAX_ROW || end > MAX_ROW) invalid(`row selection "${item}" is outside 1..${MAX_ROW}`)
      output.push({ start: Math.min(start, end), end: Math.max(start, end) })
    } else {
      const match = /^([A-Za-z]{1,3})(?::([A-Za-z]{1,3}))?$/.exec(text)
      if (match === null) invalid(`invalid column selection "${item}"`)
      const start = columnToIndex(match[1])
      const end = match[2] === undefined ? start : columnToIndex(match[2])
      output.push({ start: Math.min(start, end), end: Math.max(start, end) })
    }
  }
  return output
}

/**
 * Quote a worksheet name for use in formulas when needed. A name that would
 * parse as a cell reference ("A1") must be quoted as well.
 * @param {string} name
 */
export function quoteSheetName(name) {
  const text = String(name ?? '')
  if (/^[A-Za-z_][A-Za-z0-9_.]*$/u.test(text) && !/^[A-Za-z]{1,3}\d+$/u.test(text)) return text
  return `'${text.replaceAll("'", "''")}'`
}

/**
 * Read a quoted or unquoted worksheet token at the start of `source`.
 * Quoted names use Excel's doubled-apostrophe escaping.
 */
function readSheetToken(source) {
  const quoted = /^'(?:[^']|'')+'/u.exec(source)
  if (quoted !== null) {
    return {
      raw: quoted[0],
      name: quoted[0].slice(1, -1).replaceAll("''", "'"),
    }
  }
  const plain = /^[\p{L}\p{N}_][\p{L}\p{N}_.]*/u.exec(source)
  if (plain !== null) return { raw: plain[0], name: plain[0] }
  return null
}

/** Format a 3-D sheet span. Excel quotes the whole `First:Last` span once. */
function formatSheetSpan(first, second) {
  const a = String(first)
  const b = String(second)
  const quotedA = quoteSheetName(a)
  const quotedB = quoteSheetName(b)
  if (quotedA.startsWith("'") || quotedB.startsWith("'")) {
    return `'${a.replaceAll("'", "''")}:${b.replaceAll("'", "''")}'`
  }
  return `${quotedA}:${quotedB}`
}

function sheetReferenceBoundary(text, index) {
  if (index === 0) return true
  const previous = text[index - 1]
  // `[Book.xlsx]Sales!A1` belongs to the external workbook, not this one.
  return previous !== ']' && !/[A-Za-z0-9_.'\\\p{L}\p{N}]/u.test(previous)
}

/**
 * Rewrite single-sheet and 3-D (`First:Last!A1`) worksheet references in one
 * simultaneous pass. A map is used instead of sequential replacements so a
 * swap or multi-sheet rename can never rewrite the result of an earlier step
 * a second time. Text inside double-quoted string literals is left alone.
 * @param {string} text
 * @param {{oldName: string, newName: string}[]} mappings
 * @returns {string}
 */
export function rewriteSheetMappings(text, mappings) {
  if (typeof text !== 'string' || text.length === 0) return text
  const map = new Map()
  for (const mapping of mappings ?? []) {
    const from = String(mapping?.oldName ?? '')
    const to = String(mapping?.newName ?? '')
    if (from === '' || from === to) continue
    // A case-only rename keeps every reference valid; rewriting would be a
    // no-op for Excel but could mangle already-quoted names.
    if (from.toLowerCase() === to.toLowerCase()) continue
    map.set(from.toLowerCase(), to)
  }
  if (map.size === 0) return text
  let output = ''
  let index = 0
  let inString = false
  let changed = false
  while (index < text.length) {
    const char = text[index]
    if (char === '"') {
      inString = !inString
      output += char
      index++
      continue
    }
    if (!inString && sheetReferenceBoundary(text, index)) {
      const rest = text.slice(index)
      const first = readSheetToken(rest)
      if (first !== null) {
        const afterFirst = first.raw.length
        if (rest[afterFirst] === '!') {
          const isExternal = first.name.includes(']')
          const quotedSpan = first.raw.startsWith("'") && !isExternal ? first.name.indexOf(':') : -1
          if (quotedSpan > 0) {
            const startName = first.name.slice(0, quotedSpan)
            const endName = first.name.slice(quotedSpan + 1)
            const mappedStart = map.get(startName.toLowerCase())
            const mappedEnd = map.get(endName.toLowerCase())
            if (mappedStart !== undefined || mappedEnd !== undefined) {
              output += `${formatSheetSpan(mappedStart ?? startName, mappedEnd ?? endName)}!`
              index += afterFirst + 1
              changed = true
              continue
            }
          }
          const mapped = isExternal ? undefined : map.get(first.name.toLowerCase())
          if (mapped !== undefined) {
            output += `${quoteSheetName(mapped)}!`
            index += afterFirst + 1
            changed = true
            continue
          }
        } else if (rest[afterFirst] === ':') {
          const second = readSheetToken(rest.slice(afterFirst + 1))
          if (second !== null) {
            const bang = afterFirst + 1 + second.raw.length
            if (rest[bang] === '!') {
              const mappedFirst = map.get(first.name.toLowerCase())
              const mappedSecond = map.get(second.name.toLowerCase())
              if (mappedFirst !== undefined || mappedSecond !== undefined) {
                output += `${formatSheetSpan(mappedFirst ?? first.name, mappedSecond ?? second.name)}!`
                index += bang + 1
                changed = true
                continue
              }
            }
          }
        }
      }
    }
    output += char
    index++
  }
  return changed ? output : text
}

/**
 * Rewrite every worksheet reference `Old!` / `'Old Name'!` inside a formula or
 * range expression so it points at the renamed sheet. Text inside double-quoted
 * string literals is left alone, and a prefix of a longer sheet name is not
 * matched. References are case-insensitive, like Excel.
 * @param {string} text
 * @param {string} oldName
 * @param {string} newName
 * @returns {string}
 */
export function rewriteSheetReferences(text, oldName, newName) {
  return rewriteSheetMappings(text, [{ oldName, newName }])
}
