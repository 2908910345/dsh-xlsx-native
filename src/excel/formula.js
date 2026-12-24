/**
 * A1 formula reference translation for shared formulas.
 *
 * Excel stores one formula body per shared group and lets the dependent cells
 * reference it by index. Reading such a cell requires shifting the relative
 * row/column parts from the master cell to the dependent cell. The translator
 * deliberately handles only the common A1 form and leaves strings, sheet
 * names and function names alone.
 */

/**
 * Shift relative A1 references in a formula.
 * @param {string} formula
 * @param {{row: number, col: number}} from master cell
 * @param {{row: number, col: number}} to dependent cell
 * @returns {string}
 */
export function translateFormula(formula, from, to) {
  const rowDelta = to.row - from.row
  const colDelta = to.col - from.col
  if (rowDelta === 0 && colDelta === 0) return formula

  let output = ''
  let cursor = 0
  const length = formula.length
  while (cursor < length) {
    const char = formula[cursor]
    if (char === '"') {
      const end = findDoubleQuoteEnd(formula, cursor)
      output += formula.slice(cursor, end)
      cursor = end
      continue
    }
    if (char === "'") {
      const end = findSingleQuoteEnd(formula, cursor)
      output += formula.slice(cursor, end)
      cursor = end
      continue
    }
    // A chunk of ordinary formula text: translate A1 references in it.
    let end = cursor
    while (end < length && formula[end] !== '"' && formula[end] !== "'") end++
    output += translateChunk(formula.slice(cursor, end), rowDelta, colDelta)
    cursor = end
  }
  return output
}

function findDoubleQuoteEnd(text, start) {
  let cursor = start + 1
  while (cursor < text.length) {
    if (text[cursor] === '"') {
      if (text[cursor + 1] === '"') { cursor += 2; continue }
      return cursor + 1
    }
    cursor++
  }
  return text.length
}

function findSingleQuoteEnd(text, start) {
  let cursor = start + 1
  while (cursor < text.length) {
    if (text[cursor] === "'") {
      if (text[cursor + 1] === "'") { cursor += 2; continue }
      return cursor + 1
    }
    cursor++
  }
  return text.length
}

function translateChunk(chunk, rowDelta, colDelta) {
  if (chunk.length === 0) return chunk
  const translatePlain = text => text.replace(
    /(?<![A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.(])/gu,
    (whole, colAbsolute, column, rowAbsolute, rowText) => {
      let row = Number(rowText)
      let columnIndex = columnToIndex(column)
      if (rowAbsolute === '') row += rowDelta
      if (colAbsolute === '') columnIndex += colDelta
      if (row < 1 || row > 1_048_576 || columnIndex < 1 || columnIndex > 16_384) return '#REF!'
      return `${colAbsolute}${columnLabel(columnIndex)}${rowAbsolute}${row}`
    },
  )
  // Structured references may contain column names that look like cell
  // addresses (for example [Q1]). They are not A1 references and must stay
  // byte-for-byte intact while the surrounding formula is translated.
  let output = ''
  let cursor = 0
  let plainStart = 0
  while (cursor < chunk.length) {
    if (chunk[cursor] !== '[') { cursor++; continue }
    output += translatePlain(chunk.slice(plainStart, cursor))
    let depth = 0
    let end = cursor
    while (end < chunk.length) {
      if (chunk[end] === '[') depth++
      else if (chunk[end] === ']') {
        depth--
        if (depth === 0) { end++; break }
      }
      end++
    }
    output += chunk.slice(cursor, end)
    cursor = end
    plainStart = end
  }
  output += translatePlain(chunk.slice(plainStart))
  return output
}

function columnToIndex(label) {
  let value = 0
  for (const character of label) value = value * 26 + character.charCodeAt(0) - 64
  return value
}

function columnLabel(index) {
  let value = index
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return label
}
