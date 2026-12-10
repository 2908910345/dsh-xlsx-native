/**
 * Small XML DOM for OOXML parts.
 *
 * Requirements that drove this implementation:
 *  - preserve unknown elements and attributes verbatim (charts, extensions,
 *    alternate content, VML fallbacks), so re-serializing a worksheet does not
 *    silently drop parts of the schema this plugin does not understand;
 *  - keep attribute order and namespace prefixes;
 *  - decode and re-encode XML entities correctly;
 *  - be able to serialize a sheet part after targeted mutations.
 *
 * The DOM is deliberately tiny: element, text, CDATA, comment and PI nodes.
 */

import { XlsxError } from './errors.js'

/**
 * @typedef {{type: 'doc', children: Node[]}} DocNode
 * @typedef {{type: 'element', name: string, attrs: {name: string, value: string}[], children: Node[], selfClosing: boolean}} ElementNode
 * @typedef {{type: 'text', value: string}} TextNode
 * @typedef {{type: 'cdata', value: string}} CdataNode
 * @typedef {{type: 'comment', value: string}} CommentNode
 * @typedef {{type: 'pi', value: string}} PiNode
 * @typedef {ElementNode|TextNode|CdataNode|CommentNode|PiNode} Node
 */

const ENTITIES = new Map([
  ['amp', '&'],
  ['lt', '<'],
  ['gt', '>'],
  ['quot', '"'],
  ['apos', "'"],
  ['nbsp', '\u00A0'],
])

/**
 * Decode the five XML entities plus numeric character references. Unknown
 * entities are left untouched (OOXML does not use them, but preserving them is
 * safer than corrupting a part).
 * @param {string} text
 */
export function decodeEntities(text) {
  if (!text.includes('&')) return text
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z][a-zA-Z0-9]*);/g, (match, body) => {
    if (body.startsWith('#x')) {
      const code = Number.parseInt(body.slice(2), 16)
      return Number.isFinite(code) ? String.fromCodePoint(code) : match
    }
    if (body.startsWith('#')) {
      const code = Number.parseInt(body.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : match
    }
    return ENTITIES.get(body) ?? match
  })
}

/** Escape character data. */
export function escapeText(text) {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

/** Escape one double-quoted attribute value. */
export function escapeAttr(text) {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/"/g, '&quot;')
    .replace(/\r/g, '&#13;')
    .replace(/\n/g, '&#10;')
    .replace(/\t/g, '&#9;')
}

/**
 * Parse an XML string into a document node.
 * @param {string|Buffer|Uint8Array} input
 * @returns {DocNode}
 */
export function parseXml(input) {
  let text = typeof input === 'string' ? input : Buffer.from(input).toString('utf8')
  if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1)
  /** @type {DocNode} */
  const doc = { type: 'doc', children: [] }
  /** @type {(DocNode|ElementNode)[]} */
  const stack = [doc]
  const length = text.length
  let cursor = 0

  const top = () => stack[stack.length - 1]
  const pushText = (value) => {
    if (value.length === 0) return
    top().children.push({ type: 'text', value: decodeEntities(value) })
  }

  while (cursor < length) {
    const lt = text.indexOf('<', cursor)
    if (lt === -1) {
      pushText(text.slice(cursor))
      break
    }
    if (lt > cursor) pushText(text.slice(cursor, lt))
    cursor = lt

    if (text.startsWith('<!--', cursor)) {
      const end = text.indexOf('-->', cursor + 4)
      if (end === -1) throw xmlError('unterminated XML comment', cursor)
      top().children.push({ type: 'comment', value: text.slice(cursor + 4, end) })
      cursor = end + 3
      continue
    }
    if (text.startsWith('<![CDATA[', cursor)) {
      const end = text.indexOf(']]>', cursor + 9)
      if (end === -1) throw xmlError('unterminated CDATA section', cursor)
      top().children.push({ type: 'cdata', value: text.slice(cursor + 9, end) })
      cursor = end + 3
      continue
    }
    if (text.startsWith('<?', cursor)) {
      const end = text.indexOf('?>', cursor + 2)
      if (end === -1) throw xmlError('unterminated processing instruction', cursor)
      top().children.push({ type: 'pi', value: text.slice(cursor, end + 2) })
      cursor = end + 2
      continue
    }
    if (text.startsWith('<!DOCTYPE', cursor)) {
      const end = skipDeclaration(text, cursor)
      top().children.push({ type: 'pi', value: text.slice(cursor, end) })
      cursor = end
      continue
    }
    if (text.startsWith('</', cursor)) {
      const end = text.indexOf('>', cursor + 2)
      if (end === -1) throw xmlError('unterminated closing tag', cursor)
      const name = text.slice(cursor + 2, end).trim()
      const current = stack.pop()
      if (current === undefined || current.type !== 'element' || current.name !== name) {
        throw xmlError(`unexpected closing tag </${name}>`, cursor)
      }
      cursor = end + 1
      continue
    }
    if (text.startsWith('<!', cursor)) {
      const end = text.indexOf('>', cursor + 2)
      if (end === -1) throw xmlError('unterminated markup declaration', cursor)
      cursor = end + 1
      continue
    }

    const parsed = parseStartTag(text, cursor)
    const parent = top()
    parent.children.push(parsed.element)
    cursor = parsed.next
    if (!parsed.element.selfClosing) stack.push(parsed.element)
  }

  if (stack.length !== 1) {
    const unclosed = stack[stack.length - 1]
    throw xmlError(`unclosed element <${unclosed.type === 'element' ? unclosed.name : '?'}>`, length)
  }
  return doc
}

/** Skip a <!DOCTYPE ...> declaration including an internal subset. */
function skipDeclaration(text, cursor) {
  let depth = 0
  let quote = ''
  for (let index = cursor + 2; index < text.length; index++) {
    const char = text[index]
    if (quote !== '') {
      if (char === quote) quote = ''
      continue
    }
    if (char === '"' || char === "'") { quote = char; continue }
    if (char === '[') { depth++; continue }
    if (char === ']') { depth = Math.max(0, depth - 1); continue }
    if (char === '>' && depth === 0) return index + 1
  }
  throw xmlError('unterminated DOCTYPE declaration', cursor)
}

/**
 * Parse a start tag and its attributes.
 * @param {string} text
 * @param {number} cursor offset of '<'
 */
function parseStartTag(text, cursor) {
  let index = cursor + 1
  const nameStart = index
  while (index < text.length && !/[\s/>]/.test(text[index])) index++
  if (index === nameStart) throw xmlError('empty element name', cursor)
  const name = text.slice(nameStart, index)
  /** @type {{name: string, value: string}[]} */
  const attrs = []
  let selfClosing = false
  for (;;) {
    while (index < text.length && /\s/.test(text[index])) index++
    if (index >= text.length) throw xmlError(`unterminated start tag <${name}>`, cursor)
    if (text[index] === '>') { index++; break }
    if (text[index] === '/' && text[index + 1] === '>') { selfClosing = true; index += 2; break }
    const attrStart = index
    while (index < text.length && !/[\s=/>]/.test(text[index])) index++
    if (index === attrStart) throw xmlError(`invalid attribute in <${name}>`, index)
    const attrName = text.slice(attrStart, index)
    while (index < text.length && /\s/.test(text[index])) index++
    if (text[index] !== '=') throw xmlError(`attribute "${attrName}" has no value`, index)
    index++
    while (index < text.length && /\s/.test(text[index])) index++
    const quote = text[index]
    if (quote !== '"' && quote !== "'") throw xmlError(`attribute "${attrName}" is not quoted`, index)
    index++
    const valueStart = index
    while (index < text.length && text[index] !== quote) index++
    if (index >= text.length) throw xmlError(`attribute "${attrName}" is unterminated`, valueStart)
    const raw = text.slice(valueStart, index)
    index++
    attrs.push({ name: attrName, value: decodeEntities(raw) })
  }
  return { element: { type: 'element', name, attrs, children: [], selfClosing }, next: index }
}

/** @param {string} message @param {number} offset */
function xmlError(message, offset) {
  return new XlsxError('XML_INVALID', `invalid XML part: ${message} (at byte ${offset})`)
}

/**
 * Serialize a document or node back to XML.
 * @param {DocNode|Node} node
 * @returns {string}
 */
export function serializeXml(node) {
  const chunks = []
  const walk = (current) => {
    switch (current.type) {
      case 'doc':
        for (const child of current.children) walk(child)
        break
      case 'element': {
        chunks.push('<', current.name)
        for (const attr of current.attrs) {
          chunks.push(' ', attr.name, '="', escapeAttr(attr.value), '"')
        }
        if (current.selfClosing && current.children.length === 0) {
          chunks.push('/>')
        } else {
          chunks.push('>')
          for (const child of current.children) walk(child)
          chunks.push('</', current.name, '>')
        }
        break
      }
      case 'text':
        chunks.push(escapeText(current.value))
        break
      case 'cdata':
        chunks.push('<![CDATA[', current.value.replaceAll(']]>', ']]]]><![CDATA[>'), ']]>')
        break
      case 'comment':
        chunks.push('<!--', current.value, '-->')
        break
      case 'pi':
        chunks.push(current.value)
        break
      default:
        break
    }
  }
  walk(node)
  return chunks.join('')
}

/* ------------------------------------------------------------------ */
/* DOM helpers                                                         */
/* ------------------------------------------------------------------ */

/** Local part of a possibly prefixed XML name. */
export function localName(name) {
  const colon = name.indexOf(':')
  return colon === -1 ? name : name.slice(colon + 1)
}

/** Create an element node. */
export function el(name, attrs = {}, children = []) {
  return {
    type: 'element',
    name,
    attrs: Object.entries(attrs).map(([attrName, value]) => ({ name: attrName, value: String(value) })),
    children,
    selfClosing: children.length === 0,
  }
}

/** Create a text node. */
export function text(value) {
  return { type: 'text', value: String(value) }
}

/** Get an attribute value (exact name), or undefined. */
export function attr(element, name) {
  if (element === undefined || element === null || element.type !== 'element') return undefined
  return element.attrs.find(entry => entry.name === name)?.value
}

/** Get an attribute by local name (any prefix). */
export function attrLoose(element, name) {
  if (element === undefined || element === null || element.type !== 'element') return undefined
  return element.attrs.find(entry => localName(entry.name) === name)?.value
}

/** Set an attribute, replacing an exact-name match or appending. */
export function setAttr(element, name, value) {
  const existing = element.attrs.find(entry => entry.name === name)
  if (existing === undefined) element.attrs.push({ name, value: String(value) })
  else existing.value = String(value)
}

/** Remove an attribute by exact name. */
export function removeAttr(element, name) {
  const index = element.attrs.findIndex(entry => entry.name === name)
  if (index !== -1) element.attrs.splice(index, 1)
}

/** First direct child element with an exact local name. */
export function child(element, name) {
  if (element === undefined || element === null) return undefined
  return element.children.find(entry => entry.type === 'element' && localName(entry.name) === name)
}

/** All direct child elements with an exact local name. */
export function children(element, name) {
  if (element === undefined || element === null) return []
  return element.children.filter(entry => entry.type === 'element' && localName(entry.name) === name)
}

/** First direct child element with any namespace prefix. */
export function deepChild(element, name) {
  if (element === undefined || element === null) return undefined
  for (const entry of element.children) {
    if (entry.type !== 'element') continue
    if (localName(entry.name) === name) return entry
    const found = deepChild(entry, name)
    if (found !== undefined) return found
  }
  return undefined
}

/** Concatenate every descendant text node, optionally skipping named subtrees. */
export function getText(element, skip = []) {
  if (element === undefined || element === null) return ''
  let output = ''
  const walk = (node) => {
    if (node.type === 'text' || node.type === 'cdata') { output += node.value; return }
    if (node.type !== 'element') return
    if (skip.includes(localName(node.name))) return
    for (const entry of node.children) walk(entry)
  }
  for (const entry of element.children) walk(entry)
  return output
}

/** Remove every child of a node. */
export function clearChildren(element) {
  element.children = []
}

/** Deep-clone a node. */
export function cloneNode(node) {
  if (node.type === 'element') {
    return {
      type: 'element',
      name: node.name,
      attrs: node.attrs.map(entry => ({ ...entry })),
      children: node.children.map(cloneNode),
      selfClosing: node.selfClosing,
    }
  }
  if (node.type === 'doc') return { type: 'doc', children: node.children.map(cloneNode) }
  return { ...node }
}

/** Insert a child at an index. */
export function insertChild(element, node, index) {
  element.children.splice(index, 0, node)
  element.selfClosing = false
}

/** Remove a child node and report whether it was present. */
export function removeChild(element, node) {
  const index = element.children.indexOf(node)
  if (index === -1) return false
  element.children.splice(index, 1)
  return true
}

/** Ensure a direct child element exists, creating it at an optional position. */
export function ensureChild(parent, name, attrs = {}, index) {
  const existing = child(parent, name)
  if (existing !== undefined) return existing
  const created = el(name, attrs)
  if (index === undefined) insertChild(parent, created, parent.children.length)
  else insertChild(parent, created, Math.min(index, parent.children.length))
  return created
}

/** Whether an element has any element children matching a local name. */
export function hasChild(element, name) {
  return child(element, name) !== undefined
}
