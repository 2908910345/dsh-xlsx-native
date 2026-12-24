/**
 * styles.xml model: read compact style descriptors, create or reuse fonts,
 * fills, borders, number formats and cell format records.
 *
 * Styles in a workbook are shared. Editing one cell therefore must never
 * mutate an existing `<font>`/`<fill>`/`<xf>` in place; this module always
 * clones the base record, applies the requested changes and then deduplicates
 * against the existing library.
 */

import { attr, child, children, cloneNode, el, localName, parseXml, removeAttr, removeChild, serializeXml, setAttr } from './xml.js'
import { fail } from './errors.js'
import { presetStyle } from './design.js'

/** Built-in number formats defined by ECMA-376. */
export const BUILTIN_NUMBER_FORMATS = new Map([
  [0, 'General'], [1, '0'], [2, '0.00'], [3, '#,##0'], [4, '#,##0.00'],
  [9, '0%'], [10, '0.00%'], [11, '0.00E+00'], [12, '# ?/?'], [13, '# ??/??'],
  [14, 'mm-dd-yy'], [15, 'd-mmm-yy'], [16, 'd-mmm'], [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'], [19, 'h:mm:ss AM/PM'], [20, 'h:mm'], [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'], [37, '#,##0 ;(#,##0)'], [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00;(#,##0.00)'], [40, '#,##0.00;[Red](#,##0.00)'], [45, 'mm:ss'],
  [46, '[h]:mm:ss'], [47, 'mmss.0'], [48, '##0.0E+0'], [49, '@'],
])

const BUILTIN_BY_CODE = new Map()
for (const [id, code] of BUILTIN_NUMBER_FORMATS) {
  if (!BUILTIN_BY_CODE.has(code)) BUILTIN_BY_CODE.set(code, id)
}

const NAMED_COLORS = new Map(Object.entries({
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF',
  yellow: 'FFFF00', orange: 'FFA500', purple: '800080', gray: '808080', grey: '808080',
  silver: 'C0C0C0', maroon: '800000', navy: '000080', teal: '008080', olive: '808000',
  lime: '00FF00', aqua: '00FFFF', fuchsia: 'FF00FF', cyan: '00FFFF', magenta: 'FF00FF',
}))

const FONT_ORDER = ['name', 'charset', 'family', 'b', 'i', 'strike', 'outline', 'shadow', 'condense', 'extend', 'color', 'sz', 'u', 'vertAlign', 'scheme']
const BORDER_SIDES = ['left', 'right', 'top', 'bottom', 'diagonal']
const HORIZONTAL_ALIGNMENTS = new Set(['general', 'left', 'right', 'center', 'fill', 'justify', 'centerContinuous', 'distributed'])
const VERTICAL_ALIGNMENTS = new Set(['top', 'center', 'middle', 'bottom', 'justify', 'distributed'])
const BORDER_LINE_STYLES = new Set(['thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'])
const STYLESHEET_ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']

/** OOXML xsd:boolean lexical values used by attributes such as wrapText. */
function xmlBoolean(value, fallback = false) {
  if (value === undefined) return fallback
  return value === '1' || value === 'true'
}

/**
 * Normalize a color string to the OOXML `rgb` value.
 * Accepts `#RGB`, `#RRGGBB`, `RRGGBB`, `AARRGGBB`, named colors, `theme:N`
 * and `indexed:N`.
 * @param {string} value
 */
export function normalizeColor(value) {
  const text = String(value).trim()
  if (/^theme:\d+$/u.test(text) || /^indexed:\d+$/u.test(text)) return text
  const named = NAMED_COLORS.get(text.toLowerCase())
  if (named !== undefined) return `FF${named}`
  let hex = text.startsWith('#') ? text.slice(1) : text
  if (/^[0-9a-fA-F]{3}$/u.test(hex)) hex = hex.split('').map(char => char + char).join('')
  if (/^[0-9a-fA-F]{6}$/u.test(hex)) return `FF${hex.toUpperCase()}`
  if (/^[0-9a-fA-F]{8}$/u.test(hex)) return hex.toUpperCase()
  fail('INVALID_STYLE', `invalid color "${value}"; use #RRGGBB, #AARRGGBB, theme:N, indexed:N or a CSS color name`)
}

/** Convert a compact color string into element attributes. */
export function colorAttributes(value) {
  const element = colorElement(value)
  return Object.fromEntries(element.attrs.map(entry => [entry.name, entry.value]))
}

/** Read an OOXML color element into a compact model string. */
function readColor(element) {
  if (element === undefined) return undefined
  const rgb = attr(element, 'rgb')
  if (rgb !== undefined && /^[0-9a-fA-F]{6,8}$/u.test(rgb)) return `#${rgb.slice(-6).toUpperCase()}`
  const theme = attr(element, 'theme')
  if (theme !== undefined) {
    const tint = attr(element, 'tint')
    return tint === undefined ? `theme:${theme}` : `theme:${theme}?tint=${tint}`
  }
  const indexed = attr(element, 'indexed')
  if (indexed !== undefined) return `indexed:${indexed}`
  if (xmlBoolean(attr(element, 'auto'))) return 'auto'
  return undefined
}

/** Create a paint element (`fgColor`, `bgColor`, `color`, ...) from a color. */
function paintElement(name, value) {
  const color = colorElement(value)
  return { type: 'element', name, attrs: color.attrs.map(entry => ({ ...entry })), children: [], selfClosing: true }
}

/** Convert a compact color model string back into a `<color>` element. */
function colorElement(value) {
  const text = String(value)
  if (text.startsWith('theme:')) {
    const [theme, tint] = text.slice(6).split('?tint=')
    return el('color', { theme, ...(tint === undefined ? {} : { tint }) })
  }
  if (text.startsWith('indexed:')) return el('color', { indexed: text.slice(8) })
  if (text === 'auto') return el('color', { auto: '1' })
  return el('color', { rgb: normalizeColor(text) })
}

/** Whether a font flag element is present and not explicitly false. */
function flagOn(element) {
  if (element === undefined) return false
  const value = attr(element, 'val')
  return value === undefined || !(value === '0' || value === 'false')
}

function fontValues(font) {
  const get = name => child(font, name)
  const size = Number(attr(get('sz'), 'val') ?? 11)
  const underlineElement = get('u')
  const underlineValue = underlineElement === undefined ? undefined
    : attr(underlineElement, 'val') === undefined ? 'single' : attr(underlineElement, 'val')
  return {
    bold: flagOn(get('b')),
    italic: flagOn(get('i')),
    strike: flagOn(get('strike')),
    underline: underlineValue,
    size: Number.isFinite(size) ? size : 11,
    name: attr(get('name'), 'val'),
    color: readColor(get('color')),
  }
}

function diffFont(styles, fontId) {
  if (fontId === 0) return undefined
  const current = fontValues(styles.fonts[fontId] ?? styles.fonts[0])
  const base = fontValues(styles.fonts[0])
  const output = {}
  for (const key of ['bold', 'italic', 'strike', 'underline', 'size', 'name', 'color']) {
    if (current[key] !== base[key] && current[key] !== undefined) output[key] = current[key]
  }
  return Object.keys(output).length === 0 ? undefined : output
}

function fillValue(fill) {
  const pattern = child(fill, 'patternFill')
  const gradient = child(fill, 'gradientFill')
  if (gradient !== undefined) return 'gradient'
  if (pattern === undefined) return undefined
  const type = attr(pattern, 'patternType')
  if (type === undefined || type === 'none' || type === 'gray125') return undefined
  if (type === 'solid') {
    const color = readColor(child(pattern, 'fgColor')) ?? readColor(child(pattern, 'bgColor'))
    return color
  }
  const foreground = readColor(child(pattern, 'fgColor'))
  return foreground === undefined ? `pattern:${type}` : `pattern:${type}:${foreground}`
}

/** Absolute fill descriptor: what the fill is, not what it changes. */
function fillFull(fill) {
  if (fill === undefined) return { type: 'none' }
  if (child(fill, 'gradientFill') !== undefined) return { type: 'gradient' }
  const pattern = child(fill, 'patternFill')
  if (pattern === undefined) return { type: 'none' }
  const patternType = attr(pattern, 'patternType') ?? 'none'
  const foreground = readColor(child(pattern, 'fgColor'))
  const background = readColor(child(pattern, 'bgColor'))
  return {
    type: patternType === 'none' ? 'none' : patternType,
    ...(foreground === undefined ? {} : { fgColor: foreground }),
    ...(background === undefined ? {} : { bgColor: background }),
  }
}

/** Absolute border descriptor: one entry per styled side. */
function borderFull(border) {
  const output = {}
  if (border === undefined) return output
  for (const side of BORDER_SIDES) {
    const element = child(border, side)
    const style = attr(element, 'style')
    if (style === undefined || style === 'none') continue
    const color = readColor(child(element, 'color'))
    output[side] = color === undefined ? style : `${style} ${color}`
  }
  return output
}

function borderValue(border) {
  if (border === undefined) return undefined
  const sides = {}
  for (const side of BORDER_SIDES) {
    const element = child(border, side)
    const style = attr(element, 'style')
    if (style === undefined || style === 'none') continue
    const color = readColor(child(element, 'color'))
    sides[side] = color === undefined ? style : `${style} ${color}`
  }
  const values = Object.values(sides)
  if (values.length === 0) return undefined
  if (values.length === 4 && new Set(values).size === 1) return values[0]
  return sides
}

function alignmentValue(xf) {
  const alignment = child(xf, 'alignment')
  if (alignment === undefined) return {}
  const output = {}
  const horizontal = attr(alignment, 'horizontal')
  if (horizontal !== undefined && horizontal !== 'general') output.align = horizontal
  const vertical = attr(alignment, 'vertical')
  if (vertical !== undefined && vertical !== 'bottom') output.valign = vertical
  if (xmlBoolean(attr(alignment, 'wrapText'))) output.wrap = true
  const indent = attr(alignment, 'indent')
  if (indent !== undefined && Number(indent) > 0) output.indent = Number(indent)
  const rotation = attr(alignment, 'textRotation')
  if (rotation !== undefined && Number(rotation) !== 0) output.rotation = Number(rotation)
  if (xmlBoolean(attr(alignment, 'shrinkToFit'))) output.shrink = true
  return output
}

function protectionValue(xf) {
  const protection = child(xf, 'protection')
  if (protection === undefined) return {}
  const output = {}
  if (!xmlBoolean(attr(protection, 'locked'), true)) output.locked = false
  if (xmlBoolean(attr(protection, 'hidden'))) output.hidden = true
  return output
}

/** Whether a format code displays a date or time. */
export function isDateFormatCode(code) {
  if (typeof code !== 'string' || code.length === 0) return false
  let text = code
    .replace(/"[^"]*"/gu, '')
    .replace(/\\./gu, '')
    .replace(/AM\/PM|A\/P/giu, '')
  text = text.replace(/\[[^\]]*\]/gu, section => (/^\[(?:h+|m+|s+)\]$/iu.test(section) ? '0' : ''))
  return /[ymdhs]/iu.test(text)
}

/** Whether a format code displays only a time. */
export function isTimeOnlyFormatCode(code) {
  if (typeof code !== 'string') return false
  const text = code.replace(/"[^"]*"/gu, '').replace(/\\./gu, '')
  return /^[hms:.\s[\]]+$/iu.test(text) && /[hms]/iu.test(text)
}

export class Styles {
  /** @param {import('./workbook.js').Workbook} workbook */
  constructor(workbook) {
    this.workbook = workbook
    this.partName = workbook.getStylesPartName()
    this.dirty = false
    this.created = { fonts: 0, fills: 0, borders: 0, numFmts: 0, xfs: 0, dxfs: 0 }
    this.cache = new Map()
    if (!workbook.hasPart(this.partName)) {
      this.createEmpty()
    }
    this.doc = workbook.parsePart(this.partName)
    this.root = firstChildElement(this.doc, 'styleSheet')
    if (this.root === undefined) fail('INVALID_STYLES', `invalid xlsx package: ${this.partName} has no styleSheet root element`)

    this.numFmtsElement = ensureSection(this.root, 'numFmts')
    this.fontsElement = ensureSection(this.root, 'fonts')
    this.fillsElement = ensureSection(this.root, 'fills')
    this.bordersElement = ensureSection(this.root, 'borders')
    this.cellStyleXfsElement = ensureSection(this.root, 'cellStyleXfs')
    this.cellXfsElement = ensureSection(this.root, 'cellXfs')
    this.cellStylesElement = ensureSection(this.root, 'cellStyles')
    this.dxfsElement = ensureSection(this.root, 'dxfs')

    this.numFmts = new Map()
    for (const element of children(this.numFmtsElement, 'numFmt')) {
      this.numFmts.set(Number(attr(element, 'numFmtId')), { code: attr(element, 'formatCode') ?? '', element })
    }
    this.fonts = children(this.fontsElement, 'font')
    this.fills = children(this.fillsElement, 'fill')
    this.borders = children(this.bordersElement, 'border')
    this.cellStyleXfs = children(this.cellStyleXfsElement, 'xf')
    this.cellXfs = children(this.cellXfsElement, 'xf')
    this.cellStyles = children(this.cellStylesElement, 'cellStyle')
    this.dxfs = children(this.dxfsElement, 'dxf')
    if (this.fonts.length === 0) {
      this.fontsElement.children.push(el('font', {}, [el('sz', { val: '11' }), el('color', { theme: '1' }), el('name', { val: 'Calibri' }), el('family', { val: '2' })]))
      this.fonts = children(this.fontsElement, 'font')
      this.dirty = true
    }
    if (this.fills.length === 0) {
      this.fillsElement.children.push(el('fill', {}, [el('patternFill')]))
      this.fills = children(this.fillsElement, 'fill')
      this.dirty = true
    }
    if (this.borders.length === 0) {
      this.bordersElement.children.push(el('border', {}, [el('left'), el('right'), el('top'), el('bottom'), el('diagonal')]))
      this.borders = children(this.bordersElement, 'border')
      this.dirty = true
    }
    if (this.cellXfs.length === 0) {
      this.cellXfsElement.children.push(el('xf', { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0', xfId: '0' }))
      this.cellXfs = children(this.cellXfsElement, 'xf')
      this.dirty = true
    }
  }

  createEmpty() {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="0"/><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="2"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`
    this.workbook.addRawPart(this.partName, Buffer.from(xml, 'utf8'))
    this.workbook.setContentType(this.partName, 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')
    const relationId = this.workbook.nextRelationshipId(this.workbook.workbookPath)
    this.workbook.addRelationship(
      this.workbook.workbookPath, relationId,
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
      'styles.xml',
    )
    this.dirty = true
  }

  get cellXfCount() {
    return this.cellXfs.length
  }

  /** Effective number format code for an xf index. */
  numberFormatCode(xfIndex) {
    const xf = this.cellXfs[xfIndex] ?? this.cellXfs[0]
    const id = Number(attr(xf, 'numFmtId') ?? 0)
    if (this.numFmts.has(id)) return this.numFmts.get(id).code
    return BUILTIN_NUMBER_FORMATS.get(id) ?? 'General'
  }

  isDateStyle(xfIndex) {
    const code = this.numberFormatCode(xfIndex)
    return isDateFormatCode(code)
  }

  isTimeOnlyStyle(xfIndex) {
    return isTimeOnlyFormatCode(this.numberFormatCode(xfIndex))
  }

  /**
   * Describe one xf index as a compact style object.
   * @param {number} xfIndex
   * @param {'compact'|'full'} [detail]
   * @returns {object|undefined}
   */
  describe(xfIndex, detail = 'compact') {
    if (detail === 'full') return this.describeFull(xfIndex)
    const xf = this.cellXfs[xfIndex]
    if (xf === undefined) return undefined
    const output = {}
    const numFmtId = Number(attr(xf, 'numFmtId') ?? 0)
    if (numFmtId !== 0) {
      const code = this.numFmts.get(numFmtId)?.code ?? BUILTIN_NUMBER_FORMATS.get(numFmtId)
      if (code !== undefined && code !== 'General') output.numFmt = code
    }
    const font = diffFont(this, Number(attr(xf, 'fontId') ?? 0))
    if (font !== undefined) output.font = font
    const fill = fillValue(this.fills[Number(attr(xf, 'fillId') ?? 0)])
    if (fill !== undefined) output.fill = fill
    const border = borderValue(this.borders[Number(attr(xf, 'borderId') ?? 0)])
    if (border !== undefined) output.border = border
    Object.assign(output, alignmentValue(xf))
    Object.assign(output, protectionValue(xf))
    return Object.keys(output).length === 0 ? undefined : output
  }

  /**
   * Absolute description of one xf: every field is reported, including the
   * defaults a compact description omits. Used by `styleDetail: "full"`.
   * @param {number} xfIndex
   * @returns {object|undefined}
   */
  describeFull(xfIndex) {
    const xf = this.cellXfs[xfIndex]
    if (xf === undefined) return undefined
    const numFmtId = Number(attr(xf, 'numFmtId') ?? 0)
    const code = this.numFmts.get(numFmtId)?.code ?? BUILTIN_NUMBER_FORMATS.get(numFmtId) ?? 'General'
    const font = this.fonts[Number(attr(xf, 'fontId') ?? 0)] ?? this.fonts[0]
    const values = fontValues(font)
    const scheme = attr(child(font, 'scheme'), 'val')
    const vertAlign = attr(child(font, 'vertAlign'), 'val')
    const alignment = child(xf, 'alignment')
    const protection = child(xf, 'protection')
    return {
      numFmt: code,
      font: {
        name: values.name ?? 'Calibri',
        size: values.size,
        bold: values.bold,
        italic: values.italic,
        underline: values.underline ?? false,
        strike: values.strike,
        ...(values.color === undefined ? {} : { color: values.color }),
        ...(scheme === undefined ? {} : { scheme }),
        ...(vertAlign === undefined ? {} : { vertAlign }),
      },
      fill: fillFull(this.fills[Number(attr(xf, 'fillId') ?? 0)]),
      border: borderFull(this.borders[Number(attr(xf, 'borderId') ?? 0)]),
      align: attr(alignment, 'horizontal') ?? 'general',
      valign: attr(alignment, 'vertical') ?? 'bottom',
      wrap: xmlBoolean(attr(alignment, 'wrapText')),
      indent: Number(attr(alignment, 'indent') ?? 0),
      rotation: Number(attr(alignment, 'textRotation') ?? 0),
      shrink: xmlBoolean(attr(alignment, 'shrinkToFit')),
      locked: protection === undefined ? true : xmlBoolean(attr(protection, 'locked'), true),
      hidden: protection !== undefined && xmlBoolean(attr(protection, 'hidden')),
    }
  }

  /**
   * Resolve a style object against a base xf, creating new style records as
   * needed. Returns the usable cellXfs index.
   * @param {object} input
   * @param {number} [baseXfIndex]
   * @param {'merge'|'replace'} [mode]
   * @returns {{index: number, created: boolean, parts: object}}
   */
  resolve(input, baseXfIndex = 0, mode = 'merge') {
    // Normalize (and expand a `preset`, if present) before building the cache
    // key so equivalent spellings share one entry and overrides win.
    const style = normalizeStyleInput(input)
    const cacheKey = `${mode}:${baseXfIndex}:${JSON.stringify(style)}`
    const cached = this.cache.get(cacheKey)
    if (cached !== undefined) return { index: cached.index, created: false, parts: cached.parts }
    const baseXf = mode === 'replace' ? this.cellXfs[0] : (this.cellXfs[baseXfIndex] ?? this.cellXfs[0])
    const parts = { font: false, fill: false, border: false, numFmt: false, xf: false }

    let fontId = Number(attr(baseXf, 'fontId') ?? 0)
    if (hasAny(style, ['bold', 'italic', 'underline', 'strike', 'size', 'font', 'color'])) {
      const font = this.buildFont(fontId, style)
      fontId = this.internFont(font)
    }
    let fillId = Number(attr(baseXf, 'fillId') ?? 0)
    if (hasAny(style, ['bgColor', 'fill'])) {
      if (style.fill === false || style.fill === 'none') fillId = 0
      else {
        const color = style.bgColor ?? (typeof style.fill === 'string' && !['solid', 'none'].includes(style.fill) ? style.fill : undefined)
        fillId = this.internFill(color ?? '#FFFFFF')
      }
    }
    let borderId = Number(attr(baseXf, 'borderId') ?? 0)
    if (hasAny(style, ['border', 'borderColor'])) {
      if (style.border === false || style.border === 'none' || style.border === 0) borderId = 0
      else borderId = this.internBorder(borderId, style)
    }
    let numFmtId = Number(attr(baseXf, 'numFmtId') ?? 0)
    if (hasAny(style, ['numFmt'])) {
      numFmtId = this.internNumberFormat(style.numFmt)
    }

    let alignment = mode === 'replace' ? undefined : child(baseXf, 'alignment')
    alignment = this.buildAlignment(alignment, style, mode === 'replace')
    let protection = mode === 'replace' ? undefined : child(baseXf, 'protection')
    protection = this.buildProtection(protection, style, mode === 'replace')

    const xf = el('xf', {
      numFmtId: String(numFmtId), fontId: String(fontId), fillId: String(fillId), borderId: String(borderId), xfId: '0',
      ...(numFmtId !== 0 ? { applyNumberFormat: '1' } : {}),
      ...(fontId !== 0 ? { applyFont: '1' } : {}),
      ...(fillId !== 0 ? { applyFill: '1' } : {}),
      ...(borderId !== 0 ? { applyBorder: '1' } : {}),
      ...(alignment !== undefined ? { applyAlignment: '1' } : {}),
      ...(protection !== undefined ? { applyProtection: '1' } : {}),
    }, [...(alignment === undefined ? [] : [alignment]), ...(protection === undefined ? [] : [protection])])
    // Preserve non-style attributes from the base xf where they are meaningful.
    for (const name of ['quotePrefix', 'pivotButton', 'shrinkToFit']) {
      const value = attr(baseXf, name)
      if (value !== undefined && attr(xf, name) === undefined) setAttr(xf, name, value)
    }

    const existing = this.findXf(xf)
    if (existing !== -1) {
      const result = { index: existing, created: false, parts }
      this.cache.set(cacheKey, result)
      return result
    }
    this.cellXfsElement.children.push(xf)
    this.cellXfs.push(xf)
    this.created.xfs++
    this.updateCounts()
    this.dirty = true
    parts.xf = true
    const index = this.cellXfs.length - 1
    const result = { index, created: true, parts }
    this.cache.set(cacheKey, result)
    return result
  }

  /**
   * Resolve a style object to a differential format (dxf) used by conditional
   * formatting. Only font emphasis/color and solid fill are represented, which
   * covers the common "green when pass, red when fail" rules.
   */
  resolveDxf(input) {
    const style = normalizeStyleInput(input)
    const cacheKey = `dxf:${JSON.stringify(style)}`
    const cached = this.cache.get(cacheKey)
    if (cached !== undefined) return cached.index
    const font = el('font')
    if (style.bold === true) font.children.push(el('b'))
    if (style.italic === true) font.children.push(el('i'))
    if (style.strike === true) font.children.push(el('strike'))
    if (style.underline !== undefined && style.underline !== false) {
      font.children.push(el('u', style.underline === true ? {} : { val: style.underline }))
    }
    if (style.color !== undefined) font.children.push(colorElement(style.color))
    const fillColor = style.bgColor ?? (typeof style.fill === 'string' && !['none', 'solid'].includes(style.fill) ? style.fill : undefined)
    const children = []
    if (font.children.length > 0) {
      font.selfClosing = false
      children.push(font)
    }
    if (fillColor !== undefined) {
      children.push(el('fill', {}, [el('patternFill', { patternType: 'solid' }, [
        paintElement('fgColor', fillColor),
        paintElement('bgColor', fillColor),
      ])]))
    }
    if (children.length === 0) {
      fail('INVALID_STYLE', 'conditional format style needs at least a font effect/color or bgColor/fill')
    }
    const dxf = el('dxf', {}, children)
    const serialized = serializeXml(dxf)
    const existing = this.dxfs.findIndex(item => serializeXml(item) === serialized)
    if (existing !== -1) {
      this.cache.set(cacheKey, { index: existing })
      return existing
    }
    this.dxfsElement.children.push(dxf)
    this.dxfs.push(dxf)
    this.created.dxfs++
    this.updateCounts()
    this.dirty = true
    const index = this.dxfs.length - 1
    this.cache.set(cacheKey, { index })
    return index
  }

  buildFont(baseFontId, style) {
    const base = this.fonts[baseFontId] ?? this.fonts[0]
    const font = cloneNode(base)
    if (style.bold !== undefined) setFlag(font, 'b', style.bold)
    if (style.italic !== undefined) setFlag(font, 'i', style.italic)
    if (style.strike !== undefined) setFlag(font, 'strike', style.strike)
    if (style.underline !== undefined) {
      if (style.underline === false || style.underline === null) removeChild(font, child(font, 'u'))
      else {
        let underline = child(font, 'u')
        if (underline === undefined) underline = insertFontChild(font, 'u')
        setAttr(underline, 'val', style.underline === true ? 'single' : style.underline)
      }
    }
    if (style.size !== undefined) {
      let size = child(font, 'sz')
      if (size === undefined) size = insertFontChild(font, 'sz')
      setAttr(size, 'val', String(style.size))
    }
    if (style.font !== undefined) {
      let name = child(font, 'name')
      if (name === undefined) name = insertFontChild(font, 'name')
      setAttr(name, 'val', String(style.font))
    }
    if (style.color !== undefined) {
      let color = child(font, 'color')
      if (color === undefined) color = insertFontChild(font, 'color')
      for (const name of ['rgb', 'theme', 'indexed', 'auto', 'tint']) removeAttr(color, name)
      const replacement = colorElement(style.color)
      color.attrs = replacement.attrs
    }
    return font
  }

  internFont(font) {
    const serialized = serializeXml(font)
    const index = this.fonts.findIndex(item => serializeXml(item) === serialized)
    if (index !== -1) return index
    this.fontsElement.children.push(font)
    this.fonts.push(font)
    this.created.fonts++
    this.dirty = true
    this.updateCounts()
    return this.fonts.length - 1
  }

  internFill(color) {
    const fill = el('fill', {}, [el('patternFill', { patternType: 'solid' }, [
      paintElement('fgColor', color),
      el('bgColor', { indexed: '64' }),
    ])])
    const serialized = serializeXml(fill)
    const index = this.fills.findIndex(item => serializeXml(item) === serialized)
    if (index !== -1) return index
    this.fillsElement.children.push(fill)
    this.fills.push(fill)
    this.created.fills++
    this.dirty = true
    this.updateCounts()
    return this.fills.length - 1
  }

  internBorder(baseBorderId, style) {
    const base = this.borders[baseBorderId] ?? this.borders[0]
    const border = cloneNode(base)
    const borderSpec = style.border
    const color = style.borderColor
    const sides = typeof borderSpec === 'string'
      ? Object.fromEntries(BORDER_SIDES.slice(0, 4).map(side => [side, borderSpec]))
      : (borderSpec !== null && typeof borderSpec === 'object' ? borderSpec : {})
    for (const side of BORDER_SIDES) {
      const spec = sides[side]
      if (spec === undefined) continue
      let element = child(border, side)
      if (element === undefined) {
        element = el(side)
        border.children.push(element)
      }
      if (spec === false || spec === 'none' || spec === 0) {
        removeAttr(element, 'style')
        const existingColor = child(element, 'color')
        if (existingColor !== undefined) removeChild(element, existingColor)
        continue
      }
      const [lineStyle, inlineColor] = String(spec).trim().split(/\s+/u)
      setAttr(element, 'style', lineStyle)
      const effectiveColor = inlineColor ?? color
      if (effectiveColor !== undefined) {
        let colorElementNode = child(element, 'color')
        if (colorElementNode === undefined) colorElementNode = el('color')
        for (const name of ['rgb', 'theme', 'indexed', 'auto', 'tint']) removeAttr(colorElementNode, name)
        const replacement = colorElement(effectiveColor)
        colorElementNode.attrs = replacement.attrs
        if (child(element, 'color') === undefined) element.children.push(colorElementNode)
      }
    }
    const serialized = serializeXml(border)
    const index = this.borders.findIndex(item => serializeXml(item) === serialized)
    if (index !== -1) return index
    this.bordersElement.children.push(border)
    this.borders.push(border)
    this.created.borders++
    this.dirty = true
    this.updateCounts()
    return this.borders.length - 1
  }

  internNumberFormat(value) {
    if (typeof value === 'number') {
      if (!BUILTIN_NUMBER_FORMATS.has(value) && !this.numFmts.has(value)) {
        fail('INVALID_STYLE', `unknown numeric numFmt id ${value}; pass a format code string such as "0.00%" or a known built-in id`)
      }
      return value
    }
    const code = String(value)
    if (code.trim() === '') fail('INVALID_STYLE', 'numFmt must not be an empty format code')
    if (BUILTIN_BY_CODE.has(code)) return BUILTIN_BY_CODE.get(code)
    for (const [id, record] of this.numFmts) {
      if (record.code === code) return id
    }
    let nextId = 164
    for (const id of this.numFmts.keys()) nextId = Math.max(nextId, id + 1)
    const element = el('numFmt', { numFmtId: String(nextId), formatCode: code })
    this.numFmtsElement.children.push(element)
    this.numFmts.set(nextId, { code, element })
    this.created.numFmts++
    this.dirty = true
    this.updateCounts()
    return nextId
  }

  buildAlignment(base, style, replace) {
    const requested = hasAny(style, ['align', 'valign', 'wrap', 'indent', 'rotation', 'shrink'])
    if (!requested) return replace || base === undefined ? undefined : cloneNode(base)
    const alignment = base === undefined ? el('alignment') : cloneNode(base)
    if (style.align !== undefined) {
      if (style.align === false || style.align === 'default' || style.align === 'general') removeAttr(alignment, 'horizontal')
      else setAttr(alignment, 'horizontal', style.align)
    }
    if (style.valign !== undefined) {
      if (style.valign === false || style.valign === 'default') removeAttr(alignment, 'vertical')
      else setAttr(alignment, 'vertical', style.valign === 'middle' ? 'center' : style.valign)
    }
    if (style.wrap !== undefined) {
      if (style.wrap) setAttr(alignment, 'wrapText', '1')
      else removeAttr(alignment, 'wrapText')
    }
    if (style.indent !== undefined) {
      if (Number(style.indent) === 0) removeAttr(alignment, 'indent')
      else setAttr(alignment, 'indent', String(style.indent))
    }
    if (style.rotation !== undefined) {
      if (Number(style.rotation) === 0) removeAttr(alignment, 'textRotation')
      else setAttr(alignment, 'textRotation', String(style.rotation))
    }
    if (style.shrink !== undefined) {
      if (style.shrink) setAttr(alignment, 'shrinkToFit', '1')
      else removeAttr(alignment, 'shrinkToFit')
    }
    if (alignment.attrs.length === 0 && alignment.children.length === 0) return undefined
    return alignment
  }

  buildProtection(base, style, replace) {
    const requested = hasAny(style, ['locked', 'hidden'])
    if (!requested) return replace || base === undefined ? undefined : cloneNode(base)
    const protection = base === undefined ? el('protection') : cloneNode(base)
    if (style.locked !== undefined) {
      if (style.locked) removeAttr(protection, 'locked')
      else setAttr(protection, 'locked', '0')
    }
    if (style.hidden !== undefined) {
      if (style.hidden) setAttr(protection, 'hidden', '1')
      else removeAttr(protection, 'hidden')
    }
    if (alignmentEmpty(protection)) return undefined
    return protection
  }

  findXf(xf) {
    const signature = xfSignature(xf)
    for (let index = 0; index < this.cellXfs.length; index++) {
      if (xfSignature(this.cellXfs[index]) === signature) return index
    }
    return -1
  }

  updateCounts() {
    setCount(this.numFmtsElement, this.numFmts.size)
    setCount(this.fontsElement, this.fonts.length)
    setCount(this.fillsElement, this.fills.length)
    setCount(this.bordersElement, this.borders.length)
    setCount(this.cellXfsElement, this.cellXfs.length)
    setCount(this.dxfsElement, this.dxfs.length)
  }

  save() {
    if (!this.dirty) return
    this.updateCounts()
    this.workbook.markXmlDirty(this.partName, this.doc)
  }
}

/* ------------------------------------------------------------------ */
/* helpers                                                             */
/* ------------------------------------------------------------------ */

function firstChildElement(doc, name) {
  return doc.children.find(node => node.type === 'element' && localName(node.name) === name)
}

function ensureSection(root, name) {
  let section = child(root, name)
  if (section !== undefined) return section
  section = el(name)
  const rank = STYLESHEET_ORDER.indexOf(name)
  let insertAt = root.children.length
  for (let index = 0; index < root.children.length; index++) {
    const node = root.children[index]
    if (node.type !== 'element') continue
    const nodeRank = STYLESHEET_ORDER.indexOf(localName(node.name))
    if (nodeRank > rank) { insertAt = index; break }
  }
  root.children.splice(insertAt, 0, section)
  root.selfClosing = false
  return section
}

function setCount(section, count) {
  if (section === undefined) return
  setAttr(section, 'count', String(count))
}

function insertFontChild(font, name) {
  const element = el(name)
  const rank = FONT_ORDER.indexOf(name)
  let insertAt = font.children.length
  for (let index = 0; index < font.children.length; index++) {
    const node = font.children[index]
    if (node.type !== 'element') continue
    const nodeRank = FONT_ORDER.indexOf(localName(node.name))
    if (nodeRank > rank) { insertAt = index; break }
  }
  font.children.splice(insertAt, 0, element)
  font.selfClosing = false
  return element
}

function setFlag(font, name, enabled) {
  const existing = child(font, name)
  if (enabled) {
    if (existing === undefined) insertFontChild(font, name)
    else removeAttr(existing, 'val')
  } else if (existing !== undefined) {
    removeChild(font, existing)
  }
}

function hasAny(object, keys) {
  return keys.some(key => Object.hasOwn(object, key) && object[key] !== undefined)
}

function alignmentEmpty(element) {
  return element.attrs.length === 0 && element.children.length === 0
}

function xfSignature(xf) {
  const alignment = child(xf, 'alignment')
  const protection = child(xf, 'protection')
  return [
    attr(xf, 'numFmtId') ?? '0',
    attr(xf, 'fontId') ?? '0',
    attr(xf, 'fillId') ?? '0',
    attr(xf, 'borderId') ?? '0',
    attr(xf, 'applyNumberFormat') ?? '',
    attr(xf, 'applyFont') ?? '',
    attr(xf, 'applyFill') ?? '',
    attr(xf, 'applyBorder') ?? '',
    attr(xf, 'applyAlignment') ?? '',
    attr(xf, 'applyProtection') ?? '',
    alignment === undefined ? '' : serializeXml(alignment),
    protection === undefined ? '' : serializeXml(protection),
  ].join('|')
}

const STYLE_INPUT_KEYS = new Set([
  'bold', 'b', 'italic', 'i', 'underline', 'u', 'strike',
  'size', 'fontSize', 'font', 'fontName', 'color', 'fontColor',
  'bgColor', 'fillColor', 'background', 'fill', 'border', 'borderColor',
  'align', 'horizontal', 'valign', 'vertical', 'wrap', 'wrapText',
  'indent', 'rotation', 'textRotation', 'shrink', 'shrinkToFit',
  'numFmt', 'numberFormat', 'format', 'locked', 'hidden',
])
const FONT_OBJECT_KEYS = new Set([...STYLE_INPUT_KEYS].filter(key => key !== 'font').concat('name'))

function validateAlignmentValue(key, value, allowed) {
  if (value === undefined || value === false || value === 'default' || value === 'general') return
  if (typeof value !== 'string' || !allowed.has(value)) {
    fail('INVALID_STYLE', `${key} must be one of ${[...allowed].join(', ')}, "default" or false; got ${JSON.stringify(value)}`)
  }
}

function validateBorderValue(border) {
  if (border === undefined || border === false || border === 0 || border === 'none') return
  const checkSide = (value, label) => {
    if (value === false || value === 0 || value === 'none') return
    if (typeof value !== 'string' || value.trim() === '') fail('INVALID_STYLE', `${label} must be a border line style such as "thin" or false`)
    const lineStyle = value.trim().split(/\s+/u)[0]
    if (!BORDER_LINE_STYLES.has(lineStyle)) {
      fail('INVALID_STYLE', `unknown border line style "${lineStyle}" in ${label}; use ${[...BORDER_LINE_STYLES].join(', ')}`)
    }
  }
  if (typeof border === 'string') { checkSide(border, 'border'); return }
  if (border === null || typeof border !== 'object' || Array.isArray(border)) {
    fail('INVALID_STYLE', 'border must be a line style string such as "thin", an object of sides, or false')
  }
  for (const [side, value] of Object.entries(border)) {
    if (!BORDER_SIDES.includes(side)) fail('INVALID_STYLE', `unknown border side "${side}"; use left, right, top, bottom or diagonal`)
    checkSide(value, `border.${side}`)
  }
}

/** Normalize user style aliases into the canonical style fields. */
export function normalizeStyleInput(input) {
  if (input === null || typeof input !== 'object' || Array.isArray(input)) {
    fail('INVALID_STYLE', 'style must be an object such as {"bold":true,"bgColor":"#FFF2CC"}')
  }
  const raw = { ...input }
  let presetName
  if (Object.hasOwn(raw, 'preset')) {
    presetName = raw.preset
    delete raw.preset
  }
  if (raw.font !== undefined && raw.font !== null) {
    if (typeof raw.font === 'object' && !Array.isArray(raw.font)) {
      for (const key of Object.keys(raw.font)) {
        if (!FONT_OBJECT_KEYS.has(key)) fail('INVALID_STYLE', `unknown style field "font.${key}"`)
      }
      if (raw.font.name !== undefined && raw.fontName === undefined) raw.fontName = raw.font.name
      Object.assign(raw, raw.font)
      if (raw.font.name !== undefined) delete raw.name
      delete raw.font
    } else if (typeof raw.font !== 'string') {
      fail('INVALID_STYLE', 'font must be a font name or an object such as {"name":"Arial","size":11,"bold":true}')
    }
  }
  for (const key of Object.keys(raw)) {
    if (!STYLE_INPUT_KEYS.has(key)) {
      fail('INVALID_STYLE', `unknown style field "${key}"; supported fields are bold, italic, underline, strike, size, font, color, bgColor, fill, border, borderColor, align, valign, wrap, indent, rotation, shrink, numFmt, locked and hidden`)
    }
  }
  const style = {}
  const assign = (key, value) => { if (value !== undefined) style[key] = value }
  assign('bold', raw.bold ?? raw.b)
  assign('italic', raw.italic ?? raw.i)
  assign('underline', raw.underline ?? raw.u)
  assign('strike', raw.strike)
  assign('size', raw.size ?? raw.fontSize)
  assign('font', typeof raw.font === 'string' ? raw.font : raw.fontName)
  assign('color', raw.color ?? raw.fontColor)
  assign('bgColor', raw.bgColor ?? raw.fillColor ?? raw.background)
  assign('fill', raw.fill)
  assign('border', raw.border)
  assign('borderColor', raw.borderColor)
  assign('align', raw.align ?? raw.horizontal)
  assign('valign', raw.valign ?? raw.vertical)
  assign('wrap', raw.wrap ?? raw.wrapText)
  assign('indent', raw.indent)
  assign('rotation', raw.rotation ?? raw.textRotation)
  assign('shrink', raw.shrink ?? raw.shrinkToFit)
  assign('numFmt', raw.numFmt ?? raw.numberFormat ?? raw.format)
  assign('locked', raw.locked)
  assign('hidden', raw.hidden)

  if (style.size !== undefined) {
    const size = Number(style.size)
    if (!Number.isFinite(size) || size < 1 || size > 409) fail('INVALID_STYLE', 'font size must be between 1 and 409')
    style.size = size
  }
  if (style.underline !== undefined && style.underline !== false && style.underline !== true) {
    const value = String(style.underline)
    if (!['single', 'double', 'singleAccounting', 'doubleAccounting'].includes(value)) {
      fail('INVALID_STYLE', 'underline must be true, false, "single", "double", "singleAccounting" or "doubleAccounting"')
    }
    style.underline = value
  }
  for (const key of ['bold', 'italic', 'strike', 'wrap', 'shrink', 'locked', 'hidden']) {
    if (style[key] !== undefined && typeof style[key] !== 'boolean') {
      fail('INVALID_STYLE', `${key} must be a boolean, got ${JSON.stringify(style[key])}`)
    }
  }
  if (style.font !== undefined && (typeof style.font !== 'string' || style.font.trim() === '')) {
    fail('INVALID_STYLE', 'font must be a non-empty font name')
  }
  validateAlignmentValue('align', style.align, HORIZONTAL_ALIGNMENTS)
  validateAlignmentValue('valign', style.valign, VERTICAL_ALIGNMENTS)
  validateBorderValue(style.border)
  if (style.fill !== undefined && typeof style.fill !== 'string' && typeof style.fill !== 'boolean') {
    fail('INVALID_STYLE', 'fill must be "solid", "none", false or a color string; use bgColor for solid colors')
  }
  if (style.numFmt !== undefined && typeof style.numFmt !== 'string' && typeof style.numFmt !== 'number') {
    fail('INVALID_STYLE', 'numFmt must be a format code string such as "0.00%" or a built-in format id')
  }
  if (typeof style.numFmt === 'number' && (!Number.isInteger(style.numFmt) || style.numFmt < 0)) {
    fail('INVALID_STYLE', 'numeric numFmt must be a non-negative integer built-in format id')
  }
  if (typeof style.numFmt === 'string' && style.numFmt.trim() === '') {
    fail('INVALID_STYLE', 'numFmt must not be an empty format code')
  }
  if (style.rotation !== undefined) {
    const rotation = Number(style.rotation)
    if (!Number.isInteger(rotation) || rotation < 0 || rotation > 180) fail('INVALID_STYLE', 'rotation must be an integer from 0 to 180')
  }
  if (style.indent !== undefined) {
    const indent = Number(style.indent)
    if (!Number.isInteger(indent) || indent < 0 || indent > 250) fail('INVALID_STYLE', 'indent must be an integer from 0 to 250')
  }
  let resolved = style
  if (presetName !== undefined) {
    // Expand the preset first, then let canonical override fields win. Doing
    // this after alias normalization makes aliases such as `b: false` and
    // `font: { size: 12 }` override the matching preset fields correctly.
    resolved = { ...presetStyle(presetName), ...style }
    if (style.border !== undefined && (style.border === false || style.border === 'none' || style.border === 0) && style.borderColor === undefined) {
      delete resolved.borderColor
    }
    if (style.fill !== undefined && (style.fill === false || style.fill === 'none') && style.bgColor === undefined) {
      delete resolved.bgColor
    }
  }
  if (resolved.borderColor !== undefined
    && (resolved.border === undefined || resolved.border === false || resolved.border === 'none' || resolved.border === 0)) {
    fail('INVALID_STYLE', 'borderColor needs border, for example {"border":"thin","borderColor":"#BFBFBF"}')
  }
  return resolved
}
