/**
 * Page setup, print areas/titles and a native print-pagination estimate.
 *
 * `applyPageSetup` edits the worksheet's print options, margins, page setup and
 * header/footer elements plus the sheet-local `_xlnm.Print_Area` /
 * `_xlnm.Print_Titles` defined names. `readPageSetup` surfaces the same data to
 * xlsx_read/xlsx_inspect, and `printPlanForSheet` estimates page boundaries
 * from column widths, row heights, paper size and manual page breaks. The
 * estimate is a layout aid; the Office engine's PDF output remains the
 * authoritative pagination.
 */

import { fail } from './errors.js'
import {
  attr, child, children, el, getText, localName, removeAttr, removeChild, setAttr, text,
} from './xml.js'
import { formatRange, parseLineSelection, parseRange, quoteSheetName } from './refs.js'
import { insertWorksheetElement } from './workbook.js'
import { readLayout, usedRange } from './sheet.js'

const DEFAULT_MARGINS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
const PRINT_AREA_NAME = /^_xlnm\.Print_Area$/iu
const PRINT_TITLES_NAME = /^_xlnm\.Print_Titles$/iu

/** Paper sizes in millimetres (width x height, portrait). */
export const PAPER_SIZES = {
  1: { name: 'Letter', width: 215.9, height: 279.4 },
  2: { name: 'LetterSmall', width: 215.9, height: 279.4 },
  3: { name: 'Tabloid', width: 279.4, height: 431.8 },
  4: { name: 'Ledger', width: 431.8, height: 279.4 },
  5: { name: 'Legal', width: 215.9, height: 355.6 },
  6: { name: 'Statement', width: 139.7, height: 215.9 },
  7: { name: 'Executive', width: 184.15, height: 266.7 },
  8: { name: 'A3', width: 297, height: 420 },
  9: { name: 'A4', width: 210, height: 297 },
  10: { name: 'A4Small', width: 210, height: 297 },
  11: { name: 'A5', width: 148, height: 210 },
  12: { name: 'B4', width: 250, height: 354 },
  13: { name: 'B5', width: 182, height: 257 },
  14: { name: 'Folio', width: 215.9, height: 330.2 },
  15: { name: 'Quarto', width: 215.9, height: 275 },
  16: { name: 'Standard10x14', width: 254, height: 355.6 },
  17: { name: 'Standard11x17', width: 279.4, height: 431.8 },
  18: { name: 'Note', width: 215.9, height: 279.4 },
  19: { name: 'No9Envelope', width: 98.4, height: 225.4 },
  20: { name: 'No10Envelope', width: 104.8, height: 241.3 },
  21: { name: 'No14Envelope', width: 107.9, height: 266.7 },
  22: { name: 'C5Envelope', width: 162, height: 229 },
  23: { name: 'DLEnvelope', width: 110, height: 220 },
  24: { name: 'C3Envelope', width: 324, height: 458 },
  25: { name: 'C4Envelope', width: 229, height: 324 },
  26: { name: 'C6Envelope', width: 114, height: 162 },
  27: { name: 'C65Envelope', width: 114, height: 229 },
  28: { name: 'B4Envelope', width: 250, height: 353 },
  29: { name: 'B5Envelope', width: 176, height: 250 },
  30: { name: 'B6Envelope', width: 176, height: 125 },
  31: { name: 'ItalyEnvelope', width: 110, height: 230 },
  32: { name: 'A4Extra', width: 236, height: 322 },
  33: { name: 'A4Plus', width: 210, height: 330 },
  34: { name: 'LetterRotated', width: 279.4, height: 215.9 },
  35: { name: 'A4Rotated', width: 297, height: 210 },
  36: { name: 'A5Rotated', width: 210, height: 148 },
  37: { name: 'B4JisRotated', width: 364, height: 257 },
  38: { name: 'B5JisRotated', width: 257, height: 182 },
  39: { name: 'A3Rotated', width: 420, height: 297 },
  40: { name: 'A4Rotated2', width: 297, height: 210 },
  41: { name: 'B5Rotated', width: 257, height: 182 },
  42: { name: 'B4Rotated', width: 364, height: 257 },
  43: { name: 'A2', width: 420, height: 594 },
  44: { name: 'A3Rotated2', width: 420, height: 297 },
  45: { name: 'A3Extra', width: 322, height: 445 },
  46: { name: 'A5Extra', width: 174, height: 235 },
  47: { name: 'B5Extra', width: 201, height: 276 },
  48: { name: 'A2Rotated', width: 594, height: 420 },
  49: { name: 'A3ExtraRotated', width: 445, height: 322 },
  50: { name: 'A4ExtraRotated', width: 322, height: 236 },
  51: { name: 'LetterExtra', width: 236, height: 279.4 },
  52: { name: 'LegalExtra', width: 236, height: 355.6 },
  53: { name: 'TabloidExtra', width: 297, height: 431.8 },
  54: { name: 'A4Extra2', width: 236, height: 322 },
  55: { name: 'LetterTransverse', width: 279.4, height: 215.9 },
  56: { name: 'A4Transverse', width: 297, height: 210 },
  57: { name: 'LetterExtraTransverse', width: 279.4, height: 236 },
  58: { name: 'SuperA', width: 227, height: 356 },
  59: { name: 'SuperB', width: 305, height: 487 },
  60: { name: 'LetterPlus', width: 215.9, height: 304.8 },
  61: { name: 'A4Plus2', width: 210, height: 330 },
  62: { name: 'A5Transverse', width: 210, height: 148 },
  63: { name: 'B5JisTransverse', width: 257, height: 182 },
  64: { name: 'A3Transverse', width: 420, height: 297 },
  65: { name: 'A4ExtraTransverse', width: 297, height: 236 },
  66: { name: 'A2Transverse', width: 594, height: 420 },
  67: { name: 'A3ExtraTransverse', width: 445, height: 322 },
  68: { name: 'A4Extra3', width: 210, height: 330 },
  69: { name: 'A4', width: 210, height: 297 },
  70: { name: 'LetterExtra2', width: 215.9, height: 279.4 },
  71: { name: 'A3Extra2', width: 297, height: 420 },
  72: { name: 'A4Small2', width: 210, height: 297 },
}

const DEFAULT_COLUMN_WIDTH = 8.43
const DEFAULT_ROW_HEIGHT = 15
const PX_PER_INCH = 96
const PX_PER_POINT = 96 / 72
const COLUMN_PADDING_PX = 5
const CHAR_WIDTH_PX = 7

function worksheetRoot(workbook, sheet) {
  const doc = workbook.getSheetDoc(sheet)
  const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'worksheet')
  if (root === undefined) fail('INVALID_SHEET', `worksheet "${sheet.name}" has no worksheet root element`)
  return root
}

function numberAttr(element, name, fallback) {
  const raw = attr(element, name)
  if (raw === undefined || raw === '') return fallback
  const value = Number(raw)
  return Number.isFinite(value) ? value : fallback
}

function splitTopLevel(textValue) {
  const parts = []
  let quote = false
  let start = 0
  for (let index = 0; index < textValue.length; index++) {
    const character = textValue[index]
    if (character === "'") {
      if (quote && textValue[index + 1] === "'") { index++; continue }
      quote = !quote
      continue
    }
    if (character === ',' && !quote) {
      parts.push(textValue.slice(start, index))
      start = index + 1
    }
  }
  parts.push(textValue.slice(start))
  return parts.map(part => part.trim()).filter(part => part !== '')
}

function parsePrintAreas(textValue) {
  const areas = []
  for (const part of splitTopLevel(String(textValue ?? ''))) {
    try {
      const range = parseRange(part)
      areas.push(range)
    } catch { /* ignore an unparsable area */ }
  }
  return areas
}

function parsePrintTitles(textValue) {
  const output = {}
  const rowMatch = /\$(\d{1,7}):\$(\d{1,7})/u.exec(String(textValue ?? ''))
  if (rowMatch !== null) output.rows = `${Math.min(Number(rowMatch[1]), Number(rowMatch[2]))}:${Math.max(Number(rowMatch[1]), Number(rowMatch[2]))}`
  const columnMatch = /\$([A-Za-z]{1,3}):\$([A-Za-z]{1,3})/u.exec(String(textValue ?? ''))
  if (columnMatch !== null) output.columns = `${columnMatch[1].toUpperCase()}:${columnMatch[2].toUpperCase()}`
  return output
}

function breaksOf(root, sectionName) {
  const section = child(root, sectionName)
  if (section === undefined) return []
  const output = []
  for (const brk of children(section, 'brk')) {
    const id = Number(attr(brk, 'id'))
    if (Number.isFinite(id) && id >= 1) output.push(id)
  }
  return [...new Set(output)].sort((a, b) => a - b)
}

function headerFooterText(root, tag) {
  const section = child(root, 'headerFooter')
  if (section === undefined) return undefined
  const element = child(section, tag)
  return element === undefined ? undefined : getText(element)
}

/**
 * Read print/page settings for one worksheet, including printed areas, print
 * titles and manual page breaks.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 */
export function readPageSetup(workbook, sheet) {
  const root = worksheetRoot(workbook, sheet)
  const sheetPr = child(root, 'sheetPr')
  const setUpPr = sheetPr === undefined ? undefined : child(sheetPr, 'pageSetUpPr')
  const fitToPage = (attr(setUpPr, 'fitToPage') ?? '') === '1' || (attr(setUpPr, 'fitToPage') ?? '') === 'true'
  const pageSetup = child(root, 'pageSetup')
  const pageMargins = child(root, 'pageMargins')
  const printOptions = child(root, 'printOptions')
  const orientation = attr(pageSetup, 'orientation') ?? 'portrait'
  const paperSize = numberAttr(pageSetup, 'paperSize', 1)
  const margins = {}
  for (const key of ['left', 'right', 'top', 'bottom', 'header', 'footer']) {
    margins[key] = numberAttr(pageMargins, key, DEFAULT_MARGINS[key])
  }
  const printArea = []
  let printTitles = {}
  let printAreaText
  let printTitlesText
  for (const entry of workbook.getDefinedNames()) {
    if (entry.localSheetId !== sheet.index) continue
    if (PRINT_AREA_NAME.test(entry.name)) {
      const areas = parsePrintAreas(entry.text)
      if (areas.length > 0) {
        printArea.push(...areas.map(area => formatRange(area.r1, area.c1, area.r2, area.c2)))
        printAreaText = entry.text
      }
    } else if (PRINT_TITLES_NAME.test(entry.name)) {
      printTitles = parsePrintTitles(entry.text)
      printTitlesText = entry.text
    }
  }
  const header = headerFooterText(root, 'oddHeader')
  const footer = headerFooterText(root, 'oddFooter')
  const rawHeaderFooter = child(root, 'headerFooter')
  return {
    orientation,
    paperSize,
    paperSizeName: PAPER_SIZES[paperSize]?.name ?? `paper${paperSize}`,
    scale: numberAttr(pageSetup, 'scale', 100),
    fitToPage,
    ...(fitToPage ? {
      fitToWidth: numberAttr(pageSetup, 'fitToWidth', 1),
      fitToHeight: numberAttr(pageSetup, 'fitToHeight', 1),
    } : {}),
    pageOrder: attr(pageSetup, 'pageOrder') ?? 'downThenOver',
    margins,
    ...(header === undefined ? {} : { header }),
    ...(footer === undefined ? {} : { footer }),
    ...(attr(rawHeaderFooter, 'differentFirst') === '1' ? { differentFirst: true } : {}),
    ...(attr(rawHeaderFooter, 'differentOddEven') === '1' ? { differentOddEven: true } : {}),
    centerHorizontally: (attr(printOptions, 'horizontalCentered') ?? '') === '1' || (attr(printOptions, 'horizontalCentered') ?? '') === 'true',
    centerVertically: (attr(printOptions, 'verticalCentered') ?? '') === '1' || (attr(printOptions, 'verticalCentered') ?? '') === 'true',
    gridLines: (attr(printOptions, 'gridLines') ?? '') === '1' || (attr(printOptions, 'gridLines') ?? '') === 'true',
    ...(printArea.length > 0 ? { printArea: printArea[0], printAreas: printArea, printAreaText } : {}),
    ...(printTitles.rows === undefined && printTitles.columns === undefined ? {} : { printTitles: printTitles, printTitlesText }),
    manualRowBreaks: breaksOf(root, 'rowBreaks'),
    manualColumnBreaks: breaksOf(root, 'colBreaks'),
  }
}

function removeDefinedNameEntries(workbook, name, localSheetId) {
  const root = child(workbook.workbookRoot, 'definedNames')
  if (root === undefined) return false
  let removed = false
  for (const element of [...children(root, 'definedName')]) {
    if (attr(element, 'name') !== name) continue
    if (String(attr(element, 'localSheetId') ?? '') !== String(localSheetId ?? '')) continue
    removeChild(root, element)
    removed = true
  }
  if (removed) workbook.markXmlDirty(workbook.workbookPath, workbook.workbookDoc)
  return removed
}

function setDefinedName(workbook, name, refersTo, localSheetId) {
  if (refersTo === null || refersTo === undefined || String(refersTo).trim() === '') {
    return removeDefinedNameEntries(workbook, name, localSheetId)
  }
  return workbook.addOrUpdateDefinedName(name, refersTo, localSheetId) !== 'unchanged'
}

function absoluteRange(range) {
  const column = index => {
    let value = index
    let label = ''
    while (value > 0) {
      const remainder = (value - 1) % 26
      label = String.fromCharCode(65 + remainder) + label
      value = Math.floor((value - 1) / 26)
    }
    return label
  }
  return `$${column(range.c1)}$${range.r1}:$${column(range.c2)}$${range.r2}`
}

function normalizeHeaderFooterValue(value, label) {
  if (value === undefined) return undefined
  if (value === null) return { set: true, text: null }
  if (typeof value === 'string') return { set: true, text: value }
  if (typeof value === 'object' && !Array.isArray(value)) {
    for (const key of Object.keys(value)) {
      if (!['left', 'center', 'right'].includes(key)) {
        fail('INVALID_OPERATION', `pageSetup ${label} has unknown field ${JSON.stringify(key)}; expected left, center or right`)
      }
    }
    const sections = []
    for (const key of ['left', 'center', 'right']) {
      if (value[key] === undefined || value[key] === null) continue
      if (typeof value[key] !== 'string') {
        fail('INVALID_OPERATION', `pageSetup ${label}.${key} must be a string`)
      }
      sections.push(`&${key[0].toUpperCase()}${value[key]}`)
    }
    return { set: true, text: sections.join('') }
  }
  fail('INVALID_OPERATION', `pageSetup ${label} must be a string or an object with left/center/right strings`)
}

function ensureRootChild(root, name) {
  let element = child(root, name)
  if (element === undefined) {
    element = el(name)
    insertWorksheetElement(root, element)
  }
  return element
}

/**
 * Apply one `pageSetup` operation to a worksheet root.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 * @param {any} root
 * @param {any} operation
 * @returns {{changed: boolean, warnings: string[]}}
 */
export function applyPageSetup(workbook, sheet, root, operation) {
  const before = JSON.stringify(readPageSetup(workbook, sheet))
  const warnings = []

  if (operation.orientation !== undefined) {
    if (operation.orientation !== 'portrait' && operation.orientation !== 'landscape') {
      fail('INVALID_OPERATION', 'pageSetup orientation must be "portrait" or "landscape"')
    }
  }
  if (operation.paperSize !== undefined) {
    if (!Number.isInteger(operation.paperSize) || operation.paperSize < 1 || operation.paperSize > 118) {
      fail('INVALID_OPERATION', 'pageSetup paperSize must be an integer from 1 to 118 (9 = A4, 1 = Letter)')
    }
  }
  if (operation.scale !== undefined) {
    if (!Number.isInteger(operation.scale) || operation.scale < 10 || operation.scale > 400) {
      fail('INVALID_OPERATION', 'pageSetup scale must be an integer percentage from 10 to 400')
    }
  }
  let fitToWidth = operation.fitToWidth
  let fitToHeight = operation.fitToHeight
  for (const [label, value] of [['fitToWidth', fitToWidth], ['fitToHeight', fitToHeight]]) {
    if (value === undefined) continue
    if (!Number.isInteger(value) || value < 0 || value > 1000) {
      fail('INVALID_OPERATION', `pageSetup ${label} must be an integer from 0 to 1000 (0 means automatic)`)
    }
  }
  let fitToPage = operation.fitToPage
  if (fitToPage !== undefined && typeof fitToPage !== 'boolean') {
    fail('INVALID_OPERATION', 'pageSetup fitToPage must be a boolean')
  }
  if (fitToWidth !== undefined || fitToHeight !== undefined) fitToPage = true
  if (fitToPage === true && operation.scale !== undefined) {
    fail('INVALID_OPERATION', 'pageSetup cannot combine scale with fitToPage/fitToWidth/fitToHeight; choose one sizing mode')
  }
  // Choosing a fixed scale on a sheet that was previously fit-to-page turns
  // fit-to-page off; otherwise the stored flag would keep overriding scale.
  if (operation.scale !== undefined && fitToPage === undefined) fitToPage = false

  const margins = operation.margins
  if (margins !== undefined) {
    if (margins === null || typeof margins !== 'object' || Array.isArray(margins)) {
      fail('INVALID_OPERATION', 'pageSetup margins must be an object such as {"left":0.5,"top":0.6}')
    }
    for (const [key, value] of Object.entries(margins)) {
      if (!['left', 'right', 'top', 'bottom', 'header', 'footer'].includes(key)) {
        fail('INVALID_OPERATION', `pageSetup margins has unknown field ${JSON.stringify(key)}; expected left, right, top, bottom, header or footer`)
      }
      if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 100) {
        fail('INVALID_OPERATION', `pageSetup margin ${key} must be a number of inches from 0 to 100`)
      }
    }
  }
  for (const flag of ['centerHorizontally', 'centerVertically', 'gridLines', 'blackAndWhite', 'draft']) {
    if (operation[flag] !== undefined && typeof operation[flag] !== 'boolean') {
      fail('INVALID_OPERATION', `pageSetup ${flag} must be a boolean`)
    }
  }
  let printArea
  if (operation.printArea !== undefined) {
    if (operation.printArea === null || operation.printArea === '') {
      printArea = null
    } else if (typeof operation.printArea === 'string') {
      let parsed
      try {
        parsed = parseRange(operation.printArea)
      } catch (error) {
        fail('INVALID_OPERATION', `pageSetup printArea is not a valid A1 range: ${error instanceof Error ? error.message : String(error)}`)
      }
      if (parsed.sheet !== undefined && parsed.sheet.toLowerCase() !== sheet.name.toLowerCase()) {
        fail('INVALID_OPERATION', `pageSetup printArea refers to sheet "${parsed.sheet}" but the operation targets "${sheet.name}"; omit the sheet prefix`)
      }
      printArea = `${quoteSheetName(sheet.name)}!${absoluteRange(parsed)}`
    } else {
      fail('INVALID_OPERATION', 'pageSetup printArea must be a range string such as "A1:D20", or null/"" to clear it')
    }
  }
  const parseTitles = (value, kind, label) => {
    if (value === undefined) return undefined
    if (value === null || value === '') return null
    if (typeof value !== 'string') fail('INVALID_OPERATION', `pageSetup ${label} must be a string such as "${kind === 'row' ? '1:2' : 'A:B'}" or null`)
    let selections
    try {
      selections = parseLineSelection(value, kind)
    } catch (error) {
      fail('INVALID_OPERATION', `pageSetup ${label} is invalid: ${error instanceof Error ? error.message : String(error)}`)
    }
    if (selections.length !== 1) fail('INVALID_OPERATION', `pageSetup ${label} must name one range`)
    const { start, end } = selections[0]
    if (kind === 'row') return `$${start}:$${end}`
    const labelOf = index => {
      let columnIndex = index
      let output = ''
      while (columnIndex > 0) {
        const remainder = (columnIndex - 1) % 26
        output = String.fromCharCode(65 + remainder) + output
        columnIndex = Math.floor((columnIndex - 1) / 26)
      }
      return output
    }
    return `$${labelOf(start)}:$${labelOf(end)}`
  }
  const titlesRows = parseTitles(operation.printTitlesRows, 'row', 'printTitlesRows')
  const titlesColumns = parseTitles(operation.printTitlesColumns, 'column', 'printTitlesColumns')

  // sheetPr / pageSetUpPr: fit-to-page flag
  if (fitToPage !== undefined) {
    let sheetPr = child(root, 'sheetPr')
    if (fitToPage) {
      if (sheetPr === undefined) {
        sheetPr = el('sheetPr')
        insertWorksheetElement(root, sheetPr)
      }
      const existing = child(sheetPr, 'pageSetUpPr')
      if (existing === undefined) {
        const setUp = el('pageSetUpPr', { fitToPage: '1' })
        // pageSetUpPr sits after tabColor/outlinePr and before extLst.
        const ext = child(sheetPr, 'extLst')
        const at = ext === undefined ? sheetPr.children.length : sheetPr.children.indexOf(ext)
        sheetPr.children.splice(at, 0, setUp)
        sheetPr.selfClosing = false
      } else {
        setAttr(existing, 'fitToPage', '1')
      }
    } else if (sheetPr !== undefined) {
      const existing = child(sheetPr, 'pageSetUpPr')
      if (existing !== undefined) {
        removeAttr(existing, 'fitToPage')
        if (existing.attrs.length === 0 && existing.children.length === 0) removeChild(sheetPr, existing)
      }
      if (sheetPr.attrs.length === 0 && sheetPr.children.length === 0) {
        removeChild(root, sheetPr)
      }
    }
  }

  // printOptions
  const printOptionKeys = ['horizontalCentered', 'verticalCentered', 'gridLines', 'blackAndWhite', 'draft']
  if (printOptionKeys.some(key => operation[key === 'centerHorizontally' ? 'centerHorizontally' : key === 'centerVertically' ? 'centerVertically' : key] !== undefined)) {
    let options = child(root, 'printOptions')
    if (options === undefined) {
      options = el('printOptions')
      insertWorksheetElement(root, options)
    }
    const mapping = {
      horizontalCentered: operation.centerHorizontally,
      verticalCentered: operation.centerVertically,
      gridLines: operation.gridLines,
      blackAndWhite: operation.blackAndWhite,
      draft: operation.draft,
    }
    for (const [attributeName, value] of Object.entries(mapping)) {
      if (value !== undefined) setAttr(options, attributeName, value ? '1' : '0')
    }
  }

  // pageMargins
  if (margins !== undefined) {
    let element = child(root, 'pageMargins')
    if (element === undefined) {
      element = el('pageMargins')
      insertWorksheetElement(root, element)
    }
    for (const key of ['left', 'right', 'top', 'bottom', 'header', 'footer']) {
      if (margins[key] !== undefined) setAttr(element, key, String(margins[key]))
      else if (attr(element, key) === undefined) setAttr(element, key, String(DEFAULT_MARGINS[key]))
    }
  }

  // pageSetup
  const pageAttributes = ['orientation', 'paperSize', 'scale', 'fitToWidth', 'fitToHeight', 'pageOrder', 'firstPageNumber', 'useFirstPageNumber']
  const touchesPageSetup = operation.orientation !== undefined || operation.paperSize !== undefined
    || operation.scale !== undefined || operation.pageOrder !== undefined
    || operation.firstPageNumber !== undefined || operation.useFirstPageNumber !== undefined
    || fitToWidth !== undefined || fitToHeight !== undefined || fitToPage !== undefined
  if (touchesPageSetup) {
    let element = child(root, 'pageSetup')
    if (element === undefined) {
      element = el('pageSetup')
      insertWorksheetElement(root, element)
    }
    if (operation.orientation !== undefined) setAttr(element, 'orientation', operation.orientation)
    if (operation.paperSize !== undefined) setAttr(element, 'paperSize', String(operation.paperSize))
    if (operation.scale !== undefined) {
      setAttr(element, 'scale', String(operation.scale))
      removeAttr(element, 'fitToWidth')
      removeAttr(element, 'fitToHeight')
    }
    if (fitToPage === true) {
      const existingWidth = attr(element, 'fitToWidth')
      const existingHeight = attr(element, 'fitToHeight')
      if (fitToWidth !== undefined) setAttr(element, 'fitToWidth', String(fitToWidth))
      else if (existingWidth === undefined) setAttr(element, 'fitToWidth', '1')
      if (fitToHeight !== undefined) setAttr(element, 'fitToHeight', String(fitToHeight))
      else if (existingHeight === undefined) setAttr(element, 'fitToHeight', '1')
      removeAttr(element, 'scale')
    } else if (fitToPage === false) {
      removeAttr(element, 'fitToWidth')
      removeAttr(element, 'fitToHeight')
    }
    if (operation.pageOrder !== undefined) {
      if (operation.pageOrder !== 'downThenOver' && operation.pageOrder !== 'overThenDown') {
        fail('INVALID_OPERATION', 'pageSetup pageOrder must be "downThenOver" or "overThenDown"')
      }
      setAttr(element, 'pageOrder', operation.pageOrder)
    }
    if (operation.firstPageNumber !== undefined) {
      if (!Number.isInteger(operation.firstPageNumber) || operation.firstPageNumber < 1) {
        fail('INVALID_OPERATION', 'pageSetup firstPageNumber must be a positive integer')
      }
      setAttr(element, 'firstPageNumber', String(operation.firstPageNumber))
    }
    if (operation.useFirstPageNumber !== undefined) {
      setAttr(element, 'useFirstPageNumber', operation.useFirstPageNumber ? '1' : '0')
    }
    if (attr(element, 'orientation') === undefined && attr(element, 'paperSize') === undefined
      && attr(element, 'scale') === undefined && attr(element, 'fitToWidth') === undefined
      && attr(element, 'fitToHeight') === undefined && attr(element, 'pageOrder') === undefined
      && attr(element, 'firstPageNumber') === undefined && attr(element, 'useFirstPageNumber') === undefined) {
      removeChild(root, element)
    }
  }

  // headerFooter
  const header = normalizeHeaderFooterValue(operation.header, 'header')
  const footer = normalizeHeaderFooterValue(operation.footer, 'footer')
  if ((header !== undefined && header.set) || (footer !== undefined && footer.set)) {
    let section = child(root, 'headerFooter')
    if (section === undefined) {
      section = el('headerFooter')
      insertWorksheetElement(root, section)
    }
    for (const [tag, value] of [['oddHeader', header], ['oddFooter', footer]]) {
      if (value === undefined || !value.set) continue
      const existing = child(section, tag)
      if (value.text === null || value.text === '') {
        if (existing !== undefined) removeChild(section, existing)
      } else if (existing === undefined) {
        section.children.push(el(tag, {}, [text(value.text)]))
        section.selfClosing = false
      } else {
        existing.children = [text(value.text)]
        existing.selfClosing = false
      }
    }
    if (section.attrs.length === 0 && section.children.length === 0) removeChild(root, section)
  }

  // print area and print titles (sheet-local defined names)
  if (printArea !== undefined) {
    setDefinedName(workbook, '_xlnm.Print_Area', printArea, sheet.index)
  }
  if (titlesRows !== undefined || titlesColumns !== undefined) {
    const current = readPageSetup(workbook, sheet).printTitles ?? {}
    const rows = titlesRows === undefined ? current.rows : titlesRows
    const columns = titlesColumns === undefined ? current.columns : titlesColumns
    const parts = []
    const quoted = quoteSheetName(sheet.name)
    if (columns !== null && columns !== undefined && columns !== '') parts.push(`${quoted}!${columns}`)
    if (rows !== null && rows !== undefined && rows !== '') parts.push(`${quoted}!${rows}`)
    setDefinedName(workbook, '_xlnm.Print_Titles', parts.length === 0 ? null : parts.join(','), sheet.index)
  }

  const after = JSON.stringify(readPageSetup(workbook, sheet))
  if (before === after) return { changed: false, warnings }
  return { changed: true, warnings }
}

/* ------------------------------------------------------------------ */
/* native print pagination estimate                                    */
/* ------------------------------------------------------------------ */

function columnLabelOf(index) {
  let value = index
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return label
}

function groupColumns(area, widths, usableWidth, manualBreaks) {
  const groups = []
  let current = null
  for (let column = area.c1; column <= area.c2; column++) {
    if (manualBreaks.includes(column) && current !== null) {
      groups.push(current)
      current = null
    }
    const width = widths(column)
    if (current === null) {
      current = { c1: column, c2: column, width: 0 }
    }
    if (current.width > 0 && current.width + width > usableWidth + 0.001) {
      groups.push(current)
      current = { c1: column, c2: column, width: 0 }
    }
    current.c2 = column
    current.width += width
  }
  if (current !== null) groups.push(current)
  if (groups.length === 0) groups.push({ c1: area.c1, c2: area.c1, width: 0 })
  return groups
}

function groupRows(area, heights, usableHeight, manualBreaks) {
  const groups = []
  let current = null
  for (let row = area.r1; row <= area.r2; row++) {
    if (manualBreaks.includes(row) && current !== null) {
      groups.push(current)
      current = null
    }
    const height = heights(row)
    if (current === null) {
      current = { r1: row, r2: row, height: 0 }
    }
    if (current.height > 0 && current.height + height > usableHeight + 0.001) {
      groups.push(current)
      current = { r1: row, r2: row, height: 0 }
    }
    current.r2 = row
    current.height += height
  }
  if (current !== null) groups.push(current)
  if (groups.length === 0) groups.push({ r1: area.r1, r2: area.r1, height: 0 })
  return groups
}

/**
 * Estimate how many printed pages a worksheet needs under its page setup, and
 * the A1 range of each page. Hidden rows/columns count as zero size; manual
 * page breaks are honored. This is a deterministic approximation (no font
 * metrics); use Office rendering when exact pagination matters.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 * @param {{maxPages?: number}} [options]
 */
export function printPlanForSheet(workbook, sheet, options = {}) {
  const setup = readPageSetup(workbook, sheet)
  const xml = workbook.sheetText(sheet)
  const used = usedRange(xml)
  let areas = []
  if (Array.isArray(setup.printAreas) && setup.printAreas.length > 0) {
    for (const reference of setup.printAreas) {
      try {
        const parsed = parseRange(reference)
        areas.push({ r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 })
      } catch { /* skip */ }
    }
  }
  if (areas.length === 0) areas = [{ r1: used.r1, c1: used.c1, r2: used.r2, c2: used.c2 }]
  const layout = readLayout(xml, areas[0])
  const defaultColumnWidth = Number.isFinite(layout.defaultColWidth) ? layout.defaultColWidth : DEFAULT_COLUMN_WIDTH
  const defaultRowHeight = Number.isFinite(layout.defaultRowHeight) ? layout.defaultRowHeight : DEFAULT_ROW_HEIGHT
  const columnWidth = column => {
    const entry = layout.columns?.[columnLabelOf(column)]
    if (entry?.hidden === true) return 0
    const width = Number.isFinite(entry?.width) ? entry.width : defaultColumnWidth
    return Math.max(0, width * CHAR_WIDTH_PX + COLUMN_PADDING_PX)
  }
  const rowHeight = row => {
    const entry = layout.rows?.[row]
    if (entry?.hidden === true) return 0
    const height = Number.isFinite(entry?.height) ? entry.height : defaultRowHeight
    return Math.max(0, height * PX_PER_POINT)
  }
  const paper = PAPER_SIZES[setup.paperSize] ?? PAPER_SIZES[1]
  const landscape = setup.orientation === 'landscape'
  const paperWidth = (landscape ? paper.height : paper.width) / 25.4 * PX_PER_INCH
  const paperHeight = (landscape ? paper.width : paper.height) / 25.4 * PX_PER_INCH
  const margins = setup.margins ?? DEFAULT_MARGINS
  const usableWidth = Math.max(1, paperWidth - (margins.left + margins.right) * PX_PER_INCH)
  const usableHeight = Math.max(1, paperHeight - (Math.max(margins.top, margins.header) + Math.max(margins.bottom, margins.footer)) * PX_PER_INCH)

  let scale = Math.min(Math.max(setup.scale / 100, 0.1), 4)
  if (setup.fitToPage) {
    const fitWidth = Number.isFinite(setup.fitToWidth) && setup.fitToWidth > 0 ? setup.fitToWidth : 0
    const fitHeight = Number.isFinite(setup.fitToHeight) && setup.fitToHeight > 0 ? setup.fitToHeight : 0
    let totalWidth = 0
    let totalHeight = 0
    for (const area of areas) {
      let areaWidth = 0
      let areaHeight = 0
      for (let column = area.c1; column <= area.c2; column++) areaWidth += columnWidth(column)
      for (let row = area.r1; row <= area.r2; row++) areaHeight += rowHeight(row)
      totalWidth = Math.max(totalWidth, areaWidth)
      totalHeight += areaHeight
    }
    const ratioX = fitWidth > 0 && totalWidth > 0 ? (usableWidth * fitWidth) / totalWidth : Infinity
    const ratioY = fitHeight > 0 && totalHeight > 0 ? (usableHeight * fitHeight) / totalHeight : Infinity
    const ratio = Math.min(ratioX, ratioY)
    // Fit-to-page shrinks oversized content; it never enlarges beyond 100%.
    if (Number.isFinite(ratio)) scale = Math.min(Math.max(ratio, 0.1), 1)
  }

  const maxPages = Number.isFinite(Number(options.maxPages)) && Number(options.maxPages) > 0 ? Math.floor(Number(options.maxPages)) : 200
  const columnGroupsByArea = []
  const rowGroupsByArea = []
  for (const area of areas) {
    const areaScale = scale
    const groups = groupColumns(
      area,
      column => columnWidth(column) * areaScale,
      usableWidth,
      setup.manualColumnBreaks ?? [],
    )
    // Areas with different sizes do not change the scale; recompute is not
    // needed because the scale is shared.
    columnGroupsByArea.push(groups)
  }
  for (const area of areas) {
    const groups = groupRows(
      area,
      row => rowHeight(row) * scale,
      usableHeight,
      setup.manualRowBreaks ?? [],
    )
    rowGroupsByArea.push(groups)
  }
  // Manual breaks are absolute row/column ids; if the print area starts after a
  // break, it still applies to the following row/column.

  const pages = []
  let pageNumber = 0
  let truncated = false
  const pageOrder = setup.pageOrder === 'overThenDown' ? 'overThenDown' : 'downThenOver'
  if (pageOrder === 'downThenOver') {
    for (let areaIndex = 0; areaIndex < areas.length; areaIndex++) {
      for (const columns of columnGroupsByArea[areaIndex]) {
        for (const rows of rowGroupsByArea[areaIndex]) {
          if (pages.length >= maxPages) { truncated = true; break }
          pageNumber++
          pages.push({
            page: pageNumber,
            range: formatRange(rows.r1, columns.c1, rows.r2, columns.c2),
            rows: `${rows.r1}:${rows.r2}`,
            columns: `${columnLabel(columns.c1)}:${columnLabel(columns.c2)}`,
            area: areaIndex + 1,
          })
        }
        if (truncated) break
      }
      if (truncated) break
    }
  } else {
    for (let areaIndex = 0; areaIndex < areas.length; areaIndex++) {
      for (const rows of rowGroupsByArea[areaIndex]) {
        for (const columns of columnGroupsByArea[areaIndex]) {
          if (pages.length >= maxPages) { truncated = true; break }
          pageNumber++
          pages.push({
            page: pageNumber,
            range: formatRange(rows.r1, columns.c1, rows.r2, columns.c2),
            rows: `${rows.r1}:${rows.r2}`,
            columns: `${columnLabel(columns.c1)}:${columnLabel(columns.c2)}`,
            area: areaIndex + 1,
          })
        }
        if (truncated) break
      }
      if (truncated) break
    }
  }
  return {
    sheet: sheet.name,
    paperSize: setup.paperSize,
    paperSizeName: paper.name,
    orientation: setup.orientation,
    printArea: areas.map(area => formatRange(area.r1, area.c1, area.r2, area.c2)),
    scalePercent: Math.round(scale * 100),
    fitToPage: setup.fitToPage,
    pageOrder,
    manualRowBreaks: setup.manualRowBreaks ?? [],
    manualColumnBreaks: setup.manualColumnBreaks ?? [],
    usableWidthPx: Math.round(usableWidth),
    usableHeightPx: Math.round(usableHeight),
    pageCount: pages.length,
    pages,
    truncated,
    estimated: true,
    note: 'Page boundaries are estimated from column widths, row heights, paper size, margins and manual breaks; Office rendering is authoritative.',
  }
}

/**
 * Compute a display zoom percentage (10..100) at which the used range's
 * columns fit the printable width of `pagesWide` pages under the sheet's
 * paper size, orientation and left/right margins. Hidden columns count as
 * zero width, matching `printPlanForSheet`; content is never enlarged past
 * 100%. This is a view-scale estimate, not a change to the sheet's print
 * `pageSetup` scale or fit-to-page flags.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {any} sheet
 * @param {{pagesWide?: number}} [options]
 */
export function fitToWidthScale(workbook, sheet, options = {}) {
  const pagesWide = Number.isInteger(options.pagesWide) && options.pagesWide > 0 ? options.pagesWide : 1
  const setup = readPageSetup(workbook, sheet)
  const xml = workbook.sheetText(sheet)
  const used = usedRange(xml)
  const layout = readLayout(xml, used)
  const defaultColumnWidth = Number.isFinite(layout.defaultColWidth) ? layout.defaultColWidth : DEFAULT_COLUMN_WIDTH
  let totalWidth = 0
  for (let column = used.c1; column <= used.c2; column++) {
    const entry = layout.columns?.[columnLabelOf(column)]
    if (entry?.hidden === true) continue
    const width = Number.isFinite(entry?.width) ? entry.width : defaultColumnWidth
    totalWidth += Math.max(0, width * CHAR_WIDTH_PX + COLUMN_PADDING_PX)
  }
  const paper = PAPER_SIZES[setup.paperSize] ?? PAPER_SIZES[1]
  const landscape = setup.orientation === 'landscape'
  const paperWidth = (landscape ? paper.height : paper.width) / 25.4 * PX_PER_INCH
  const margins = setup.margins ?? DEFAULT_MARGINS
  const usableWidth = Math.max(1, paperWidth - (margins.left + margins.right) * PX_PER_INCH) * pagesWide
  const rawScale = totalWidth > 0 ? (usableWidth / totalWidth) * 100 : 100
  const scale = Math.min(100, Math.max(10, Math.round(rawScale)))
  return {
    pagesWide,
    usedRange: formatRange(used.r1, used.c1, used.r2, used.c2),
    totalWidthPx: Math.round(totalWidth * 100) / 100,
    usableWidthPx: Math.round(usableWidth * 100) / 100,
    rawScale: Math.round(rawScale * 100) / 100,
    scale,
    clamped: rawScale > 100 || rawScale < 10,
    paperSizeName: paper.name,
    orientation: setup.orientation,
  }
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
