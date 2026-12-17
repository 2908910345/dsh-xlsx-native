/**
 * Host Office engine adapter.
 *
 * The plugin itself only understands OOXML packages. Legacy `.xls` (BIFF) and
 * `.ods` workbooks are bridged through the Host `officeKit` service, which
 * ships with DSH and owns a LibreOffice engine:
 *
 * - `convertTo({ format: 'xlsx' })` produces a real `.xlsx` package for
 *   reading, inspecting, calculating and editing (the edited result is saved
 *   as `.xlsx`; this plugin never writes BIFF).
 * - `renderImages({ sheet, range })` produces a PNG for visual verification.
 * - `convert({ extension, source })` returns PDF bytes for `xlsx_export`.
 * - `recalculate({ extension, format, source, output })` returns a
 *   recalculated workbook for `xlsx_calc(engine: "office")`.
 *
 * Everything degrades to a structured `OFFICE_UNAVAILABLE` failure when the
 * service is absent (headless SDK embeddings without the Office kit), so the
 * OOXML tools keep working there.
 */

import { promises as fs } from 'node:fs'
import path from 'node:path'
import { fail } from './errors.js'
import { fitToWidthScale } from './page.js'
import { insertWorksheetElement, openWorkbook } from './workbook.js'
import { attr, child, children, el, localName, removeChild, setAttr } from './xml.js'

/** Extensions the Office engine can convert to .xlsx. */
const CONVERTIBLE = new Set(['.xls', '.ods'])

const CACHE_LIMIT = 8
/**
 * The Host LibreOffice kit rejects maxPixels above 16,777,216 (2^24). Keep a
 * small safety margin so every render request is accepted.
 */
const MAX_RENDER_PIXELS = 16_000_000
/** @type {Map<string, {bytes: Buffer, source: string}>} */
const conversionCache = new Map()

/** @param {unknown} extension @returns {string} */
export function normalizeOfficeExtension(extension) {
  return String(extension ?? '').toLowerCase().replace(/^\./u, '')
}

/**
 * True when the workbook must be converted before the OOXML engine sees it.
 * @param {string} extension file extension with or without the dot
 */
export function needsConversion(extension) {
  return CONVERTIBLE.has(`.${normalizeOfficeExtension(extension)}`)
}

/**
 * True when the extension identifies a BIFF `.xls` workbook.
 * @param {string} extension file extension with or without the dot
 */
export function isLegacyXls(extension) {
  return normalizeOfficeExtension(extension) === 'xls'
}

/**
 * Map a workbook extension onto the Office kit's document extension
 * vocabulary. Macro-enabled and template workbooks are ordinary OOXML
 * packages to LibreOffice, so they are addressed as `xlsx`.
 * @param {string} extension
 */
export function officeHostExtension(extension) {
  const normalized = normalizeOfficeExtension(extension)
  if (normalized === 'xlsm' || normalized === 'xltx' || normalized === 'xltm') return 'xlsx'
  return normalized
}

/** @param {any} ctx */
export function officeKitOf(ctx) {
  const service = ctx?.get?.('officeKit')
  if (service === null || service === undefined) return undefined
  return ['convertTo', 'convert', 'recalculate', 'renderImages'].some(name => typeof service[name] === 'function')
    ? service
    : undefined
}

/**
 * Validate and normalize the optional visual render options shared by
 * `renderPng` and `visualCheck`:
 * - `hideFilterButtons`: boolean — strip every worksheet's `<autoFilter>` from
 *   an in-memory render copy (the source file is never modified).
 * - `scale`: integer percentage 10..400 — explicit worksheet view zoom written
 *   as `sheetView/@zoomScale` and `sheetView/@zoomScaleNormal`.
 * - `fitToWidth`: boolean or positive integer pages-wide count — compute a
 *   zoom percentage (clamped 10..100) that fits the used range's columns into
 *   the printable page width; `true` means one page wide.
 * Returns `undefined` when no option is set, so default renders stay
 * byte-for-byte unchanged. `scale` and `fitToWidth` cannot be combined.
 * @param {{hideFilterButtons?: unknown, scale?: unknown, fitToWidth?: unknown}} [input]
 * @returns {{hideFilterButtons: boolean, scale?: number, fitToWidth?: number} | undefined}
 */
export function normalizeRenderOptions(input = {}) {
  const hide = input?.hideFilterButtons
  if (hide !== undefined && hide !== null && typeof hide !== 'boolean') {
    fail('INVALID_ARGUMENT', `hideFilterButtons must be a boolean, got ${JSON.stringify(hide)}`, 'Pass hideFilterButtons: true to hide filter buttons, or omit it.')
  }
  const hideFilterButtons = hide === true

  const rawScale = input?.scale
  let scale
  if (rawScale !== undefined && rawScale !== null) {
    if (typeof rawScale !== 'number' || !Number.isInteger(rawScale) || rawScale < 10 || rawScale > 400) {
      fail('INVALID_ARGUMENT', `scale must be an integer percentage from 10 to 400, got ${JSON.stringify(rawScale)}`, 'Pass scale as an integer between 10 and 400.')
    }
    scale = rawScale
  }

  const rawFit = input?.fitToWidth
  let fitToWidth
  if (rawFit !== undefined && rawFit !== null && rawFit !== false) {
    if (rawFit === true) {
      fitToWidth = 1
    } else if (typeof rawFit === 'number' && Number.isInteger(rawFit) && rawFit >= 1 && rawFit <= 100) {
      fitToWidth = rawFit
    } else {
      fail('INVALID_ARGUMENT', `fitToWidth must be a boolean or a positive integer pages-wide count (1-100), got ${JSON.stringify(rawFit)}`, 'Pass fitToWidth: true to fit one page wide, or a positive integer for that many pages wide.')
    }
  }

  if (scale !== undefined && fitToWidth !== undefined) {
    fail('INVALID_ARGUMENT', 'scale and fitToWidth cannot be combined; pass scale for an explicit zoom or fitToWidth to compute one')
  }
  if (!hideFilterButtons && scale === undefined && fitToWidth === undefined) return undefined
  return {
    hideFilterButtons,
    ...(scale === undefined ? {} : { scale }),
    ...(fitToWidth === undefined ? {} : { fitToWidth }),
  }
}

/** Make sure the worksheet view carries the requested zoom percentage. */
function applySheetViewZoom(root, scale) {
  let sheetViews = child(root, 'sheetViews')
  if (sheetViews === undefined) {
    sheetViews = el('sheetViews')
    insertWorksheetElement(root, sheetViews)
  }
  let sheetView = child(sheetViews, 'sheetView')
  if (sheetView === undefined) {
    sheetView = el('sheetView', { workbookViewId: '0' })
    sheetViews.children.push(sheetView)
    sheetViews.selfClosing = false
  }
  const value = String(scale)
  let changed = false
  for (const name of ['zoomScale', 'zoomScaleNormal']) {
    if (attr(sheetView, name) === value) continue
    setAttr(sheetView, name, value)
    changed = true
  }
  return changed
}

/** Public description of the render options that were actually applied. */
function describeRenderOptions(options, effectiveScale, fitToWidthInfo) {
  return {
    hideFilterButtons: options.hideFilterButtons,
    ...(effectiveScale === undefined ? {} : { scale: effectiveScale, scaleSource: options.scale !== undefined ? 'scale' : 'fitToWidth' }),
    ...(options.fitToWidth === undefined ? {} : { fitToWidth: options.fitToWidth }),
    ...(fitToWidthInfo === undefined ? {} : { fitToWidthInfo }),
  }
}

/**
 * Wrap the in-memory bytes as an authorized Office kit source.
 * @param {string} identity
 * @param {Buffer} bytes
 * @param {string} version
 */
function sourceOf(identity, bytes, version) {
  return {
    key: identity,
    version,
    bytes: bytes.length,
    read: async (_signal, _maxBytes) => ({ bytes, version }),
  }
}

/** @param {any} exec @param {string} fallback */
function ownerOf(exec, fallback) {
  const session = exec?.session ?? exec?.agent?.session
  const id = session?.id
  return typeof id === 'string' && id !== '' ? id : fallback
}

function unavailable(ctx, action) {
  return fail(
    'OFFICE_UNAVAILABLE',
    `the Host Office engine is not available, so ${action} is not supported in this composition`,
    'Use .xlsx directly, or run DSH with the Office kit mounted (it ships with the desktop app).',
    {
      retryable: false,
      zh: `Host 的 Office 引擎不可用，当前组合不支持${action}`,
      zhHint: '直接使用 .xlsx，或在挂载 Office kit 的 DSH（桌面版自带）中运行。',
    },
  )
}

/**
 * Convert a legacy workbook to an .xlsx package buffer.
 * @param {{ctx: any, exec?: any, filePath: string, bytes: Buffer, version: string, signal?: AbortSignal}} request
 * @returns {Promise<{buffer: Buffer, sourceExtension: string, converted: true, warnings: string[]}>}
 */
export async function convertToXlsx(request) {
  const extension = normalizeOfficeExtension(path.extname(request.filePath))
  if (!needsConversion(extension)) {
    return { buffer: request.bytes, sourceExtension: extension, converted: false, warnings: [] }
  }
  const cacheKey = `${path.resolve(request.filePath)}|${request.version}`
  const cached = conversionCache.get(cacheKey)
  if (cached !== undefined && cached.bytes.equals(request.bytes)) {
    return { buffer: cached.bytes, sourceExtension: extension, converted: true, warnings: [] }
  }
  // The Office kit's default maxInputBytes is 50 MiB; give the model a clear
  // message instead of a generic conversion failure.
  if (request.bytes.length > 50 * 1024 * 1024) {
    fail('FILE_TOO_LARGE', `"${request.filePath}" is ${request.bytes.length} bytes; the Office engine converts at most 50 MiB`, 'Save the workbook as .xlsx directly, or split it first.', {
      zh: `"${request.filePath}" 有 ${request.bytes.length} 字节，Office 引擎最多转换 50 MiB`,
      zhHint: '直接用 Excel/WPS 另存为 .xlsx，或先拆分工作簿。',
    })
  }
  const kit = officeKitOf(request.ctx)
  if (kit === undefined || typeof kit.convertTo !== 'function') unavailable(request.ctx, `.${extension} conversion`)
  const output = {
    owner: ownerOf(request.exec, 'xlsx-native'),
    name: `${path.basename(request.filePath, path.extname(request.filePath))}.converted.xlsx`,
  }
  let result
  try {
    result = await kit.convertTo({
      extension,
      format: 'xlsx',
      source: sourceOf(path.resolve(request.filePath), request.bytes, request.version),
      output,
    }, request.signal)
  } catch (error) {
    const code = error instanceof Error ? /** @type {any} */ (error).code : undefined
    if (code === 'unavailable') {
      fail('OFFICE_UNAVAILABLE', `the Office engine could not convert "${request.filePath}": ${error instanceof Error ? error.message : String(error)}`, 'Retry; if it persists, save the workbook as .xlsx in Excel/WPS.', { retryable: true, cause: error })
    }
    fail('CONVERT_FAILED', `cannot convert "${request.filePath}" to .xlsx: ${error instanceof Error ? error.message : String(error)}`, 'Open the workbook in Excel/WPS and save it as .xlsx, then retry.', {
      cause: error,
      zh: `无法把 "${request.filePath}" 转换成 .xlsx：${error instanceof Error ? error.message : String(error)}`,
      zhHint: '用 Excel/WPS 打开并另存为 .xlsx 后重试。',
    })
  }
  const converted = await fs.readFile(result.path)
  remember(cacheKey, converted, request.filePath)
  return {
    buffer: converted,
    sourceExtension: extension,
    converted: true,
    warnings: [
      `.${extension} was converted to .xlsx by the Office engine; formulas, charts and formatting may be normalized.`,
    ],
  }
}

function remember(key, bytes, source) {
  conversionCache.delete(key)
  conversionCache.set(key, { bytes, source })
  while (conversionCache.size > CACHE_LIMIT) {
    const oldest = conversionCache.keys().next().value
    conversionCache.delete(oldest)
  }
}

/**
 * Render one sheet, or one range on it, to a PNG.
 * Optional `hideFilterButtons`, `scale` and `fitToWidth` render options are
 * applied to an in-memory copy of the workbook; the source bytes are never
 * modified.
 * @param {{ctx: any, exec?: any, filePath: string, bytes: Buffer, version: string, extension?: string, sheet?: string, range?: string, dpi?: number, hideFilterButtons?: boolean, scale?: number, fitToWidth?: boolean|number, signal?: AbortSignal}} request
 * @returns {Promise<{png: Buffer, width: number, height: number, sheet?: string, range?: string, dpi: number, missingFonts: string[], renderOptions?: any}>}
 */
export async function renderPng(request) {
  const options = normalizeRenderOptions(request)
  let extension = officeHostExtension(request.extension ?? path.extname(request.filePath))
  const kit = officeKitOf(request.ctx)
  if (kit === undefined || typeof kit.renderImages !== 'function') unavailable(request.ctx, 'rendering')
  let sourceBytes = request.bytes
  let effectiveScale
  let fitToWidthInfo
  if (options !== undefined) {
    if (needsConversion(extension)) {
      const converted = await convertToXlsx({
        ctx: request.ctx,
        exec: request.exec,
        filePath: request.filePath,
        bytes: request.bytes,
        version: request.version,
        signal: request.signal,
      })
      sourceBytes = converted.buffer
      extension = 'xlsx'
    }
    const workbook = openWorkbook(sourceBytes, { filePath: request.filePath })
    if (options.fitToWidth !== undefined) {
      const target = workbook.findSheet(request.sheet)
      if (target === undefined || target.kind !== 'worksheet') {
        fail('INVALID_ARGUMENT', `fitToWidth needs a cell worksheet to measure; ${request.sheet === undefined ? 'the workbook has no worksheet' : `"${request.sheet}" is not one`}`)
      }
      fitToWidthInfo = fitToWidthScale(workbook, target, { pagesWide: options.fitToWidth })
      effectiveScale = fitToWidthInfo.scale
    } else if (options.scale !== undefined) {
      effectiveScale = options.scale
    }
    let anyChanged = false
    for (const sheet of workbook.listSheets()) {
      if (sheet.kind !== 'worksheet') continue
      const doc = workbook.getSheetDoc(sheet)
      const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'worksheet')
      if (root === undefined) continue
      let changed = false
      if (options.hideFilterButtons) {
        for (const filter of children(root, 'autoFilter')) {
          removeChild(root, filter)
          changed = true
        }
      }
      if (effectiveScale !== undefined && applySheetViewZoom(root, effectiveScale)) changed = true
      if (changed) {
        workbook.markSheetDirty(sheet, doc)
        anyChanged = true
      }
    }
    sourceBytes = anyChanged ? workbook.save().buffer : Buffer.from(sourceBytes)
  }
  let result
  try {
    result = await kit.renderImages({
      extension,
      source: sourceOf(path.resolve(request.filePath), sourceBytes, request.version),
      ...(request.sheet === undefined ? {} : { sheet: request.sheet }),
      ...(request.range === undefined ? {} : { range: request.range }),
      dpi: request.dpi ?? 144,
      maxImages: 1,
      maxPixels: MAX_RENDER_PIXELS,
      maxDimension: 8192,
      maxBytes: 32 * 1024 * 1024,
    }, request.signal)
  } catch (error) {
    const code = error instanceof Error ? /** @type {any} */ (error).code : undefined
    if (code === 'unavailable') {
      fail('OFFICE_UNAVAILABLE', `the Office engine could not render "${request.filePath}": ${error instanceof Error ? error.message : String(error)}`, 'Retry; if it persists, render with the office_render tool.', { retryable: true, cause: error })
    }
    fail('VISUAL_FAILED', `cannot render "${request.filePath}": ${error instanceof Error ? error.message : String(error)}`, 'Check the sheet/range name and retry.', {
      cause: error,
      zh: `无法渲染 "${request.filePath}"：${error instanceof Error ? error.message : String(error)}`,
      zhHint: '检查工作表/区域名称后重试。',
    })
  }
  const image = result.images?.[0]
  if (image === undefined) {
    fail('VISUAL_FAILED', `the Office engine returned no image for "${request.filePath}"`, 'The requested sheet or range may be empty.', {
      zh: `Office 引擎没有为 "${request.filePath}" 返回图像`,
      zhHint: '请求的工作表或区域可能为空。',
    })
  }
  return {
    png: Buffer.from(image.png),
    width: image.width,
    height: image.height,
    ...(image.sheet === undefined ? {} : { sheet: image.sheet }),
    ...(image.range === undefined ? {} : { range: image.range }),
    dpi: result.dpi ?? request.dpi ?? 144,
    missingFonts: result.missingFonts ?? [],
    ...(options === undefined ? {} : { renderOptions: describeRenderOptions(options, effectiveScale, fitToWidthInfo) }),
  }
}

function officeFailure(code, action, request, error, hint) {
  const rawCode = error instanceof Error ? /** @type {any} */ (error).code : undefined
  if (rawCode === 'unavailable') {
    fail('OFFICE_UNAVAILABLE', `the Office engine could not ${action} "${request.filePath}": ${error instanceof Error ? error.message : String(error)}`, 'Retry; if it persists, save the workbook as .xlsx in Excel/WPS.', { retryable: true, cause: error })
  }
  fail(code, `cannot ${action} "${request.filePath}": ${error instanceof Error ? error.message : String(error)}`, hint, {
    cause: error,
    zh: `无法${action.startsWith('export') ? '导出' : '重算'} "${request.filePath}"：${error instanceof Error ? error.message : String(error)}`,
    zhHint: action.startsWith('export') ? '检查输出路径和工作簿是否可打开后重试。' : '用 Excel/WPS 打开并重算后另存，或改用 engine:"builtin"。',
  })
}

/**
 * Export a workbook to PDF through the Host Office engine.
 * @param {{ctx: any, exec?: any, filePath: string, bytes: Buffer, version: string, extension?: string, signal?: AbortSignal}} request
 * @returns {Promise<{pdf: Buffer, missingFonts: string[], via: 'convert'|'convertTo'}>}
 */
export async function convertToPdf(request) {
  const extension = officeHostExtension(request.extension ?? path.extname(request.filePath))
  const kit = officeKitOf(request.ctx)
  const source = sourceOf(path.resolve(request.filePath), request.bytes, request.version)
  let pdf
  let missingFonts = []
  let via
  if (kit !== undefined && typeof kit.convert === 'function' && extension !== 'ods') {
    let result
    try {
      result = await kit.convert({
        extension,
        priority: 'foreground',
        source,
      }, request.signal)
    } catch (error) {
      officeFailure('EXPORT_FAILED', 'export PDF for', request, error, 'Check that the workbook opens in Excel/WPS and retry.')
    }
    pdf = Buffer.from(result?.pdf ?? [])
    missingFonts = result?.missingFonts ?? []
    via = 'convert'
  } else if (kit !== undefined && typeof kit.convertTo === 'function') {
    let result
    try {
      result = await kit.convertTo({
        extension,
        format: 'pdf',
        source,
        output: {
          owner: ownerOf(request.exec, 'xlsx-native'),
          name: `${path.basename(request.filePath, path.extname(request.filePath))}.pdf`,
        },
      }, request.signal)
    } catch (error) {
      officeFailure('EXPORT_FAILED', 'export PDF for', request, error, 'Check that the workbook opens in Excel/WPS and retry.')
    }
    try {
      pdf = await fs.readFile(result.path)
    } catch (error) {
      fail('EXPORT_FAILED', `the Office engine reported a PDF for "${request.filePath}" but it could not be read: ${error instanceof Error ? error.message : String(error)}`, 'Retry the export.', { retryable: true, cause: error })
    }
    missingFonts = result.missingFonts ?? []
    via = 'convertTo'
  } else {
    unavailable(request.ctx, 'PDF export')
  }
  if (pdf.length < 5 || pdf.subarray(0, 5).toString('latin1') !== '%PDF-') {
    fail('EXPORT_FAILED', `the Office engine did not return a valid PDF for "${request.filePath}"`, 'Check that the workbook opens in Excel/WPS, or export the PDF manually.')
  }
  return { pdf, missingFonts, via }
}

/**
 * Recalculate a workbook with the Host's LibreOffice engine and return the
 * recalculated package bytes. This is the compatibility route for formulas
 * beyond the built-in 56-function evaluator.
 * @param {{ctx: any, exec?: any, filePath: string, bytes: Buffer, version: string, extension?: string, signal?: AbortSignal}} request
 * @returns {Promise<{buffer: Buffer, missingFonts: string[]}>}
 */
export async function recalculateWithOffice(request) {
  const extension = officeHostExtension(request.extension ?? path.extname(request.filePath))
  const kit = officeKitOf(request.ctx)
  if (kit === undefined || typeof kit.recalculate !== 'function') {
    unavailable(request.ctx, 'LibreOffice recalculation')
  }
  let result
  try {
    result = await kit.recalculate({
      extension,
      format: 'xlsx',
      source: sourceOf(path.resolve(request.filePath), request.bytes, request.version),
      output: {
        owner: ownerOf(request.exec, 'xlsx-native'),
        name: `${path.basename(request.filePath, path.extname(request.filePath))}.recalculated.xlsx`,
      },
    }, request.signal)
  } catch (error) {
    officeFailure('RECALC_FAILED', 'recalculate', request, error, 'Check that the workbook opens in Excel/WPS, or use engine:"builtin".')
  }
  let buffer
  try {
    buffer = await fs.readFile(result.path)
  } catch (error) {
    fail('RECALC_FAILED', `the Office engine reported a recalculated workbook for "${request.filePath}" but it could not be read: ${error instanceof Error ? error.message : String(error)}`, 'Retry, or use engine:"builtin".', { retryable: true, cause: error })
  }
  return { buffer, missingFonts: result.missingFonts ?? [] }
}
