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
 *
 * Everything degrades to a structured `OFFICE_UNAVAILABLE` failure when the
 * service is absent (headless SDK embeddings without the Office kit), so the
 * OOXML tools keep working there.
 */

import { promises as fs } from 'node:fs'
import path from 'node:path'
import { fail } from './errors.js'

/** Extensions the Office engine can convert to .xlsx. */
const CONVERTIBLE = new Set(['.xls', '.ods'])

const CACHE_LIMIT = 8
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

/** @param {any} ctx */
export function officeKitOf(ctx) {
  const service = ctx?.get?.('officeKit')
  return typeof service?.convertTo === 'function' ? service : undefined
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
  if (kit === undefined) unavailable(request.ctx, `.${extension} conversion`)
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
 * @param {{ctx: any, exec?: any, filePath: string, bytes: Buffer, version: string, extension?: string, sheet?: string, range?: string, dpi?: number, signal?: AbortSignal}} request
 * @returns {Promise<{png: Buffer, width: number, height: number, sheet?: string, range?: string, dpi: number, missingFonts: string[]}>}
 */
export async function renderPng(request) {
  const extension = normalizeOfficeExtension(request.extension ?? path.extname(request.filePath))
  const kit = officeKitOf(request.ctx)
  if (kit === undefined) unavailable(request.ctx, 'rendering')
  let result
  try {
    result = await kit.renderImages({
      extension,
      source: sourceOf(path.resolve(request.filePath), request.bytes, request.version),
      ...(request.sheet === undefined ? {} : { sheet: request.sheet }),
      ...(request.range === undefined ? {} : { range: request.range }),
      dpi: request.dpi ?? 144,
      maxImages: 1,
      maxPixels: 24_000_000,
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
  }
}
