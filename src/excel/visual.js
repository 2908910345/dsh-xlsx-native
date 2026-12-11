/**
 * Visual verification.
 *
 * The Host Office engine renders a worksheet (or a range) to PNG. This module
 * stores that render as a baseline next to the workbook, renders again after a
 * change, and reports exactly what moved:
 *
 * - `render`  — render and return the image path, changing no baseline.
 * - `capture` — render and save the image as the new baseline.
 * - `compare` — render and diff against the baseline; when no baseline exists
 *   the render becomes the baseline and the result says so.
 *
 * Baselines live in `<cwd>/.dsh-xlsx/visual/`, one keyed pair (`.png` + `.json`)
 * per workbook/sheet/range/dpi, so a user can inspect or delete them.
 */

import { createHash } from 'node:crypto'
import { promises as fs } from 'node:fs'
import path from 'node:path'
import { fail } from './errors.js'
import { decodePng, diffOverlayImage, diffPng, encodePng } from './png.js'
import { renderPng } from './office.js'
import { visualDirectory } from './workspace.js'

const SNAPSHOT_KEEP = 20

/**
 * Deterministic baseline key for one view of one workbook.
 * @param {string} filePath
 * @param {string|undefined} sheet
 * @param {string|undefined} range
 * @param {number} dpi
 */
export function visualKey(filePath, sheet, range, dpi) {
  const identity = process.platform === 'win32' ? path.resolve(filePath).toLowerCase() : path.resolve(filePath)
  return createHash('sha256')
    .update(`${identity}|${sheet ?? ''}|${range ?? ''}|${dpi}`)
    .digest('hex')
    .slice(0, 16)
}

async function readIfExists(target) {
  try {
    return await fs.readFile(target)
  } catch {
    return undefined
  }
}

async function pruneSnapshots(directory, key, keep) {
  let entries
  try {
    entries = await fs.readdir(directory)
  } catch {
    return
  }
  const prefix = `${key}-`
  const snapshots = entries
    .filter(name => name.startsWith(prefix) && name.endsWith('.png') && !name.endsWith('.diff.png'))
    .map(name => path.join(directory, name))
  const stats = []
  for (const file of snapshots) {
    try {
      stats.push({ file, mtime: (await fs.stat(file)).mtimeMs })
    } catch { /* skip */ }
  }
  stats.sort((a, b) => b.mtime - a.mtime)
  for (const { file } of stats.slice(keep)) await fs.unlink(file).catch(() => {})
}

/**
 * Render, capture or compare one view.
 * @param {{
 *   ctx: any, exec?: any, cwd: string, filePath: string, bytes: Buffer, version: string,
 *   extension?: string, sheet?: string, range?: string, dpi?: number, action?: string,
 *   signal?: AbortSignal
 * }} request
 */
export async function visualCheck(request) {
  const action = normalizeAction(request.action)
  const dpi = clampDpi(request.dpi)
  const directory = visualDirectory(request.cwd)
  await fs.mkdir(directory, { recursive: true })
  const key = visualKey(request.filePath, request.sheet, request.range, dpi)
  const baselinePng = path.join(directory, `${key}.png`)
  const baselineMeta = path.join(directory, `${key}.json`)

  const rendered = await renderPng({
    ctx: request.ctx,
    exec: request.exec,
    filePath: request.filePath,
    bytes: request.bytes,
    version: request.version,
    extension: request.extension,
    sheet: request.sheet,
    range: request.range,
    dpi,
    signal: request.signal,
  })
  const view = {
    ...(request.sheet === undefined ? {} : { sheet: request.sheet }),
    ...(request.range === undefined ? {} : { range: request.range }),
    dpi,
    width: rendered.width,
    height: rendered.height,
  }
  const currentPath = path.join(directory, `${key}-${request.version}.png`)
  await fs.writeFile(currentPath, rendered.png)
  await pruneSnapshots(directory, key, SNAPSHOT_KEEP)

  if (action === 'render') {
    return {
      ok: true,
      action,
      file: { path: request.filePath, version: request.version },
      view,
      images: { current: currentPath },
      missingFonts: rendered.missingFonts,
    }
  }

  if (action === 'capture') {
    await fs.writeFile(baselinePng, rendered.png)
    const meta = {
      file: request.filePath,
      version: request.version,
      sheet: request.sheet ?? null,
      range: request.range ?? null,
      dpi,
      width: rendered.width,
      height: rendered.height,
      capturedAt: new Date().toISOString(),
    }
    await fs.writeFile(baselineMeta, JSON.stringify(meta, null, 2))
    return {
      ok: true,
      action: 'capture',
      file: { path: request.filePath, version: request.version },
      view,
      baseline: { path: baselinePng, version: request.version, capturedAt: meta.capturedAt },
      images: { current: currentPath, baseline: baselinePng },
      missingFonts: rendered.missingFonts,
    }
  }

  const previous = await readIfExists(baselinePng)
  if (request.expected !== undefined && request.expected !== null && request.expected !== '') {
    // Compare with an author-supplied "expected image" instead of the baseline.
    const expectedPath = path.resolve(request.expected)
    const expectedBytes = await readIfExists(expectedPath)
    if (expectedBytes === undefined) {
      fail('VISUAL_FAILED', `expected image "${expectedPath}" does not exist`, 'Pass a PNG path, or omit expected to compare with the stored baseline.', {
        zh: `期望图 "${expectedPath}" 不存在`,
        zhHint: '传入 PNG 路径，或省略 expected 与已保存的基线比较。',
      })
    }
    let expectedImage
    let currentImage
    try {
      expectedImage = decodePng(expectedBytes)
      currentImage = decodePng(rendered.png)
    } catch (error) {
      fail('VISUAL_FAILED', `cannot decode the expected PNG: ${error instanceof Error ? error.message : String(error)}`, 'Use a non-interlaced 8-bit PNG.', { cause: error })
    }
    const comparison = diffPng(expectedImage, currentImage)
    const overlay = diffOverlayImage(expectedImage, currentImage)
    const diffPath = path.join(directory, `${key}-${request.version}.diff.png`)
    await fs.writeFile(diffPath, encodePng(overlay))
    const result = {
      ok: true,
      action: 'compare',
      file: { path: request.filePath, version: request.version },
      view,
      baseline: null,
      expected: { path: expectedPath, width: expectedImage.width, height: expectedImage.height },
      comparison: {
        identical: comparison.identical,
        changedPixels: comparison.changedPixels,
        changedRatio: comparison.changedRatio,
        bbox: comparison.bbox,
        regions: comparison.regions,
        ...(comparison.dimensionMismatch === true
          ? { dimensionMismatch: true, expectedSize: { width: comparison.widthA, height: comparison.heightA }, currentSize: { width: comparison.widthB, height: comparison.heightB } }
          : {}),
      },
      images: { current: currentPath, expected: expectedPath, diff: diffPath },
      missingFonts: rendered.missingFonts,
    }
    result.message = comparison.identical
      ? 'the render is pixel-identical to the expected image'
      : `the render differs from the expected image: ${comparison.changedPixels} pixel(s), ${(comparison.changedRatio * 100).toFixed(2)}% of the compared area`
    return result
  }
  if (previous === undefined) {
    // No baseline yet: capture it and say so, so the next run can compare.
    await fs.writeFile(baselinePng, rendered.png)
    const meta = {
      file: request.filePath,
      version: request.version,
      sheet: request.sheet ?? null,
      range: request.range ?? null,
      dpi,
      width: rendered.width,
      height: rendered.height,
      capturedAt: new Date().toISOString(),
    }
    await fs.writeFile(baselineMeta, JSON.stringify(meta, null, 2))
    return {
      ok: true,
      action: 'capture',
      capturedBaseline: true,
      file: { path: request.filePath, version: request.version },
      view,
      baseline: { path: baselinePng, version: request.version, capturedAt: meta.capturedAt },
      images: { current: currentPath, baseline: baselinePng },
      note: 'no baseline existed; the current render was captured as the new baseline',
      missingFonts: rendered.missingFonts,
    }
  }

  let meta = null
  try {
    meta = JSON.parse(await fs.readFile(baselineMeta, 'utf8'))
  } catch { /* a missing or torn meta file keeps the comparison usable */ }

  let baselineImage
  let currentImage
  try {
    baselineImage = decodePng(previous)
    currentImage = decodePng(rendered.png)
  } catch (error) {
    fail('VISUAL_FAILED', `cannot decode the rendered PNG: ${error instanceof Error ? error.message : String(error)}`, 'Delete the baseline in .dsh-xlsx/visual and capture again.', { cause: error })
  }
  const comparison = diffPng(baselineImage, currentImage)
  const overlay = diffOverlayImage(baselineImage, currentImage)
  const diffPath = path.join(directory, `${key}-${request.version}.diff.png`)
  await fs.writeFile(diffPath, encodePng(overlay))
  const result = {
    ok: true,
    action: 'compare',
    file: { path: request.filePath, version: request.version },
    view,
    baseline: {
      path: baselinePng,
      ...(meta?.version === undefined ? {} : { version: meta.version }),
      ...(meta?.capturedAt === undefined ? {} : { capturedAt: meta.capturedAt }),
    },
    comparison: {
      identical: comparison.identical,
      changedPixels: comparison.changedPixels,
      changedRatio: comparison.changedRatio,
      bbox: comparison.bbox,
      regions: comparison.regions,
      ...(comparison.dimensionMismatch === true
        ? { dimensionMismatch: true, baselineSize: { width: comparison.widthA, height: comparison.heightA }, currentSize: { width: comparison.widthB, height: comparison.heightB } }
        : {}),
    },
    images: { current: currentPath, baseline: baselinePng, diff: diffPath },
    missingFonts: rendered.missingFonts,
  }
  if (comparison.identical) {
    result.message = 'the render is pixel-identical to the baseline'
  } else {
    const percent = (comparison.changedRatio * 100).toFixed(2)
    result.message = `the render differs from the baseline: ${comparison.changedPixels} pixel(s), ${percent}% of the compared area`
  }
  if (meta?.version !== undefined && meta.version !== request.version) {
    result.baselineVersion = meta.version
  }
  return result
}

/** @param {unknown} action */
function normalizeAction(action) {
  const value = typeof action === 'string' ? action.trim().toLowerCase() : 'compare'
  if (value === '' || value === 'compare' || value === 'diff') return 'compare'
  if (value === 'capture' || value === 'update' || value === 'save') return 'capture'
  if (value === 'render' || value === 'preview') return 'render'
  fail('INVALID_ARGUMENT', `unknown visual action "${action}"; use render, capture or compare`)
}

/** @param {unknown} dpi */
function clampDpi(dpi) {
  const value = Number(dpi ?? 144)
  if (!Number.isFinite(value) || value < 48) return 144
  return Math.min(Math.round(value), 300)
}
