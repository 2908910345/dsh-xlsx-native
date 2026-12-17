import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { promises as fs } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { performCreate } from '../src/excel/create.js'
import { normalizeRenderOptions, renderPng } from '../src/excel/office.js'
import { encodePng } from '../src/excel/png.js'
import { openWorkbook } from '../src/excel/workbook.js'
import { visualCheck, visualKey } from '../src/excel/visual.js'

const outputRoot = fileURLToPath(new URL('./output', import.meta.url))
const workdir = path.join(outputRoot, `visual-options-${Date.now()}`)
await fs.mkdir(workdir, { recursive: true })

/* source workbook: Wide clamps fitToWidth low, Narrow clamps it at 100 --- */
const sourcePath = path.join(workdir, 'options.xlsx')
const headers = Array.from({ length: 20 }, (_, index) => `H${index + 1}`)
const numbers = Array.from({ length: 20 }, (_, index) => index + 1)
const created = await performCreate({
  filePath: sourcePath,
  overwrite: true,
  sheets: ['Wide', 'Narrow'],
  operations: [
    { op: 'set', sheet: 'Wide', range: 'A1:T2', values: [headers, numbers] },
    { op: 'column', sheet: 'Wide', columns: 'A:T', width: 60 },
    { op: 'autofilter', sheet: 'Wide', range: 'A1:T2' },
    { op: 'pageSetup', sheet: 'Wide', orientation: 'portrait', paperSize: 9 },
    { op: 'set', sheet: 'Narrow', range: 'A1:B2', values: [['k', 'v'], ['a', 1]] },
    { op: 'column', sheet: 'Narrow', columns: 'A:B', width: 10 },
    { op: 'autofilter', sheet: 'Narrow', range: 'A1:B2' },
    { op: 'pageSetup', sheet: 'Narrow', orientation: 'portrait', paperSize: 9 },
  ],
})
assert.equal(created.ok, true, 'fixture workbook created')
const sourceBytes = await fs.readFile(sourcePath)

/* fake Office kit ------------------------------------------------------- */
const basePng = encodePng({ width: 8, height: 6, data: new Uint8Array(8 * 6 * 4).fill(200) })
/** @type {{request: any, bytes: Buffer}[]} */
const renderCalls = []
/** @type {any[]} */
const conversions = []
const fakeKit = {
  async convertTo(request) {
    conversions.push(request)
    const copy = path.join(workdir, `converted-${conversions.length}.xlsx`)
    await fs.writeFile(copy, sourceBytes)
    return { path: copy, bytes: sourceBytes.length, missingFonts: [] }
  },
  async renderImages(request) {
    const source = await request.source.read(new AbortController().signal, 64 * 1024 * 1024)
    const bytes = Buffer.from(source.bytes)
    renderCalls.push({ request, bytes })
    return {
      images: [{ png: basePng, width: 8, height: 6, sheet: request.sheet, range: request.range }],
      pageCount: 1,
      dpi: request.dpi ?? 144,
      missingFonts: [],
    }
  },
}
const ctx = {
  get(name) {
    if (name === 'officeKit') return fakeKit
    return undefined
  },
}

function sheetXml(bytes, sheetName) {
  const workbook = openWorkbook(bytes, { filePath: 'rendered.xlsx' })
  return workbook.sheetText(workbook.findSheet(sheetName))
}

function expectInvalid(fn, label) {
  assert.throws(fn, error => {
    assert.equal(error.code, 'INVALID_ARGUMENT', `${label}: code`)
    assert.ok(typeof error.message === 'string' && error.message.length > 0, `${label}: message`)
    return true
  }, label)
}

async function expectInvalidAsync(promise, label) {
  await assert.rejects(promise, error => {
    assert.equal(error.code, 'INVALID_ARGUMENT', `${label}: code`)
    assert.ok(typeof error.message === 'string' && error.message.length > 0, `${label}: message`)
    return true
  }, label)
}

/* option normalization and validation ----------------------------------- */
assert.equal(normalizeRenderOptions({}), undefined)
assert.equal(normalizeRenderOptions({ hideFilterButtons: false }), undefined)
assert.equal(normalizeRenderOptions({ scale: undefined, fitToWidth: undefined }), undefined)
assert.equal(normalizeRenderOptions({ fitToWidth: false }), undefined)
assert.deepEqual(normalizeRenderOptions({ hideFilterButtons: true }), { hideFilterButtons: true })
assert.deepEqual(normalizeRenderOptions({ scale: 70 }), { hideFilterButtons: false, scale: 70 })
assert.deepEqual(normalizeRenderOptions({ fitToWidth: true }), { hideFilterButtons: false, fitToWidth: 1 })
assert.deepEqual(normalizeRenderOptions({ fitToWidth: 2 }), { hideFilterButtons: false, fitToWidth: 2 })
for (const badScale of [9, 401, 70.5, 0, -10, '70', NaN, Infinity]) {
  expectInvalid(() => normalizeRenderOptions({ scale: badScale }), `scale ${String(badScale)}`)
}
for (const badFit of ['wide', 0, 1.5, 101, -1, {}, []]) {
  expectInvalid(() => normalizeRenderOptions({ fitToWidth: badFit }), `fitToWidth ${JSON.stringify(badFit)}`)
}
for (const badHide of ['yes', 1, 0, {}]) {
  expectInvalid(() => normalizeRenderOptions({ hideFilterButtons: badHide }), `hideFilterButtons ${JSON.stringify(badHide)}`)
}
expectInvalid(() => normalizeRenderOptions({ scale: 80, fitToWidth: true }), 'scale with fitToWidth')
assert.deepEqual(normalizeRenderOptions({ scale: 80, fitToWidth: false }), { hideFilterButtons: false, scale: 80 })

/* baseline keys: default unchanged, option variants distinct ------------- */
const identity = process.platform === 'win32' ? path.resolve(sourcePath).toLowerCase() : path.resolve(sourcePath)
const legacyKey = createHash('sha256').update(`${identity}|Wide||144`).digest('hex').slice(0, 16)
assert.equal(visualKey(sourcePath, 'Wide', undefined, 144), legacyKey, 'four-argument key is unchanged')
assert.equal(visualKey(sourcePath, 'Wide', undefined, 144, {}), legacyKey)
assert.equal(visualKey(sourcePath, 'Wide', undefined, 144, { hideFilterButtons: false }), legacyKey)
assert.equal(visualKey(sourcePath, 'Wide', undefined, 144, { fitToWidth: false }), legacyKey)
expectInvalid(() => visualKey(sourcePath, 'Wide', undefined, 144, { scale: 5 }), 'visualKey invalid scale')
const variantKeys = {
  default: legacyKey,
  hide: visualKey(sourcePath, 'Wide', undefined, 144, { hideFilterButtons: true }),
  scale: visualKey(sourcePath, 'Wide', undefined, 144, { scale: 80 }),
  fit: visualKey(sourcePath, 'Wide', undefined, 144, { fitToWidth: true }),
  fit2: visualKey(sourcePath, 'Wide', undefined, 144, { fitToWidth: 2 }),
  combo: visualKey(sourcePath, 'Wide', undefined, 144, { hideFilterButtons: true, scale: 80 }),
}
assert.equal(new Set(Object.values(variantKeys)).size, Object.keys(variantKeys).length, 'every option variant has a distinct key')

/* default render forwards the original bytes and keeps autoFilter -------- */
renderCalls.length = 0
const defaultRendered = await renderPng({ ctx, filePath: sourcePath, bytes: sourceBytes, version: 'v-default', sheet: 'Wide', dpi: 96 })
assert.equal(renderCalls.length, 1)
const defaultBytes = renderCalls[0].bytes
assert.ok(defaultBytes.equals(sourceBytes), 'default render passes the source bytes through untouched')
assert.equal(defaultRendered.renderOptions, undefined, 'default render adds no renderOptions')
assert.match(sheetXml(defaultBytes, 'Wide'), /<autoFilter\b/u, 'default render keeps autoFilter')
assert.doesNotMatch(sheetXml(defaultBytes, 'Wide'), /zoomScale/u, 'default render writes no zoomScale')

/* hideFilterButtons removes autoFilter from the in-memory bytes ----------- */
renderCalls.length = 0
const hidden = await visualCheck({
  ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-hide',
  sheet: 'Wide', action: 'render', layout: false, hideFilterButtons: true,
})
assert.equal(hidden.ok, true)
assert.equal(hidden.renderOptions.hideFilterButtons, true)
assert.equal(hidden.renderOptions.scale, undefined)
assert.equal(renderCalls.length, 1)
const hiddenBytes = renderCalls[0].bytes
assert.ok(!hiddenBytes.equals(sourceBytes), 'hidden-filter render uses a modified in-memory copy')
for (const name of ['Wide', 'Narrow']) {
  const xml = sheetXml(hiddenBytes, name)
  assert.doesNotMatch(xml, /<autoFilter\b/u, `${name}: autoFilter removed`)
  assert.doesNotMatch(xml, /zoomScale/u, `${name}: no zoom without a zoom option`)
}
assert.match(sheetXml(hiddenBytes, 'Wide'), /H20/u, 'cell content survives the filter removal')
assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes), 'source workbook bytes are unchanged after hideFilterButtons')

/* scale sets zoomScale/zoomScaleNormal in rendered bytes ----------------- */
renderCalls.length = 0
const scaled = await visualCheck({
  ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-scale',
  sheet: 'Wide', action: 'render', layout: false, scale: 70,
})
assert.equal(scaled.ok, true)
assert.deepEqual(scaled.renderOptions, { hideFilterButtons: false, scale: 70, scaleSource: 'scale' })
const scaledBytes = renderCalls.at(-1).bytes
for (const name of ['Wide', 'Narrow']) {
  const xml = sheetXml(scaledBytes, name)
  assert.match(xml, /<sheetView\b[^>]*zoomScale="70"/u, `${name}: zoomScale 70`)
  assert.match(xml, /<sheetView\b[^>]*zoomScaleNormal="70"/u, `${name}: zoomScaleNormal 70`)
  assert.match(xml, /<autoFilter\b/u, `${name}: autoFilter kept with scale`)
}
assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes), 'source workbook bytes are unchanged after scale')

renderCalls.length = 0
const directScale = await renderPng({
  ctx, filePath: sourcePath, bytes: sourceBytes, version: 'v-scale-direct',
  sheet: 'Narrow', dpi: 96, scale: 125, hideFilterButtons: true,
})
assert.deepEqual(directScale.renderOptions, { hideFilterButtons: true, scale: 125, scaleSource: 'scale' })
assert.match(sheetXml(renderCalls.at(-1).bytes, 'Wide'), /zoomScale="125"/u)
assert.doesNotMatch(sheetXml(renderCalls.at(-1).bytes, 'Wide'), /<autoFilter\b/u)
assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes))

/* invalid options fail with INVALID_ARGUMENT in renderPng/visualCheck ----- */
renderCalls.length = 0
for (const bad of [{ scale: 9 }, { scale: 401 }, { scale: 70.5 }, { scale: '70' }, { fitToWidth: 0 }, { fitToWidth: 'wide' }, { hideFilterButtons: 'yes' }, { scale: 70, fitToWidth: true }]) {
  await expectInvalidAsync(renderPng({ ctx, filePath: sourcePath, bytes: sourceBytes, version: 'v-bad', sheet: 'Wide', ...bad }), `renderPng ${JSON.stringify(bad)}`)
  await expectInvalidAsync(visualCheck({ ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-bad', sheet: 'Wide', action: 'render', layout: false, ...bad }), `visualCheck ${JSON.stringify(bad)}`)
}
await expectInvalidAsync(visualCheck({ ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-bad-pages', sheet: 'Wide', pages: true, scale: 5 }), 'pages invalid scale')
assert.equal(renderCalls.length, 0, 'invalid options never reach the Office kit')
assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes))

/* fitToWidth computes a clamped view zoom -------------------------------- */
renderCalls.length = 0
const fitted = await visualCheck({
  ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-fit',
  sheet: 'Wide', action: 'render', layout: false, fitToWidth: true,
})
assert.equal(fitted.ok, true)
assert.equal(fitted.renderOptions.hideFilterButtons, false)
assert.equal(fitted.renderOptions.fitToWidth, 1)
assert.equal(fitted.renderOptions.scaleSource, 'fitToWidth')
assert.equal(fitted.renderOptions.scale, 10, 'fitToWidth scale is clamped to 10%')
assert.equal(fitted.renderOptions.fitToWidthInfo.clamped, true)
assert.ok(fitted.renderOptions.fitToWidthInfo.rawScale < 10, 'raw width ratio is below the 10% clamp')
assert.equal(fitted.renderOptions.fitToWidthInfo.usedRange, 'A1:T2')
const fittedBytes = renderCalls.at(-1).bytes
assert.ok(!fittedBytes.equals(defaultBytes), 'fitToWidth render bytes differ from the default render')
const fittedXml = sheetXml(fittedBytes, 'Wide')
assert.match(fittedXml, /zoomScale="10"/u)
assert.match(fittedXml, /zoomScaleNormal="10"/u)
assert.match(fittedXml, /<autoFilter\b/u, 'fitToWidth alone keeps autoFilter')
assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes), 'source workbook bytes are unchanged after fitToWidth')

renderCalls.length = 0
const fittedTwoPages = await visualCheck({
  ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-fit2',
  sheet: 'Wide', action: 'render', layout: false, fitToWidth: 2,
})
assert.equal(fittedTwoPages.renderOptions.fitToWidth, 2)
assert.equal(fittedTwoPages.renderOptions.scaleSource, 'fitToWidth')
assert.equal(fittedTwoPages.renderOptions.fitToWidthInfo.clamped, false)
assert.equal(fittedTwoPages.renderOptions.fitToWidthInfo.pagesWide, 2)
assert.equal(fittedTwoPages.renderOptions.scale, 16, 'two pages wide allows twice the width')
assert.match(sheetXml(renderCalls.at(-1).bytes, 'Wide'), /zoomScale="16"/u)

renderCalls.length = 0
const narrowFit = await visualCheck({
  ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes, version: 'v-fit-narrow',
  sheet: 'Narrow', action: 'render', layout: false, fitToWidth: true,
})
assert.equal(narrowFit.renderOptions.scale, 100, 'fitToWidth never enlarges past 100%')
assert.equal(narrowFit.renderOptions.fitToWidthInfo.clamped, true)
assert.ok(narrowFit.renderOptions.fitToWidthInfo.rawScale > 100)
assert.match(sheetXml(renderCalls.at(-1).bytes, 'Narrow'), /zoomScale="100"/u)

/* capture/compare use distinct baselines per option variant --------------- */
const baseRequest = { ctx, cwd: workdir, filePath: sourcePath, bytes: sourceBytes }
renderCalls.length = 0
const defaultCapture = await visualCheck({ ...baseRequest, version: 'v-cap-default', sheet: 'Wide', action: 'capture', layout: false })
assert.equal(defaultCapture.action, 'capture')
assert.equal(defaultCapture.renderOptions, undefined)
assert.equal(path.basename(defaultCapture.baseline.path), `${variantKeys.default}.png`)
const scaleCapture = await visualCheck({ ...baseRequest, version: 'v-cap-scale', sheet: 'Wide', action: 'capture', layout: false, scale: 80 })
assert.equal(scaleCapture.renderOptions.scale, 80)
assert.equal(path.basename(scaleCapture.baseline.path), `${variantKeys.scale}.png`)
assert.notEqual(scaleCapture.baseline.path, defaultCapture.baseline.path)
const hideCapture = await visualCheck({ ...baseRequest, version: 'v-cap-hide', sheet: 'Wide', action: 'capture', layout: false, hideFilterButtons: true })
assert.equal(hideCapture.renderOptions.hideFilterButtons, true)
assert.equal(path.basename(hideCapture.baseline.path), `${variantKeys.hide}.png`)
const fitCapture = await visualCheck({ ...baseRequest, version: 'v-cap-fit', sheet: 'Wide', action: 'capture', layout: false, fitToWidth: true })
assert.equal(fitCapture.renderOptions.scale, 10)
assert.equal(path.basename(fitCapture.baseline.path), `${variantKeys.fit}.png`)
assert.ok(new Set([defaultCapture, scaleCapture, hideCapture, fitCapture].map(item => item.baseline.path)).size === 4, 'four distinct baseline files')

const comparedDefault = await visualCheck({ ...baseRequest, version: 'v-cmp-default', sheet: 'Wide', action: 'compare', layout: false })
assert.equal(comparedDefault.action, 'compare')
assert.equal(comparedDefault.comparison.identical, true, 'default compare still matches its default baseline')
assert.equal(comparedDefault.capturedBaseline, undefined)
const comparedNewVariant = await visualCheck({ ...baseRequest, version: 'v-cmp-scale', sheet: 'Wide', action: 'compare', layout: false, scale: 55 })
assert.equal(comparedNewVariant.capturedBaseline, true, 'an unseen option variant captures its own baseline')
assert.notEqual(comparedNewVariant.baseline.path, defaultCapture.baseline.path)
assert.equal(comparedNewVariant.renderOptions.scale, 55)
const comparedAgain = await visualCheck({ ...baseRequest, version: 'v-cmp-default-2', sheet: 'Wide', action: 'compare', layout: false })
assert.equal(comparedAgain.comparison.identical, true, 'the default baseline was not overwritten by option variants')

/* paginated previews accept options and validate them --------------------- */
renderCalls.length = 0
const pages = await visualCheck({ ...baseRequest, version: 'v-pages', sheet: 'Wide', pages: true, maxPages: 2, dpi: 96, layout: false, scale: 60 })
assert.equal(pages.ok, true)
assert.equal(pages.action, 'pages')
assert.equal(pages.pages.length, 2)
assert.equal(pages.renderOptions.scale, 60)
assert.equal(pages.renderOptions.hideFilterButtons, false)
assert.equal(renderCalls.length, 2)
for (const call of renderCalls) {
  assert.equal(call.request.range, pages.pages[renderCalls.indexOf(call)].range)
  const xml = sheetXml(call.bytes, 'Wide')
  assert.match(xml, /zoomScale="60"/u)
  assert.match(xml, /<autoFilter\b/u)
}
renderCalls.length = 0
const pagesHidden = await visualCheck({ ...baseRequest, version: 'v-pages-hide', sheet: 'Wide', pages: true, maxPages: 1, dpi: 96, layout: false, hideFilterButtons: true, fitToWidth: true })
assert.equal(pagesHidden.renderOptions.hideFilterButtons, true)
assert.equal(pagesHidden.renderOptions.scale, 10)
assert.equal(pagesHidden.renderOptions.scaleSource, 'fitToWidth')
const pageXml = sheetXml(renderCalls[0].bytes, 'Wide')
assert.match(pageXml, /zoomScale="10"/u)
assert.doesNotMatch(pageXml, /<autoFilter\b/u)
assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes))

/* legacy .xls input: convert first, then transform the in-memory copy ----- */
const legacyPath = path.join(workdir, 'legacy.xls')
const legacyBytes = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3])
await fs.writeFile(legacyPath, legacyBytes)
renderCalls.length = 0
const conversionCount = conversions.length
const legacyRendered = await visualCheck({
  ctx, cwd: workdir, filePath: legacyPath, bytes: legacyBytes, version: 'v-legacy',
  sheet: 'Wide', action: 'render', layout: false, hideFilterButtons: true, scale: 75,
})
assert.equal(legacyRendered.ok, true)
assert.equal(legacyRendered.renderOptions.hideFilterButtons, true)
assert.equal(legacyRendered.renderOptions.scale, 75)
assert.ok(conversions.length > conversionCount, 'legacy input was converted before transformation')
const legacyCall = renderCalls.at(-1)
assert.equal(legacyCall.request.extension, 'xlsx')
const legacyXml = sheetXml(legacyCall.bytes, 'Wide')
assert.match(legacyXml, /zoomScale="75"/u)
assert.doesNotMatch(legacyXml, /<autoFilter\b/u)
assert.ok((await fs.readFile(legacyPath)).equals(legacyBytes), 'legacy source bytes are unchanged')

assert.ok((await fs.readFile(sourcePath)).equals(sourceBytes), 'source workbook bytes remain unchanged at the end')
console.log('visual render option tests passed')
