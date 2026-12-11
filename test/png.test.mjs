/**
 * Self-check for src/excel/png.js. Run from the plugin root with:
 *   node test/png.test.mjs
 *
 * Every fixture is built in code, so the test needs no image files: synthetic
 * RGBA gradients for round trips, hand-built PNGs for each colour type and
 * scanline filter, and deliberately damaged buffers for the error paths.
 */

import assert from 'node:assert/strict'
import fs from 'node:fs'
import { deflateSync } from 'node:zlib'
import {
  decodePng,
  encodePng,
  diffPng,
  diffOverlayImage,
  imageSize,
} from '../src/excel/png.js'

const SIGNATURE = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A])
const CHANNELS = { 0: 1, 2: 3, 4: 2, 6: 4 }

/* PNG construction helpers ---------------------------------------------- */

const CRC_TABLE = (() => {
  const table = new Uint32Array(256)
  for (let index = 0; index < 256; index++) {
    let value = index
    for (let bit = 0; bit < 8; bit++) {
      value = value & 1 ? 0xEDB88320 ^ (value >>> 1) : value >>> 1
    }
    table[index] = value >>> 0
  }
  return table
})()

/** CRC-32/ISO-HDLC over one or more byte ranges. */
function crc32(...parts) {
  let crc = 0xFFFFFFFF
  for (const part of parts) {
    for (let index = 0; index < part.length; index++) {
      crc = CRC_TABLE[(crc ^ part[index]) & 0xFF] ^ (crc >>> 8)
    }
  }
  return (crc ^ 0xFFFFFFFF) >>> 0
}

/** One PNG chunk; `badCrc` deliberately corrupts the checksum. */
function chunk(type, data, { badCrc = false } = {}) {
  const typeBytes = Buffer.from(type, 'latin1')
  const header = Buffer.alloc(8)
  header.writeUInt32BE(data.length, 0)
  header.write(type, 4, 'latin1')
  const trailer = Buffer.alloc(4)
  trailer.writeUInt32BE((crc32(typeBytes, data) ^ (badCrc ? 1 : 0)) >>> 0, 0)
  return Buffer.concat([header, data, trailer])
}

/** IHDR payload with the fields this codec cares about. */
function ihdrChunk({ width, height, bitDepth = 8, colorType = 6, interlace = 0 }) {
  const data = Buffer.alloc(13)
  data.writeUInt32BE(width, 0)
  data.writeUInt32BE(height, 4)
  data[8] = bitDepth
  data[9] = colorType
  data[10] = 0
  data[11] = 0
  data[12] = interlace
  return chunk('IHDR', data)
}

function paethPredictor(a, b, c) {
  const p = a + b - c
  const pa = Math.abs(p - a)
  const pb = Math.abs(p - b)
  const pc = Math.abs(p - c)
  if (pa <= pb && pa <= pc) return a
  if (pb <= pc) return b
  return c
}

/** Apply one PNG scanline filter (the inverse of what the decoder must undo). */
function applyFilter(filterType, row, prior, bpp) {
  const output = Buffer.alloc(row.length)
  for (let index = 0; index < row.length; index++) {
    const left = index >= bpp ? row[index - bpp] : 0
    const up = prior[index]
    const upperLeft = index >= bpp ? prior[index - bpp] : 0
    let predictor = 0
    if (filterType === 1) predictor = left
    else if (filterType === 2) predictor = up
    else if (filterType === 3) predictor = (left + up) >>> 1
    else if (filterType === 4) predictor = paethPredictor(left, up, upperLeft)
    output[index] = (row[index] - predictor) & 0xFF
  }
  return output
}

function splitBuffer(buffer, parts) {
  if (parts <= 1) return [buffer]
  const size = Math.max(1, Math.ceil(buffer.length / parts))
  const output = []
  for (let index = 0; index < buffer.length; index += size) {
    output.push(buffer.subarray(index, Math.min(index + size, buffer.length)))
  }
  return output
}

/** Build a PNG around raw, unfiltered pixel samples. */
function buildPng({
  width,
  height,
  colorType,
  samples,
  filters = 0,
  bitDepth = 8,
  interlace = 0,
  trns = null,
  extras = [],
  splitIdat = 1,
}) {
  const channels = CHANNELS[colorType] ?? 1
  const rowBytes = width * channels
  const raw = Buffer.alloc(height * (rowBytes + 1))
  const prior = new Uint8Array(rowBytes)
  for (let y = 0; y < height; y++) {
    const row = samples.subarray(y * rowBytes, (y + 1) * rowBytes)
    const filterType = typeof filters === 'function'
      ? filters(y)
      : Array.isArray(filters) ? filters[y % filters.length] : filters
    raw[y * (rowBytes + 1)] = filterType
    applyFilter(filterType, row, prior, channels).copy(raw, y * (rowBytes + 1) + 1)
    prior.set(row)
  }
  const compressed = deflateSync(raw)
  const chunks = [ihdrChunk({ width, height, bitDepth, colorType, interlace })]
  if (trns !== null) chunks.push(chunk('tRNS', trns))
  for (const part of splitBuffer(compressed, splitIdat)) chunks.push(chunk('IDAT', part))
  for (const extra of extras) chunks.push(extra)
  chunks.push(chunk('IEND', Buffer.alloc(0)))
  return Buffer.concat([SIGNATURE, ...chunks])
}

function trnsGray(value) {
  const data = Buffer.alloc(2)
  data.writeUInt16BE(value, 0)
  return data
}

function trnsRgb(red, green, blue) {
  const data = Buffer.alloc(6)
  data.writeUInt16BE(red, 0)
  data.writeUInt16BE(green, 2)
  data.writeUInt16BE(blue, 4)
  return data
}

/** The RGBA bytes a colour type plus tRNS key should expand to. */
function expandRgba({ width, height, colorType, samples, trns = null }) {
  const channels = CHANNELS[colorType]
  const output = new Uint8Array(width * height * 4)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const source = (y * width + x) * channels
      const target = (y * width + x) * 4
      if (colorType === 0) {
        const gray = samples[source]
        output[target] = gray
        output[target + 1] = gray
        output[target + 2] = gray
        output[target + 3] = trns !== null && trns.gray === gray ? 0 : 255
      } else if (colorType === 2) {
        const red = samples[source]
        const green = samples[source + 1]
        const blue = samples[source + 2]
        output[target] = red
        output[target + 1] = green
        output[target + 2] = blue
        const keyed = trns !== null && trns.red === red && trns.green === green && trns.blue === blue
        output[target + 3] = keyed ? 0 : 255
      } else if (colorType === 4) {
        output[target] = samples[source]
        output[target + 1] = samples[source]
        output[target + 2] = samples[source]
        output[target + 3] = samples[source + 1]
      } else {
        output[target] = samples[source]
        output[target + 1] = samples[source + 1]
        output[target + 2] = samples[source + 2]
        output[target + 3] = samples[source + 3]
      }
    }
  }
  return output
}

function pixelAt(image, x, y) {
  const offset = (y * image.width + x) * 4
  return Array.from(image.data.subarray(offset, offset + 4))
}

/** Deterministic pseudo-random bytes (LCG), so failures reproduce. */
function randomBytes(length, seed) {
  const output = new Uint8Array(length)
  let state = seed >>> 0
  for (let index = 0; index < length; index++) {
    state = (state * 1664525 + 1013904223) >>> 0
    output[index] = state >>> 24
  }
  return output
}

function makeGradient(width, height) {
  const data = new Uint8Array(width * height * 4)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const offset = (y * width + x) * 4
      data[offset] = Math.round((x / Math.max(1, width - 1)) * 255)
      data[offset + 1] = Math.round((y / Math.max(1, height - 1)) * 255)
      data[offset + 2] = (x * 37 + y * 11) & 0xFF
      data[offset + 3] = 255 - ((x + y) % 3) * 40
    }
  }
  return { width, height, data }
}

/** Byte offset of the first chunk of a type, or a thrown Error. */
function findChunkOffset(buffer, type) {
  let offset = SIGNATURE.length
  while (offset + 8 <= buffer.length) {
    const length = buffer.readUInt32BE(offset)
    if (buffer.toString('latin1', offset + 4, offset + 8) === type) return offset
    offset += 12 + length
  }
  throw new Error(`chunk ${type} not found`)
}

/** Run `fn`, require it to throw an Error with a string code, return the code. */
function errorCode(fn, label) {
  try {
    fn()
  } catch (error) {
    assert.ok(error instanceof Error, `${label}: throws an Error`)
    assert.equal(typeof error.code, 'string', `${label}: error carries a code property`)
    return error.code
  }
  return assert.fail(`${label}: expected the call to throw`)
}

/* 1. encode -> decode round trip ----------------------------------------- */

const gradient = makeGradient(3, 2)
const encoded = encodePng(gradient)
assert.ok(Buffer.isBuffer(encoded), 'encodePng returns a Buffer')
assert.equal(encoded.subarray(0, 8).toString('hex'), SIGNATURE.toString('hex'), 'encoded bytes start with the PNG signature')
const decoded = decodePng(encoded)
assert.equal(decoded.width, 3)
assert.equal(decoded.height, 2)
assert.ok(decoded.data instanceof Uint8Array, 'decodePng returns a Uint8Array')
assert.deepEqual(Array.from(decoded.data), Array.from(gradient.data), 'RGBA bytes survive the encode/decode round trip')

/* 2. the smallest possible image ----------------------------------------- */

const single = { width: 1, height: 1, data: Uint8Array.of(12, 34, 56, 78) }
const singleRound = decodePng(encodePng(single))
assert.equal(singleRound.width, 1)
assert.equal(singleRound.height, 1)
assert.deepEqual(Array.from(singleRound.data), [12, 34, 56, 78], 'a 1x1 image round trips')

/* 3. every scanline filter, 0..4 ----------------------------------------- */

const mixedSamples = randomBytes(5 * 4 * 4, 7)
const mixedPng = buildPng({
  width: 5,
  height: 4,
  colorType: 6,
  samples: mixedSamples,
  filters: row => row % 5,
})
assert.deepEqual(
  Array.from(decodePng(mixedPng).data),
  Array.from(mixedSamples),
  'rows filtered with None/Sub/Up/Average/Paeth decode exactly',
)
for (let filterType = 0; filterType <= 4; filterType++) {
  const samples = randomBytes(3 * 2 * 4, 101 + filterType)
  const png = buildPng({ width: 3, height: 2, colorType: 6, samples, filters: filterType })
  assert.deepEqual(
    Array.from(decodePng(png).data),
    Array.from(samples),
    `filter ${filterType} decodes exactly`,
  )
}

/* 4. colour types 0, 2, 4, 6 (with tRNS where it applies) ---------------- */

const graySamples = Uint8Array.of(0, 42, 128, 200, 255, 42, 7, 90, 255, 1)
const grayKey = { gray: 42 }
const grayPng = buildPng({
  width: 5,
  height: 2,
  colorType: 0,
  samples: graySamples,
  filters: [0, 4],
  trns: trnsGray(42),
})
assert.deepEqual(
  Array.from(decodePng(grayPng).data),
  Array.from(expandRgba({ width: 5, height: 2, colorType: 0, samples: graySamples, trns: grayKey })),
  'grey rows expand to RGBA and the tRNS key becomes transparent',
)

const rgbSamples = Uint8Array.of(10, 20, 30, 1, 2, 3, 200, 100, 50, 8, 9, 10, 5, 6, 7, 10, 20, 30)
const rgbPng = buildPng({
  width: 3,
  height: 2,
  colorType: 2,
  samples: rgbSamples,
  filters: [1, 2],
  trns: trnsRgb(10, 20, 30),
})
assert.deepEqual(
  Array.from(decodePng(rgbPng).data),
  Array.from(expandRgba({
    width: 3,
    height: 2,
    colorType: 2,
    samples: rgbSamples,
    trns: { red: 10, green: 20, blue: 30 },
  })),
  'RGB rows expand to RGBA and the tRNS colour becomes transparent',
)

const grayAlphaSamples = randomBytes(4 * 2 * 2, 31)
const grayAlphaPng = buildPng({ width: 4, height: 2, colorType: 4, samples: grayAlphaSamples, filters: 3 })
assert.deepEqual(
  Array.from(decodePng(grayAlphaPng).data),
  Array.from(expandRgba({ width: 4, height: 2, colorType: 4, samples: grayAlphaSamples })),
  'grey+alpha rows expand to RGBA',
)

/* Type 6 split over three IDAT chunks plus ancillary chunks, one of them
   deliberately carrying a bad CRC: ancillary chunks must be ignored. */
const rgbaSamples = randomBytes(3 * 3 * 4, 71)
const rgbaPng = buildPng({
  width: 3,
  height: 3,
  colorType: 6,
  samples: rgbaSamples,
  splitIdat: 3,
  extras: [
    chunk('gAMA', Buffer.from([0x00, 0x00, 0x00, 0x01])),
    chunk('pHYs', Buffer.from([0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x01])),
    chunk('sRGB', Buffer.from([0x00]), { badCrc: true }),
    chunk('tEXt', Buffer.from('Comment\0generated by test/png.test.mjs', 'latin1'), { badCrc: true }),
  ],
})
assert.deepEqual(
  Array.from(decodePng(rgbaPng).data),
  Array.from(rgbaSamples),
  'RGBA data split across IDAT chunks decodes, and ancillary chunks are ignored',
)

/* tRNS on an alpha colour type is not a colour key and must not change pixels. */
const rgbaWithTrns = buildPng({
  width: 2,
  height: 1,
  colorType: 6,
  samples: rgbaSamples.subarray(0, 8),
  trns: trnsRgb(0, 0, 0),
})
assert.deepEqual(Array.from(decodePng(rgbaWithTrns).data), Array.from(rgbaSamples.subarray(0, 8)), 'tRNS is ignored for RGBA')

/* 5. diffPng ------------------------------------------------------------- */

const baseImage = makeGradient(4, 4)
const sameImage = { width: 4, height: 4, data: Uint8Array.from(baseImage.data) }
const sameDiff = diffPng(baseImage, sameImage)
assert.equal(sameDiff.identical, true)
assert.equal(sameDiff.changedPixels, 0)
assert.equal(sameDiff.changedRatio, 0)
assert.equal(sameDiff.bbox, null)
assert.deepEqual(sameDiff.regions, [])
assert.equal(sameDiff.pixelsCompared, 16)
assert.equal(sameDiff.dimensionMismatch, false)

const onePixel = { width: 4, height: 4, data: Uint8Array.from(baseImage.data) }
onePixel.data.set([1, 1, 1, 1], (1 * 4 + 2) * 4)
const oneDiff = diffPng(baseImage, onePixel)
assert.equal(oneDiff.identical, false)
assert.equal(oneDiff.changedPixels, 1)
assert.equal(oneDiff.changedRatio, 1 / 16)
assert.deepEqual(oneDiff.bbox, { x: 2, y: 1, width: 1, height: 1 })
assert.equal(oneDiff.regions.length, 1)
assert.equal(oneDiff.regions[0].pixels, 1)
assert.ok(
  oneDiff.regions[0].x <= 2 && oneDiff.regions[0].y <= 1
  && oneDiff.regions[0].x + oneDiff.regions[0].width >= 3
  && oneDiff.regions[0].y + oneDiff.regions[0].height >= 2,
  'the region rectangle covers the changed pixel',
)

const blockImage = { width: 4, height: 4, data: Uint8Array.from(baseImage.data) }
for (let y = 1; y <= 2; y++) {
  for (let x = 1; x <= 2; x++) blockImage.data.set([9, 9, 9, 9], (y * 4 + x) * 4)
}
const blockDiff = diffPng(baseImage, blockImage)
assert.equal(blockDiff.changedPixels, 4)
assert.deepEqual(blockDiff.bbox, { x: 1, y: 1, width: 2, height: 2 }, 'bbox spans a 2x2 block')

/* Bucket merging: adjacent buckets become one rectangle, vertically too. */
const stripBase = { width: 32, height: 32, data: new Uint8Array(32 * 32 * 4) }
const stripAfter = { width: 32, height: 32, data: new Uint8Array(32 * 32 * 4) }
for (let y = 0; y < 32; y++) {
  for (let x = 0; x < 16; x++) stripAfter.data[(y * 32 + x) * 4] = 200
}
const stripDiff = diffPng(stripBase, stripAfter)
assert.deepEqual(stripDiff.regions, [{ x: 0, y: 0, width: 16, height: 32, pixels: 16 * 32 }], 'vertically adjacent buckets merge into one tall rectangle')
assert.deepEqual(stripDiff.bbox, { x: 0, y: 0, width: 16, height: 32 })

const cornerBase = { width: 32, height: 32, data: new Uint8Array(32 * 32 * 4) }
const cornerAfter = { width: 32, height: 32, data: new Uint8Array(32 * 32 * 4) }
for (let y = 0; y < 32; y++) {
  for (let x = 0; x < 32; x++) {
    if (x < 16 || y < 16) cornerAfter.data[(y * 32 + x) * 4] = 200
  }
}
const cornerDiff = diffPng(cornerBase, cornerAfter)
assert.deepEqual(cornerDiff.regions, [
  { x: 0, y: 0, width: 32, height: 16, pixels: 32 * 16 },
  { x: 0, y: 16, width: 16, height: 16, pixels: 16 * 16 },
], 'an L-shaped change splits into non-overlapping rectangles, largest first')

/* Sizes differ: compare only the overlap, report both sizes. */
const smaller = { width: 2, height: 3, data: new Uint8Array(2 * 3 * 4) }
for (let y = 0; y < 3; y++) {
  for (let x = 0; x < 2; x++) {
    const source = (y * 4 + x) * 4
    smaller.data.set(baseImage.data.subarray(source, source + 4), (y * 2 + x) * 4)
  }
}
smaller.data[0] = 250
const sizeDiff = diffPng(baseImage, smaller)
assert.equal(sizeDiff.identical, false)
assert.equal(sizeDiff.dimensionMismatch, true)
assert.equal(sizeDiff.width, 2)
assert.equal(sizeDiff.height, 3)
assert.equal(sizeDiff.pixelsCompared, 6)
assert.equal(sizeDiff.changedPixels, 1)
assert.equal(sizeDiff.changedRatio, 1 / 6)
assert.equal(sizeDiff.widthA, 4)
assert.equal(sizeDiff.heightA, 4)
assert.equal(sizeDiff.widthB, 2)
assert.equal(sizeDiff.heightB, 3)

/* Tolerance compares each channel, not the RGB sum. */
const nearImage = { width: 4, height: 4, data: Uint8Array.from(baseImage.data) }
nearImage.data.set([baseImage.data[(1 * 4 + 1) * 4] + 5, baseImage.data[(1 * 4 + 1) * 4 + 1], baseImage.data[(1 * 4 + 1) * 4 + 2], baseImage.data[(1 * 4 + 1) * 4 + 3]], (1 * 4 + 1) * 4)
assert.equal(diffPng(baseImage, nearImage, { threshold: 4 }).changedPixels, 1)
assert.equal(diffPng(baseImage, nearImage, { threshold: 5 }).changedPixels, 0)

/* Regions: many isolated changes, capped at 20, and deterministic.
   Changes sit 40 px apart in both axes, so no two share a 16x16 bucket. */
const spreadBase = makeGradient(220, 200)
const spreadAfter = { width: 220, height: 200, data: Uint8Array.from(spreadBase.data) }
for (let row = 0; row < 5; row++) {
  for (let column = 0; column < 5; column++) {
    const x = 8 + column * 40
    const y = 8 + row * 40
    spreadAfter.data.set([0, 0, 0, 0], (y * 220 + x) * 4)
  }
}
const spreadDiff = diffPng(spreadBase, spreadAfter)
assert.equal(spreadDiff.changedPixels, 25)
assert.equal(spreadDiff.regions.length, 20, 'regions are capped at 20')
assert.deepEqual(diffPng(spreadBase, spreadAfter).regions, spreadDiff.regions, 'regions are deterministic')
assert.ok(spreadDiff.regions.every(region => region.pixels >= 1), 'each region reports at least one changed pixel')

/* 6. diffOverlayImage ---------------------------------------------------- */

const overlayBase = { width: 3, height: 2, data: new Uint8Array(3 * 2 * 4) }
for (let y = 0; y < 2; y++) {
  for (let x = 0; x < 3; x++) {
    const offset = (y * 3 + x) * 4
    overlayBase.data[offset] = 5 + x * 10
    overlayBase.data[offset + 1] = 10 + y * 20
    overlayBase.data[offset + 2] = 100
    overlayBase.data[offset + 3] = 200
  }
}
const overlayAfter = { width: 3, height: 2, data: Uint8Array.from(overlayBase.data) }
overlayAfter.data.set([0, 0, 0, 0], (0 * 3 + 1) * 4)
const overlay = diffOverlayImage(overlayBase, overlayAfter)
assert.equal(overlay.width, 3)
assert.equal(overlay.height, 2)
assert.deepEqual(pixelAt(overlay, 1, 0), [255, 0, 0, 255], 'changed pixels are painted solid red')
assert.deepEqual(pixelAt(overlay, 0, 0), [3, 6, 55, 200], 'unchanged pixels are dimmed by the background factor')
assert.deepEqual(pixelAt(overlay, 2, 1), [14, 17, 55, 200], 'untouched pixels keep their alpha')

const fullBackground = diffOverlayImage(overlayBase, overlayAfter, { background: 1 })
assert.deepEqual(pixelAt(fullBackground, 0, 0), [5, 10, 100, 200], 'background:1 leaves the base pixels unchanged')
assert.deepEqual(pixelAt(fullBackground, 1, 0), [255, 0, 0, 255])

const overlayRound = decodePng(encodePng(overlay))
assert.deepEqual(Array.from(overlayRound.data), Array.from(overlay.data), 'the overlay round trips through encode/decode')

/* Union canvas when the sizes differ: extra area is black, overlap is compared. */
const unionBase = { width: 2, height: 2, data: new Uint8Array(2 * 2 * 4).fill(100) }
const unionAfter = { width: 4, height: 3, data: new Uint8Array(4 * 3 * 4).fill(100) }
unionAfter.data.set([0, 0, 0, 0], 0)
const unionOverlay = diffOverlayImage(unionBase, unionAfter)
assert.equal(unionOverlay.width, 4)
assert.equal(unionOverlay.height, 3)
assert.deepEqual(pixelAt(unionOverlay, 0, 0), [255, 0, 0, 255], 'overlap differences are painted red')
assert.deepEqual(pixelAt(unionOverlay, 1, 0), [55, 55, 55, 100], 'overlap pixels come from the base image')
assert.deepEqual(pixelAt(unionOverlay, 2, 0), [0, 0, 0, 0], 'area beyond the base image is black')
assert.deepEqual(pixelAt(unionOverlay, 3, 2), [0, 0, 0, 0], 'area beyond both images is black')
assert.equal(unionOverlay.data.length, 4 * 3 * 4)

/* Overlay tolerance follows diffPng. */
const overlayNear = { width: 3, height: 2, data: Uint8Array.from(overlayBase.data) }
overlayNear.data[0] = overlayBase.data[0] + 3
assert.deepEqual(pixelAt(diffOverlayImage(overlayBase, overlayNear, { threshold: 5 }), 0, 0), [
  Math.round(5 * 0.55), Math.round(10 * 0.55), 55, 200,
], 'a change within the threshold stays dimmed')

/* 7. imageSize ----------------------------------------------------------- */

assert.deepEqual(imageSize(encoded), { width: 3, height: 2 })
assert.deepEqual(imageSize(encodePng(overlay)), { width: 3, height: 2 }, 'imageSize reads an encoded overlay')

/* The packaged 160x96 RGBA fixture is a real PNG produced outside this codec. */
const logoBytes = fs.readFileSync(new URL('./fixtures/logo.png', import.meta.url))
assert.deepEqual(imageSize(logoBytes), { width: 160, height: 96 })
const logo = decodePng(logoBytes)
assert.equal(logo.width, 160)
assert.equal(logo.height, 96)
assert.equal(logo.data.length, 160 * 96 * 4)
const logoRound = decodePng(encodePng(logo))
assert.deepEqual(Array.from(logoRound.data), Array.from(logo.data), 'a real PNG round trips through encode/decode')

/* 8. malformed input ----------------------------------------------------- */

const validPng = encodePng(makeGradient(8, 8))
const corruptIhdr = Buffer.from(validPng)
corruptIhdr[16] ^= 0xFF
assert.equal(errorCode(() => decodePng(corruptIhdr), 'IHDR CRC'), 'PNG_CORRUPT')

const idatOffset = findChunkOffset(validPng, 'IDAT')
const corruptIdat = Buffer.from(validPng)
corruptIdat[idatOffset + 8 + 2] ^= 0xFF
assert.equal(errorCode(() => decodePng(corruptIdat), 'IDAT CRC'), 'PNG_CORRUPT')

const truncatedIdat = validPng.subarray(0, idatOffset + 12)
assert.equal(errorCode(() => decodePng(truncatedIdat), 'truncated IDAT'), 'PNG_CORRUPT')
assert.equal(errorCode(() => decodePng(validPng.subarray(0, validPng.length - 12)), 'missing IEND'), 'PNG_CORRUPT')
assert.equal(errorCode(() => decodePng(Buffer.from('this is not a png')), 'non-PNG bytes'), 'PNG_CORRUPT')
assert.equal(errorCode(() => decodePng(validPng.subarray(0, 3)), 'shorter than the signature'), 'PNG_CORRUPT')
assert.equal(errorCode(() => imageSize(Buffer.from('GIF89a, not a png')), 'imageSize on non-PNG'), 'PNG_CORRUPT')
assert.equal(errorCode(() => decodePng('a string, not bytes'), 'non-binary input'), 'PNG_INVALID')

const palettePng = buildPng({ width: 2, height: 2, colorType: 3, samples: Uint8Array.of(0, 1, 1, 0) })
assert.equal(errorCode(() => decodePng(palettePng), 'palette PNG'), 'PNG_UNSUPPORTED')

const interlacedPng = buildPng({ width: 2, height: 2, colorType: 6, samples: randomBytes(16, 5), interlace: 1 })
assert.equal(errorCode(() => decodePng(interlacedPng), 'interlaced PNG'), 'PNG_UNSUPPORTED')

const deepPng = buildPng({ width: 2, height: 2, colorType: 6, samples: randomBytes(16, 5), bitDepth: 16 })
assert.equal(errorCode(() => decodePng(deepPng), '16-bit PNG'), 'PNG_UNSUPPORTED')

/* Argument validation is a programmer error, not file damage. */
assert.equal(errorCode(() => encodePng({ width: 0, height: 1, data: new Uint8Array(4) }), 'zero width'), 'PNG_INVALID')
assert.equal(errorCode(() => encodePng({ width: 2, height: 2, data: new Uint8Array(4) }), 'short RGBA data'), 'PNG_INVALID')
assert.equal(errorCode(() => encodePng(null), 'null image'), 'PNG_INVALID')
assert.equal(errorCode(() => diffPng({ width: 2, height: 2, data: new Uint8Array(3) }, sameImage), 'bad diff input'), 'PNG_INVALID')
assert.equal(errorCode(() => diffPng(baseImage, baseImage, { threshold: 'x' }), 'bad threshold'), 'PNG_INVALID')
assert.equal(errorCode(() => diffOverlayImage(baseImage, baseImage, { background: 'x' }), 'bad background'), 'PNG_INVALID')

console.log('png codec and diff tests passed')
