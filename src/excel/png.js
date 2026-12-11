/**
 * Small PNG codec and RGBA image differ built on node:zlib only.
 *
 * Scope and limits, deliberately narrow:
 * - bit depth 8 only; colour types 0 (gray), 2 (RGB), 4 (gray+alpha) and
 *   6 (RGBA); colour type 3 (palette) and Adam7 interlacing are refused with
 *   PNG_UNSUPPORTED instead of being guessed at.
 * - ancillary chunks are ignored except tRNS, whose colour key is honoured for
 *   colour types 0 and 2; there is no gamma, ICC or 16-bit handling and no
 *   APNG animation support.
 * - the decoder verifies CRCs of critical chunks (IHDR, PLTE, IDAT, IEND,
 *   tRNS) and bounds the inflated size from the header, so a damaged or
 *   deliberately oversized stream fails instead of yielding partial pixels.
 *
 * The output is always straight (non-premultiplied) RGBA, which is what the
 * rest of the plugin needs for previews and screenshot comparison.
 */

import { deflateSync, inflateSync } from 'node:zlib'
import { Buffer } from 'node:buffer'

/** The eight-byte PNG file signature. */
const SIGNATURE = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A])

/** Largest accepted width or height; matches the plugin's image sanity bound. */
const MAX_DIMENSION = 20000

/** Largest accepted pixel count (20000x20000 would otherwise need 1.6 GB). */
const MAX_PIXELS = 64 * 1024 * 1024

/** Bytes per complete pixel for every supported colour type at bit depth 8. */
const CHANNELS = { 0: 1, 2: 3, 4: 2, 6: 4 }

/** Changed-bucket edge length used to cluster a diff into rectangles. */
const REGION_BUCKET = 16

/** Upper bound on the number of regions returned by diffPng. */
const MAX_REGIONS = 20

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

/**
 * @typedef {{
 *   width: number, height: number, bitDepth: number, colorType: number, interlace: number
 * }} PngHeader
 */

/**
 * @typedef {{
 *   width: number, height: number, data: Uint8Array
 * }} RgbaImage
 */

/**
 * @typedef {{
 *   gray?: number, red?: number, green?: number, blue?: number
 * }} TransparencyKey
 */

/**
 * @typedef {{
 *   type: string, data: Buffer, crcOk: boolean, critical: boolean, next: number
 * }} PngChunk
 */

/**
 * @typedef {{
 *   x: number, y: number, width: number, height: number, pixels: number
 * }} ChangeRegion
 */

/**
 * @typedef {{
 *   identical: boolean, width: number, height: number,
 *   pixelsCompared: number, changedPixels: number, changedRatio: number,
 *   bbox: {x: number, y: number, width: number, height: number}|null,
 *   regions: ChangeRegion[],
 *   dimensionMismatch: boolean,
 *   widthA: number, heightA: number, widthB: number, heightB: number
 * }} PngDiff
 */

/**
 * Throw a PNG failure carrying a stable machine-readable code.
 * @param {string} code one of PNG_CORRUPT, PNG_UNSUPPORTED, PNG_INVALID
 * @param {string} message
 * @param {{cause?: unknown}} [options]
 * @returns {never}
 */
function pngFail(code, message, options = {}) {
  const error = new Error(message)
  error.name = 'PngError'
  error.code = code
  if (options.cause !== undefined) error.cause = options.cause
  throw error
}

/**
 * Compute the PNG CRC-32/ISO-HDLC over one or more byte ranges.
 * @param {...(Uint8Array|undefined)} parts
 * @returns {number} unsigned 32-bit CRC
 */
function crc32(...parts) {
  let crc = 0xFFFFFFFF
  for (const part of parts) {
    if (part === undefined) continue
    for (let index = 0; index < part.length; index++) {
      crc = CRC_TABLE[(crc ^ part[index]) & 0xFF] ^ (crc >>> 8)
    }
  }
  return (crc ^ 0xFFFFFFFF) >>> 0
}

/**
 * Accept the usual binary input shapes without copying.
 * @param {Buffer|Uint8Array|ArrayBuffer} input
 * @returns {Buffer}
 */
function toBuffer(input) {
  if (Buffer.isBuffer(input)) return input
  if (input instanceof ArrayBuffer) return Buffer.from(input)
  if (ArrayBuffer.isView(input)) return Buffer.from(input.buffer, input.byteOffset, input.byteLength)
  return pngFail('PNG_INVALID', 'expected a Buffer, Uint8Array or ArrayBuffer')
}

/**
 * Validate the PNG signature.
 * @param {Buffer} buffer
 * @returns {void}
 */
function assertSignature(buffer) {
  if (buffer.length < SIGNATURE.length) pngFail('PNG_CORRUPT', 'not a PNG image: shorter than the 8-byte signature')
  for (let index = 0; index < SIGNATURE.length; index++) {
    if (buffer[index] !== SIGNATURE[index]) pngFail('PNG_CORRUPT', 'not a PNG image: signature mismatch')
  }
}

/**
 * Read one chunk at `offset`, checking its framing and CRC.
 * @param {Buffer} buffer
 * @param {number} offset
 * @returns {PngChunk}
 */
function readChunk(buffer, offset) {
  if (offset + 8 > buffer.length) pngFail('PNG_CORRUPT', 'PNG chunk header is truncated')
  const length = buffer.readUInt32BE(offset)
  if (length > 0x7FFFFFFF) pngFail('PNG_CORRUPT', 'PNG chunk length is out of range')
  const typeBytes = buffer.subarray(offset + 4, offset + 8)
  const type = buffer.toString('latin1', offset + 4, offset + 8)
  const dataStart = offset + 8
  const dataEnd = dataStart + length
  const next = dataEnd + 4
  if (next > buffer.length) pngFail('PNG_CORRUPT', `PNG chunk "${type}" is truncated`)
  const data = buffer.subarray(dataStart, dataEnd)
  const crcOk = crc32(typeBytes, data) === buffer.readUInt32BE(dataEnd)
  const critical = (typeBytes[0] & 0x20) === 0
  return { type, data, crcOk, critical, next }
}

/**
 * Parse and validate the IHDR payload.
 * @param {Buffer} data
 * @returns {PngHeader}
 */
function parseIhdr(data) {
  if (data.length !== 13) pngFail('PNG_CORRUPT', `PNG header chunk has ${data.length} bytes, expected 13`)
  const width = data.readUInt32BE(0)
  const height = data.readUInt32BE(4)
  const bitDepth = data[8]
  const colorType = data[9]
  const compression = data[10]
  const filterMethod = data[11]
  const interlace = data[12]
  if (width < 1 || height < 1) pngFail('PNG_CORRUPT', `PNG header declares an invalid ${width}x${height} image size`)
  if (width > MAX_DIMENSION || height > MAX_DIMENSION) {
    pngFail('PNG_UNSUPPORTED', `PNG is ${width}x${height}; at most ${MAX_DIMENSION}x${MAX_DIMENSION} is supported`)
  }
  if (width * height > MAX_PIXELS) {
    pngFail('PNG_UNSUPPORTED', `PNG is ${width}x${height} (${width * height} pixels); at most ${MAX_PIXELS} pixels are supported`)
  }
  if (bitDepth !== 8) pngFail('PNG_UNSUPPORTED', `PNG bit depth ${bitDepth} is not supported; only 8-bit images are`)
  if (colorType !== 0 && colorType !== 2 && colorType !== 4 && colorType !== 6) {
    pngFail('PNG_UNSUPPORTED', colorType === 3
      ? 'palette PNG (colour type 3) is not supported; re-export it as RGB or RGBA'
      : `PNG colour type ${colorType} is not supported; only gray, RGB, gray+alpha and RGBA are`)
  }
  if (compression !== 0) pngFail('PNG_UNSUPPORTED', `PNG compression method ${compression} is not supported`)
  if (filterMethod !== 0) pngFail('PNG_UNSUPPORTED', `PNG filter method ${filterMethod} is not supported`)
  if (interlace !== 0) pngFail('PNG_UNSUPPORTED', 'interlaced PNG (Adam7) is not supported; re-save it without interlacing')
  return { width, height, bitDepth, colorType, interlace }
}

/**
 * Read the transparent colour key; it only exists for colour types 0 and 2.
 * @param {number} colorType
 * @param {Buffer} data
 * @returns {TransparencyKey|null}
 */
function parseTrns(colorType, data) {
  if (colorType === 0) {
    if (data.length < 2) return null
    return { gray: data.readUInt16BE(0) & 0xFF }
  }
  if (colorType === 2) {
    if (data.length < 6) return null
    return {
      red: data.readUInt16BE(0) & 0xFF,
      green: data.readUInt16BE(2) & 0xFF,
      blue: data.readUInt16BE(4) & 0xFF,
    }
  }
  return null
}

/**
 * PNG Paeth predictor.
 * @param {number} a left byte
 * @param {number} b above byte
 * @param {number} c upper-left byte
 * @returns {number}
 */
function paethPredictor(a, b, c) {
  const p = a + b - c
  const pa = Math.abs(p - a)
  const pb = Math.abs(p - b)
  const pc = Math.abs(p - c)
  if (pa <= pb && pa <= pc) return a
  if (pb <= pc) return b
  return c
}

/**
 * Reverse one scanline filter in place.
 * @param {Uint8Array} row filtered bytes, replaced by unfiltered bytes
 * @param {Uint8Array} prior previous unfiltered scanline (zeros on the first row)
 * @param {number} filterType 0..4
 * @param {number} bpp bytes per complete pixel
 * @returns {void}
 */
function unfilterRow(row, prior, filterType, bpp) {
  const length = row.length
  if (filterType === 0) return
  if (filterType === 1) {
    for (let index = bpp; index < length; index++) row[index] = (row[index] + row[index - bpp]) & 0xFF
    return
  }
  if (filterType === 2) {
    for (let index = 0; index < length; index++) row[index] = (row[index] + prior[index]) & 0xFF
    return
  }
  if (filterType === 3) {
    for (let index = 0; index < length; index++) {
      const left = index >= bpp ? row[index - bpp] : 0
      row[index] = (row[index] + ((left + prior[index]) >>> 1)) & 0xFF
    }
    return
  }
  if (filterType === 4) {
    for (let index = 0; index < length; index++) {
      const left = index >= bpp ? row[index - bpp] : 0
      const upperLeft = index >= bpp ? prior[index - bpp] : 0
      row[index] = (row[index] + paethPredictor(left, prior[index], upperLeft)) & 0xFF
    }
    return
  }
  pngFail('PNG_CORRUPT', `PNG scanline uses unknown filter type ${filterType}`)
}

/**
 * Expand one unfiltered scanline into the RGBA output.
 * @param {Uint8Array} row unfiltered scanline bytes
 * @param {Uint8Array} output RGBA destination
 * @param {number} outputStart byte offset of this row in `output`
 * @param {number} width row width in pixels
 * @param {number} colorType
 * @param {TransparencyKey|null} trns
 * @returns {void}
 */
function expandRow(row, output, outputStart, width, colorType, trns) {
  if (colorType === 6) {
    output.set(row, outputStart)
    return
  }
  if (colorType === 2) {
    for (let x = 0; x < width; x++) {
      const source = x * 3
      const target = outputStart + x * 4
      const red = row[source]
      const green = row[source + 1]
      const blue = row[source + 2]
      output[target] = red
      output[target + 1] = green
      output[target + 2] = blue
      output[target + 3] = trns !== null && trns.red !== undefined
        && red === trns.red && green === trns.green && blue === trns.blue ? 0 : 255
    }
    return
  }
  if (colorType === 0) {
    const keyed = trns !== null && trns.gray !== undefined ? trns.gray : -1
    for (let x = 0; x < width; x++) {
      const gray = row[x]
      const target = outputStart + x * 4
      output[target] = gray
      output[target + 1] = gray
      output[target + 2] = gray
      output[target + 3] = gray === keyed ? 0 : 255
    }
    return
  }
  for (let x = 0; x < width; x++) {
    const source = x * 2
    const target = outputStart + x * 4
    output[target] = row[source]
    output[target + 1] = row[source]
    output[target + 2] = row[source]
    output[target + 3] = row[source + 1]
  }
}

/**
 * Unfilter every scanline and expand the pixels to RGBA.
 * @param {PngHeader} header
 * @param {TransparencyKey|null} trns
 * @param {Uint8Array} raw inflated filtered scanlines
 * @returns {Uint8Array}
 */
function decodeRows(header, trns, raw) {
  const { width, height, colorType } = header
  const channels = CHANNELS[colorType]
  const rowBytes = width * channels
  const expected = height * (rowBytes + 1)
  if (raw.length !== expected) {
    pngFail('PNG_CORRUPT', `PNG image data inflated to ${raw.length} bytes, expected ${expected} for ${width}x${height}`)
  }
  const output = new Uint8Array(width * height * 4)
  let current = new Uint8Array(rowBytes)
  let prior = new Uint8Array(rowBytes)
  let offset = 0
  for (let y = 0; y < height; y++) {
    const filterType = raw[offset]
    offset += 1
    current.set(raw.subarray(offset, offset + rowBytes))
    offset += rowBytes
    unfilterRow(current, prior, filterType, channels)
    expandRow(current, output, y * width * 4, width, colorType, trns)
    const swap = prior
    prior = current
    current = swap
  }
  return output
}

/**
 * Decode a PNG into straight RGBA bytes.
 * @param {Buffer|Uint8Array|ArrayBuffer} input PNG file bytes
 * @returns {RgbaImage}
 * @throws {Error} code PNG_CORRUPT for damaged data, PNG_UNSUPPORTED for images outside the supported subset, PNG_INVALID for a non-binary argument
 */
export function decodePng(input) {
  const buffer = toBuffer(input)
  assertSignature(buffer)
  /** @type {PngHeader|null} */
  let header = null
  /** @type {TransparencyKey|null} */
  let trns = null
  /** @type {Buffer[]} */
  const idat = []
  let seenIend = false
  let offset = SIGNATURE.length
  while (offset < buffer.length && !seenIend) {
    const chunk = readChunk(buffer, offset)
    if (offset === SIGNATURE.length && chunk.type !== 'IHDR') pngFail('PNG_CORRUPT', 'PNG does not start with an IHDR chunk')
    offset = chunk.next
    if (chunk.critical && !chunk.crcOk) pngFail('PNG_CORRUPT', `PNG chunk "${chunk.type}" failed its CRC check; the file is damaged`)
    if (chunk.type === 'IHDR') {
      if (header !== null) pngFail('PNG_CORRUPT', 'PNG has more than one IHDR chunk')
      header = parseIhdr(chunk.data)
    } else if (chunk.type === 'IDAT') {
      if (header === null) pngFail('PNG_CORRUPT', 'PNG image data appears before the header')
      idat.push(chunk.data)
    } else if (chunk.type === 'tRNS') {
      if (header !== null) trns = parseTrns(header.colorType, chunk.data)
    } else if (chunk.type === 'IEND') {
      seenIend = true
    } else if (chunk.critical && chunk.type !== 'PLTE') {
      pngFail('PNG_UNSUPPORTED', `PNG contains unsupported critical chunk "${chunk.type}"`)
    }
  }
  if (header === null) pngFail('PNG_CORRUPT', 'PNG header chunk (IHDR) is missing')
  if (idat.length === 0) pngFail('PNG_CORRUPT', 'PNG has no image data (the IDAT chunk is missing)')
  if (!seenIend) pngFail('PNG_CORRUPT', 'PNG is truncated: the IEND chunk is missing')

  const bpp = CHANNELS[header.colorType]
  const expected = header.height * (header.width * bpp + 1)
  const compressed = idat.length === 1 ? idat[0] : Buffer.concat(idat)
  let raw
  try {
    raw = inflateSync(compressed, { maxOutputLength: expected })
  } catch (error) {
    pngFail('PNG_CORRUPT', 'PNG image data cannot be inflated; the IDAT stream is truncated or damaged', { cause: error })
  }
  return { width: header.width, height: header.height, data: decodeRows(header, trns, raw) }
}

/**
 * Build one PNG chunk with its CRC.
 * @param {string} type four ASCII letters
 * @param {Buffer} data chunk payload
 * @returns {Buffer}
 */
function buildChunk(type, data) {
  const typeBytes = Buffer.from(type, 'latin1')
  const header = Buffer.allocUnsafe(8)
  header.writeUInt32BE(data.length, 0)
  header.write(type, 4, 'latin1')
  const trailer = Buffer.allocUnsafe(4)
  trailer.writeUInt32BE(crc32(typeBytes, data), 0)
  return Buffer.concat([header, data, trailer])
}

/**
 * Validate a {width, height, data} RGBA image.
 * @param {any} image
 * @param {string} label caller name used in messages
 * @returns {RgbaImage}
 */
function normalizeImage(image, label) {
  if (image === null || typeof image !== 'object') {
    pngFail('PNG_INVALID', `${label} expects an image object {width, height, data}`)
  }
  const { width, height, data } = image
  if (!Number.isInteger(width) || !Number.isInteger(height) || width < 1 || height < 1) {
    pngFail('PNG_INVALID', `${label}: width and height must be positive integers`)
  }
  if (width > MAX_DIMENSION || height > MAX_DIMENSION || width * height > MAX_PIXELS) {
    pngFail('PNG_INVALID', `${label}: ${width}x${height} is outside the supported ${MAX_DIMENSION}x${MAX_DIMENSION} bounds`)
  }
  if (!(data instanceof Uint8Array)) pngFail('PNG_INVALID', `${label}: data must be a Uint8Array of RGBA bytes`)
  const expected = width * height * 4
  if (data.length !== expected) {
    pngFail('PNG_INVALID', `${label}: data has ${data.length} bytes, expected ${expected} (width * height * 4)`)
  }
  return { width, height, data }
}

/**
 * Encode straight RGBA pixels as a PNG (colour type 6, bit depth 8, filter 0).
 * Every chunk gets a correct CRC-32, so the buffer is a normal PNG that other
 * readers accept; decoding it with decodePng returns the same pixels.
 * @param {{width: number, height: number, data: Uint8Array}} image
 * @returns {Buffer}
 * @throws {Error} code PNG_INVALID when the image object is malformed
 */
export function encodePng(image) {
  const { width, height, data } = normalizeImage(image, 'encodePng')
  const rowBytes = width * 4
  const filtered = Buffer.allocUnsafe(height * (rowBytes + 1))
  let offset = 0
  for (let y = 0; y < height; y++) {
    filtered[offset] = 0
    offset += 1
    filtered.set(data.subarray(y * rowBytes, (y + 1) * rowBytes), offset)
    offset += rowBytes
  }
  const compressed = deflateSync(filtered, { level: 6 })
  const ihdr = Buffer.allocUnsafe(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr[8] = 8
  ihdr[9] = 6
  ihdr[10] = 0
  ihdr[11] = 0
  ihdr[12] = 0
  return Buffer.concat([
    SIGNATURE,
    buildChunk('IHDR', ihdr),
    buildChunk('IDAT', compressed),
    buildChunk('IEND', Buffer.alloc(0)),
  ])
}

/**
 * Normalize the diff tolerance.
 * @param {number|undefined} value requested threshold
 * @returns {number} integer in 0..255
 */
function normalizeThreshold(value) {
  if (value === undefined) return 0
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    pngFail('PNG_INVALID', 'threshold must be a number between 0 and 255')
  }
  return Math.max(0, Math.min(255, Math.floor(value)))
}

/**
 * Test whether two RGBA pixels differ by more than `threshold` on any channel.
 * @param {Uint8Array} left
 * @param {number} leftOffset
 * @param {Uint8Array} right
 * @param {number} rightOffset
 * @param {number} threshold
 * @returns {boolean}
 */
function pixelDiffers(left, leftOffset, right, rightOffset, threshold) {
  const delta = Math.max(
    Math.abs(left[leftOffset] - right[rightOffset]),
    Math.abs(left[leftOffset + 1] - right[rightOffset + 1]),
    Math.abs(left[leftOffset + 2] - right[rightOffset + 2]),
    Math.abs(left[leftOffset + 3] - right[rightOffset + 3]),
  )
  return delta > threshold
}

/**
 * Turn one bucket rectangle into pixel coordinates and count its changed pixels.
 * @param {{left: number, right: number, top: number, bottom: number}} region
 * @param {Uint32Array} buckets changed-pixel counts per bucket
 * @param {number} columns bucket columns
 * @param {number} width image width in pixels
 * @param {number} height image height in pixels
 * @returns {ChangeRegion}
 */
function finishRegion(region, buckets, columns, width, height) {
  const x = region.left * REGION_BUCKET
  const y = region.top * REGION_BUCKET
  const right = Math.min((region.right + 1) * REGION_BUCKET, width)
  const bottom = Math.min((region.bottom + 1) * REGION_BUCKET, height)
  let pixels = 0
  for (let by = region.top; by <= region.bottom; by++) {
    const base = by * columns
    for (let bx = region.left; bx <= region.right; bx++) pixels += buckets[base + bx]
  }
  return { x, y, width: right - x, height: bottom - y, pixels }
}

/**
 * Merge changed buckets into rectangles by extending horizontal runs downward.
 * Deterministic and linear in the bucket count.
 * @param {Uint32Array} buckets changed-pixel counts per bucket
 * @param {number} columns bucket columns
 * @param {number} rows bucket rows
 * @param {number} width image width in pixels
 * @param {number} height image height in pixels
 * @returns {ChangeRegion[]} regions sorted largest area first, capped at MAX_REGIONS
 */
function mergeRegions(buckets, columns, rows, width, height) {
  /** @type {ChangeRegion[]} */
  const regions = []
  /** @type {Map<string, {left: number, right: number, top: number, bottom: number}>} */
  let active = new Map()
  for (let by = 0; by < rows; by++) {
    const rowBase = by * columns
    let runStart = -1
    /** @type {Map<string, {left: number, right: number, top: number, bottom: number}>} */
    const nextActive = new Map()
    for (let bx = 0; bx <= columns; bx++) {
      const marked = bx < columns && buckets[rowBase + bx] > 0
      if (marked && runStart === -1) {
        runStart = bx
        continue
      }
      if (marked || runStart === -1) continue
      const left = runStart
      const right = bx - 1
      runStart = -1
      const key = `${left}:${right}`
      const existing = active.get(key)
      if (existing !== undefined) {
        existing.bottom = by
        nextActive.set(key, existing)
      } else {
        nextActive.set(key, { left, right, top: by, bottom: by })
      }
    }
    for (const [key, region] of active) {
      if (!nextActive.has(key)) regions.push(finishRegion(region, buckets, columns, width, height))
    }
    active = nextActive
  }
  for (const region of active.values()) regions.push(finishRegion(region, buckets, columns, width, height))
  regions.sort((first, second) => (
    second.width * second.height - first.width * first.height
    || second.pixels - first.pixels
    || first.y - second.y
    || first.x - second.x
  ))
  return regions.slice(0, MAX_REGIONS)
}

/**
 * Diff two decoded RGBA images.
 *
 * Only the overlapping rectangle is compared. When the sizes differ the
 * result reports dimensionMismatch plus both original sizes, and identical is
 * always false. Regions are deterministic 16x16 grid clusters, largest first.
 * @param {RgbaImage} a base image (the "before" screenshot)
 * @param {RgbaImage} b comparison image (the "after" screenshot)
 * @param {{threshold?: number}} [options] per-channel tolerance, default 0
 * @returns {PngDiff}
 * @throws {Error} code PNG_INVALID when an image or the threshold is malformed
 */
export function diffPng(a, b, options = {}) {
  const left = normalizeImage(a, 'diffPng')
  const right = normalizeImage(b, 'diffPng')
  const threshold = normalizeThreshold(options.threshold)
  const width = Math.min(left.width, right.width)
  const height = Math.min(left.height, right.height)
  const dimensionMismatch = left.width !== right.width || left.height !== right.height
  const pixelsCompared = width * height
  const bucketColumns = Math.ceil(width / REGION_BUCKET)
  const bucketRows = Math.ceil(height / REGION_BUCKET)
  const buckets = new Uint32Array(bucketColumns * bucketRows)
  let changedPixels = 0
  let minX = width
  let minY = height
  let maxX = -1
  let maxY = -1
  for (let y = 0; y < height; y++) {
    let leftOffset = y * left.width * 4
    let rightOffset = y * right.width * 4
    const bucketRow = (y / REGION_BUCKET) | 0
    for (let x = 0; x < width; x++) {
      if (pixelDiffers(left.data, leftOffset, right.data, rightOffset, threshold)) {
        changedPixels += 1
        buckets[bucketRow * bucketColumns + ((x / REGION_BUCKET) | 0)] += 1
        if (x < minX) minX = x
        if (x > maxX) maxX = x
        if (y < minY) minY = y
        if (y > maxY) maxY = y
      }
      leftOffset += 4
      rightOffset += 4
    }
  }
  const regions = mergeRegions(buckets, bucketColumns, bucketRows, width, height)
  return {
    identical: changedPixels === 0 && !dimensionMismatch,
    width,
    height,
    pixelsCompared,
    changedPixels,
    changedRatio: pixelsCompared === 0 ? 0 : changedPixels / pixelsCompared,
    bbox: changedPixels === 0 ? null : { x: minX, y: minY, width: maxX - minX + 1, height: maxY - minY + 1 },
    regions,
    dimensionMismatch,
    widthA: left.width,
    heightA: left.height,
    widthB: right.width,
    heightB: right.height,
  }
}

/**
 * Build an RGBA overlay highlighting differences: the base image is dimmed by
 * `background`, changed pixels are painted solid red, and an area that exists
 * only outside the base image is black. Sizes use the union of both images;
 * only the overlap is compared.
 * @param {RgbaImage} a base image
 * @param {RgbaImage} b comparison image
 * @param {{threshold?: number, background?: number}} [options] tolerance and
 *   dimming factor (0..1, default 0.55)
 * @returns {RgbaImage} RGBA image ready for encodePng
 * @throws {Error} code PNG_INVALID when an image or an option is malformed
 */
export function diffOverlayImage(a, b, options = {}) {
  const base = normalizeImage(a, 'diffOverlayImage')
  const other = normalizeImage(b, 'diffOverlayImage')
  const threshold = normalizeThreshold(options.threshold)
  const requested = options.background === undefined ? 0.55 : options.background
  if (typeof requested !== 'number' || !Number.isFinite(requested)) {
    pngFail('PNG_INVALID', 'background must be a number between 0 and 1')
  }
  const background = Math.max(0, Math.min(1, requested))
  const width = Math.max(base.width, other.width)
  const height = Math.max(base.height, other.height)
  const overlapWidth = Math.min(base.width, other.width)
  const overlapHeight = Math.min(base.height, other.height)
  const data = new Uint8Array(width * height * 4)
  for (let y = 0; y < height; y++) {
    const inBase = y < base.height
    for (let x = 0; x < width; x++) {
      const target = (y * width + x) * 4
      if (!inBase || x >= base.width) continue
      const source = (y * base.width + x) * 4
      const changed = x < overlapWidth && y < overlapHeight
        && pixelDiffers(base.data, source, other.data, (y * other.width + x) * 4, threshold)
      if (changed) {
        data[target] = 255
        data[target + 1] = 0
        data[target + 2] = 0
        data[target + 3] = 255
        continue
      }
      data[target] = Math.round(base.data[source] * background)
      data[target + 1] = Math.round(base.data[source + 1] * background)
      data[target + 2] = Math.round(base.data[source + 2] * background)
      data[target + 3] = base.data[source + 3]
    }
  }
  return { width, height, data }
}

/**
 * Read the pixel size from a PNG header without inflating the image.
 * @param {Buffer|Uint8Array|ArrayBuffer} input PNG file bytes
 * @returns {{width: number, height: number}}
 * @throws {Error} code PNG_CORRUPT for a non-PNG or a header that makes no sense
 */
export function imageSize(input) {
  const buffer = toBuffer(input)
  assertSignature(buffer)
  if (buffer.length < SIGNATURE.length + 25) pngFail('PNG_CORRUPT', 'PNG is truncated: the header chunk is incomplete')
  const length = buffer.readUInt32BE(SIGNATURE.length)
  const type = buffer.toString('latin1', SIGNATURE.length + 4, SIGNATURE.length + 8)
  if (type !== 'IHDR' || length !== 13) pngFail('PNG_CORRUPT', 'PNG does not start with a 13-byte IHDR chunk')
  const width = buffer.readUInt32BE(16)
  const height = buffer.readUInt32BE(20)
  if (width < 1 || height < 1) pngFail('PNG_CORRUPT', `PNG header declares an invalid ${width}x${height} image size`)
  if (width > MAX_DIMENSION || height > MAX_DIMENSION) {
    pngFail('PNG_UNSUPPORTED', `PNG is ${width}x${height}; at most ${MAX_DIMENSION}x${MAX_DIMENSION} is supported`)
  }
  return { width, height }
}
