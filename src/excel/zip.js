/**
 * Minimal ZIP reader/writer built on node:zlib.
 *
 * Office Open XML packages are ordinary ZIP archives. This module deliberately
 * implements only what an OOXML package needs: stored and deflated entries,
 * optional ZIP64 central directories, original entry order and metadata
 * preserved, and a writer that emits ordinary (non-ZIP64) archives.
 *
 * It exists so the plugin has no runtime npm dependency and so every package
 * part that is not edited can be written back byte for byte.
 */

import { deflateRawSync, inflateRawSync } from 'node:zlib'
import { Buffer } from 'node:buffer'
import { XlsxError, fail } from './errors.js'

const EOCD_SIG = 0x06054b50
const ZIP64_EOCD_SIG = 0x06064b50
const ZIP64_LOCATOR_SIG = 0x07064b50
const CENTRAL_SIG = 0x02014b50
const LOCAL_SIG = 0x04034b50

/** Largest uncompressed entry this reader will materialize (zip-bomb guard). */
const MAX_ENTRY_BYTES = 512 * 1024 * 1024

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
 * Compute the ZIP CRC-32 of a buffer.
 * @param {Buffer|Uint8Array} buffer
 * @returns {number} unsigned 32-bit CRC
 */
export function crc32(buffer) {
  let crc = 0xFFFFFFFF
  for (let index = 0; index < buffer.length; index++) {
    crc = CRC_TABLE[(crc ^ buffer[index]) & 0xFF] ^ (crc >>> 8)
  }
  return (crc ^ 0xFFFFFFFF) >>> 0
}

/** @param {number} value */
function u16(value) {
  const buffer = Buffer.allocUnsafe(2)
  buffer.writeUInt16LE(value & 0xFFFF, 0)
  return buffer
}

/** @param {number} value */
function u32(value) {
  const buffer = Buffer.allocUnsafe(4)
  buffer.writeUInt32LE(value >>> 0, 0)
  return buffer
}

/** @param {number} value */
function u64(value) {
  const buffer = Buffer.allocUnsafe(8)
  buffer.writeBigUInt64LE(BigInt(value), 0)
  return buffer
}

/**
 * Convert a Date to the DOS date/time pair used by ZIP headers.
 * @param {Date} date
 */
function dosDateTime(date) {
  const year = Math.max(1980, date.getFullYear())
  return {
    time: (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1),
    date: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
  }
}

/**
 * Read one ZIP archive.
 * @param {Buffer|Uint8Array} input
 * @param {{verifyCrc?: boolean}} [options]
 * @returns {{entries: Map<string, {name: string, data: Buffer, method: number, time: number, date: number, externalAttrs: number, comment: string, flags: number}>, order: string[], comment: string, zip64: boolean}}
 */
export function readZip(input, options = {}) {
  const buffer = Buffer.isBuffer(input) ? input : Buffer.from(input)
  const verifyCrc = options.verifyCrc !== false
  if (buffer.length < 22) fail('ZIP_INVALID', 'not a valid xlsx package: the file is too small to be a ZIP archive')
  const eocd = findEocd(buffer)
  if (eocd === -1) {
    fail('ZIP_INVALID', 'not a valid xlsx package: the ZIP end-of-central-directory record is missing', 'The file may be an old .xls workbook, an encrypted workbook, or a damaged file.')
  }
  let entryCount = buffer.readUInt16LE(eocd + 10)
  let centralSize = buffer.readUInt32LE(eocd + 12)
  let centralOffset = buffer.readUInt32LE(eocd + 16)
  let commentLength = buffer.readUInt16LE(eocd + 20)
  let comment = ''
  if (commentLength > 0 && eocd + 22 + commentLength <= buffer.length) {
    comment = buffer.toString('utf8', eocd + 22, eocd + 22 + commentLength)
  }

  let zip64 = false
  if (entryCount === 0xFFFF || centralSize === 0xFFFFFFFF || centralOffset === 0xFFFFFFFF) {
    zip64 = true
    const locatorOffset = eocd - 20
    if (locatorOffset < 0 || buffer.readUInt32LE(locatorOffset) !== ZIP64_LOCATOR_SIG) {
      fail('ZIP_INVALID', 'invalid xlsx package: the ZIP64 locator is missing')
    }
    const zip64Offset = Number(buffer.readBigUInt64LE(locatorOffset + 8))
    if (zip64Offset < 0 || zip64Offset + 56 > buffer.length || buffer.readUInt32LE(zip64Offset) !== ZIP64_EOCD_SIG) {
      fail('ZIP_INVALID', 'invalid xlsx package: the ZIP64 directory record is missing')
    }
    entryCount = Number(buffer.readBigUInt64LE(zip64Offset + 32))
    centralSize = Number(buffer.readBigUInt64LE(zip64Offset + 40))
    centralOffset = Number(buffer.readBigUInt64LE(zip64Offset + 48))
  }

  if (centralOffset < 0 || centralSize < 0 || centralOffset + centralSize > buffer.length) {
    fail('ZIP_INVALID', 'invalid xlsx package: the central directory lies outside the file')
  }

  /** @type {Map<string, any>} */
  const entries = new Map()
  const order = []
  let cursor = centralOffset
  for (let index = 0; index < entryCount; index++) {
    if (cursor + 46 > buffer.length || buffer.readUInt32LE(cursor) !== CENTRAL_SIG) {
      fail('ZIP_INVALID', `invalid xlsx package: central directory entry ${index + 1} is damaged`)
    }
    const flags = buffer.readUInt16LE(cursor + 8)
    const method = buffer.readUInt16LE(cursor + 10)
    const time = buffer.readUInt16LE(cursor + 12)
    const date = buffer.readUInt16LE(cursor + 14)
    const crc = buffer.readUInt32LE(cursor + 16)
    let compressedSize = buffer.readUInt32LE(cursor + 20)
    let uncompressedSize = buffer.readUInt32LE(cursor + 24)
    const nameLength = buffer.readUInt16LE(cursor + 28)
    const extraLength = buffer.readUInt16LE(cursor + 30)
    const entryCommentLength = buffer.readUInt16LE(cursor + 32)
    const externalAttrs = buffer.readUInt32LE(cursor + 38)
    let localOffset = buffer.readUInt32LE(cursor + 42)

    const nameStart = cursor + 46
    const nameEnd = nameStart + nameLength
    if (nameEnd > buffer.length) fail('ZIP_INVALID', 'invalid xlsx package: a ZIP entry name is truncated')
    const name = buffer.toString('utf8', nameStart, nameEnd)
    const extraStart = nameEnd
    const extraEnd = extraStart + extraLength
    if (extraEnd > buffer.length) fail('ZIP_INVALID', 'invalid xlsx package: a ZIP entry extra field is truncated')

    if (uncompressedSize === 0xFFFFFFFF || compressedSize === 0xFFFFFFFF || localOffset === 0xFFFFFFFF) {
      const extra = buffer.subarray(extraStart, extraEnd)
      const zip64Data = readZip64Extra(extra)
      if (zip64Data === null) fail('ZIP_INVALID', `invalid xlsx package: entry "${name}" needs a ZIP64 extra field`)
      if (uncompressedSize === 0xFFFFFFFF) uncompressedSize = zip64Data.uncompressedSize
      if (compressedSize === 0xFFFFFFFF) compressedSize = zip64Data.compressedSize
      if (localOffset === 0xFFFFFFFF) localOffset = zip64Data.localOffset
    }

    const entryCommentStart = extraEnd
    const entryCommentEnd = entryCommentStart + entryCommentLength
    if (entryCommentEnd > buffer.length) fail('ZIP_INVALID', 'invalid xlsx package: a ZIP comment is truncated')
    const entryComment = entryCommentLength > 0 ? buffer.toString('utf8', entryCommentStart, entryCommentEnd) : ''

    if (uncompressedSize > MAX_ENTRY_BYTES) {
      fail('ZIP_TOO_LARGE', `invalid xlsx package: entry "${name}" declares ${uncompressedSize} uncompressed bytes, above the ${MAX_ENTRY_BYTES}-byte safety limit`)
    }
    if (compressedSize > buffer.length) fail('ZIP_INVALID', `invalid xlsx package: entry "${name}" declares more bytes than the file holds`)

    if (localOffset + 30 > buffer.length || buffer.readUInt32LE(localOffset) !== LOCAL_SIG) {
      fail('ZIP_INVALID', `invalid xlsx package: local header for "${name}" is damaged`)
    }
    const localNameLength = buffer.readUInt16LE(localOffset + 26)
    const localExtraLength = buffer.readUInt16LE(localOffset + 28)
    const dataStart = localOffset + 30 + localNameLength + localExtraLength
    const dataEnd = dataStart + compressedSize
    if (dataEnd > buffer.length) fail('ZIP_INVALID', `invalid xlsx package: data for "${name}" is truncated`)
    const compressed = buffer.subarray(dataStart, dataEnd)

    let data
    if (method === 0) {
      data = Buffer.from(compressed)
    } else if (method === 8) {
      try {
        data = inflateRawSync(compressed, { maxOutputLength: Math.max(uncompressedSize, 1) })
      } catch (error) {
        fail('ZIP_INVALID', `invalid xlsx package: entry "${name}" cannot be inflated`, String(error))
      }
    } else if (method === 12) {
      fail('ZIP_UNSUPPORTED', `unsupported xlsx package compression for "${name}": bzip2`)
    } else if (method === 14) {
      fail('ZIP_UNSUPPORTED', `unsupported xlsx package compression for "${name}": LZMA`)
    } else if (method === 99) {
      fail('ZIP_ENCRYPTED', 'this workbook is encrypted or uses AES-protected ZIP entries; remove the password first')
    } else {
      fail('ZIP_UNSUPPORTED', `unsupported xlsx package compression method ${method} for "${name}"`)
    }

    if (data.length !== uncompressedSize) {
      fail('ZIP_INVALID', `invalid xlsx package: entry "${name}" inflated to ${data.length} bytes, expected ${uncompressedSize}`)
    }
    if (verifyCrc && crc !== 0 && crc32(data) !== crc) {
      fail('ZIP_INVALID', `invalid xlsx package: entry "${name}" failed its CRC check`, 'The file is damaged; recover it with Excel/WPS or restore a backup.')
    }

    if (entries.has(name)) fail('ZIP_INVALID', `invalid xlsx package: duplicate ZIP entry "${name}"`)
    entries.set(name, { name, data, method, time, date, externalAttrs, comment: entryComment, flags })
    order.push(name)
    cursor = entryCommentEnd
  }

  return { entries, order, comment, zip64 }
}

/**
 * Locate the end-of-central-directory record, scanning backward over the
 * maximum possible comment length.
 * @param {Buffer} buffer
 */
function findEocd(buffer) {
  const minimum = Math.max(0, buffer.length - 22 - 0xFFFF)
  for (let offset = buffer.length - 22; offset >= minimum; offset--) {
    if (buffer.readUInt32LE(offset) === EOCD_SIG) return offset
  }
  return -1
}

/**
 * Parse the ZIP64 extended information field.
 * @param {Buffer} extra
 */
function readZip64Extra(extra) {
  let cursor = 0
  while (cursor + 4 <= extra.length) {
    const id = extra.readUInt16LE(cursor)
    const size = extra.readUInt16LE(cursor + 2)
    const start = cursor + 4
    const end = start + size
    if (end > extra.length) return null
    if (id === 0x0001) {
      let field = start
      let uncompressedSize = 0
      let compressedSize = 0
      let localOffset = 0
      if (field + 8 <= end) { uncompressedSize = Number(extra.readBigUInt64LE(field)); field += 8 }
      if (field + 8 <= end) { compressedSize = Number(extra.readBigUInt64LE(field)); field += 8 }
      if (field + 8 <= end) { localOffset = Number(extra.readBigUInt64LE(field)); field += 8 }
      return { uncompressedSize, compressedSize, localOffset }
    }
    cursor = end
  }
  return null
}

/**
 * Write a ZIP archive. Entry order, names and external attributes are
 * preserved; contents are deflated. Archives that would require ZIP64 are
 * refused because xlsx workbooks practically never reach that size.
 * @param {{entries: Map<string, any>, order: string[], comment?: string}} zip
 * @returns {Buffer}
 */
export function writeZip(zip) {
  const order = zip.order ?? [...zip.entries.keys()]
  const chunks = []
  const central = []
  let offset = 0
  const now = new Date()

  for (const name of order) {
    const entry = zip.entries.get(name)
    if (entry === undefined) continue
    const data = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data)
    if (data.length > 0xFFFFFFFF) fail('ZIP_TOO_LARGE', `cannot save: entry "${name}" exceeds the 4 GiB ZIP limit`)
    const compressed = deflateRawSync(data, { level: 6 })
    const crc = crc32(data)
    const flags = /^[\x20-\x7E]*$/.test(name) ? 0 : 0x0800
    const stamp = entry.time !== undefined && entry.date !== undefined
      ? { time: entry.time, date: entry.date }
      : dosDateTime(now)
    const nameBytes = Buffer.from(name, 'utf8')
    const localHeader = Buffer.concat([
      u32(LOCAL_SIG), u16(20), u16(flags), u16(8), u16(stamp.time), u16(stamp.date),
      u32(crc), u32(compressed.length), u32(data.length), u16(nameBytes.length), u16(0),
      nameBytes,
    ])
    chunks.push(localHeader, compressed)

    const centralHeader = Buffer.concat([
      u32(CENTRAL_SIG), u16(20), u16(20), u16(flags), u16(8), u16(stamp.time), u16(stamp.date),
      u32(crc), u32(compressed.length), u32(data.length), u16(nameBytes.length), u16(0), u16(0),
      u16(0), u16(0), u32(entry.externalAttrs ?? 0), u32(offset),
      nameBytes,
    ])
    central.push(centralHeader)
    offset += localHeader.length + compressed.length
  }

  if (order.length > 0xFFFF) fail('ZIP_TOO_LARGE', 'cannot save: the workbook has more than 65535 ZIP entries')
  const centralOffset = offset
  const centralBuffer = Buffer.concat(central)
  const commentBytes = Buffer.from(zip.comment ?? '', 'utf8')
  if (commentBytes.length > 0xFFFF) fail('ZIP_TOO_LARGE', 'cannot save: the ZIP comment is too long')
  if (centralOffset > 0xFFFFFFFF || centralBuffer.length > 0xFFFFFFFF) {
    fail('ZIP_TOO_LARGE', 'cannot save: the workbook is larger than 4 GiB')
  }
  const eocd = Buffer.concat([
    u32(EOCD_SIG), u16(0), u16(0), u16(order.length), u16(order.length),
    u32(centralBuffer.length), u32(centralOffset), u16(commentBytes.length), commentBytes,
  ])
  return Buffer.concat([...chunks, centralBuffer, eocd])
}

export { XlsxError }
