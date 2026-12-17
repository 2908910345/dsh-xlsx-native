/**
 * Value conversion helpers: Excel serial dates, ISO strings and scalar typing.
 */

const MS_PER_DAY = 86_400_000

/** Whether a string looks like an ISO date or date-time without a timezone. */
export function isIsoDateString(value) {
  return typeof value === 'string'
    && /^\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d{1,9})?)?)?$/u.test(value)
}

/**
 * Convert an ISO date/date-time string to an Excel serial value.
 * @param {string} value
 * @param {boolean} date1904
 * @returns {number}
 */
export function isoToSerial(value, date1904) {
  const text = value.includes('T') ? value : value.includes(' ') ? value.replace(' ', 'T') : `${value}T00:00:00`
  const parsed = Date.parse(`${text}Z`)
  if (!Number.isFinite(parsed)) throw new Error(`invalid ISO date "${value}"`)
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
  let serial = (parsed - epoch) / MS_PER_DAY
  if (!date1904 && serial >= 0 && serial < 61) serial -= 1
  if (serial < 0) throw new Error(`date "${value}" is before the Excel epoch`)
  return serial
}

/**
 * Convert an Excel serial value to an ISO date/date-time string.
 * @param {number} serial
 * @param {boolean} date1904
 * @param {{timeOnly?: boolean}} [options]
 * @returns {string}
 */
export function serialToIso(serial, date1904, options = {}) {
  if (!Number.isFinite(serial)) return String(serial)
  let milliseconds
  if (date1904) {
    milliseconds = Date.UTC(1904, 0, 1) + serial * MS_PER_DAY
  } else if (serial < 60) {
    milliseconds = Date.UTC(1899, 11, 30) + (serial + 1) * MS_PER_DAY
  } else if (serial === 60) {
    return '1900-02-29'
  } else {
    milliseconds = Date.UTC(1899, 11, 30) + serial * MS_PER_DAY
  }
  const date = new Date(Math.round(milliseconds / 1000) * 1000)
  if (Number.isNaN(date.getTime())) return String(serial)
  const isoDate = `${date.getUTCFullYear().toString().padStart(4, '0')}-${String(date.getUTCMonth() + 1).padStart(2, '0')}-${String(date.getUTCDate()).padStart(2, '0')}`
  const isoTime = `${String(date.getUTCHours()).padStart(2, '0')}:${String(date.getUTCMinutes()).padStart(2, '0')}:${String(date.getUTCSeconds()).padStart(2, '0')}`
  if (options.timeOnly === true) return isoTime
  const fraction = serial - Math.floor(serial)
  if (fraction === 0) return isoDate
  return `${isoDate}T${isoTime}`
}

/** Truncate a number for compact output without losing integer precision. */
export function cleanNumber(value) {
  if (!Number.isFinite(value)) return value
  // Normalize negative zero so every tool result stays lossless JSON.
  if (value === 0) return 0
  if (Number.isInteger(value)) return value
  return Number(value.toPrecision(15))
}

/** Whether a value is a plain JSON scalar. */
export function isScalar(value) {
  return value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean'
}
