/**
 * Error vocabulary for the XLSX toolkit. Every failure thrown by the engine is
 * an XlsxError so tool wrappers can render a path plus a concrete next step.
 */

export class XlsxError extends Error {
  /**
   * @param {string} code stable machine code
   * @param {string} message model-facing message
   * @param {{cause?: unknown, hint?: string}} [options]
   */
  constructor(code, message, options = {}) {
    super(message, options.cause === undefined ? undefined : { cause: options.cause })
    this.name = 'XlsxError'
    this.code = code
    this.hint = options.hint
  }
}

/** @param {string} code @param {string} message @param {string} [hint] */
export function fail(code, message, hint) {
  throw new XlsxError(code, message, hint === undefined ? {} : { hint })
}

/** Wrap an unknown error without losing a classified XlsxError. */
export function asXlsxError(error, code = 'XLSX_ERROR') {
  if (error instanceof XlsxError) return error
  const message = error instanceof Error ? error.message : String(error)
  return new XlsxError(code, message, { cause: error })
}
