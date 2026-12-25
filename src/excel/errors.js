/**
 * Error vocabulary for the XLSX toolkit.
 *
 * Every failure thrown by the engine is an {@link XlsxError}: a stable machine
 * code, a model-facing message, an optional next-step hint and an explicit
 * `retryable` flag so an agent can tell a transient lock / busy file from a
 * request that must be corrected. The tool layer turns these into the JSON
 * shape `{ ok: false, error: { code, message, hint, retryable } }`.
 */

/** Codes whose failure is usually transient; retrying the same call may work. */
const RETRYABLE_CODES = new Set([
  'FILE_BUSY',
  'WRITE_FAILED',
  'WRITE_VERIFY_FAILED',
  'BACKUP_FAILED',
  'OFFICE_BUSY',
  'LOCK_TIMEOUT',
  'XLSX_ERROR',
])

/** Stable machine codes the toolkit uses. Not exhaustive: plugins may add codes. */
export const ERROR_CODES = Object.freeze({
  INVALID_ARGUMENT: 'INVALID_ARGUMENT',
  INVALID_PATH: 'INVALID_PATH',
  INVALID_OPERATION: 'INVALID_OPERATION',
  INVALID_RANGE: 'INVALID_RANGE',
  FILE_NOT_FOUND: 'FILE_NOT_FOUND',
  FILE_ACCESS: 'FILE_ACCESS',
  FILE_BUSY: 'FILE_BUSY',
  FILE_TOO_LARGE: 'FILE_TOO_LARGE',
  NOT_A_FILE: 'NOT_A_FILE',
  UNSUPPORTED_FORMAT: 'UNSUPPORTED_FORMAT',
  VERSION_CONFLICT: 'VERSION_CONFLICT',
  BACKUP_NOT_FOUND: 'BACKUP_NOT_FOUND',
  BACKUP_FAILED: 'BACKUP_FAILED',
  WRITE_FAILED: 'WRITE_FAILED',
  WRITE_VERIFY_FAILED: 'WRITE_VERIFY_FAILED',
  VALIDATE_FAILED: 'VALIDATE_FAILED',
  SIGNED_WORKBOOK: 'SIGNED_WORKBOOK',
  SHEET_NOT_FOUND: 'SHEET_NOT_FOUND',
  SANDBOX_DENIED: 'SANDBOX_DENIED',
  APPROVAL_REQUIRED: 'APPROVAL_REQUIRED',
  OFFICE_UNAVAILABLE: 'OFFICE_UNAVAILABLE',
  CONVERT_FAILED: 'CONVERT_FAILED',
  EXPORT_FAILED: 'EXPORT_FAILED',
  RECALC_FAILED: 'RECALC_FAILED',
  XLS_WRITE_UNSUPPORTED: 'XLS_WRITE_UNSUPPORTED',
  VISUAL_FAILED: 'VISUAL_FAILED',
  BATCH_FAILED: 'BATCH_FAILED',
  JOB_NOT_FOUND: 'JOB_NOT_FOUND',
})

/**
 * True when `code` denotes a failure worth retrying unchanged.
 * @param {string} code
 */
export function isRetryableCode(code) {
  return RETRYABLE_CODES.has(code)
}

export class XlsxError extends Error {
  /**
   * @param {string} code stable machine code
   * @param {string} message model-facing message (English; localized on output)
   * @param {{cause?: unknown, hint?: string, retryable?: boolean, details?: Record<string, unknown>, zh?: string, zhHint?: string}} [options]
   */
  constructor(code, message, options = {}) {
    super(message, options.cause === undefined ? undefined : { cause: options.cause })
    this.name = 'XlsxError'
    this.code = code
    this.hint = options.hint
    this.retryable = options.retryable ?? isRetryableCode(code)
    this.details = options.details
    this.zh = options.zh
    this.zhHint = options.zhHint
  }
}

/**
 * Throw a classified failure.
 * @param {string} code stable machine code
 * @param {string} message model-facing message
 * @param {string} [hint] concrete next step
 * @param {{retryable?: boolean, cause?: unknown, details?: Record<string, unknown>, zh?: string, zhHint?: string}} [options]
 * @returns {never}
 */
export function fail(code, message, hint, options = {}) {
  throw new XlsxError(code, message, {
    ...options,
    hint: hint === undefined ? options.hint : hint,
  })
}

/** Wrap an unknown error without losing a classified XlsxError. */
export function asXlsxError(error, code = 'XLSX_ERROR') {
  if (error instanceof XlsxError) return error
  const message = error instanceof Error ? error.message : String(error)
  const native = error instanceof Error ? error.code : undefined
  return new XlsxError(code, message, { cause: error, details: native === undefined ? undefined : { nativeCode: native } })
}

/**
 * Map a Node filesystem failure onto the toolkit vocabulary.
 * `EBUSY`/`EAGAIN`/`ENOTEMPTY` are transient on Windows and marked retryable.
 * @param {unknown} error
 * @param {string} target the path being written, for the message
 */
export function classifyFsError(error, target) {
  if (error instanceof XlsxError) return error
  const code = error instanceof Error ? error.code : undefined
  const message = error instanceof Error ? error.message : String(error)
  if (code === 'ENOENT') {
    return new XlsxError('FILE_NOT_FOUND', `"${target}" does not exist`, {
      cause: error,
      hint: 'Check the path and retry.',
      zh: `"${target}" 不存在`,
      zhHint: '检查路径后重试。',
    })
  }
  if (code === 'EBUSY' || code === 'EAGAIN' || code === 'ETXTBSY') {
    return new XlsxError('FILE_BUSY', `"${target}" is busy: ${message}`, {
      cause: error,
      hint: 'Another program (Excel/WPS) may have the file open. Close it and retry.',
      retryable: true,
      zh: `"${target}" 正被占用：${message}`,
      zhHint: '可能被 Excel/WPS 打开；关闭文件后重试。',
    })
  }
  if (code === 'EPERM' || code === 'EACCES') {
    return new XlsxError('FILE_ACCESS', `"${target}" is not writable: ${message}`, {
      cause: error,
      hint: 'Choose a writable location or adjust the file permissions.',
      zh: `"${target}" 不可写：${message}`,
      zhHint: '选择可写位置或调整文件权限。',
    })
  }
  return new XlsxError('WRITE_FAILED', `cannot update "${target}": ${message}`, {
    cause: error,
    hint: 'The change was rolled back. Retry, or save to a different path.',
    retryable: true,
    zh: `无法更新 "${target}"：${message}`,
    zhHint: '修改已回滚；请重试或另存为其他路径。',
  })
}

/** Chinese one-line summaries per code, used when a failure has no explicit translation. */
const ZH_CODE_TEXT = {
  INVALID_ARGUMENT: '参数不合法',
  INVALID_PATH: '路径为空',
  INVALID_OPERATION: '操作参数不合法',
  INVALID_RANGE: '区域不合法',
  INVALID_STYLE: '样式不合法',
  INVALID_VALUE: '单元格值不合法',
  INVALID_SHEET_NAME: '工作表名称不合法',
  INVALID_NAME: '定义名称不合法',
  INVALID_SHEET: '工作表结构无效',
  INVALID_STYLES: '样式表结构无效',
  INVALID_COLUMN: '列参数不合法',
  INVALID_ROW: '行参数不合法',
  INVALID_LAYOUT: '布局参数不合法',
  INVALID_PART: '包部件名不合法',
  INVALID_RELATIONSHIP: '关系 ID 冲突',
  FILE_NOT_FOUND: '文件不存在',
  FILE_ACCESS: '没有文件访问权限',
  FILE_BUSY: '文件正被占用',
  FILE_TOO_LARGE: '文件超出大小上限',
  FILE_EXISTS: '文件已存在',
  NOT_A_FILE: '不是普通文件',
  UNSUPPORTED_FORMAT: '不支持的文件格式',
  VERSION_CONFLICT: '版本冲突：文件已被修改',
  BACKUP_NOT_FOUND: '备份不存在',
  BACKUP_FAILED: '备份失败',
  WRITE_FAILED: '写入失败',
  WRITE_VERIFY_FAILED: '写入后校验失败',
  VALIDATE_FAILED: '工作簿包校验失败',
  SIGNED_WORKBOOK: '拒绝编辑已签名的工作簿',
  SHEET_NOT_FOUND: '工作表不存在',
  SHEET_NOT_WORKSHEET: '该工作表不是单元格工作表',
  SHEET_TOO_LARGE: '工作表过大',
  TOO_MANY_ROWS: '一次操作的行数过多',
  RANGE_TOO_LARGE: '区域过大',
  RANGE_LIMIT: '超出工作表行列上限',
  MERGED_RANGE: '区域包含合并单元格',
  MERGE_OVERLAP: '合并区域重叠',
  MERGE_NOT_FOUND: '合并区域不存在',
  ARRAY_FORMULA: '该单元格属于数组公式区域',
  SHARED_FORMULA: '共享公式无法展开',
  LAST_SHEET: '不能删除最后一个工作表',
  LAST_VISIBLE_SHEET: '不能删除最后一个可见工作表',
  APPEND_WIDTH: '追加行的列数与表格不匹配',
  TABLE_NOT_FOUND: '表格不存在',
  OUTPUT_EXISTS: '输出文件已存在',
  SANDBOX_DENIED: '沙箱拒绝写入',
  APPROVAL_REQUIRED: '写入需要用户批准',
  OFFICE_UNAVAILABLE: 'Office 引擎不可用',
  CONVERT_FAILED: '转换 .xlsx 失败',
  EXPORT_FAILED: '导出 PDF 失败',
  RECALC_FAILED: 'LibreOffice 重算失败',
  XLS_WRITE_UNSUPPORTED: '不支持就地写入 .xls',
  VISUAL_FAILED: '视觉校验失败',
  BATCH_SKIPPED: '批量操作已跳过',
  JOB_NOT_FOUND: '后台任务不存在或已过期',
  ZIP_INVALID: '文件不是有效的 xlsx 包',
  ZIP_ENCRYPTED: '工作簿已加密',
  ZIP_UNSUPPORTED: '工作簿使用了不支持的压缩方式',
  XLS_ENCRYPTED_OR_BINARY: '加密或二进制的旧版工作簿',
  INVALID_XLSX: '无效的 xlsx 包',
  XLSX_ERROR: '工作簿操作失败',
}

/**
 * Serialize a failure for a model-facing tool result. With `zh`, explicit
 * translations win; otherwise the code's one-line Chinese summary becomes the
 * message and the original English message is preserved as `detail`.
 * @param {unknown} error
 * @param {'en'|'zh'} [locale]
 */
export function toToolError(error, locale = 'en') {
  const classified = asXlsxError(error)
  const zh = locale === 'zh'
  let message = classified.message
  let detail
  let hint = classified.hint
  if (zh) {
    if (classified.zh !== undefined) {
      message = classified.zh
    } else if (ZH_CODE_TEXT[classified.code] !== undefined) {
      message = ZH_CODE_TEXT[classified.code]
      detail = classified.message
    }
    if (classified.zhHint !== undefined) hint = classified.zhHint
  }
  /** @type {{code: string, message: string, hint?: string, retryable: boolean, detail?: string, details?: Record<string, unknown>}} */
  const payload = { code: classified.code, message, retryable: classified.retryable === true }
  if (hint !== undefined && hint !== '') payload.hint = hint
  if (detail !== undefined) payload.detail = detail
  if (classified.details !== undefined && Object.keys(classified.details).length > 0) payload.details = classified.details
  const result = { ok: false, error: payload }
  if (classified.details !== undefined && classified.details !== null && typeof classified.details === 'object') {
    if (typeof classified.details.applied === 'boolean') result.applied = classified.details.applied
    if (typeof classified.details.committed === 'boolean') result.committed = classified.details.committed
    if (typeof classified.details.rolledBack === 'boolean') result.rolledBack = classified.details.rolledBack
    if (typeof classified.details.phase === 'string') result.phase = classified.details.phase
    if (Array.isArray(classified.details.executedOperations)) result.executedOperations = classified.details.executedOperations
    if (Array.isArray(classified.details.stagedOperations)) result.stagedOperations = classified.details.stagedOperations
  }
  return result
}
