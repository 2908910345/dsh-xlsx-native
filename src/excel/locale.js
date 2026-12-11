/**
 * Bilingual text for the model-facing surface: tool names, descriptions,
 * presentation titles and the short hints embedded in tool results.
 *
 * The plugin registers tools once, so the locale is resolved at registration
 * time from the plugin config (`locale: "auto"`) and the process environment.
 * Detailed engine messages stay in the language the engine produced; their
 * stable `code` plus these hints are what the model acts on.
 */

/** @typedef {'en'|'zh'} Locale */

const TOOL_TEXT = {
  en: {
    'xlsx_inspect.description': 'Inspect an Excel workbook (.xlsx/.xlsm/.xls) before editing: sheets and visibility, used ranges, tables, charts, images, comments, validations, conditional formats, defined names, styles and warnings. Read-only; returns a version token for xlsx_edit. Call this first, then xlsx_read for cell values.',
    'xlsx_read.description': 'Read one range of an Excel worksheet. Returns a 2D values matrix, sparse formulas, deduplicated cell styles, merged ranges and layout (freeze, auto filter, row heights, column widths). Dates are ISO strings and are marked in types. Use maxCells to bound output; nextRange continues where it stopped. Read-only.',
    'xlsx_create.description': 'Create a new .xlsx workbook, or copy a template byte-for-byte, and optionally populate it in the same call. Pass sheets to create several blank worksheets, or operations (the same objects xlsx_edit accepts) to write headers, values, formulas, styles, column widths, freeze panes, auto filters, tables and defined names immediately. A new workbook starts from a minimal valid package; a template copy keeps every part (charts, pivots, VBA) untouched unless operations are given. Use overwrite:true to replace an existing file (its previous bytes are backed up).',
    'xlsx_edit.description': 'Atomically edit an Excel workbook: values, formulas, styles, clears, merges, column/row layout, freeze, auto filter, worksheet add/rename/delete/move/duplicate, defined names, insert/delete rows or columns, append rows, sort, dedupe and find/replace. Operations apply in order; the file is backed up (default), written atomically, reopened and verified. Insert/delete translates every affected formula, defined name, table range, conditional format, validation, hyperlink, chart series and pivot-cache source. A sheet rename rewrites the same reference set. Values and formulas are not recalculated by Excel, but xlsx_edit reports the engine\'s calculated values and mismatches when formulas change. A write to a non-anchor cell of a merged range is refused. An edit that changes nothing returns unchanged:true without writing. Use expectVersion from xlsx_inspect/xlsx_read to reject stale edits. Prefer one call with several operations over many calls.',
    'xlsx_calc.description': 'Evaluate a workbook\'s stored formulas with the built-in engine (SUM, AVERAGE, MIN, MAX, COUNT/COUNTA/COUNTBLANK, ROUND/ABS/MOD, IF/IFERROR/AND/OR, VLOOKUP/HLOOKUP/INDEX/MATCH, COUNTIF/SUMIF/COUNTIFS/SUMIFS, text and date functions) and compare each result with the formula\'s cached value. Returns calculated values, mismatches (cached vs computed), formulas the engine cannot evaluate, and the workbook version. Read-only; nothing is written. Use it to confirm an edit without opening Excel.',
    'xlsx_backup.description': 'List or restore automatic backups for a workbook. Each successful xlsx_edit creates a backup before writing. Restore validates the backup, backs up the current file, replaces it atomically and verifies the result.',
    'xlsx_batch.description': 'Apply one operation list to many workbooks in one call, or apply per-file operation lists. Each file is edited in its own atomic transaction with backup, verification and audit; one failure does not stop later files unless continueOnError is false. Returns a per-file result summary with versions, change counts, warnings and backup ids. Use dryRun to validate the whole batch without writing.',
    'xlsx_visual.description': 'Render a worksheet (or a range) to PNG through the Host Office engine and compare it with a stored baseline image or an author-supplied expected PNG. Actions: render (return the PNG path), capture (save the current render as the new baseline), compare (render again and report changed pixels and regions). Use it after layout or formatting edits to prove the visual result, or pass visual:true to xlsx_edit to compare automatically after a write.',
    'xlsx_audit.description': 'Read the workbook audit trail kept in .dsh-xlsx/audit.jsonl: who changed which file, when, which cells changed and which backup restores that version. Filter by path, session, tool or time. Read-only.',
    'xlsx_convert.description': 'Convert a legacy workbook to .xlsx through the Host Office engine: .xls and .ods are written as a real .xlsx package that the other tools can edit. Returns the output path and a warning list; the source file is never modified.',
    'xlsx_rollback.description': 'Restore one workbook from a named backup. Equivalent to xlsx_backup action:"restore" with the safety backup and verification; exposed as a slash command for the Client backup timeline.',
  },
  zh: {
    'xlsx_inspect.description': '编辑前先检查 Excel 工作簿（.xlsx/.xlsm/.xls）：工作表与可见性、已用区域、表格、图表、图片、批注、验证、条件格式、定义名称、样式和告警。只读；返回供 xlsx_edit 使用的版本号。先调用它，再用 xlsx_read 读取单元格值。',
    'xlsx_read.description': '读取一个工作表区域。返回二维值矩阵、稀疏公式、去重后的单元格样式、合并区域和布局（冻结、自动筛选、行高、列宽）。日期以 ISO 字符串返回并在 types 中标注。用 maxCells 限制输出；截断时可用 nextRange 继续读取。只读。',
    'xlsx_create.description': '新建 .xlsx 工作簿，或按字节复制模板，并可在同一次调用中填充内容。用 sheets 建多个空工作表，或用 operations（与 xlsx_edit 相同的对象）直接写表头、值、公式、样式、列宽、冻结、筛选、表格和定义名称。新建簿从最小合法包开始；模板复制默认逐字节保留图表、透视和 VBA。overwrite:true 可覆盖已有文件（会保留备份）。',
    'xlsx_edit.description': '原子编辑 Excel 工作簿：值、公式、样式、清除、合并、行列布局、冻结、自动筛选、工作表增删改名排序复制、定义名称、插入/删除行列、追加行、排序、去重和查找替换。操作按顺序执行；默认先备份、原子写入、重新打开校验。插入/删除行列会同步平移受影响的公式、定义名称、表格范围、条件格式、验证、超链接、图表系列和透视缓存源；工作表改名会改写同一批引用。Excel 不会在此重算，但写公式时 xlsx_edit 会返回内置引擎的计算值与缓存值差异。写合并区非锚点单元格会被拒绝；没有实际变化的编辑返回 unchanged:true 且不写盘。用 xlsx_inspect/xlsx_read 返回的 expectVersion 防止覆盖并发修改。尽量一次调用包含多个操作。',
    'xlsx_calc.description': '用内置引擎计算工作簿中已保存的公式（SUM、AVERAGE、MIN、MAX、COUNT/COUNTA/COUNTBLANK、ROUND/ABS/MOD、IF/IFERROR/AND/OR、VLOOKUP/HLOOKUP/INDEX/MATCH、COUNTIF/SUMIF/COUNTIFS/SUMIFS、文本与日期函数），并与公式的缓存值比较。返回计算值、不一致项（缓存 vs 计算）、无法计算的公式和工作簿版本。只读，不写盘。用于不打开 Excel 也能确认编辑结果。',
    'xlsx_backup.description': '列出或恢复工作簿的自动备份。每次成功的 xlsx_edit 在写入前备份。恢复会校验备份、先备份当前文件、原子替换并再次校验。',
    'xlsx_batch.description': '一次调用对多个工作簿应用同一组操作，或分别应用每个文件的操作列表。每个文件独立事务：备份、校验、审计；默认某个文件失败不会阻止后续文件（continueOnError）。返回逐文件结果摘要，含版本、变更数、告警和备份 id。用 dryRun 可在不写盘的情况下验证整批操作。',
    'xlsx_visual.description': '通过 Host 的 Office 引擎把工作表（或区域）渲染成 PNG，并与已保存的基线图或显式给出的期望 PNG 比较。动作：render（返回 PNG 路径）、capture（把当前渲染保存为新基线）、compare（重新渲染并报告变化像素与区域）。布局或格式编辑后用它确认视觉结果；也可以给 xlsx_edit 传 visual:true，在写入后自动比较。',
    'xlsx_audit.description': '读取 .dsh-xlsx/audit.jsonl 中的工作簿审计记录：谁在何时改了哪个文件、哪些单元格、用哪个备份可以恢复该版本。可按路径、会话、工具或时间过滤。只读。',
    'xlsx_convert.description': '通过 Host 的 Office 引擎把旧格式工作簿转换成 .xlsx：.xls 与 .ods 会写成真正的 .xlsx 包，之后可用其他工具编辑。返回输出路径和告警列表；源文件不会被修改。',
    'xlsx_rollback.description': '用指定备份恢复一个工作簿。等价于 xlsx_backup action:"restore"，包含安全备份与校验；以斜杠命令形式暴露给 Client 的备份时间线。',
  },
}

const SHARED_TEXT = {
  en: {
    'hint.noBackups': 'No backups yet; the first xlsx_edit with backup enabled creates one.',
    'hint.restore': 'Pass a backup id to action="restore" to roll back.',
    'hint.reRead': 'Re-read the workbook and retry the edit.',
    'hint.dryRun': 'Nothing was written. Re-run without dryRun to apply.',
    'hint.converted': 'The .xls source was converted to .xlsx by the Office engine; formulas, charts and formatting may be normalized by the conversion.',
    'hint.savedAs': 'A .xls workbook cannot be written in place by this plugin; the edited result was saved as .xlsx. Convert the source with xlsx_convert if you need a stable copy.',
    'hint.visualBaseline': 'No baseline existed for this view; the current render was captured as the new baseline. Run the same edit again to compare.',
    'label.audit': 'audit',
  },
  zh: {
    'hint.noBackups': '还没有备份；第一次启用备份的 xlsx_edit 会创建。',
    'hint.restore': '把备份 id 传给 action="restore" 即可回滚。',
    'hint.reRead': '重新读取工作簿后再试。',
    'hint.dryRun': '没有写入任何内容；去掉 dryRun 再运行即可应用。',
    'hint.converted': '.xls 源文件已由 Office 引擎转换成 .xlsx；公式、图表和格式可能被转换过程规范化。',
    'hint.savedAs': '本插件无法就地写入 .xls；编辑结果已另存为 .xlsx。需要稳定副本时先用 xlsx_convert 转换源文件。',
    'hint.visualBaseline': '该视图还没有基线；当前渲染已保存为新基线，再次执行同一编辑即可比较。',
    'label.audit': '审计',
  },
}

/**
 * Resolve the effective locale: an explicit `en`/`zh` wins, `auto` follows
 * the process locale, falling back to English.
 * @param {unknown} requested
 * @returns {Locale}
 */
export function resolveLocale(requested) {
  const value = typeof requested === 'string' ? requested.trim().toLowerCase() : 'auto'
  if (value === 'zh' || value === 'zh-cn' || value === 'zh-hans' || value === 'cn') return 'zh'
  if (value === 'en' || value === 'en-us' || value === 'en-gb') return 'en'
  if (value !== 'auto' && value !== '') return 'en'
  const env = `${process.env.LC_ALL ?? ''} ${process.env.LC_MESSAGES ?? ''} ${process.env.LANG ?? ''}`.toLowerCase()
  if (/(^|\s|[._-])zh/u.test(env)) return 'zh'
  try {
    const resolved = Intl.DateTimeFormat().resolvedOptions().locale ?? ''
    if (resolved.toLowerCase().startsWith('zh')) return 'zh'
  } catch { /* keep English */ }
  return 'en'
}

/**
 * One tool's description in the requested locale.
 * @param {Locale} locale
 * @param {string} tool
 */
export function toolDescription(locale, tool) {
  return TOOL_TEXT[locale]?.[`${tool}.description`] ?? TOOL_TEXT.en[`${tool}.description`] ?? ''
}

/** @param {Locale} locale @param {string} key */
export function sharedText(locale, key) {
  return SHARED_TEXT[locale]?.[key] ?? SHARED_TEXT.en[key] ?? key
}

/**
 * Build the full description map for one locale.
 * @param {Locale} locale
 */
export function descriptionsFor(locale) {
  const tools = ['xlsx_inspect', 'xlsx_read', 'xlsx_create', 'xlsx_edit', 'xlsx_calc', 'xlsx_backup', 'xlsx_batch', 'xlsx_visual', 'xlsx_audit', 'xlsx_convert', 'xlsx_rollback']
  const output = {}
  for (const tool of tools) output[tool] = toolDescription(locale, tool)
  return output
}

/** Presentation titles used by presentCall, localized. @param {Locale} locale */
export function presentationTitles(locale) {
  return locale === 'zh'
    ? { inspect: '检查', read: '读取', create: '新建', edit: '编辑', calc: '计算', backup: '备份', batch: '批量', visual: '视觉校验', audit: '审计', convert: '转换' }
    : { inspect: 'Inspect', read: 'Read', create: 'Create', edit: 'Edit', calc: 'Calculate', backup: 'Backup', batch: 'Batch', visual: 'Visual check', audit: 'Audit', convert: 'Convert' }
}

export { TOOL_TEXT, SHARED_TEXT }
