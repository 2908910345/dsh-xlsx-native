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
    'xlsx_inspect.description': 'Inspect an Excel workbook (.xlsx/.xlsm/.xls) before editing: sheets and visibility, used ranges, tables, charts, images, comments, validations, conditional formats, defined names, sparklines, styles and warnings. Read-only; returns a version token for xlsx_edit. Call this first, then xlsx_read for cell values.',
    'xlsx_read.description': 'Read one range of an Excel worksheet. Returns a 2D values matrix, sparse formulas, deduplicated cell styles, merged ranges and layout (freeze, auto filter, row heights, column widths). Dates are ISO strings and are marked in types. Pass include:["pageSetup"] for print settings, margins, headers/footers, print area/titles and manual page breaks. Use maxCells to bound output; nextRange continues where it stopped. Read-only.',
    'xlsx_profile.description': 'Read-only data profile for AI-friendly workbook understanding. Finds likely header rows and candidate table regions (including declared Excel tables), classifies each column (number, percentage, date, text, identifier, measure, dimension, mixed), and reports null/blank ratios, distinct-value and formula coverage, numeric/date ranges, suggested number formats and data-quality issues such as numbers or dates stored as text, duplicate/blank headers, mixed types and error values. Use before choosing ranges, formulas, charts or validation; results are deterministic estimates and bounded by maxRows/maxColumns/maxDistinct.',
    'xlsx_create.description': 'Create a new .xlsx workbook, or copy a template byte-for-byte, and optionally populate it in the same call. Pass sheets to create several blank worksheets, or operations (the same objects xlsx_edit accepts) to write headers, values, formulas, styles, column widths, freeze panes, auto filters, tables and defined names immediately. A new workbook starts from a minimal valid package; a template copy keeps every part (charts, pivots, VBA) untouched unless operations are given. Use overwrite:true to replace an existing file (its previous bytes are backed up).',
    'xlsx_edit.description': 'Atomically edit an Excel workbook: values, formulas, styles, clears, merges, column/row layout, freeze, auto filter, worksheet add/rename/swap/delete/move/duplicate, defined names, insert/delete rows or columns, append rows, fillDown/fillRight, sort, dedupe and find/replace, plus native dataValidation, conditionalFormat, protect, hyperlink, comment (legacy cell notes with VML), pageSetup (orientation, paper size, scale, fit-to-page, margins, print area/titles, header/footer, print options), chart (column/bar/line/area/pie) and sparkline operations. Operations apply in order; the file is backed up (default), written atomically, reopened and verified. Insert/delete translates every affected formula, defined name, table range, conditional format, validation, hyperlink, chart series and pivot-cache source. Rename/swap rewrites single-sheet and 3-D references, reports referenceChanges with exact cells/parts, and all worksheet-scoped writes require an explicit sheet. Content changes invalidate affected downstream caches; calculate:true (or calculateAll:true) evaluates the whole workbook and persists computed caches, while recalculateSheets limits scope when explicitly requested. Results include applied/committed/rolledBack, committedOperations and stagedOperations, and failed edits never report staged work as executed. Use valueType or automatic ISO detection for date inputs, compact row.heights / column.widths maps, style.ranges, autoFitColumns to widen hash/truncated columns, and autoFitRows to give wrapped text enough row height (wrap itself does not change row height). Successful edits include a compact layoutReview with issueCounts and suggested actions (pass layout:false to skip). A write to a non-anchor cell of a merged range is refused. An edit that changes nothing returns unchanged:true without writing. Use expectVersion from xlsx_inspect/xlsx_read to reject stale edits. Extras: style.preset (title/header/input/formula/total/note/warning/success/error/kpi/zebra), styleFrom (copy an existing cell style), formatTable (one-call consistent table makeover with presets/print/zebra/number formats), table (native Excel table create/update/resize/rename/delete), conditionalFormat presets/custom thresholds/remove/replace, dataValidation templates, and chart create/update/delete with colors, labels, axes, legend and stacking. Prefer one call with several operations over many calls.',
    'xlsx_job.description': 'Query a background xlsx_edit/xlsx_batch/xlsx_calc job started when the call exceeded its wait threshold. Returns running status or the final result including the committed version and change summary. Pass waitMs to block until the job settles (max 300000). Finished jobs are kept for the latest 100 operations.',
    'xlsx_calc.description': 'Evaluate a workbook\'s stored formulas and compare each result with the formula\'s cached value. engine:"builtin" (default) uses the in-process formula engine (including SUM/AVERAGE/INDEX/MATCH/VLOOKUP, SUMIFS/COUNTIFS, ROW/ROWS/COLUMN/COLUMNS, EDATE/EOMONTH/DATEDIF, SUMPRODUCT, text and date functions); engine:"office" sends an in-memory copy to the Host LibreOffice engine so formulas beyond the built-in set are recalculated, and reports its cached values. Returns calculated values, mismatches (cached vs computed), formulas the engine cannot evaluate, and the workbook version. Pass overrides (an array of {sheet, ref, value}) for an in-memory what-if: those cells are changed temporarily, the workbook is recalculated, and key results are returned without writing anything. Pass persist:true (without overrides) to write computed caches back atomically with backup/audit; filter/maxEntries select and bound returned results; background/waitMs turn long calculations into jobs. Pass assertions [{sheet,ref,expected,tolerance?}] for expected-value checks, and cases [{name?,overrides?,assertions}] for independent in-memory what-if regression tests; results include assertionStatus/assertionSummary and per-case passed/actual details. Assertions/cases require engine:"builtin" and cannot be combined with persist.',
    'xlsx_backup.description': 'List or restore automatic backups for a workbook. Each successful xlsx_edit creates a backup before writing. Restore validates the backup, backs up the current file, replaces it atomically and verifies the result.',
    'xlsx_batch.description': 'Apply one operation list to many workbooks in one call, or apply per-file operation lists. Each file is edited in its own atomic transaction with backup, verification and audit; one failure does not stop later files unless continueOnError is false. Returns a per-file result summary with versions, change counts, warnings and backup ids. Use dryRun to validate the whole batch without writing.',
    'xlsx_visual.description': 'Render a worksheet (or a range) to PNG through the Host Office engine and compare it with a stored baseline image or an author-supplied expected PNG. Actions: render (return the PNG path), capture (save the current render as the new baseline), compare (render again and report changed pixels and regions). Results include native layout diagnostics: numeric cells that will show ###, truncated or overflowing text, wrapped text clipped by row height, narrow columns and an estimated print-pagination plan; pass layout:false to skip. Pass page (1-based) or pages:true to render printed pages separately as PNGs (baselines are not used in paginated preview mode). Options hideFilterButtons, scale (10-400) and fitToWidth (true or pages wide) render from an in-memory transformed copy without modifying the source. Use it after layout or formatting edits to prove the visual result, or pass visual:true to xlsx_edit to compare automatically after a write.',
    'xlsx_audit.description': 'Read the workbook audit trail kept in .dsh-xlsx/audit.jsonl: who changed which file, when, which cells changed and which backup restores that version. Filter by path, session, tool or time. Read-only.',
    'xlsx_convert.description': 'Convert a legacy workbook to .xlsx through the Host Office engine: .xls and .ods are written as a real .xlsx package that the other tools can edit. Returns the output path and a warning list; the source file is never modified.',
    'xlsx_export.description': 'Export a workbook to PDF through the Host Office engine without modifying the source. Writes the PDF atomically (default destination: same name with .pdf), refuses to overwrite an existing PDF unless overwrite:true (the previous PDF is backed up), validates the PDF header and records the export in the audit trail. Pass expectVersion to refuse exporting a changed workbook.',
    'xlsx_analyze.description': 'Read-only workbook audit. mode:"audit" (default) reports formula dependencies, hard-coded numbers, layout diagnostics and an estimated print plan, bounded by maxEntries/maxCells/maxIssues with constant filters. mode:"delivery" runs the readiness gate with formula errors, stale caches, data-quality, layout and hardcoded checks. engine:"auto" (default) uses Host Office recalculation when available and otherwise falls back to builtin, reporting which engine was authoritative; engine:"office" requires Office and engine:"builtin" never invokes it. Advisory findings stay visible but do not gate readiness; blocking findings and mandatory not-checked coverage do. visual:true renders args.sheet/args.range or explicit visualViews (up to 8); unchecked views are never treated as passed. Read-only.',
    'xlsx_rollback.description': 'Restore one workbook from a named backup. Equivalent to xlsx_backup action:"restore" with the safety backup and verification; exposed as a slash command for the Client backup timeline.',
  },
  zh: {
    'xlsx_inspect.description': '编辑前先检查 Excel 工作簿（.xlsx/.xlsm/.xls）：工作表与可见性、已用区域、表格、图表、图片、批注、验证、条件格式、定义名称、迷你图、样式和告警。只读；返回供 xlsx_edit 使用的版本号。先调用它，再用 xlsx_read 读取单元格值。',
    'xlsx_read.description': '读取一个工作表区域。返回二维值矩阵、稀疏公式、去重后的单元格样式、合并区域和布局（冻结、自动筛选、行高、列宽）。日期以 ISO 字符串返回并在 types 中标注。传 include:["pageSetup"] 可返回页面设置、页边距、页眉页脚、打印区域/标题和手动分页符。用 maxCells 限制输出；截断时可用 nextRange 继续读取。只读。',
    'xlsx_profile.description': '只读数据画像，帮助 AI 看懂工作簿数据。自动识别候选表头和数据区（包括已声明的 Excel 表格），逐列判断数字、百分比、日期、文本、标识列、度量列、维度列或混合类型，并返回空值率、非重复值、公式占比、数值/日期范围、建议数字格式与数据质量信号（数字或日期存成文本、重复/空白表头、类型混杂、错误值）。选区域、写公式、做图表或数据验证前调用；结果为确定性估算，受 maxRows/maxColumns/maxDistinct 限制。',
    'xlsx_create.description': '新建 .xlsx 工作簿，或按字节复制模板，并可在同一次调用中填充内容。用 sheets 建多个空工作表，或用 operations（与 xlsx_edit 相同的对象）直接写表头、值、公式、样式、列宽、冻结、筛选、表格和定义名称。新建簿从最小合法包开始；模板复制默认逐字节保留图表、透视和 VBA。overwrite:true 可覆盖已有文件（会保留备份）。',
    'xlsx_edit.description': '原子编辑 Excel 工作簿：值、公式、样式、清除、合并、行列布局、冻结、自动筛选、工作表增删改名交换排序复制、定义名称、插入/删除行列、追加行、fillDown/fillRight、排序、去重、查找替换，以及原生数据验证、条件格式、工作表保护、超链接、批注（旧式单元格批注，含 VML）、页面设置（方向、纸张、缩放、适应页宽、页边距、打印区域/标题、页眉页脚、打印选项）、图表（柱形/条形/折线/面积/饼图）和迷你图操作。操作按顺序执行；默认先备份、原子写入、重新打开校验。插入/删除行列会同步平移受影响的公式、定义名称、表格范围、条件格式、验证、超链接、图表系列和透视缓存源；工作表改名/交换会改写普通与三维引用，并以 referenceChanges 报告具体单元格/部件，所有工作表级写操作必须显式指定 sheet。内容变化会让受影响的下游缓存失效；calculate:true（或 calculateAll:true）用内置引擎计算整本工作簿并写回缓存，recalculateSheets 仅在显式指定时缩小范围。结果包含 applied/committed/rolledBack、committedOperations 与 stagedOperations；失败的编辑不会把暂存操作报告为已执行。日期输入支持自动识别 ISO 日期或 valueType，可用 row.heights / column.widths 紧凑批量设置行列尺寸、style.ranges 批量设样式、autoFitColumns 自动加宽被截断的列，以及 autoFitRows 为换行文本补足行高（wrap 本身不改行高）。成功写入会附带紧凑的 layoutReview（issueCounts 与建议动作），传 layout:false 可跳过。写合并区非锚点单元格会被拒绝；没有实际变化的编辑返回 unchanged:true 且不写盘。用 xlsx_inspect/xlsx_read 返回的 expectVersion 防止覆盖并发修改。新增：style.preset 语义样式预设、styleFrom 复用已有单元格样式、formatTable 一键统一美化、table 原生表格增改删、conditionalFormat 常用预设/自定义阈值/删除替换、dataValidation 模板，以及图表更新/删除、配色、数据标签、坐标轴、图例与堆叠。尽量一次调用包含多个操作。',
    'xlsx_job.description': '查询因等待超时而转到后台的 xlsx_edit/xlsx_batch/xlsx_calc 任务。返回运行状态，或包含最终版本号与变更摘要的结果。传 waitMs 可等待任务完成（最多 300000 毫秒）。最近 100 个已结束任务会被保留。',
    'xlsx_calc.description': '计算工作簿中已保存的公式并与公式的缓存值比较。engine:"builtin"（默认）使用进程内公式引擎（含 SUM/AVERAGE/INDEX/MATCH/VLOOKUP、SUMIFS/COUNTIFS、ROW/ROWS/COLUMN/COLUMNS、EDATE/EOMONTH/DATEDIF、SUMPRODUCT、文本与日期函数）；engine:"office" 把内存副本交给 Host 的 LibreOffice 引擎重算，可覆盖内置引擎不支持的公式并返回其缓存结果。返回计算值、不一致项（缓存 vs 计算）、无法计算的公式和工作簿版本。传 overrides（{sheet, ref, value} 数组）可在内存中做情景试算：临时改动这些输入、重算并返回关键结果，不写入工作簿。传 persist:true（不可与 overrides 同用）会把计算出的缓存值带备份、审计地原子写回工作簿；filter/maxEntries 过滤并限制返回项；background/waitMs 可把耗时计算转为后台任务。传 assertions（{sheet,ref,expected,tolerance?}）做期望值断言，传 cases（{name?,overrides?,assertions}）做独立的内存情景回归测试；返回 assertionStatus/assertionSummary 与逐例实际值。断言/情景测试目前要求 engine:"builtin"，且不可与 persist 同用。用于不打开 Excel 也能确认编辑结果。',
    'xlsx_backup.description': '列出或恢复工作簿的自动备份。每次成功的 xlsx_edit 在写入前备份。恢复会校验备份、先备份当前文件、原子替换并再次校验。',
    'xlsx_batch.description': '一次调用对多个工作簿应用同一组操作，或分别应用每个文件的操作列表。每个文件独立事务：备份、校验、审计；默认某个文件失败不会阻止后续文件（continueOnError）。返回逐文件结果摘要，含版本、变更数、告警和备份 id。用 dryRun 可在不写盘的情况下验证整批操作。',
    'xlsx_visual.description': '通过 Host 的 Office 引擎把工作表（或区域）渲染成 PNG，并与已保存的基线图或显式给出的期望 PNG 比较。动作：render（返回 PNG 路径）、capture（把当前渲染保存为新基线）、compare（重新渲染并报告变化像素与区域）。结果附带原生版式检测：将显示为 ### 的数值单元格、被截断或溢出的文本、因行高不足被裁掉的换行文本、列宽不足及预计打印分页方案；传 layout:false 可跳过。传 page（从 1 开始）或 pages:true 可把打印页分别渲染为 PNG（分页预览模式不使用基线）。支持 hideFilterButtons（隐藏筛选按钮）、scale（10-400 缩放）与 fitToWidth（按页宽自适应），只修改内存副本不影响源文件。布局或格式编辑后用它确认视觉结果；也可以给 xlsx_edit 传 visual:true，在写入后自动比较。',
    'xlsx_audit.description': '读取 .dsh-xlsx/audit.jsonl 中的工作簿审计记录：谁在何时改了哪个文件、哪些单元格、用哪个备份可以恢复该版本。可按路径、会话、工具或时间过滤。只读。',
    'xlsx_convert.description': '通过 Host 的 Office 引擎把旧格式工作簿转换成 .xlsx：.xls 与 .ods 会写成真正的 .xlsx 包，之后可用其他工具编辑。返回输出路径和告警列表；源文件不会被修改。',
    'xlsx_export.description': '通过 Host 的 Office 引擎把工作簿导出为 PDF，不修改源文件。原子写入 PDF（默认与源文件同名、扩展名 .pdf）；目标已存在时默认拒绝覆盖（overwrite:true 时先备份旧 PDF）；校验 PDF 头并把导出记入审计日志。传 expectVersion 可在源文件已变化时拒绝导出。',
    'xlsx_analyze.description': '只读工作簿审计。mode:"audit"（默认）返回公式依赖、硬编码、版式诊断与预计打印方案，受 maxEntries/maxCells/maxIssues 限制，常量可用 ignoreConstantValues、ignoreConstantBelow、ignoreConstantCells 过滤。mode:"delivery" 运行交付门禁，覆盖公式错误、过期缓存、数据质量、版式与硬编码。engine:"auto"（默认）在 Host Office 可用时以 Office 重算为权威，否则回退 builtin 并报告实际引擎；engine:"office" 强制使用 Office，engine:"builtin" 不调用 Office。advisory 发现会保留展示但不阻断；blocking 与必须检查却 not-checked 的覆盖缺口仍会阻止就绪。visual:true 渲染 args.sheet/args.range 或显式 visualViews（最多 8 个）；未完成的视图不会被当作通过。只读。',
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
  const tools = ['xlsx_inspect', 'xlsx_read', 'xlsx_profile', 'xlsx_create', 'xlsx_edit', 'xlsx_job', 'xlsx_calc', 'xlsx_backup', 'xlsx_batch', 'xlsx_visual', 'xlsx_audit', 'xlsx_export', 'xlsx_analyze', 'xlsx_convert', 'xlsx_rollback']
  const output = {}
  for (const tool of tools) output[tool] = toolDescription(locale, tool)
  return output
}

/** Presentation titles used by presentCall, localized. @param {Locale} locale */
export function presentationTitles(locale) {
  return locale === 'zh'
    ? { inspect: '检查', read: '读取', profile: '数据画像', create: '新建', edit: '编辑', job: '后台任务', calc: '计算', backup: '备份', batch: '批量', visual: '视觉校验', audit: '审计', export: '导出', analyze: '分析', convert: '转换' }
    : { inspect: 'Inspect', read: 'Read', profile: 'Profile', create: 'Create', edit: 'Edit', job: 'Job', calc: 'Calculate', backup: 'Backup', batch: 'Batch', visual: 'Visual check', audit: 'Audit', export: 'Export', analyze: 'Analyze', convert: 'Convert' }
}

export { TOOL_TEXT, SHARED_TEXT }
