![在不破坏图表、样式和批注的前提下就地读写工作簿](preview.svg)

## 能做什么

- **十四个工具**：检查、读取、画像、新建、编辑、后台任务、计算、备份、批量、视觉校验、审计、导出、分析、转换。
- **原生 OOXML 编辑**：只重写被改动的部件，图表、透视、批注、表格与 VBA 保持字节不变。
- **新增原生内容**：旧式批注与 VML、页面设置/打印区域/重复标题/页眉页脚、柱形/条形/折线/面积/饼图、迷你图；Host Office 引擎可用时支持 PDF 导出与 LibreOffice 重算。
- **静态审计与版式修复**：`xlsx_analyze` 不依赖 Excel 即报告公式依赖、硬编码常量/覆盖、版式风险（`###`、截断、溢出、换行裁切、列宽不足）以及预计打印分页方案。成功写入会返回紧凑的 `layoutReview`；`autoFitRows` 为换行文本补足行高，`autoFitColumns` 只加宽被截断或显示 `###` 的列（`overflow` 仅作提示）。
- **安全写入**：备份、原子替换、重新打开校验、`expectVersion` 版本守卫，以及回滚命令。
- **工作区可见状态**：备份、`audit.jsonl`、视觉基线与转换临时文件都在 `<工作区>/.dsh-xlsx/`。
- **兼容旧格式**：`.xls`/`.ods` 通过 Host 的 Office 引擎读取、计算和转换；编辑结果另存为 `.xlsx`。
- **结构化错误**（`{code, message, hint, retryable}`）、与 DSH 沙箱/审批对齐、中英文工具文案。
- **Client 卡片**：工作表预览、变更 diff、备份时间线与一键回滚。

## 版本更新

### v1.4.1（2026-12-25）

- **定向写入**：所有工作表级 `xlsx_edit` 操作必须显式传 `sheet`；缺省及顶层默认表会被拒绝，不再静默落到首张可见表。改名/交换结果返回具体的 `referenceChanges`（含三维引用）；失败事务用 `stagedOperations` 与 `committedOperations` 区分暂存和已提交。
- **计算可靠性**：内容变化会跨表清理受影响的下游公式缓存，`calculate:true` 覆盖整本工作簿。内置引擎支持 `SUMPRODUCT` 中的区域比较与数组运算；深依赖链触发调用栈保护时不再伪造 `#VALUE!`。
- **交付门禁**：`engine:"auto"` 在 Host Office 可用时以 Office 重算为权威，advisory 发现不再单独阻断就绪；新增显式 `visualViews` 与打印分页建议。

### v1.3.1（2026-12-23）

- **换行与行高**：新增 `autoFitRows` 操作，为换行后被裁切的文本补足行高（可用 `rows` 限定范围，`maxHeight` 默认 409 磅，合并区域按整段行高计算），不改列宽。`autoFitColumns` 现在只加宽数值 `###` 或真正被截断的列，不再为换行裁切或可正常溢出的文本加宽，`overflow` 仅作信息提示。
- **写入后版式反馈**：`xlsx_edit` 与 `xlsx_create` 成功写入后默认返回紧凑的 `layoutReview`，包含 `issueCounts`、每表前 20 条问题及 `suggestedAction`（换行裁切 → 增高行，`###`/截断 → 加宽列）。传 `layout: false` 可关闭，`layoutMaxIssues`/`layoutMaxCells` 可调整预算；自动视觉对比结果保留 `visual.layout`。
- **样式与校验**：修正行/列默认样式的合并语义并新增 `mode`（`merge`/`replace`）：列样式以该列原有默认样式为基线，且不覆盖单元格显式样式；`row.height` 与 `row.heights` 支持 `"auto"` 清除自定义行高。完善对齐、边框、布尔字段、`numFmt` 等样式校验，并兼容 OOXML 布尔写法（如 `wrapText="true"`）。
- **版式诊断**：完善合并区域的换行与行高判断、列宽/行高建议及诊断输出，并补充回归测试与文档。

### v1.3.0（2026-12-17）

- **默认使用原生工具**：运行时注册同名 `office-xlsx` skill 覆盖 DSH 内置 skill，并在可见 `xlsx_*` 工具时附加默认路由提示，让模型默认用本插件处理 `.xlsx`/`.xlsm`/`.xltx`/`.xltm`/`.xls`/`.ods`，无需每次提醒；用户明确要求 Python 流程时仍按用户要求执行。
- **新增三个工具（共 13 个）**：`xlsx_job` 查询或等待后台编辑/批量任务；`xlsx_export` 经 Host Office 引擎导出 PDF；`xlsx_analyze` 做不依赖 Office 的静态审计（公式依赖、不支持的函数、外部引用、硬编码常量/覆盖、版式风险、预计打印分页）。
- **计算与缓存**：`xlsx_calc` 内置引擎扩充至 60+ 个函数（新增 `ROW`/`ROWS`/`COLUMN`/`COLUMNS`、`EDATE`/`EOMONTH`/`DATEDIF`、`SUMPRODUCT` 等），新增 `engine: "office"` LibreOffice 重算、`persist: true` 写回缓存、`filter`/`maxEntries` 与后台计算。`xlsx_edit` 支持 `calculate: true`/`calculateAll`/`recalculateSheets` 把公式结果写为缓存值，并提供 `formulaLint`/`sampleCheck`/`dependencyCheck`；`xlsx_read` 可用 `include: ["calculation"]` 查看 `formulaCache`；编辑结果新增 `applied`/`executedOperations`，数值输出统一清洗 `-0` 与非有限值。
- **编辑能力扩展**：`xlsx_edit` 新增 `fillDown`/`fillRight`、`dataValidation`、`conditionalFormat`、`protect`、`hyperlink`、`comment`（旧式批注 + VML）、`pageSetup`（页面/打印选项、打印区域/重复标题、页眉页脚）、`chart`（柱形/条形/折线/面积/饼图）与 `sparkline` 迷你图；`xlsx_read` 可读取页面设置。新增紧凑的 `row.heights`/`column.widths`、`style.ranges` 与 `autoFitColumns`，取消单次 operations 数量及样式/清除区域、`cells` 数组的旧上限。
- **视觉与诊断增强**：`xlsx_visual` 结果附带工作表版式诊断（`###`、截断/溢出、换行裁切、列宽不足、打印分页估算），支持 `page`/`pages` 按打印页分别渲染 PNG，并新增 `hideFilterButtons`、`scale`、`fitToWidth` 选项；渲染失败仍不会阻塞编辑。

### v1.2.0（2026-12-11）

- **工具从 4 个扩展到 10 个**：新增 `xlsx_create`（新建工作簿、多工作表或字节级复制模板）、`xlsx_calc`（内置引擎计算 56 个常用函数并与缓存值对比）、`xlsx_batch`（多工作簿批量事务，支持 `dryRun`/`continueOnError`）、`xlsx_visual`（经 Host Office 引擎渲染 PNG 并与基线逐像素比较）、`xlsx_audit`（查询 JSONL 审计记录）、`xlsx_convert`（经 Host Office 引擎把 `.xls`/`.ods` 转为 `.xlsx`）。
- **结构与数据操作**：`xlsx_edit` 新增 `insertRows`/`deleteRows`/`insertColumns`/`deleteColumns`（同步平移/收缩公式、定义名称、表格、筛选、验证、超链接、图表系列与透视缓存源，数组公式被切开时拒绝）、`append`、`sort`、`dedupe`、`replace`，并支持 `dryRun` 预览；`xlsx_create` 可在同一次调用里写表头、值、公式、样式、列宽、冻结、筛选、表格与定义名称。
- **Client 卡片与回滚**：新增 `/xlsx-rollback` 命令和每个工具对应的 Client 卡片，展示工作表预览、差异高亮、备份时间线，并支持一键回滚。
- **设置与工作区状态**：备份、审计、视觉模式、语言等配置改为 volatile Config，在插件设置页修改后即时生效；备份、`audit.jsonl`、视觉基线与转换临时文件统一放在 `<工作区>/.dsh-xlsx/`。
- **错误与兼容**：错误以 `{code, message, hint, retryable}` 结构化返回并与 DSH 沙箱/审批策略对齐，提供中英文工具文案。`.xls`/`.ods` 可经 Host Office 引擎读取、计算和转换，编辑结果另存为 `.xlsx`，源文件不变。
- **自动视觉校验**：`xlsx_edit` 写入后按 `visualMode` 自动对比基线或采集基线；Office 引擎不可用或渲染失败不会让编辑失败。

### v1.0.0（2026-12-10）

- 首个版本：原生 OOXML 就地读写 Excel，不重建整个工作簿；图表、图片、透视缓存、批注、表格、定义名称与 VBA 按字节保留，运行时零第三方依赖。
- 四个核心工具：`xlsx_inspect`（工作簿结构、特性与样式总览）、`xlsx_read`（读取区域的值、公式、样式、合并与布局）、`xlsx_edit`（一次事务执行批量编辑）、`xlsx_backup`（列出并恢复自动备份）。
- `xlsx_edit` 支持 `set`、`style`、`clear`、`merge`/`unmerge`、`column`、`row`、`freeze`、`autofilter`、`layout`、`sheet`（增删改移复制）与 `defineName`。
- 每次写入都带 `expectVersion` 版本守卫、写入前备份、原子替换、重新打开校验与失败恢复；支持 `.xlsx`、`.xlsm`、`.xltx`、`.xltm`。
