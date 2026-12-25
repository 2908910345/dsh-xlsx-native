# dsh-xlsx-native

给 **DeepSeek Harness** 用的原生 Excel 读写工具。模型不用再每次临时写 Python 脚本：十四个工具完成"数据画像、看懂、读取、编辑、批量、后台任务、审计、视觉校验、PDF 导出、静态分析、回滚"。

[English](README.md)

## 为什么

通用表格库会把整个工作簿读进自己的模型再整体保存。方便，但图表、数据透视表、切片器、主题、批注、VBA 经常因此消失，一次"小修改"就变成一份损坏的报表。

`dsh-xlsx-native` 把工作簿当成它本来的样子：一个由 OOXML 部件组成的 ZIP 包。它只修改操作真正涉及的部件，其余部件按原字节透传；写入前备份、原子替换、重新打开并校验被编辑的单元格后才报告成功。

- **运行时零依赖**：只用 Node 内置的 `zlib`、`crypto`、`fs`、`path`、`os`，无需构建，也无需下载依赖。
- **不用 Python**：没有解释器路径、环境漂移和启动开销。
- **不重建工作簿**：图表、图片、透视缓存、批注、表格、定义名称和 `vbaProject.bin` 原样保留。
- **不盲改**：写入前可读样式、日期、合并、冻结、筛选、列宽行高。
- **失败可恢复**：自动备份、`expectVersion` 版本守卫、原子重命名、备份恢复工具。

## 默认使用原生工具

安装后不需要每次对模型说“只用这个插件”。Host 提供 skill 和 system prompt 服务时，插件会自动做两件事：

- 注册一个同名的运行时 `office-xlsx` skill，覆盖 DSH 自带的 `office-xlsx` skill。内置版本开头写着“除非用户或 AGENTS.md 指定其他库，否则用 openpyxl 和 pandas”，这正是之前必须口头强调的原因。覆盖后，模型通过原有的 `office` → `office-xlsx` 路由读到的就是这套 `xlsx_*` 流程。
- 注册一条 system prompt 指令：当前步骤能看到 `xlsx_inspect` 时，要求模型对 `.xlsx`、`.xlsm`、`.xltx`、`.xltm`、`.xls`、`.ods` 使用 `xlsx_*` 工具，不要写 Python 或 shell 脚本，也不要用通用的 `office_render`/`office_convert`/`office_recalculate` 工具处理 Excel，或为 Excel 任务调用 `load_workspace_dependencies`。

用户明确要求 Python 流程时仍按用户要求执行。这是提示词层面的默认路由，不是工具级隔离；要完全关闭，停用插件即可。极简 Host 如果没有 skill 或 system prompt 服务，插件仍会正常注册工具。升级后请开新会话验证，已有会话历史里可能还留着旧的内置 skill 指令。

## 工具

| 工具 | 作用 |
|---|---|
| `xlsx_inspect` | 工作簿总览：工作表与可见性、已用区域、表格、图表、图片、批注、迷你图、数据验证、条件格式、定义名称、样式库、警告、版本令牌。只读。 |
| `xlsx_read` | 读取指定区域：二维值、稀疏公式、去重样式、日期类型、合并、布局（冻结/筛选/行高/列宽），可选验证、批注、超链接、表格、条件格式和页面设置（打印设置、页边距、页眉页脚、打印区域/标题、手动分页符）。只读。 |
| `xlsx_create` | 新建 `.xlsx`：空白工作簿、多工作表，或字节级复制模板；可在同一次调用里写表头、公式、样式、列宽、冻结、筛选、表格与定义名称。 |
| `xlsx_edit` | 一次事务执行一批操作：值、公式、样式、清除、合并、列、行、插入/删除行列、追加行、排序、去重、查找替换、冻结、筛选、布局、工作表增删改移复制与交换、定义名称、数据验证、条件格式、保护、超链接、批注、页面设置、图表、迷你图、`autoFitColumns` 与 `autoFitRows`。成功写入默认返回紧凑的 `layoutReview`。 |
| `xlsx_job` | 查询/等待超过等待阈值后转入后台的 `xlsx_edit`/`xlsx_batch` 任务，返回最终版本号与变更摘要；`waitMs` 可等待任务完成。 |
| `xlsx_calc` | 计算工作簿中的公式并与文件里的缓存值对比，返回 `calculated`、`mismatch`、`unsupported`。`engine: "builtin"` 使用进程内公式引擎（含 ROW/ROWS/COLUMN/COLUMNS、EDATE/EOMONTH/DATEDIF、SUMPRODUCT）；`engine: "office"` 把内存副本交给 Host 的 LibreOffice 引擎重算，可覆盖内置引擎不支持的公式。只读。 |
| `xlsx_backup` | 列出自动备份，或恢复指定备份（恢复前会再备份当前文件）。Client 卡片提供一键回滚（走 `/xlsx-rollback` 命令）。 |
| `xlsx_batch` | 一次调用对多个工作簿应用同一组操作，或逐文件操作；每个文件独立事务，支持 `continueOnError` 与 `dryRun`，返回逐文件结果。 |
| `xlsx_visual` | 通过 Host 的 Office 引擎把工作表/区域渲染成 PNG，并与基线比较：`render`、`capture`、`compare`，返回变化像素比例和差异区域。结果附带原生版式检测（`###`、截断、溢出、换行裁切、列宽不足、打印分页估算）；`page`/`pages` 可把打印页分别渲染为 PNG。 |
| `xlsx_audit` | 读取 `.dsh-xlsx/audit.jsonl`：谁在何时改了哪个文件、哪些单元格、用哪个备份恢复该版本。 |
| `xlsx_export` | 通过 Host 的 Office 引擎把工作簿导出为 PDF（原子写入、PDF 头校验、覆盖前备份、审计记录、`expectVersion` 守卫）；源文件不变。 |
| `xlsx_analyze` | 只读结构审计（公式依赖、定义名称、不支持的函数、外部引用、硬编码、版式与打印分页）及交付门禁；delivery 在 Office 可用时以 Office 重算为权威（`engine:"auto"`），区分 advisory 与阻断项，并可用 `visualViews` 显式渲染多个视图。 |
| `xlsx_convert` | 通过 Host 的 Office 引擎把 `.xls`/`.ods` 转成真正的 `.xlsx`（源文件不变）。 |

支持 `.xlsx`、`.xlsm`、`.xltx`、`.xltm`；`.xls`/`.ods` 通过 Host 的 Office 引擎读取、计算和转换（编辑结果另存为 `.xlsx`）。`.xlsb`、加密工作簿和数字签名工作簿会被拒绝，并给出下一步建议。

## 安装

### 本地目录

1. 打开 DSH 侧栏 **Plugins**；
2. 点击 **Add plugin**，选择包含 `package.json` 的目录；
3. 或让 Agent 安装：

```text
plugin_manager install_bundle target: "D:\\代码\\dsh插件大全\\dsh-excel"
```

无需构建。bundle 会插入一个 Host 插件行（`xlsx-native`），注册十四个工具，在 Host 提供相关服务时覆盖内置 `office-xlsx` skill 并写入一条 Excel 默认路由提示词，同时注册 `/xlsx-rollback` 命令和每个工具对应的 Client 卡片视图。

### 从 GitHub

```text
plugin_manager install_bundle target: "github:https://github.com/2908910345/dsh-xlsx-native"
```

或在 **Plugins > Add plugin** 中填写仓库地址。包没有依赖，安装时只拉取仓库本身。

如果 DSH 进程直连 `github.com` 超时（需要代理的网络环境很常见），可先用可用的 Git 网络克隆仓库，再按上面的「本地目录」方式安装克隆下来的目录。

### 可选配置

每个字段都能在 **设置 → 插件 → XLSX 原生表格** 里直接修改（字段声明为 volatile，改完即时生效，无需重启插件）；也可以在 profile 行或安装时传入同样的键：

```yaml
- id: xlsx-native
  name: dsh-xlsx-native
  config:
    maxFileBytes: 67108864   # 超过则拒绝
    backup: true             # 每次成功写入前备份
    backupDir: ''            # 默认 <工作区>/.dsh-xlsx/backups
    keepBackups: 20
    backupMaxAgeDays: 14
    audit: true              # 写入 <工作区>/.dsh-xlsx/audit.jsonl
    visualMode: compare      # off | compare | capture，每次编辑后
    jobWaitMs: 15000         # 等待超过该毫秒数就返回 job_id，转后台任务
    locale: auto             # auto | en | zh
```

备份、审计、视觉基线和转换临时文件都放在 `<会话工作区>/.dsh-xlsx/`，看得见、方便清理。切换语言后错误消息立即生效；工具描述与卡片标题在插件重新加载（下次启动 DSH 或重新启用插件）后更新。

## 快速开始

### 1. 先看结构

```json
{ "path": "reports/Q4.xlsx" }
```

返回工作表、已用区域、特性清单和 `file.version`。把版本令牌传给编辑，可以拒绝过期写入。

### 2. 只读需要的区域

```json
{
  "path": "reports/Q4.xlsx",
  "sheet": "Sales",
  "range": "A1:G20",
  "styleDetail": "compact",
  "include": ["formulas", "merges", "layout"]
}
```

返回：

- `values`：行优先二维数组，空单元格为 `null`
- `formulas`：稀疏公式，如 `{ "E3": "=C3*D3" }`
- `types`：标记 `date` / `error`，避免日期和文本混淆
- `styleDefs` + `cellStyles`：去重样式，只引用非默认样式
- `merged`、`layout` 以及按 `include` 返回的附加信息
- `formulaCache`（`include: ["calculation"]`）：公式单元格中缓存值缺失、与内置引擎不一致或无法计算的清单

日期按单元格数字格式和工作簿的 1900/1904 日期系统输出 ISO 字符串。超过 `maxCells` 时返回 `truncated: true` 和 `nextRange`。

### 3. 一次调用完成编辑

```json
{
  "path": "reports/Q4.xlsx",
  "expectVersion": "a1b2c3d4e5f60718",
  "operations": [
    { "op": "set", "sheet": "Sales", "range": "C3:D3", "values": [[100, 2]] },
    { "op": "set", "sheet": "Sales", "cells": [
      { "ref": "E3", "formula": "=C3*D3" },
      { "ref": "F3", "value": "2026-06-01" },
      { "ref": "G3", "value": 0.42, "style": { "numFmt": "0.0%" } }
    ]},
    { "op": "style", "sheet": "Sales", "range": "A1:G1", "style": {
      "bold": true, "bgColor": "#1F6FEB", "color": "#FFFFFF",
      "align": "center", "border": "thin #BFBFBF"
    }},
    { "op": "freeze", "sheet": "Sales", "cell": "B3" },
    { "op": "autofilter", "sheet": "Sales", "range": "A1:G22" }
  ]
}
```

返回：

- `changes`：单元格/公式/样式/结构操作计数
- `diff`：最多 50 个变化单元格的前后值
- `backup`：编辑前备份的绝对路径
- `version`：新版本令牌
- `warnings`：公式未计算、图表/透视未刷新、宏/严格模式提示
- `featuresBefore` / `featuresAfter`：图表、图片、表格、批注、定义名称、宏数量对比

`dryRun: true` 会完整计算并校验，但不写文件。返回的 `version`、`bytes` 是磁盘上的当前值；`wouldBeVersion`、`wouldBeBytes` 是真正写入后会得到的结果。

## 操作一览

| `op` | 字段 | 说明 |
|---|---|---|
| `set` | `sheet`、`range?`、`values?`、`formulas?`、`styles?`、`cells?`、`style?` | 块写入或稀疏写入；矩阵中 `null`/缺省单元格跳过，而 `cells[].value:null` 清空内容；`cells[].clear` 可先清除内容/样式/全部。`values` 中以 `=` 开头的字符串会按文本写入并给出警告，请改用 `formulas`/`cells[].formula`。 |
| `style` | `sheet`、`range`、`style`、`mode?` | `merge`（默认）在现有样式上合并；`replace` 从默认格式重新开始。 |
| `clear` | `sheet`、`range`、`what?` | `content`、`style`、`all`。 |
| `merge` / `unmerge` | `sheet`、`range` | 重叠合并报错；取消不存在的合并报错。 |
| `column` | `sheet`、`columns`、`width?`、`hidden?`、`style?`、`mode?` | 列选择支持 `"A:C"`、`"A"` 或数组。`style` 写列默认样式；`merge`（默认）以该列原有默认样式为基线，`replace` 从默认样式开始。它不覆盖已有单元格显式样式，逐格套样式请用 `style`。 |
| `row` | `sheet`、`rows`、`height?`、`hidden?`、`style?`、`mode?` | 行选择支持 `"2:5"`、`"7"` 或数组。`height` 可为 0–409 的数字，或 `"auto"` 清除自定义高度；`style`/`mode` 同列默认样式语义。 |
| `insertRows` / `deleteRows` | `sheet`、`rows` | 插入/删除行，例如 `"3"`、`"5:7"`。公式、合并、筛选、验证、超链接、定义名称、表格、图表系列会同步平移/收缩；数组公式被切开时拒绝。 |
| `insertColumns` / `deleteColumns` | `sheet`、`columns` | 插入/删除列，例如 `"B"`、`"C:D"`。列宽/隐藏列、表格列、定义名称一并调整。 |
| `append` | `sheet`、`values`、`formulas?`、`styles?`、`style?`、`table?` | 在真实末行之后追加行；`table` 为表名或 `true` 时扩展表格范围；自动继承上方行的样式，并扩展自动筛选。 |
| `fillDown` / `fillRight` | `sheet`、`range` | 把区域首行（或首列）的值、公式和样式向下（或向右）填充；公式按相对 A1 引用平移。 |
| `sort` | `sheet`、`range`、`keys`、`hasHeader?` | 多键排序；`keys` 为 `{column: "B", order: "desc"}` 数组，列可用字母或区域内 1 基序号；公式随行平移。 |
| `dedupe` | `sheet`、`range`、`keys?`、`hasHeader?`、`keep?` | 按列去重并删除重复行（`keep` 默认 `first`），下方行随之上移。 |
| `replace` | `sheet`、`range?`、`find`、`replace`、`target?`、`matchCase?`、`regex?`、`wholeCell?` | 默认在整表的值与公式中查找替换；`target` 可限定 `values`/`formulas`。 |
| `freeze` | `sheet`、`cell` | `B2` 冻结一行一列；省略 `cell` 取消冻结。 |
| `autofilter` | `sheet`、`range`、`remove?` | 省略 `range` 或传 `remove:true` 取消筛选。 |
| `layout` | `sheet`、`defaultRowHeight?`、`defaultColWidth?`、`showGridLines?`、`tabColor?` | `tabColor: "none"` 清除。 |
| `sheet` | `action`、`name?`、`newName?`、`sheets?`、`index?` | `add`、`rename`、`swap`、`delete`、`move`、`duplicate`。除 `add` 外 `name` 是现有表名；`add` 时 `name` 是新表名；`swap` 用 `sheets: ["A", "B"]` 原子交换两个表名。 |
| `defineName` | `name`、`refersTo`、`localSheet?` | 新增或更新定义名称。 |
| `dataValidation` | `sheet`、`range`、`type`、`list?`、`formula1?`、`formula2?`、`operator?`、`allowBlank?`、`promptTitle?`、`prompt?`、`errorTitle?`、`error?`、`errorStyle?` | 原生数据验证：下拉列表（`type:"list"` + `list` 选项数组或 `formula1` 区域/公式）、数值/日期/文本长度/自定义校验，支持输入提示与错误警告。 |
| `conditionalFormat` | `sheet`、`range`、`type`、`formula1?`、`formula2?`、`operator?`、`style?`、`colors?`、`color?`、`iconSet?`、`priority?`、`stopIfTrue?` | 原生条件格式：`expression` 公式规则、`cellIs` 比较规则（需 `style`）、`colorScale`、`dataBar`、`iconSet`。 |
| `protect` | `sheet`、`enabled?`、`password?`、`allow?` | 添加/移除工作表保护；`allow` 列出保留的权限（默认允许选择、排序、筛选）。配合单元格样式 `locked:false` 解锁输入区。 |
| `hyperlink` | `sheet`、`ref`、`url?`、`location?`、`display?`、`tooltip?` | 写入超链接：`location` 为工作簿内跳转目标（如 `"'目录'!A1"`），`url` 为外部链接；每个单元格一个链接。 |
| `comment` | `sheet`、`commentCells?`、`ref?`、`text?`、`author?`、`remove?` | 写入或删除旧式单元格批注（`xl/commentsN.xml` + VML 绘图 + `<legacyDrawing>` 关系）。`commentCells` 为 `[{ref, text, author?, remove?}]`；也可单条 `ref` + `text`/`remove`。删除全部批注会清理 comments/VML 部件。 |
| `pageSetup` | `sheet`、`orientation?`、`paperSize?`、`scale?`、`fitToPage?`、`fitToWidth?`、`fitToHeight?`、`pageOrder?`、`firstPageNumber?`、`useFirstPageNumber?`、`margins?`、`header?`、`footer?`、`centerHorizontally?`、`centerVertically?`、`gridLines?`、`blackAndWhite?`、`draft?`、`printArea?`、`printTitlesRows?`、`printTitlesColumns?` | 页面设置、页边距、打印选项与 Excel 页眉页脚代码（`&L/&C/&R/&P/&N/&D`）。打印区域/重复标题写入工作表级 `_xlnm.Print_Area` / `_xlnm.Print_Titles` 定义名称，传 `""` 清除。缩放与适应页面互斥。 |
| `chart` | `sheet`、`chartType`、`series`、`categories?`、`title?`、`anchor?`、`width?`、`height?` | 在目标工作表创建柱形、条形、折线、面积或饼图，并写入数据缓存使其无需重算即可显示。`series` 为 `[{name?, values, categories?}]`；值和分类必须是单行或单列区域（可带表名前缀）。复用并保留已有绘图；饼图只能有一个系列。 |
| `sparkline` | `sheet`、`cell`、`dataRange`、`type?`、标记/颜色等参数 | 在单个单元格创建折线/柱形/盈亏迷你图，数据来自单行或单列区域；支持标记、最高/最低/负值/首尾点、坐标轴、隐藏数据及颜色。保留已有 `extLst` 扩展；覆盖同一单元格时移除旧迷你图。 |
| `autoFitColumns` | `sheet`、`columns?`、`maxCells?` | 只对 `hash` 或 `truncated` 问题的列推荐并加宽；`wrapClipped` 和可正常溢出的 `overflow` 不会触发加宽，行高不变。 |
| `autoFitRows` | `sheet`、`rows?`、`maxHeight?`、`maxCells?` | 为 `wrapClipped` 的换行文本补足行高，`rows` 可限定范围，`maxHeight` 默认 409；不改列宽，合并区按整段行高计算。 |

**工作表级写操作（除 `sheet` 与 `defineName` 外）必须显式传 `sheet`；省略会直接以 `INVALID_OPERATION` 拒绝，不再落到第一张可见表。** 顶层 `sheet` 也会被拒绝。每个已执行操作会回传实际 `sheet`；`rename`/`swap` 回传 `referenceChanges`（表、单元格/部件、改写前后）与 `referenceChangeSummary`。失败预检返回 `committed:false`、`rolledBack:false`、`phase:"preflight"`；已有暂存后失败返回 `rolledBack:true`、`phase:"staged"`、`executedOperations:[]` 和 `stagedOperations`；只有成功才是 `committed:true`、`phase:"committed"` 与 `committedOperations`。

样式字段（均可选）：`bold`、`italic`、`underline`、`strike`、`size`、`font`、`color`、`bgColor`、`fill`、`border`、`borderColor`、`align`、`valign`、`wrap`、`indent`、`rotation`、`shrink`、`numFmt`、`locked`、`hidden`。

向"有效数字格式为日期/时间"的单元格写入 `YYYY-MM-DD` 或 `YYYY-MM-DDTHH:mm:ss` 字符串时，会自动转成正确的 Excel 序列值。

### 换行与版式修复

`wrap:true` 只写入换行标记，**不会自动调整行高**。长文本的推荐顺序是：

1. 设置 `style`：`{wrap:true, valign:"top"}`；
2. 用 `autoFitRows`（或 `row.heights`）为这些行补足行高；
3. 检查结果中的 `layoutReview`，必要时调用 `xlsx_analyze`（`include:["layout"]`）或 `xlsx_visual` 复核。

`autoFitColumns` 只处理数值 `###` 或真正被截断的文本，不会为可正常溢出的文本或换行裁切盲目加宽列；`overflow` 只是信息级提示。`xlsx_analyze` 的 `widthSuggestions` 与 `rowHeightSuggestions` 分别给出列宽和行高建议。

每次成功写入后，`xlsx_edit` 与 `xlsx_create` 默认返回紧凑的 `layoutReview`（`issueCounts`、每表前 20 条问题和 `suggestedAction`：`wrapClipped` → `increaseRowHeight`，`hash`/`truncated` → `widenColumn`）。传 `layout:false` 跳过；可用 `layoutMaxIssues` / `layoutMaxCells` 调整每表预算。自动视觉对比的结果也保留 `visual.layout`。

## 安全与保真

每次编辑都会：

1. 读取并哈希工作簿（版本令牌）；
2. 若提供 `expectVersion` 则校验；
3. 在内存中应用全部操作，只重新序列化被修改的 XML 部件；
4. 保存到缓冲区，重新打开，检查关系与每个被编辑单元格；
5. 再次读取磁盘文件，检测并发外部修改；
6. 写备份（默认 `<工作区>/.dsh-xlsx/backups`，按工作簿路径哈希隔离）；
7. 在同目录写临时文件、fsync、重命名覆盖原文件；
8. 重新打开写入后的文件并再次校验；任一步失败则恢复原字节；
9. 把这次变更追加到 `<工作区>/.dsh-xlsx/audit.jsonl`（操作者、路径、前后版本、变更单元格、备份 id 和恢复调用）。

测试会逐字节比较未修改的 ZIP 部件。与本次编辑无关时，图表、图片、透视缓存、表格定义和 `vbaProject.bin` 从不重建；`comment` 编辑只重写该工作表的批注部件与 VML 批注框（其它 VML 形状保留），`chart` 编辑向已有绘图追加而不是重建。

### 结构化错误与沙箱

预期失败以数据形式返回，而不是抛一段字符串，模型可以按 `code` 分支并对瞬时占用自动重试：

```json
{ "ok": false, "error": { "code": "FILE_BUSY", "message": "…", "hint": "…", "retryable": true } }
```

每次写入前都会按会话的 DSH 沙箱策略检查：`read-only` 拒绝写入；`workspace-write` 允许工作区与登记过的额外根目录，越界写入走 Host 审批通道；`danger-full-access` 不限制。审批被拒绝或不可用时返回 `SANDBOX_DENIED` / `APPROVAL_REQUIRED`，不会碰文件。

### 视觉校验

`xlsx_visual` 通过 Host 的 `officeKit` 服务把工作表（或 A1 区域）渲染成 PNG，并与 `.dsh-xlsx/visual/` 里的基线逐像素比较：

- `capture`：把当前渲染保存为基线；
- `compare`：返回 `identical`、`changedPixels`、`changedRatio`、变化区域包围盒与最多 20 个合并区域，并写出红色叠加的差异图；传 `expected: "reference.png"` 可与显式期望图比较，而不是与基线比较；
- `render`：只出图，不改基线。

每次视觉结果还附带该工作表的 `layout` 版式诊断（数值 `###` 溢出、文本截断/溢出、换行裁切、列宽不足和打印分页估算）；传 `layout: false` 可跳过。传 `page`（从 1 开始）或 `pages: true`（配合 `maxPages`）会把打印页分别渲染成 PNG；分页预览模式不读写基线。

`xlsx_edit` 在真正写入后也会自动做一次（默认 `visualMode: compare`）：第一次编辑保存基线，后续编辑报告视觉结果是否变化。Office 引擎不可用或渲染失败只会附加 `visual: { skipped, reason }`，不会让编辑失败。

### 批量与审计

`xlsx_batch` 一次最多编辑 100 个工作簿。每个文件都是完整事务（版本守卫、备份、原子写入、校验、审计）；`continueOnError: false` 会在第一个失败处停止，其余标记为 `skipped`。`xlsx_audit` 读取 JSONL 审计记录，可按路径、会话、工具和时间过滤，每条都带可恢复该版本的备份 id。

## 设计、表格、质量与规则预设（v1.4）

- **看懂数据**：`xlsx_profile` 自动识别候选表头/数据区（含原生表格），返回列类型、空值率、非重复值、公式占比、数值/日期范围和问题信号（数字/日期存成文本、重复/空白表头、混合类型、错误值）。`xlsx_inspect include:["theme"]` 可读取主题配色与字体。
- **做出成品**：`style` 支持 `preset`（`title/subtitle/header/subheader/body/input/formula/total/note/warning/success/error/kpi/zebra`），`styleFrom` 复制已有单元格样式；`formatTable` 用 `preset: business|finance|minimal` 一次完成表头/正文/斑马行/总计行、基础列宽、冻结、筛选、自动行高列宽与可选打印设置；`xlsx_edit` 仍保留全部细粒度样式字段。
- **原生表格**：`table` 操作支持 `action: create|update|resize|rename|delete`，带真实表头、自动筛选、表样式、带区行、总计行元数据及 `totalsFunctions`；公式解析/求值支持 `Table[Column]`、`[#Headers]/[#Data]/[#Totals]/[#All]`、`[@Column]` 等常用结构化引用。
- **更可靠的公式**：`xlsx_analyze mode:"delivery"` 汇总公式错误值、解析/循环错误、相邻公式模式偏离、过期缓存、数据质量、版式、打印分页与硬编码风险，并按 `pass/warn/block/not-checked` 输出建议；公式检查默认在 Host Office 可用时以 Office 重算为权威（`engine:"auto"`），advisory 发现不阻断，阻断项和必须检查却未覆盖的项才会阻止就绪；可选 `visual:true` 配合 `visualViews` 渲染最多 8 个指定视图。`xlsx_calc` 新增 `assertions` 与 `cases`，把 what-if 变成可重复的期望值测试。
- **更省心的编辑**：`append` 默认向下延续公式并扩展相邻的数据验证/条件格式区域；`sort`/`dedupe` 在未显式传 `hasHeader` 时自动识别高置信表头，并保护末尾“合计/总计/Total”行。
- **图表与业务规则**：`chart` 可更新/删除已有图表，支持系列配色、数据标签、图例位置、轴标题/范围/数字格式、网格线、堆叠、组合图与次坐标轴；`conditionalFormat` 提供 duplicate/unique/blanks/errors/top10/bottom10/aboveAverage/textContains/dateWithinDays 等预设、自定义阈值和 `action: remove|replace`；`dataValidation` 提供 `dropdown/numberRange/dateRange/required` 模板。

## 限制

- **默认路由是提示词偏好，不是硬隔离**：skill 和 system prompt 会强烈引导模型走 `xlsx_*`，但模型仍可能在不常见的情况下选择其他路径；如果要求“绝不可能用 Python”，需要在专用 preset 中移除 shell 工具并限制 `load_workspace_dependencies`。
- **公式缓存与计算引擎**：默认写入的公式没有缓存值；内容变化时会清理受影响的下游公式缓存，并设置 `fullCalcOnLoad="1"` 由 Excel/WPS 打开时重算。`calculate:true` 或 `calculateAll:true` 会用内置引擎计算整本工作簿并写回公式缓存值（`recalculateSheets` 才限定表），`calculation.sheets` 给出逐表 checked/cached/skipped/failed（无法计算的公式在 `calculation.unsupported` 中说明）。结果包含 `applied`、`committed`、`committedOperations` 与 `stagedOperations`，可选 `formulaLint` / `sampleCheck` / `dependencyCheck` 提供兼容性、抽样试算和依赖检查；`xlsx_calc(persist:true)` 可在带备份/审计的情况下写回缓存，并用 `filter` / `maxEntries` 控制返回，用 `background`/`waitMs` 转为后台任务。`xlsx_read` 的 `include: ["calculation"]` 返回 `formulaCache`，列出缓存缺失、与引擎结果不一致和无法计算的公式。内置的 `xlsx_calc` 与 `xlsx_edit` 的 `calculation` 结果用常用函数子集（含 ROW/ROWS/COLUMN/COLUMNS、EDATE/EOMONTH/DATEDIF、SUMPRODUCT）求值，用于"改完先看对不对"；它不覆盖所有 Excel 函数，最终结果仍以 Excel/WPS 为准。delivery 门禁中内置引擎报出的公式错误只作为未确认警告和 not-checked 覆盖缺口，不会冒充权威阻断；需要 Office 复核后才能作为权威错误，且仍会阻止 `readyToDeliver:true`。工具输出会统一清洗 `-0` 与非有限数值，保证结果可无损序列化。
- **图表/透视表只保留不刷新**：已有图表与绘图按字节保留（新建图表作为新部件追加到工作表绘图）；插删行列会平移图表系列与透视缓存源，但新写入的数据仍需在 Excel/WPS 打开时刷新图表。
- **插入/删除行列会改写引用**：公式、定义名称、合并、筛选、验证、超链接、表格范围与图表系列同步平移/收缩；做不到的（数组公式被切开、数据透视表内部字段、图片锚点）会给出明确警告或拒绝。
- **图表与迷你图为新增写入；数据透视表、切片器、图片和 VBA 不可编辑**：其他操作从不重建已有图表/绘图。可创建的图表类型为柱形、条形、折线、面积和饼图（不支持散点、3D、组合图和次坐标轴）；迷你图写入工作表的 Excel 2009 扩展命名空间 `extLst`。
- **批注是旧式 Note**：`comment` 写入经典 `xl/commentsN.xml` 与 VML 批注框（Excel/WPS 的"批注/注释"）；现代线程批注（threaded comments）作为包部件保留但不编辑。
- **版式诊断和打印分页是估算**：`xlsx_visual`（支持 `hideFilterButtons` 隐藏筛选按钮、`scale` 缩放、`fitToWidth` 按页宽自适应）与 `xlsx_analyze` 根据列宽、行高、纸张、页边距、适应页面和手动分页符估算显示宽度（中日韩/全角字符按两列宽计）、`###` 数值溢出、文本截断/溢出、换行裁切、列宽不足和分页边界。它们是确定性的无字体度量启发式，不是像素级引擎；需要精确版式时以 Office 渲染的 PNG 或 PDF 为准。
- **PDF 导出和 LibreOffice 重算依赖 Host Office 引擎**：`xlsx_export` 走 `officeKit.convert`（没有时回退 `convertTo`），写入前校验返回的 `%PDF-` 头；`xlsx_calc(engine:"office")` 调用 `officeKit.recalculate` 并返回临时工作簿里的缓存结果，传 `persist:true` 可写回。没有引擎时两者都返回结构化 `OFFICE_UNAVAILABLE`；未成功 persist 时不写任何文件。
- **工作表改名/交换会改写引用并逐项报告**：公式（含 `A:C!A1` 三维引用）、条件格式与数据验证公式、内部超链接、定义名称、图表系列、透视缓存源与表格公式都会指向新名称；结果返回具体的 `referenceChanges` 和汇总，`swap` 在一次同步映射中交换两个名称。仅大小写变化的改名不改写文本，因为 Excel 引用不区分大小写。
- **合并单元格只接受写入左上角锚点**：写入其它成员会"保存成功但永远不显示"，因此直接拒绝，并在提示里给出锚点地址。
- **共享公式已处理**：读取时把依赖单元格还原为平移后的公式；编辑其中任一单元格会把整个共享组展开为普通公式，其余单元格继续可用。数组公式/数据表公式覆盖的单元格拒绝单格编辑。
- **没有实际变化的编辑不写盘**：重复设置相同的冻结、筛选、列宽、样式或值会返回 `unchanged: true`，文件字节不变，`version` 令牌也不会变。
- **旧格式走 Office 引擎**：`.xls`/`.ods` 先由 Host 的 `officeKit` 服务转成 `.xlsx` 再交给 OOXML 引擎；转换可能规范化公式、图表和格式，而且本插件不写 BIFF——编辑 `.xls` 会另存同名 `.xlsx`（可用 `saveAs` 指定路径），源文件保持不动。`.xlsb` 仍不支持；加密和签名工作簿需先解锁或另存副本。
- **视觉基线按工作簿/工作表/区域/DPI 区分**：改 DPI 或区域会生成独立基线；删除 `.dsh-xlsx/visual` 里的条目会在下次 compare 时重新采集。渲染受 Host Office 引擎限制（单张最多 1600 万像素、32 MiB PNG），且永远不会阻塞编辑。
- **严格 OOXML** 可读，新增工作表使用严格关系类型；但结构编辑仍可能不被所有编辑器接受，会返回警告。
- 默认限制：单文件 64 MiB、单工作表 XML 96 MiB、单次 `set` 块 200 000 单元格、行布局操作 50 000 行；不再有单次 200 个 operations 的限制，样式/清除区域与 `cells` 数组也不再有 20 000 单元格上限（在内存中完整处理）。可用 `row.heights` / `column.widths` 映射与 `style.ranges` 做紧凑多区域批量设置；`autoFitColumns` 自动加宽被截断的列，`autoFitRows` 为换行文本补足行高。

## 工作原理

```
index.js                 插件入口 apply(ctx)、volatile Config
client.js                Client 卡片：表格预览、diff 高亮、备份时间线、一键回滚
src/tools.js             十四个工具定义、沙箱检查、审计、旧格式桥接
src/guidance.js          覆盖 office-xlsx skill 与 Excel 默认路由提示词
src/excel/zip.js         零依赖 ZIP 读写（zlib + CRC32）
src/excel/xml.js         保留未知元素的轻量 XML DOM
src/excel/workbook.js    包模型：部件、关系、内容类型、工作表、样式
src/excel/styles.js      样式描述与去重创建
src/excel/sheet.js       流式读取 + 目标部位写入
src/excel/refs.js        A1 引用与范围
src/excel/shift.js       插删行列时的引用平移（公式/定义名称/表格/图表）
src/excel/structure.js   行列结构编辑与部件级引用修补
src/excel/tables.js      表格（ListObject）读写
src/excel/create.js      新建工作簿 / 模板复制
src/excel/evaluate.js    公式求值引擎（60+ 个函数）
src/excel/read.js        xlsx_inspect / xlsx_read 输出
src/excel/edit.js        操作、事务、校验、追加/排序/去重/替换
src/excel/page.js        页面设置、打印区域/标题与分页估算
src/excel/comments.js    旧式批注 + VML 批注框
src/excel/charts.js      图表部件与迷你图扩展写入
src/excel/layout.js      原生版式诊断
src/excel/analyze.js     公式依赖/硬编码静态审计
src/excel/backup.js      备份列表/创建/恢复
src/excel/fsutil.js      原子写、版本哈希、按文件串行
src/excel/office.js      Host officeKit 桥接（.xls/.ods 与渲染）
src/excel/visual.js      基线采集与 PNG 比较
src/excel/png.js         PNG 编解码、像素 diff 与叠加图（仅 zlib）
src/excel/audit.js       JSONL 审计与恢复入口
src/excel/sandbox.js     DSH 沙箱策略与审批对齐
src/excel/workspace.js   工作区可见状态路径（.dsh-xlsx）
src/excel/errors.js      错误码、可重试分类、结构化工具错误
src/excel/locale.js      中英文工具文案与提示
```

XML 层保留未知元素、属性和命名空间前缀，因此含绘图、表格、条件格式和扩展的工作表在单元格编辑后仍然完整。

## 开发

```powershell
# 用自带 Python + openpyxl 生成复杂夹具
& "$PYTHON" test/make_fixtures.py

node test/kernel.test.mjs
node test/open.test.mjs
node test/read.test.mjs
node test/inspect.test.mjs
node test/edit.test.mjs
node test/file-edit.test.mjs
node test/structure.test.mjs
node test/shift.test.mjs
node test/structural-ops.test.mjs
node test/transform.test.mjs
node test/create.test.mjs
node test/evaluate.test.mjs
node test/preview.test.mjs
node test/audit-fixes.test.mjs
node test/jobs.test.mjs
node test/native-features.test.mjs
node test/png.test.mjs
node test/tools.test.mjs
node test/guidance.test.mjs
node test/p2.test.mjs
node test/p2-content.test.mjs
node test/p2-review.test.mjs
node test/client.test.mjs
node test/macro.test.mjs
node test/xlsxwriter.test.mjs
node test/shared-formula.test.mjs

# 独立用 openpyxl 校验编辑/结构/新建后的文件
& "$PYTHON" test/validate_edited.py
& "$PYTHON" test/validate_structural.py
& "$PYTHON" test/validate_created.py
```

`test/fixtures/rich.xlsx` 含图表、图片、表格、批注、超链接、条件格式、数据验证、定义名称、隐藏表、图表工作表和大量样式；`test/fixtures/macro.xlsm` 用于校验 VBA 部件字节保真。

## 许可证

MIT，见 [LICENSE](LICENSE)。
