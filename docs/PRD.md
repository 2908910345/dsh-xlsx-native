# XLSX Native — 需求文档（PRD）

- 文档版本：v1.0
- 日期：2026-12-10
- 插件名：`dsh-xlsx-native`（Host 插件，bundle id：`xlsx`）
- 工作仓库：`D:\代码\dsh插件大全\dsh-excel`
- 目标宿主：DeepSeek Harness（DSH）Desktop / Web，profile 由 `@deepseek-ai/dsh` 提供
- 对标的现有方案：模型每次临时编写 Python（openpyxl / pandas）或 Node（exceljs）脚本来操作工作簿

---

## 1. 背景与问题

### 1.1 现状

AI 模型在 Office / WPS 场景中处理 Excel 时，通常需要：

1. 先写一段 Python/Node 探索脚本，打印工作表、区域、样式；
2. 再写一段脚本做修改；
3. 再写一段脚本重新打开验证；
4. 失败后反复调试脚本。

这条链路有四个直接成本：

- **Token 成本高**：每轮都要生成、阅读、修改几十到几百行代码和完整脚本输出。
- **保真风险高**：openpyxl / pandas / SheetJS 等库保存时会重建整个工作簿，容易丢失图表、数据透视表、切片器、部分条件格式、主题、批注、图片、VBA、外部链接等；pandas 的 DataFrame 往返更是会直接清空格式和多表结构。
- **样式不可见**：模型看到的通常只是值，无法判断单元格是标题、日期、百分比、合并单元格、条件格式还是被冻结的表头，于是"改对了值、做丑了表"。
- **不可恢复**：脚本直接覆盖原文件时没有统一备份、版本校验和原子写入；中途异常可能留下坏文件。

### 1.2 机会

Excel 的 `.xlsx` / `.xlsm` 本质上是一个 ZIP 包，内部是 OOXML XML 部件。只要：

- 只重新序列化**确实被修改的部件**；
- 其余部件（图表、透视缓存、图片、VBA、主题、外部链接等）**原字节透传**；
- 写入前备份、写入时原子替换、写入后重新解包校验；

就能在"可自由编辑"与"不破坏文件"之间取得远好于通用库的平衡。模型只需要调用少量语义化工具，无需每次生成脚本。

---

## 2. 产品目标与非目标

### 2.1 目标（Goals）

| ID | 目标 | 可度量结果 |
|---|---|---|
| G1 | 模型可低成本地"看懂"工作簿 | 一次 `xlsx_inspect` 返回结构、区域、特性；一次 `xlsx_read` 返回值/公式/样式/合并/布局 |
| G2 | 模型可自由修改工作簿 | 值、公式、样式、合并、列宽行高、冻结、筛选、工作表增删改移、定义名称 |
| G3 | 修改不破坏未触及内容 | 未修改的 ZIP 部件字节级不变；图表/透视/VBA/图片等原样保留；修改后可被 openpyxl 与 Office 正常打开 |
| G4 | 修改可回滚、可审计 | 默认自动备份、返回差异与备份路径；版本守卫防止并发覆盖；支持列出/恢复备份 |
| G5 | 样式可读可写 | 读取字体/填充/边框/对齐/数字格式/日期，写入时可复用或新建样式 |
| G6 | 安装简单 | 零运行时依赖；支持 `plugin_manager install_bundle` 本地目录安装，也支持从 GitHub 安装 |
| G7 | Token 高效 | 工具返回稀疏、去重、分页/截断并给出继续读取方式，不返回整本工作簿 |

### 2.2 非目标（Non-goals，v1 明确不做）

- 不追求完整公式引擎：内置 56 个常用函数的求值器只用于"改完先自检"（`xlsx_calc` / `calculation`），最终结果以 Excel/WPS 打开时重算为准。
- 不支持旧版二进制 `.xls`、二进制工作簿 `.xlsb`、OpenDocument `.ods`；给出明确错误与转换建议。
- 不编辑图表、数据透视表、切片器、图片、VBA 宏代码；这些特性只做**保留**与**存在性检查**。
- 不做 Excel 级 UI（任务窗格、可视化编辑器）；交互仍在对话中完成。
- 不渲染截图；视觉检查可复用 DSH 内置的 `office_render`。
- 不处理加密/受密码保护的工作簿。

---

## 3. 用户与场景

### 3.1 用户画像

- **P1 日常办公用户**：有现成报表，希望 AI 改数据、补公式、调格式，但不懂脚本，最怕文件被改坏。
- **P2 数据/运营用户**：需要批量清洗、核对、汇总多个工作簿，关注速度和数据准确性。
- **P3 开发者/Agent 构建者**：希望有稳定的 Excel 工具面，避免每个任务重复生成代码。

### 3.2 核心场景

1. **看懂**：上传/打开一个工作簿，问"这个表结构是什么？哪些单元格是日期？表头是什么样式？"
2. **精准修改**：把 `C2:C100` 的空值填 0，把 `D` 列公式改为 `=B2*C2`，给表头加粗+底色+冻结首行。
3. **新建**：从零创建一个带多工作表、表头样式、公式、列宽、冻结和筛选的报表。
4. **保真修改**：一个带图表、条件格式、批注、定义名称的旧报表，只改几个单元格后图表和格式仍在。
5. **回滚**：改错了，一句话恢复上一次备份。
6. **差异确认**：修改后返回"改了哪些单元格、从什么变成什么"，模型可自检再汇报。

---

## 4. 功能需求

### 4.1 工具面（FR-T）

| ID | 工具 | 作用 | 只读 |
|---|---|---|---|
| FR-T1 | `xlsx_inspect` | 工作簿级总览：工作表、可见性、已用区域、定义名称、表格、合并、条件格式、数据验证、批注、图表/图片/透视表数量、宏与外部链接、警告 | 是 |
| FR-T2 | `xlsx_read` | 读取指定工作表/区域：二维值矩阵、公式、稀疏样式、合并、行高列宽、冻结、筛选、验证、批注、超链接、表格 | 是 |
| FR-T3 | `xlsx_edit` | 一次调用批量执行编辑操作；默认备份 + 原子写入 + 重开校验 + 差异摘要 | 否 |
| FR-T4 | `xlsx_backup` | 列出某工作簿的备份、恢复指定备份 | 否（恢复） |
| FR-T5 | `xlsx_create` | 新建工作簿 / 复制模板 / 一次建多表并写入初始内容 | 否 |
| FR-T6 | `xlsx_calc` | 内置引擎求值并与缓存值比对，返回 calculated / mismatch / unsupported | 是 |
| FR-T7 | `xlsx_batch` | 多文件批量编辑；逐文件事务、逐文件结果、`continueOnError`、`dryRun` | 否 |
| FR-T8 | `xlsx_visual` | 通过 Host `officeKit` 渲染 PNG 并与基线逐像素比较（render / capture / compare） | 否（capture 写基线） |
| FR-T9 | `xlsx_audit` | 读取工作区审计日志，按路径/会话/工具/时间过滤，返回恢复入口 | 是 |
| FR-T10 | `xlsx_convert` | 通过 Host `officeKit` 把 `.xls`/`.ods` 转成 `.xlsx` | 否 |
| FR-T11 | `/xlsx-rollback` | 斜杠命令形式的备份恢复，供 Client 时间线一键回滚 | 否 |
| FR-T12 | Client 卡片 | 每个工具一个 `tool.call.toolview`：表格预览、diff 高亮、备份时间线、一键回滚 | — |

### 4.2 `xlsx_inspect`

参数：

- `path`（必填）：`.xlsx` / `.xlsm` / `.xltx` / `.xltm` 路径（`.xls` / `.ods` 经 Host Office 引擎转换后同样可读），支持相对当前会话工作目录。
- `sheet`（可选）：只详查某个工作表。
- `include`（可选）：`summary` / `sheets` / `namedRanges` / `features` / `styles` / `warnings`，默认 `summary,sheets,warnings`。
- `maxStyles`（可选，默认 40）：最多返回多少个样式描述。

必须返回：

- 文件：规范路径、字节数、扩展名、是否含宏、是否加密/签名、版本令牌。
- 工作表：名称、索引、可见性、类型（worksheet/chartsheet）、已用区域、合并数、冻结、筛选、表格、验证数、条件格式范围数、批注数、图表/图片数、透视表数、标签颜色。
- 定义名称（含隐藏、局部工作表）。
- 特性清单与警告：图表/透视表/切片器"保留但不刷新"；公式"打开时重算"；严格 OOXML/外部链接等。

### 4.3 `xlsx_read`

参数：

- `path`（必填）
- `sheet`（可选）：名称或从 0 开始的索引；缺省第一个可见工作表。
- `range`（可选）：`A1:F20`、`A1`、`A:A`、`2:5`、`Sheet1!A1:B2`；缺省已用区域。
- `maxCells`（可选，默认 2000，硬上限 20000）：超过则截断并返回 `truncated` 与建议下一段范围。
- `styleDetail`（可选）：`none` / `compact`（默认）/ `full`。
- `include`（可选）：`merges`、`layout`、`validation`、`comments`、`hyperlinks`、`tables`、`formulas`；默认包含 `formulas,merges,layout`。

返回约定：

- `values`：二维数组，行优先；空单元格为 `null`；日期输出 ISO 字符串；错误值输出 `#DIV/0!` 等；布尔为 `true/false`。
- `formulas`：稀疏对象，`{"B2":"=A1*2"}`（保留前导 `=`）。
- `styles`：稀疏对象，仅为非默认样式单元格返回；去重后的样式键或描述。
- `types`：稀疏对象，标记 `date` / `error` 等容易与文本混淆的类型。
- `merged`、`layout`（冻结、筛选、行高、列宽、隐藏列）、`comments`、`hyperlinks`、`tables`、`validation` 按 `include` 返回。
- `truncated`、`nextRange`（可继续读取的下一段）。

### 4.4 `xlsx_edit`

参数：

- `path`（必填）
- `operations`（必填，1..200 个操作）
- `dryRun`（可选，默认 `false`）：只计算差异，不写文件。
- `backup`（可选，默认 `true`）
- `expectVersion`（可选）：`xlsx_inspect`/`xlsx_read`/`xlsx_edit` 返回的版本令牌；不一致时拒绝写入。
- `recalc`（可选，默认 `true`）：写入公式后设置工作簿打开时全量重算。
- `calculate`（可选）：用内置引擎求值被编辑的工作表并返回 `calculation`；写入公式时自动执行。
- `previewFile`（可选，仅 `dryRun`）：把"假如写入后"的文件写到临时目录并返回 `previewPath`，便于渲染截图。

操作类型：

| `op` | 关键字段 | 说明 |
|---|---|---|
| `set` | `sheet?`, `range?`, `values?`, `formulas?`, `styles?`, `cells?`, `style?` | 块写入或稀疏写入；`values`/`formulas`/`styles` 为以 `range` 左上角起始的二维数组；`cells` 为 `{ref,value?,formula?,style?,clear?}` |
| `style` | `sheet?`, `range`, `style`, `mode?` | `merge`（默认）在现有样式上合并属性；`replace` 替换 |
| `clear` | `sheet?`, `range`, `what?` | `content`（默认）/`style`/`all` |
| `merge` / `unmerge` | `sheet?`, `range` | 合并/取消合并；重叠合并报错 |
| `column` | `sheet?`, `columns`, `width?`, `hidden?`, `style?` | 列宽、隐藏、列样式 |
| `row` | `sheet?`, `rows`, `height?`, `hidden?`, `style?` | 行高、隐藏、行样式 |
| `freeze` | `sheet?`, `cell` | `B2` 冻结首行首列；`null` 取消 |
| `autofilter` | `sheet?`, `range` | 设置/取消自动筛选 |
| `layout` | `sheet?`, `defaultRowHeight?`, `defaultColWidth?`, `showGridLines?`, `tabColor?` | 工作表级布局 |
| `sheet` | `action`, `name?`, `newName?`, `index?`, `copyOf?` | `add` / `rename` / `delete` / `move` / `duplicate` |
| `defineName` | `name`, `refersTo`, `localSheet?` | 新增或更新定义名称 |
| `insertRows` / `deleteRows` | `sheet?`, `rows` | 插入/删除行；公式、合并、筛选、验证、超链接、定义名称、表格、图表系列同步平移/收缩 |
| `insertColumns` / `deleteColumns` | `sheet?`, `columns` | 插入/删除列；列宽/隐藏列、表格列与定义名称一并调整 |
| `append` | `sheet?`, `values`, `formulas?`, `styles?`, `style?`, `table?` | 在真实末行后追加；`table` 扩展表格范围，自动继承上方样式并扩展筛选 |
| `sort` | `sheet?`, `range`, `keys`, `hasHeader?` | 多键排序；公式随行平移 |
| `dedupe` | `sheet?`, `range`, `keys?`, `hasHeader?`, `keep?` | 按列去重并删除重复行 |
| `replace` | `sheet?`, `range?`, `find`, `replace`, `target?`, `matchCase?`, `regex?`, `wholeCell?` | 值/公式查找替换 |

样式对象（写入）支持紧凑字段：

```json
{
  "bold": true, "italic": true, "underline": true, "strike": true,
  "font": "Arial", "size": 12, "color": "#C00000",
  "bgColor": "#FFF2CC", "fill": "solid",
  "border": "thin", "borderColor": "#BFBFBF",
  "align": "center", "valign": "middle", "wrap": true,
  "numFmt": "0.00%", "indent": 1, "rotation": 0,
  "locked": false
}
```

写入日期：当 `value` 为 `YYYY-MM-DD` / `YYYY-MM-DDTHH:mm:ss` 字符串，且目标单元格的有效数字格式为日期/时间格式时，自动转换为 Excel 序列值。

返回：

- `ok`、`dryRun`、`path`、`version`（写入后版本；`dryRun` 时为当前版本）、`bytes`、`backup`。
- `dryRun` 时额外返回 `wouldBeVersion` / `wouldBeBytes`（真正写入会得到的结果）。
- 无实际变化时返回 `unchanged: true`，且不写文件、不改版本令牌。
- `changes`：按工作表汇总的修改单元格数、样式创建数、结构操作。
- `diff`：最多 50 个变化单元格的 `{sheet, ref, from, to}`，超出部分给计数。
- `warnings`：例如"公式已写入但未计算，打开时重算"、"数据透视表/图表不会自动刷新"、"改名后改写了 N 处引用"。
- `featuresBefore` / `featuresAfter`：修改前后关键特性数量对比（图、透视、合并、条件格式、验证、定义名称、批注、宏）。
- `calculation`：写入公式或 `calculate:true` 时返回 `checked`、`calculated`（前 200 条）、`mismatch`、`unsupported`。
- `preview`（`dryRun`）：被编辑区域的最终值矩阵；`previewPath` 为可渲染的临时文件。

### 4.5 `xlsx_backup`

- `path`（必填）
- `action`：`list`（默认）/ `restore`
- `backup`：`restore` 时必填，备份文件绝对路径或列表返回的 `id`。
- 恢复前先为当前文件再建一份备份；恢复采用原子写入并重开校验。

### 4.6 读取保真要求（FR-R）

- 值类型：共享字符串、内联字符串、富文本（拼接为纯文本）、数字、布尔、错误、日期（ISO）、公式（含缓存值可选）。
- 样式：字体（粗/斜/下划线/删除线/字号/字体名/颜色）、填充、边框（四边+颜色）、水平/垂直对齐、自动换行、缩进、旋转、数字格式、锁定/隐藏。
- 布局：冻结窗格、自动筛选、列宽/隐藏列、行高/隐藏行、合并单元格、标签颜色、网格线显示。
- 工作簿：定义名称、表格（名称/范围/列名）、条件格式（范围+规则类型摘要）、数据验证（类型/公式/提示）、批注（作者/文本）、超链接。
- 公式：普通公式、共享公式（依赖单元格按主公式平移还原）、数组/数据表公式可识别。
- 特性盘点：图表、图片、数据透视表、切片器、OLE、VBA、外部链接、签名。

### 4.7 写入保真要求（FR-W）

1. **最小部件重写**：只重写被修改的工作表 XML、样式、工作簿关系/内容类型等；其余 ZIP 条目原字节保留。
2. **不重建工作簿**：不经过 ExcelJS/SheetJS 的整本模型；新字符串优先写 `inlineStr`，避免改动 `sharedStrings.xml`。
3. **公式**：写入 `<f>` 时移除旧缓存 `<v>`；设置 `calcPr fullCalcOnLoad="1"`；删除可能过期的 `calcChain.xml`。
4. **样式去重**：新字体/填充/边框/数字格式/`cellXfs` 先查重再追加；`apply*` 标志参与查重，避免复用缺少应用标志的格式记录。
5. **共享公式**：编辑共享组任一成员前，把整组展开为普通公式（依赖单元格按主公式平移）；数组/数据表公式覆盖的单元格拒绝单格编辑。
6. **结构安全**：新增工作表时同步写 `workbook.xml`、关系文件、内容类型；删除时清理对应关系与内容类型；不留下悬空引用。
7. **合并校验**：新增合并不得与已有合并重叠；取消合并必须存在。
8. **工作表名校验**：1–31 字符，不含 `[]:*?/\\`，不区分大小写唯一，不以单引号开头/结尾。
9. **版本守卫**：写入前记录源文件 stat + SHA-256；写入前再次 stat，变化则拒绝。
10. **原子写入**：同目录临时文件 + fsync + rename；失败不触碰原文件。
11. **写后校验**：重新解包、检查 ZIP 完整性、工作簿/关系/被编辑工作表可解析、抽样单元格值与预期一致；校验失败回滚。
12. **备份**：默认写入系统临时目录 `dsh-xlsx/backups/<路径哈希>/`，保留最近 20 份/14 天；返回绝对路径。
13. **并发**：同一文件的编辑在进程内串行化（按 realpath 排队）。
14. **重算标记**：任何值或公式变化都设置 `calcPr fullCalcOnLoad="1"`、`forceFullCalc="1"` 并删除 `calcChain.xml`，避免"值改了但公式结果还是旧的"。
15. **改名改写引用**：`sheet rename` 同步改写公式、条件格式/数据验证公式、内部超链接、定义名称、图表系列、透视缓存源与表格公式；只改大小写的改名不改写文本。
16. **合并保护**：写入合并区非左上角单元格时报 `MERGED_CELL`，提示锚点地址；否则 Excel 只显示锚点，写入等于静默丢失。
17. **幂等**：没有实际变化的编辑（相同值、相同冻结/筛选/列宽/样式）返回 `unchanged: true`，不重写文件、不改版本令牌、不改 mtime。
18. **结构化编辑**：插入/删除行列必须同步平移公式（含 `$` 绝对引用）、合并区、筛选、验证/条件格式范围、超链接、定义名称、表格 `ref`/列、图表系列与透视缓存源；数组公式被切开、表格失去数据行等情况给出拒绝或分级警告。
19. **追加**：`append` 不看 `<dimension>`，而是扫描真实有内容的行；属于表格时扩展表格范围与列宽，并扩展覆盖到末行的自动筛选。
20. **排序/去重**：排序移动整行单元格并平移公式相对引用；去重按真实行删除，下方行上移；合并区与数组公式不允许被排序切开。
21. **查找替换**：默认同时处理值与公式；公式命中后清除旧缓存并触发重算；支持大小写、正则、整格匹配。
22. **计算自检**：写入公式后自动用内置引擎求值并返回 `calculation`；`xlsx_calc` 可在不写文件的情况下核对计算值与缓存值。
23. **dryRun 预览**：只读的"假如写入"结果，包含被编辑区域的值矩阵；可选 `previewFile` 输出临时工作簿供渲染工具截图。

### 4.8 错误处理（FR-E）

预期失败以结构化数据返回，而不是字符串：

```json
{ "ok": false, "error": { "code": "FILE_BUSY", "message": "…", "hint": "…", "retryable": true, "detail": "…" } }
```

- `code`：稳定机器码（`FILE_NOT_FOUND`、`VERSION_CONFLICT`、`SANDBOX_DENIED`、`OFFICE_UNAVAILABLE`、`XLS_WRITE_UNSUPPORTED`…）。
- `retryable`：瞬时错误（`EBUSY`/`EAGAIN` → `FILE_BUSY`、写入/备份失败、审批通道暂时不可用）为 `true`，参数与格式错误为 `false`。
- `hint`：具体的下一步；`zh` 语言下 `message` 为中文，英文原文保留在 `detail`。
- 未分类的内部异常同样包装为 `XLSX_ERROR`，不让进程悬挂。

| 场景 | 行为 |
|---|---|
| 文件不存在 / 非普通文件 | `FILE_NOT_FOUND` / `NOT_A_FILE`，hint 提示检查路径 |
| 扩展名不支持 | `UNSUPPORTED_FORMAT`，明确 `.xlsx/.xlsm/.xltx/.xltm` 与经 Office 引擎的 `.xls/.ods`；`.xlsb` 明确拒绝 |
| 文件被 Excel/WPS 占用 | `FILE_BUSY`，`retryable: true` |
| 加密（CFB/OLE 头） | 拒绝：需要先解除密码 |
| 数字签名 | 拒绝编辑：会破坏签名；只读可用 |
| ZIP 损坏 | `ZIP_INVALID`，建议用 Office 修复或恢复备份 |
| 版本冲突 | `VERSION_CONFLICT`，hint 要求重新读取 |
| 沙箱只读 | `SANDBOX_DENIED`，不产生任何写入 |
| 工作区外写入且无法审批 | `APPROVAL_REQUIRED`，失败关闭 |
| Office 引擎缺失 | `OFFICE_UNAVAILABLE`，其余 OOXML 工具继续可用 |
| 参数错误 | 指出具体操作序号与字段 |
| 超过大小/单元格上限 | 指出限额并建议分段读取或缩小范围 |

### 4.9 P2 体验与生态（FR-X）

**Config 与设置页（FR-X1）**：`index.js` 导出 schemastery `Config`（从 `DSH_INSTALL_DIR` 解析宿主的 schemastery，缺失时无 schema 加载）。字段全部 `.volatile()`，在 **设置 → 插件** 里可改、可校验、即时生效：

| 字段 | 默认 | 语义 |
|---|---|---|
| `backup` | `true` | 写入前备份 |
| `backupDir` | `''` | 空值 = `<工作区>/.dsh-xlsx/backups`；相对路径按工作区解析 |
| `keepBackups` | `20` | 每个工作簿保留的备份数 |
| `backupMaxAgeDays` | `14` | 备份保留天数 |
| `maxFileBytes` | `67108864` | 单文件上限 |
| `audit` | `true` | 写入审计日志 |
| `visualMode` | `compare` | 编辑后视觉模式：`off`/`compare`/`capture` |
| `locale` | `auto` | 工具描述与错误消息语言：`auto`/`en`/`zh` |

**工作区可见状态（FR-X2）**：备份、`audit.jsonl`、视觉基线、转换缓存统一放 `<工作区>/.dsh-xlsx/`，便于用户查看与清理。

**Client 插件（FR-X3）**：`client.js` 为十个工具注册 `tool.call.toolview` 卡片：`xlsx_read` 表格预览、`xlsx_edit` 前后对比高亮 + diff、`xlsx_backup` 备份时间线、`xlsx_audit` 时间线、`xlsx_visual` 差异摘要、`xlsx_batch` 逐文件结果；编辑卡片带"回滚"按钮，通过 `ctx.remote.commands.execute` 调用 `/xlsx-rollback`。

**自动视觉校验（FR-X4）**：`xlsx_edit` 提交后按 `visualMode` 自动渲染并与基线比较；首次保存基线，之后返回 `identical`/`changedRatio`。`xlsx_visual` 还支持 `expected`：直接与用户给出的期望 PNG 比较。渲染失败只降级为 `visual.skipped`，不影响编辑。

**批量与审计（FR-X5）**：`xlsx_batch` 支持共享或逐文件操作，单文件失败不污染其他文件；审计记录 `{ts, tool, actor{sessionId,user}, path, version, previousVersion, changes, cells, backup, restore, convertedFrom, savedAs}`。

**沙箱对齐（FR-X6）**：写入前读取 `ctx.sandboxPolicy`：`read-only` 拒绝；`workspace-write` 放行工作区/额外根目录，越界走 `ctx.approval.request`；`danger-full-access` 放行。无沙箱服务时保持历史行为。

**i18n（FR-X7）**：`locale` 决定工具描述、标题与错误消息；中文错误按错误码给出中文摘要，英文细节保留在 `detail`。

**.xls 兼容（FR-X8）**：`.xls`/`.ods` 通过 `ctx.officeKit.convertTo` 转成 `.xlsx` 后读取/计算/编辑；编辑结果另存 `.xlsx`（`saveAs` 可指定），源文件不动；`xlsx_convert` 提供显式转换；`xlsx_visual` 直接渲染原文件；`xlsx_backup` 对原始字节做备份/恢复。不写 BIFF。

---

## 5. 非功能需求

| ID | 类别 | 要求 |
|---|---|---|
| NFR-1 | 保真 | 未修改部件字节级不变；修改后的文件可被 openpyxl 与 Excel/WPS 打开 |
| NFR-2 | 安全 | 不执行宏、不联网、不解析外部链接；写入遵守沙箱策略与审批 |
| NFR-3 | 性能 | 5 MB / 5 万单元格工作簿读取 < 2 s，单次编辑 < 3 s（本机 SSD 基准） |
| NFR-4 | 内存 | 默认单文件 ≤ 64 MB；单个工作表 XML ≤ 96 MB；超限拒绝编辑并说明 |
| NFR-5 | 依赖 | 运行时零 npm 依赖，仅 Node 内置模块（`fs`、`path`、`zlib`、`crypto`、`os`） |
| NFR-6 | 兼容 | DSH ≥ 0.2.2-rc.5；Node ≥ 22；Windows / macOS / Linux |
| NFR-7 | 可安装 | 本地目录 `install_bundle`；GitHub 仓库可作为 pnpm git spec 安装 |
| NFR-8 | Token | `xlsx_read` 默认只返回请求区域；样式稀疏；单次结果建议 ≤ 2 万字符，超限截断 |
| NFR-9 | 可观测 | 返回版本令牌、备份路径、差异、审计路径、警告；失败不改变原文件 |
| NFR-10 | 可测试 | 纯函数内核 + Node 测试脚本；openpyxl 交叉验证；不依赖 Excel 安装 |
| NFR-11 | 审计 | 每次提交写入 `.dsh-xlsx/audit.jsonl`，含可恢复该版本的备份 id；日志 > 8 MB 轮转 |
| NFR-12 | 沙箱 | 与 DSH 文件策略一致：只读拒绝、工作区外需审批、审批不可用则失败关闭 |
| NFR-13 | 视觉 | 渲染失败/引擎缺失只降级为 `visual.skipped`，永不阻塞编辑；基线可删除重采 |

---

## 6. 技术方案（摘要）

### 6.1 架构

```
index.js                 插件入口：apply(ctx)、volatile Config、注册 10 个工具
client.js                Client 工具卡片：预览、diff 高亮、备份时间线、一键回滚
src/tools.js             工具定义、参数校验、输出渲染
src/excel/workbook.js    打开/保存工作簿包，部件关系、工作表管理、特性盘点
src/excel/sheet.js       工作表 XML 读取/写入、行列/合并/冻结/筛选
src/excel/styles.js      styles.xml 解析、样式描述、样式去重与新建
src/excel/xml.js         轻量 XML 解析/序列化（保留未知节点）
src/excel/zip.js         零依赖 ZIP 读写（zlib + CRC32）
src/excel/refs.js        A1/区域解析、行列转换
src/excel/read.js        inspect/read 业务
src/excel/edit.js        编辑操作、差异、校验
src/excel/backup.js      备份、版本、原子写
src/excel/errors.js      统一错误
```

### 6.2 关键决策

- **不用 ExcelJS / SheetJS**：它们会重建工作簿，无法保证未触及特性。改用"ZIP 解包 + 只改目标 XML 部件 + 原样回包"。
- **不用 Python 子进程**：避免解释器路径、环境依赖、启动开销；插件在 Host 进程内用 Node 完成。
- **零依赖**：ZIP 用 `zlib` 自己实现；XML 用自研轻量 DOM；安装无需 registry 下载依赖。
- **失败安全优先**：先算后写、写临时文件、rename 替换、重开校验；任何一步失败保留原文件。
- **只读路径不建 DOM**：大表用流式扫描，避免内存爆炸。

### 6.3 兼容性矩阵

| 格式 | 读取 | 编辑 | 说明 |
|---|---|---|---|
| `.xlsx` | ✅ | ✅ | 主格式 |
| `.xlsm` / `.xltm` | ✅ | ✅ | `vbaProject.bin` 原样保留；不执行宏 |
| `.xltx` | ✅ | ✅ | 模板 |
| `.xlsb` | ❌ | ❌ | 二进制部件，明确拒绝 |
| `.xls` | ✅（Office 引擎转换） | ⚠️ 另存 `.xlsx` | 不写 BIFF；`saveAs` 可指定输出 |
| `.ods` | ✅（Office 引擎转换） | ⚠️ 另存 `.xlsx` | 同上 |
| 加密工作簿 | ❌ | ❌ | CFB 容器，需先解除密码 |
| 数字签名 | ✅ | ❌ | 编辑会破坏签名 |
| 严格 OOXML | ⚠️ | ⚠️ | 读取尽力；编辑给警告 |

---

## 7. 验收标准

```gherkin
Feature: 看懂工作簿
  Scenario: 结构总览
    Given 一个含 3 个工作表、图表、条件格式、定义名称、批注、隐藏表的 xlsx
    When 调用 xlsx_inspect
    Then 返回全部工作表及可见性、已用区域与特性计数
    And 不修改文件，版本令牌与文件哈希一致

  Scenario: 读取值、公式与样式
    Given 工作表 Sales 的 A1:F20 有数据、日期、百分比、合并表头
    When 调用 xlsx_read range="A1:F20"
    Then values 为 20 行 6 列二维数组，日期为 ISO 字符串
    And formulas 稀疏返回公式，styles 只返回非默认样式的单元格
    And 合并区域、冻结窗格、列宽按 include 返回

Feature: 编辑工作簿
  Scenario: 最小改动
    Given rich.xlsx 含图表、透视表、VBA、条件格式、批注
    When 调用 xlsx_edit 修改 B2 的值并给 A1:C1 加粗
    Then 文件可被 openpyxl 重新打开
    And 图表/透视表/VBA/条件格式/批注数量与修改前一致
    And ZIP 中除目标 sheet 与 styles 外，其余部件字节不变
    And 返回 diff 含 B2 的 before/after 与备份路径

  Scenario: 公式与重算
    Given 空工作表
    When 写入值 1、2，并在 A3 写入公式 =SUM(A1:A2)
    Then sheet XML 含 <f>SUM(A1:A2)</f> 且无旧缓存
    And workbook.xml 的 calcPr 设置 fullCalcOnLoad="1"
    And 返回警告说明公式将在打开时计算

  Scenario: 版本冲突
    Given 已读取文件并取得 version
    When 外部进程修改文件后再调用 xlsx_edit 且 expectVersion=旧值
    Then 返回版本冲突错误
    And 文件内容未改变

  Scenario: 失败不落盘
    Given 一个合法 xlsx
    When 编辑操作中第 2 个操作引用不存在的工作表
    Then 返回参数错误
    And 文件 mtime、大小、哈希均未改变
    And 不产生新备份

Feature: 结构与样式
  Scenario: 新建工作表与冻结
    When 调用 xlsx_edit 执行 sheet add、freeze B2、column 宽度、autofilter
    Then workbook.xml、rels、[Content_Types].xml 均正确更新
    And 新工作表可被 openpyxl 读取，冻结与筛选存在

  Scenario: 合并冲突
    Given 已存在 A1:B2 合并
    When 再合并 B2:C3
    Then 返回"合并区域重叠"错误，文件不变

Feature: 备份与恢复
  Scenario: 回滚
    Given 一次成功编辑生成了备份
    When 调用 xlsx_backup action=restore
    Then 文件恢复为编辑前的哈希
    And 恢复动作本身也生成了一份"恢复前"备份
```

---

## 8. 里程碑

| 阶段 | 内容 | 完成标志 |
|---|---|---|
| M1 | PRD + 用户故事 | 本文档与 `USER-STORIES.md` |
| M2 | ZIP/XML/refs/styles 内核 | 单测通过 |
| M3 | workbook/sheet 读 | inspect/read 可用 |
| M4 | edit + 备份/原子写/校验 | 复杂夹具往返通过 |
| M5 | 插件清单、locale、图标、详情页 | 安装成功 |
| M6 | DSH 内真实调用验证 | 工具出现在会话并可编辑文件 |
| M7 | GitHub 仓库与文档 | 推送成功或给出凭据步骤 |

## 9. 风险与缓解

| 风险 | 缓解 |
|---|---|
| 自研 XML 序列化改变语义 | 只用 DOM 改目标节点；未修改部件不重写；夹具回归测试 |
| Excel 对最小化 XML 挑剔 | 写后重新解析；设置必须的命名空间与 `calcPr`；用 openpyxl + LibreOffice 校验 |
| 大文件内存 | 读路径流式扫描；编辑路径设上限并明确拒绝 |
| 样式索引复杂 | 先查重再追加；保留 `cellStyleXfs` 与 `xfId`；测试多种已有样式 |
| 并发写 | 进程内按 realpath 串行 + stat/哈希守卫 |
| 恢复误操作 | 恢复前再备份；返回哈希便于确认 |
| GitHub 推送缺凭据 | 交付本地仓库与一键推送命令；提示用户完成认证后重试 |

## 10. 度量

- 单次"看懂并改一个区域"的模型工具调用次数 ≤ 3。
- 相对临时 Python 脚本方案，token 消耗下降 ≥ 60%（以同一任务对比）。
- 保真测试：未修改部件字节不变率 100%；openpyxl 重开成功率 100%。
- 编辑失败时原文件零改动率 100%。
