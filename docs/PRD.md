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

- 不计算公式、不重算缓存值；依赖 Excel/WPS 打开时重算（会设置 `fullCalcOnLoad`）。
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

### 4.2 `xlsx_inspect`

参数：

- `path`（必填）：`.xlsx` / `.xlsm` / `.xltx` / `.xltm` 路径，支持相对当前会话工作目录。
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

- `ok`、`dryRun`、`path`、`version`（新版本）、`bytes`、`backup`。
- `changes`：按工作表汇总的修改单元格数、样式创建数、结构操作。
- `diff`：最多 50 个变化单元格的 `{sheet, ref, before, after}`，超出部分给计数。
- `warnings`：例如"公式已写入但未计算，打开时重算"、"数据透视表/图表不会自动刷新"。
- `featuresPreserved`：修改前后关键特性数量对比（图、透视、合并、条件格式、验证、定义名称、批注、宏）。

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

### 4.8 错误处理（FR-E）

统一为模型可读的错误，包含路径、原因、下一步建议：

| 场景 | 行为 |
|---|---|
| 文件不存在 / 非普通文件 | `cannot ...: not found` / `not a regular file` |
| 扩展名不支持 | 明确说明支持 `.xlsx/.xlsm/.xltx/.xltm`；`.xls`/`.xlsb`/`.ods` 给转换建议 |
| 加密（CFB/OLE 头） | 拒绝：需要先解除密码 |
| 数字签名 | 拒绝编辑：会破坏签名；只读可用 |
| ZIP 损坏 | 报 `invalid xlsx package`，建议用 Office 修复 |
| 严格 OOXML / 宏 | 允许读写；宏原样保留；严格模式给警告 |
| 版本冲突 | `source changed since it was read (expected ... got ...)` |
| 参数错误 | 指出具体操作序号与字段 |
| 超过大小/单元格上限 | 指出限额并建议分段读取或缩小范围 |

---

## 5. 非功能需求

| ID | 类别 | 要求 |
|---|---|---|
| NFR-1 | 保真 | 未修改部件字节级不变；修改后的文件可被 openpyxl 与 Excel/WPS 打开 |
| NFR-2 | 安全 | 不执行宏、不联网、不解析外部链接；不把文件内容写到工作区之外（备份除外） |
| NFR-3 | 性能 | 5 MB / 5 万单元格工作簿读取 < 2 s，单次编辑 < 3 s（本机 SSD 基准） |
| NFR-4 | 内存 | 默认单文件 ≤ 64 MB；单个工作表 XML ≤ 96 MB；超限拒绝编辑并说明 |
| NFR-5 | 依赖 | 运行时零 npm 依赖，仅 Node 内置模块（`fs`、`path`、`zlib`、`crypto`、`os`） |
| NFR-6 | 兼容 | DSH ≥ 0.2.2-rc.5；Node ≥ 22；Windows / macOS / Linux |
| NFR-7 | 可安装 | 本地目录 `install_bundle`；GitHub 仓库可作为 pnpm git spec 安装 |
| NFR-8 | Token | `xlsx_read` 默认只返回请求区域；样式稀疏；单次结果建议 ≤ 2 万字符，超限截断 |
| NFR-9 | 可观测 | 返回版本令牌、备份路径、差异、警告；失败不改变原文件 |
| NFR-10 | 可测试 | 纯函数内核 + Node 测试脚本；openpyxl 交叉验证；不依赖 Excel 安装 |

---

## 6. 技术方案（摘要）

### 6.1 架构

```
index.js                 插件入口：apply(ctx)、注册 4 个工具、presentCall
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
| `.xls` | ❌ | ❌ | OLE 复合文档，建议先转换 |
| `.ods` | ❌ | ❌ | 非 OOXML，建议先转换 |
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
