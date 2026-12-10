# dsh-xlsx-native

给 **DeepSeek Harness** 用的原生 Excel 读写工具。模型不用再每次临时写 Python 脚本：四个工具完成"看懂、读取、编辑、回滚"。

[English](README.md)

## 为什么

通用表格库会把整个工作簿读进自己的模型再整体保存。方便，但图表、数据透视表、切片器、主题、批注、VBA 经常因此消失，一次"小修改"就变成一份损坏的报表。

`dsh-xlsx-native` 把工作簿当成它本来的样子：一个由 OOXML 部件组成的 ZIP 包。它只修改操作真正涉及的部件，其余部件按原字节透传；写入前备份、原子替换、重新打开并校验被编辑的单元格后才报告成功。

- **运行时零依赖**：只用 Node 内置的 `zlib`、`crypto`、`fs`、`path`、`os`，无需构建，也无需下载依赖。
- **不用 Python**：没有解释器路径、环境漂移和启动开销。
- **不重建工作簿**：图表、图片、透视缓存、批注、表格、定义名称和 `vbaProject.bin` 原样保留。
- **不盲改**：写入前可读样式、日期、合并、冻结、筛选、列宽行高。
- **失败可恢复**：自动备份、`expectVersion` 版本守卫、原子重命名、备份恢复工具。

## 工具

| 工具 | 作用 |
|---|---|
| `xlsx_inspect` | 工作簿总览：工作表与可见性、已用区域、表格、图表、图片、批注、数据验证、条件格式、定义名称、样式库、警告、版本令牌。只读。 |
| `xlsx_read` | 读取指定区域：二维值、稀疏公式、去重样式、日期类型、合并、布局（冻结/筛选/行高/列宽），可选验证、批注、超链接、表格、条件格式。只读。 |
| `xlsx_edit` | 一次事务执行一批操作：值、公式、样式、清除、合并、列、行、冻结、筛选、布局、工作表增删改移复制、定义名称。 |
| `xlsx_backup` | 列出自动备份，或恢复指定备份（恢复前会再备份当前文件）。 |

支持 `.xlsx`、`.xlsm`、`.xltx`、`.xltm`。`.xls`、`.xlsb`、`.ods`、加密工作簿和数字签名工作簿会被拒绝，并给出下一步建议。

## 安装

### 本地目录

1. 打开 DSH 侧栏 **Plugins**；
2. 点击 **Add plugin**，选择包含 `package.json` 的目录；
3. 或让 Agent 安装：

```text
plugin_manager install_bundle target: "D:\\代码\\dsh插件大全\\dsh-excel"
```

无需构建。bundle 会插入一个 Host 插件行（`xlsx-native`），注册四个工具。

### 从 GitHub

```text
plugin_manager install_bundle target: "github:https://github.com/2908910345/dsh-xlsx-native"
```

或在 **Plugins > Add plugin** 中填写仓库地址。包没有依赖，安装时只拉取仓库本身。

如果 DSH 进程直连 `github.com` 超时（需要代理的网络环境很常见），可先用可用的 Git 网络克隆仓库，再按上面的「本地目录」方式安装克隆下来的目录。

### 可选配置

```yaml
- id: xlsx-native
  name: dsh-xlsx-native
  config:
    maxFileBytes: 67108864   # 超过则拒绝
    backup: true             # 每次成功写入前备份
    backupDir: null          # 默认 <系统临时目录>/dsh-xlsx/backups/<文件哈希>/
    keepBackups: 20
    backupMaxAgeDays: 14
```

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

`dryRun: true` 会完整计算并校验，但不写文件。

## 操作一览

| `op` | 字段 | 说明 |
|---|---|---|
| `set` | `sheet?`、`range?`、`values?`、`formulas?`、`styles?`、`cells?`、`style?` | 块写入或稀疏写入；矩阵中 `null`/缺省单元格跳过；`cells[].clear` 可先清除内容/样式/全部。 |
| `style` | `sheet?`、`range`、`style`、`mode?` | `merge`（默认）在现有样式上合并；`replace` 从默认格式重新开始。 |
| `clear` | `sheet?`、`range`、`what?` | `content`、`style`、`all`。 |
| `merge` / `unmerge` | `sheet?`、`range` | 重叠合并报错；取消不存在的合并报错。 |
| `column` | `sheet?`、`columns`、`width?`、`hidden?`、`style?` | 列选择支持 `"A:C"`、`"A"` 或数组。 |
| `row` | `sheet?`、`rows`、`height?`、`hidden?`、`style?` | 行选择支持 `"2:5"`、`"7"` 或数组。 |
| `freeze` | `sheet?`、`cell` | `B2` 冻结一行一列；省略 `cell` 取消冻结。 |
| `autofilter` | `sheet?`、`range` | 省略 `range` 取消筛选。 |
| `layout` | `sheet?`、`defaultRowHeight?`、`defaultColWidth?`、`showGridLines?`、`tabColor?` | `tabColor: "none"` 清除。 |
| `sheet` | `action`、`name?`、`newName?`、`index?` | `add`、`rename`、`delete`、`move`、`duplicate`。除 `add` 外 `name` 是现有表名；`add` 时 `name` 是新表名。 |
| `defineName` | `name`、`refersTo`、`localSheet?` | 新增或更新定义名称。 |

样式字段（均可选）：`bold`、`italic`、`underline`、`strike`、`size`、`font`、`color`、`bgColor`、`fill`、`border`、`borderColor`、`align`、`valign`、`wrap`、`indent`、`rotation`、`shrink`、`numFmt`、`locked`、`hidden`。

向"有效数字格式为日期/时间"的单元格写入 `YYYY-MM-DD` 或 `YYYY-MM-DDTHH:mm:ss` 字符串时，会自动转成正确的 Excel 序列值。

## 安全与保真

每次编辑都会：

1. 读取并哈希工作簿（版本令牌）；
2. 若提供 `expectVersion` 则校验；
3. 在内存中应用全部操作，只重新序列化被修改的 XML 部件；
4. 保存到缓冲区，重新打开，检查关系与每个被编辑单元格；
5. 再次读取磁盘文件，检测并发外部修改；
6. 写备份（默认系统临时目录，按工作簿路径哈希隔离）；
7. 在同目录写临时文件、fsync、重命名覆盖原文件；
8. 重新打开写入后的文件并再次校验；任一步失败则恢复原字节。

测试会逐字节比较未修改的 ZIP 部件。图表、图片、透视缓存、表格定义、批注、VML 绘图和 `vbaProject.bin` 从不重建。

## 限制

- **不计算公式**：写入的公式没有缓存值；工作簿会设置 `fullCalcOnLoad="1"`，由 Excel/WPS 打开时重算。若要在 DSH 内刷新计算结果，可加载 `office` 技能后使用内置 `office_recalculate`。
- **图表/透视表只保留不刷新**：若依赖被改数据，请在 Excel/WPS 中刷新。
- **不支持插入/删除行列**：避免静默改写公式、合并与引用；请用 `set` 块写入，或用工作表复制/移动。
- **不编辑图表、透视表、切片器、VBA**：这些部件只透传。
- **共享公式已处理**：读取时把依赖单元格还原为平移后的公式；编辑其中任一单元格会把整个共享组展开为普通公式，其余单元格继续可用。数组公式/数据表公式覆盖的单元格拒绝单格编辑。
- **拒绝旧版/二进制格式**：`.xls`、`.xlsb`、`.ods`；加密和签名工作簿需先解锁或另存副本。
- **严格 OOXML** 可读，新增工作表使用严格关系类型；但结构编辑仍可能不被所有编辑器接受，会返回警告。
- 默认限制：单文件 64 MiB、单工作表 XML 96 MiB、单次样式/读取块 20 000 单元格、行布局操作 50 000 行；超过内存保护阈值会拒绝而不是半途修改。

## 工作原理

```
index.js                 插件入口 apply(ctx)
src/tools.js             四个工具定义与请求处理
src/excel/zip.js         零依赖 ZIP 读写（zlib + CRC32）
src/excel/xml.js         保留未知元素的轻量 XML DOM
src/excel/workbook.js    包模型：部件、关系、内容类型、工作表、样式
src/excel/styles.js      样式描述与去重创建
src/excel/sheet.js       流式读取 + 目标部位写入
src/excel/read.js        xlsx_inspect / xlsx_read 输出
src/excel/edit.js        操作、事务、校验
src/excel/backup.js      备份列表/创建/恢复
src/excel/fsutil.js      原子写、版本哈希、按文件串行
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
node test/macro.test.mjs
node test/xlsxwriter.test.mjs
node test/shared-formula.test.mjs

# 独立用 openpyxl 校验编辑后的文件
& "$PYTHON" test/validate_edited.py
```

`test/fixtures/rich.xlsx` 含图表、图片、表格、批注、超链接、条件格式、数据验证、定义名称、隐藏表、图表工作表和大量样式；`test/fixtures/macro.xlsm` 用于校验 VBA 部件字节保真。

## 许可证

MIT，见 [LICENSE](LICENSE)。
