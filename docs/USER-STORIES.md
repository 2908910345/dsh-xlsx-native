# XLSX Native — 用户故事与验收标准

- 关联文档：[PRD](PRD.md)
- 状态：v1 实现范围
- 工具命名：`xlsx_inspect` / `xlsx_read` / `xlsx_edit` / `xlsx_backup`

优先级：P0 = v1 必须；P1 = v1 应做；P2 = 后续

---

## 史诗 A：看懂工作簿

### US-A1（P0）作为办公用户，我想一句话了解整个工作簿的结构，避免先写探索脚本

**场景**：用户给一个多工作表、带图表和格式的报表，问"这是什么结构？"

**验收标准**

- [ ] `xlsx_inspect` 返回每个工作表的名称、索引、可见性、类型、已用区域。
- [ ] 返回合并单元格、冻结、筛选、表格、数据验证、条件格式、批注、图表、图片、透视表数量。
- [ ] 返回定义名称及作用范围。
- [ ] 返回警告：宏、外部链接、严格 OOXML、受保护工作表。
- [ ] 不修改文件；返回版本令牌。
- [ ] 文件不存在、扩展名不支持、加密、签名时给出可执行建议。

**测试**：`test/roundtrip.mjs` → inspect rich fixture；断言计数与 openpyxl 一致。

---

### US-A2（P0）作为数据用户，我想读取任意区域的值和公式，并清楚日期/百分比类型

**场景**：查看 `Sales!A1:F20`，需要知道哪些是日期、哪些是公式、哪些是空值。

**验收标准**

- [ ] `values` 是行优先二维数组，空值为 `null`。
- [ ] 日期输出 ISO 字符串，并在 `types` 中标记 `date`。
- [ ] 公式在 `formulas` 中稀疏返回，带前导 `=`。
- [ ] 百分比、货币等返回原始数值，数字格式在 `styles` 中可见。
- [ ] 错误值原样返回（如 `#DIV/0!`），类型标记 `error`。
- [ ] `maxCells` 生效；超限返回 `truncated=true` 和 `nextRange`。

**测试**：read fixture 的日期列、公式列、空列、错误值；断言类型与截断。

---

### US-A3（P0）作为办公用户，我想看到单元格样式，避免"值对了但表丑了"

**场景**：读取表头区域，需要知道加粗、底色、边框、对齐、数字格式。

**验收标准**

- [ ] `styleDetail=compact` 时只返回非默认样式单元格。
- [ ] 样式描述包含字体、填充、边框、对齐、数字格式、锁定。
- [ ] 相同样式去重（样式表 + 单元格引用）。
- [ ] `styleDetail=none` 时不返回样式，节省 token。
- [ ] 合并单元格、冻结、列宽、行高、隐藏列在 `layout`/`merged` 中返回。

**测试**：read 表头，断言 bold/fill/numFmt/merge/freeze/width。

---

### US-A4（P1）作为数据用户，我想读取批注、超链接、数据验证和表格定义

**场景**：接手别人的表，需要知道单元格批注、跳转链接、下拉选项和表格结构。

**验收标准**

- [ ] `include=comments` 返回 `{ref:{author,text}}`。
- [ ] `include=hyperlinks` 返回 `{ref:{target,tooltip}}`。
- [ ] `include=validation` 返回类型、公式、提示信息。
- [ ] `include=tables` 返回表名、范围、列名。

---

## 史诗 B：精准编辑

### US-B1（P0）作为办公用户，我想批量改值和公式，一次调用完成

**场景**：把 `B2:B100` 的值乘以 2，`C2:C100` 写入 `=B2*2`。

**验收标准**

- [ ] `xlsx_edit` 的 `set` 支持二维 `values`/`formulas` 矩阵。
- [ ] 支持 `cells` 稀疏写入，每项可带 `style`。
- [ ] 支持 `style` 基样式应用到整个写入块。
- [ ] 公式写入后无旧缓存值，工作簿标记全量重算。
- [ ] 返回变化单元格数与最多 50 条前后差异。
- [ ] 不存在的表/非法区域返回明确错误且文件不变。

**测试**：编辑后 openpyxl 断言值、公式、`fullCalcOnLoad`。

---

### US-B2（P0）作为办公用户，我想改样式而不重建整个表

**场景**：给 `A1:F1` 加粗、深色底、白字、居中、细边框；给 `C2:C100` 设为百分比。

**验收标准**

- [ ] `style` 操作支持字体、填充、边框、对齐、数字格式、锁定。
- [ ] 默认 `merge` 保留现有样式属性，只覆盖指定字段。
- [ ] `replace` 用新样式完全替换。
- [ ] 新样式去重，不重复追加字体/填充/边框。
- [ ] 日期字符串 + 日期格式时自动转 Excel 序列号。
- [ ] 写后 openpyxl 读到的字体/填充/边框/格式正确。

**测试**：edit 后断言样式；再次应用相同样式不增长 `styles.xml` 计数。

---

### US-B3（P0）作为办公用户，我想调整列宽、行高、隐藏列、冻结和筛选

**场景**：冻结首行、列宽 18、隐藏辅助列、给数据区加筛选。

**验收标准**

- [ ] `freeze` 支持任意单元格与取消冻结。
- [ ] `column` 支持范围、宽度、隐藏、列样式。
- [ ] `row` 支持范围、高度、隐藏、行样式。
- [ ] `autofilter` 设置/取消筛选。
- [ ] `layout` 支持默认行高/列宽、网格线、标签颜色。
- [ ] openpyxl 读到的 `freeze_panes`、`column_dimensions`、`auto_filter` 正确。

**测试**：结构断言。

---

### US-B4（P0）作为办公用户，我想新增/重命名/删除/移动/复制工作表

**场景**：在现有工作簿里新增"汇总"表，改名"2026Q1"，把"隐藏数据"移到最后。

**验收标准**

- [ ] `sheet add` 在指定位置插入，名称校验（长度、非法字符、大小写唯一）。
- [ ] `rename` 更新名称，拒绝重名/非法名。
- [ ] `delete` 同步删除关系与内容类型，至少保留一个可见工作表。
- [ ] `move` 调整顺序。
- [ ] `duplicate` 复制值/公式/样式/合并/列宽/冻结/筛选；不复制图表/表格/绘图等关系部件，并给警告。
- [ ] 新表写入后 `[Content_Types].xml` 与 `xl/_rels/workbook.xml.rels` 一致。

**测试**：openpyxl 读取表名与顺序；自研包解析关系无悬空。

---

### US-B5（P1）作为数据用户，我想管理定义名称

**场景**：给 `Sales!$B$2:$B$100` 定义名称 `Revenue`。

**验收标准**

- [ ] `defineName` 新增/更新，`localSheet` 指定局部名称。
- [ ] 名称合法性与重复处理。
- [ ] openpyxl `defined_names` 可读到。

### US-B6（P0）作为办公用户，我编辑共享公式中的一格时，其他格子的公式不能坏

**验收标准**

- [ ] 读取共享公式的依赖单元格时，返回按主公式平移后的公式。
- [ ] 编辑共享组任一成员前，整组展开为普通公式；其余单元格的公式保持等价。
- [ ] 数组公式/数据表公式覆盖的单元格拒绝单格编辑，并说明先在 Excel/WPS 中处理。

**测试**：`test/shared-formula.test.mjs`。

### US-B7（P0）作为办公用户，我改了一个输入值后打开文件，结果列必须是对的

**场景**：`E3` 是 `=C3*D3`，我把 `C3` 从 10 改成 11。

**验收标准**

- [ ] 只改值也会设置 `fullCalcOnLoad="1"` / `forceFullCalc="1"`，并删除 `calcChain.xml`。
- [ ] 返回 `warnings` 说明公式结果由 Excel/WPS 打开时重算。
- [ ] 只改样式（不碰值/公式）不触发重算标记。

**测试**：`test/fixes.test.mjs`。

### US-B8（P0）作为办公用户，我改了工作表名字，公式和图表不能变成 `#REF!`

**验收标准**

- [ ] 改名后，引用旧表名的公式改写为新名称（含引号形式 `'Old Name'!` 与裸名 `Old!`）。
- [ ] 定义名称、条件格式/数据验证公式、内部超链接、图表系列、透视缓存源、表格公式一并改写。
- [ ] 仅大小写变化的改名不改写文本。
- [ ] 返回改写处数与涉及的部件。
- [ ] 图表标题等文本内容不被误改。

**测试**：`test/fixes.test.mjs`。

### US-B9（P0）作为办公用户，我不想写进"看不见"的单元格

**验收标准**

- [ ] 写入合并区非左上角单元格时报 `MERGED_CELL`，提示锚点地址，文件不变。
- [ ] 写入锚点正常成功。
- [ ] 重复设置相同值/冻结/筛选/列宽返回 `unchanged: true` 且文件字节不变。

**测试**：`test/fixes.test.mjs`。

---

## 史诗 C：不破坏文件

### US-C1（P0）作为办公用户，我改几个单元格后，图表、条件格式、批注、VBA 必须还在

**场景**：原文件有柱状图、条件格式、批注、宏、透视表；只改 3 个值。

**验收标准**

- [ ] 修改前后 openpyxl 统计的图表/条件格式/批注/定义名称数量一致。
- [ ] `.xlsm` 的 `xl/vbaProject.bin` 字节不变。
- [ ] 未修改的 ZIP 部件字节级一致（白名单：目标 sheet、styles、workbook、rels、content types、calcChain）。
- [ ] 文件能被 openpyxl 和 LibreOffice（如可用）打开。
- [ ] 返回 `featuresBefore` / `featuresAfter` 对比。

**测试**：ZIP 条目比对 + openpyxl 特性断言。

---

### US-C2（P0）作为办公用户，我改错了能一键恢复

**场景**：误把整列覆盖，需要回到上一版本。

**验收标准**

- [ ] 每次写入前默认备份，返回绝对路径。
- [ ] 备份目录按文件哈希隔离，保留最近 20 份/14 天。
- [ ] `xlsx_backup action=list` 返回时间、大小、版本、路径。
- [ ] `restore` 恢复指定备份；恢复前自动再备份当前文件。
- [ ] 备份/恢复不改变原文件权限位。

---

### US-C3（P0）作为办公用户，我同时开两个对话改同一个文件时不能互相覆盖

**验收标准**

- [ ] 编辑前记录 stat + SHA-256；写入前重新检查。
- [ ] `expectVersion` 与当前不一致时拒绝。
- [ ] 同一进程内同一文件编辑串行执行。
- [ ] 冲突错误包含期望/实际版本。

---

### US-C4（P0）作为办公用户，任何失败都不能把文件写坏

**验收标准**

- [ ] 参数错误、区域越界、合并冲突、工作表不存在时文件 mtime/大小/哈希不变。
- [ ] 写入采用同目录临时文件 + rename；中断不留下半截文件。
- [ ] 写后重新解包并校验；校验失败不替换原文件。
- [ ] 不允许写入签名工作簿。

**测试**：注入失败、断言哈希不变。

---

## 史诗 D：易用与可安装

### US-D1（P0）作为 DSH 用户，我想在插件市场/添加插件里安装它

**验收标准**

- [ ] `package.json` 声明 `dsh.bundle.patch`、`files`、`engines.dsh`。
- [ ] `cordis.patch.yml` 插入 Host 行；无依赖、无构建脚本。
- [ ] `locale/zh.json`、`locale/en.json` 有 `meta.title/description/detail`。
- [ ] 图标为有效 SVG，≤256 KiB。
- [ ] `plugin_manager install_bundle` 安装后 `application: applied`。
- [ ] 新会话可看到 4 个 `xlsx_*` 工具。

---

### US-D2（P0）作为用户，我想从 GitHub 安装

**验收标准**

- [ ] 仓库包含完整插件与 README 安装说明。
- [ ] `pnpm add github:<user>/<repo>` 可直接安装（零依赖）。
- [ ] 仓库有 MIT LICENSE 与使用示例。
- [ ] 无凭据时交付推送命令与仓库地址。

---

### US-D3（P1）作为模型，我想工具描述足够清楚，不必反复试错

**验收标准**

- [ ] 每个工具描述说明：用途、关键参数、返回形状、限制、失败后的下一步。
- [ ] 参数描述包含默认值、范围、互斥关系。
- [ ] 不把实现细节写进模型描述。
- [ ] 单次读取默认限额，超限明确告知如何续读。

---

## 史诗 E：视觉与验证（P2）

### US-E1 作为用户，我想修改后直接看到渲染图

- 复用 DSH 内置 `office_render`（需要加载 `office` 技能）；插件不重复实现。
- `xlsx_inspect` 返回 `office_render` 可用性提示。

### US-E2 作为用户，我想让公式算出结果

- 内置 56 个常用函数的求值器（`xlsx_calc`、`xlsx_edit` 的 `calculation`），用于在会话内确认结果。
- 不支持的函数明确列入 `unsupported`；需要完整重算时仍可加载 `office` 技能使用 `office_recalculate`。

---

## 史诗 F：P0 补齐基本盘

### US-F1（P0）作为办公用户，我想从零建一个报表，而不是先找模板

- `xlsx_create`：空簿、多工作表，或字节级复制模板；同一次调用可写表头样式、列宽、冻结、筛选、公式与定义名称。
- 验收：`test/create.test.mjs`（新建、模板复制、覆盖保护、dryRun），`test/validate_created.py` 用 openpyxl 重新打开并核对冻结/筛选/列宽/公式/定义名称。

### US-F2（P0）作为办公用户，我想插入/删除行列，而公式和图表不坏

- `insertRows` / `deleteRows` / `insertColumns` / `deleteColumns`：公式、合并、筛选、验证、超链接、定义名称、表格范围、图表系列、透视缓存源同步平移或收缩。
- 验收：`test/shift.test.mjs`（引用平移边界）、`test/structural-ops.test.mjs`、`test/validate_structural.py`。

### US-F3（P0）作为数据用户，我想把新数据追加到表尾

- `append`：扫描真实末行（不看 `dimension`），继承上方样式，扩展表格与自动筛选。
- 验收：`test/transform.test.mjs`（普通表、ListObject）。

### US-F4（P0）作为数据用户，我想排序、去重、查找替换

- `sort`（多键、表头保护、公式随行平移）、`dedupe`（按列去重并删除行）、`replace`（值/公式、大小写、正则、整格）。
- 验收：`test/transform.test.mjs`。

### US-F5（P0）作为办公用户，我想改完立刻知道算得对不对

- `xlsx_calc` 与 `xlsx_edit` 的 `calculation`：内置 56 个常用函数求值，返回 `calculated` / `mismatch`；不支持的公式明确列入 `unsupported`。
- 验收：`test/evaluate.test.mjs`、`test/preview.test.mjs`（含缓存值不一致的检测）。

### US-F6（P0）作为模型，我想写盘前先看结果

- `dryRun` 返回被编辑区域的最终值矩阵；`previewFile: true` 额外写出临时工作簿，可交给 `office_render` 截图。
- 验收：`test/preview.test.mjs`、`test/fixes.test.mjs`（dryRun 版本语义）。

---

## 史诗 G：P2 体验与生态

### US-G1 作为用户，我想在设置页改插件参数，不用改 YAML

- `Config` 的 8 个字段全部 `.volatile()`：备份开关/目录/保留数/天数、大小上限、审计、视觉模式、语言；改完即时生效。
- 验收：`index.js` 在宿主 `DSH_INSTALL_DIR` 下构建出 schemastery schema（Electron-as-Node 验证 `Config({})` 返回 8 个字段与默认值）。

### US-G2 作为用户，我想在对话里直接看到表格和改动

- Client 卡片：`xlsx_read` 表格预览、`xlsx_edit` 前后对比高亮、`xlsx_backup` 备份时间线、`xlsx_audit` 时间线、`xlsx_visual` 差异摘要、`xlsx_batch` 逐文件结果。
- 验收：`client.js` 语法检查 + 注册七个 key；页面内渲染需重启 DSH 后在浏览器确认（见「完成定义」）。

### US-G3 作为办公用户，我想确认改动没有把版式弄乱

- `xlsx_visual`：render / capture / compare；compare 返回 `identical`、`changedPixels`、`changedRatio`、包围盒与区域，并写出差异图；编辑后自动 compare（首次采集基线）。
- 验收：`test/p2.test.mjs`（capture → 相同 → 改一个像素 → 差异），`test/png.test.mjs`（编解码与 diff）。

### US-G4 作为数据用户，我想一次处理一整个目录的工作簿

- `xlsx_batch`：最多 100 个文件，共享或逐文件操作，逐文件事务与结果；`continueOnError: false` 时后续标记 `skipped`。
- 验收：`test/tools.test.mjs`、`test/p2.test.mjs`。

### US-G5 作为合规用户，我想知道谁在何时改了哪些单元格

- `audit.jsonl` 记录 actor（session/user）、前后版本、变更单元格样本、备份 id 与恢复调用；`xlsx_audit` 过滤查询；> 8 MB 轮转。
- 验收：`test/tools.test.mjs`（编辑后审计条目）、`test/p2.test.mjs`（过滤）。

### US-G6 作为模型，我想区分"重试就好"和"参数错了"

- 结构化错误 `{ok:false, error:{code,message,hint,retryable,detail?}}`；`EBUSY/EAGAIN` → `FILE_BUSY` 且 `retryable: true`。
- 验收：`test/p2.test.mjs`（分类、retryable、zh 文案）。

### US-G7 作为用户，我想插件写入遵守我的沙箱设置

- `read-only` 拒绝、`workspace-write` 越界走审批、`danger-full-access` 放行；审批不可用时失败关闭。
- 验收：`test/p2.test.mjs`（五种策略分支）。

### US-G8 作为办公用户，我想打开旧的 .xls

- `.xls`/`.ods` 经 `officeKit` 转 `.xlsx` 后读取/计算；编辑另存 `.xlsx`；`xlsx_convert` 显式转换；源文件不变。
- 验收：`test/p2.test.mjs`（fake officeKit：读取、编辑另存、源文件字节不变）；真实 Office 引擎的端到端验证见「完成定义」。

### US-G9 作为中文用户，我想工具说明和报错是中文

- `locale: zh` 注册中文描述与标题；错误按 code 给中文摘要，英文细节在 `detail`。
- 验收：`test/tools.test.mjs`（中文描述与错误）。

---

| 用户故事 | 测试文件/用例 |
|---|---|
| US-A1/A2/A3 | `test/inspect.test.mjs`、`test/read.test.mjs`：inspect/read rich fixture |
| US-A4 | `test/read.test.mjs`、`test/xlsxwriter.test.mjs`：批注/超链接/表格 |
| US-B1/B2/B3 | `test/edit.test.mjs`、`test/file-edit.test.mjs`、`test/structure.test.mjs` |
| US-B4/B5 | `test/structure.test.mjs`：工作表与定义名称 |
| US-B6 | `test/shared-formula.test.mjs` |
| US-C1 | `test/edit.test.mjs`、`test/macro.test.mjs`：ZIP 部件比对与 VBA 字节保真 |
| US-C2 | `test/file-edit.test.mjs`：备份路径与恢复前提 |
| US-G1 | `index.js` 在 Electron-as-Node + `DSH_INSTALL_DIR` 下导出 8 字段 schemastery `Config` |
| US-G2 | `test/client.test.mjs`：10 个 toolview 注册、每个 payload 渲染、回滚按钮 |
| US-G3 | `test/p2.test.mjs`、`test/png.test.mjs` |
| US-G4/G5/G6/G7 | `test/p2.test.mjs`、`test/tools.test.mjs` |
| US-G8 | `test/p2.test.mjs`（fake officeKit：读取、编辑另存、源文件不变、转换） |
| US-G9 | `test/tools.test.mjs`（中文描述与错误） |
| US-C3/C4 | `test/file-edit.test.mjs`、`test/fixes.test.mjs`：版本冲突/失败不落盘/幂等 |
| 静默缺陷回归 | `test/fixes.test.mjs`：合并写入、取消隐藏、clear+style、改名改写、改值重算、批注计数、styleDetail full、dryRun 版本、空操作、输入保护 |
| US-F1 | `test/create.test.mjs`、`test/validate_created.py` |
| US-F2 | `test/shift.test.mjs`、`test/structural-ops.test.mjs`、`test/validate_structural.py` |
| US-F3/F4 | `test/transform.test.mjs` |
| US-F5 | `test/evaluate.test.mjs`、`test/preview.test.mjs` |
| US-F6 | `test/preview.test.mjs` |
| US-D1 | `test/tools.test.mjs` + 安装验证 + `cordis_inspect_query` Tool.listTools |
| US-D2 | git 仓库 + 安装说明 |

---

## 完成定义（Definition of Done）

- [ ] 所有 P0 用户故事验收标准通过。
- [ ] `docs/PRD.md`、`docs/USER-STORIES.md`、README 与实现一致。
- [ ] 复杂夹具往返测试通过，未修改部件字节不变。
- [ ] 插件安装并真实调用成功，工具输入输出与文档一致。
- [ ] 备份/恢复可用，失败路径不留坏文件。
- [ ] GitHub 仓库可被他人按 README 安装（或明确标注待用户推送）。
