# dsh-xlsx-native

Native Excel read/edit tools for **DeepSeek Harness**. Stop writing a Python script every time the model needs to look at a spreadsheet: profile, inspect, read and edit `.xlsx` / `.xlsm` workbooks with fourteen tools, without rebuilding the file.

[中文说明](README.zh.md)

## Why

Generic spreadsheet libraries load a workbook into their own model and save everything back. That is convenient, but it is also how charts, pivot tables, slicers, themes, comments and VBA disappear, and how a "small edit" turns into a broken report.

`dsh-xlsx-native` treats the workbook as what it is: a ZIP package of OOXML parts. It edits only the parts an operation actually touches, passes every other part through byte for byte, backs up the original, writes atomically, reopens the result and verifies the edited cells before reporting success.

- **No runtime dependencies** — only Node built-ins (`zlib`, `crypto`, `fs`, `path`, `os`). Nothing to build, no registry downloads beyond the package itself.
- **No Python** — no interpreter discovery, no environment drift, no startup cost.
- **No silent rebuild** — charts, images, pivot caches, comments, tables, defined names and `vbaProject.bin` stay untouched.
- **No blind edits** — styles, dates, merges, freeze panes, filters and widths are readable before writing.
- **No unrecoverable mistakes** — automatic backups, `expectVersion` guards, atomic rename and a restore tool.

## Native routing by default

After installation there is no need to tell the model "only use this plugin" on every request. When the Host provides the skill and system prompt services, the plugin does two things:

- Registers a runtime `office-xlsx` skill with the same name, shadowing the bundled `office-xlsx` skill. That bundled skill starts with "use `openpyxl` and `pandas` unless the user or AGENTS.md names another library" — the exact reason an explicit instruction used to be required. The existing `office` -> `office-xlsx` route now loads the native `xlsx_*` workflow instead.
- Contributes a system-prompt section: whenever `xlsx_inspect` is visible in the step's tool set, the model is told to use the `xlsx_*` tools for `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls` and `.ods` work, not Python or shell scripts, not the generic `office_render`/`office_convert`/`office_recalculate` tools for Excel, and not `load_workspace_dependencies` for an Excel task.

An explicit user request for a Python workflow still wins. This is a prompt-level default, not tool-level isolation; disable the plugin if you want it gone. The plugin still loads its tools on a minimal Host without the skill or system prompt services. Validate an upgrade in a new session: an existing session's history may still contain the old bundled skill instructions.

## Tools

| Tool | Purpose |
|---|---|
| `xlsx_inspect` | Workbook overview: sheets and visibility, used ranges, tables, charts, images, comments, sparklines, validations, conditional formats, defined names, style palette, warnings, version token. Read-only. |
| `xlsx_read` | Read one range: 2D values, sparse formulas, deduplicated styles, date typing, merges, layout (freeze/filter/row heights/column widths), optionally validation, comments, hyperlinks, tables, conditional formats and page setup (print settings, margins, headers/footers, print area/titles, manual breaks). Read-only. |
| `xlsx_create` | Create a new `.xlsx`: blank workbook, multiple sheets, or a byte-identical template copy; optionally populate headers, formulas, styles, widths, freeze, filter, tables and defined names in the same call. |
| `xlsx_edit` | Apply a batch of operations in one transaction: values, formulas, styles, clears, merges, columns, rows, insert/delete rows and columns, append, sort, dedupe, find/replace, freeze, auto filter, layout, worksheet add/rename/swap/delete/move/duplicate, defined names, data validation, conditional formatting, protection, hyperlinks, comments, page setup, charts, sparklines, `autoFitColumns` and `autoFitRows`. Successful writes return a compact `layoutReview` by default. |
| `xlsx_job` | Poll or wait for a background `xlsx_edit`/`xlsx_batch` job that exceeded its wait threshold; returns the final version and change summary. |
| `xlsx_calc` | Evaluate the workbook's formulas and compare them with the cached values: `calculated`, `mismatch`, `unsupported`. `engine: "builtin"` uses the in-process formula engine (including ROW/ROWS/COLUMN/COLUMNS, EDATE/EOMONTH/DATEDIF and SUMPRODUCT); `engine: "office"` recalculates an in-memory copy with the Host LibreOffice engine, covering formulas beyond that subset. Read-only. |
| `xlsx_backup` | List automatic backups for a workbook or restore one (the current file is backed up again before restoring). The Client card offers a one-click restore through the `/xlsx-rollback` command. |
| `xlsx_batch` | Apply one operation list to many workbooks, or per-file lists, each in its own atomic transaction; per-file results, `continueOnError`, `dryRun`. |
| `xlsx_visual` | Render a sheet/range to PNG through the Host Office engine and compare it with a stored baseline: `render`, `capture`, `compare` with changed-pixel ratio and diff regions. Every result carries native layout diagnostics (`###`, truncation, overflow, wrap clipping, narrow columns, print-page estimate); `page`/`pages` render printed pages separately as PNGs. |
| `xlsx_audit` | Read `.dsh-xlsx/audit.jsonl`: who changed which file, when, which cells, and which backup restores that version. |
| `xlsx_export` | Export a workbook to PDF through the Host Office engine (atomic write, PDF-header validation, overwrite protection with backup, audit entry, `expectVersion` guard). Source untouched. |
| `xlsx_analyze` | Read-only structural audit (formula dependencies, defined names, unsupported functions, external references, hard-coded literals, layout and print plan) plus the delivery gate. Delivery uses Office recalculation as authoritative when available (`engine:"auto"`), separates advisory findings from blocking ones and can render explicit `visualViews`. |
| `xlsx_convert` | Convert `.xls` / `.ods` to a real `.xlsx` package through the Host Office engine (source untouched). |

Supported formats: `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, and `.xls`/`.ods` through the Host Office engine (read, calculate, convert; edits are saved as `.xlsx`). `.xlsb`, encrypted workbooks and digitally signed workbooks are refused with a concrete next step.

## Install

### From a local directory

1. Open **Plugins** in the DSH sidebar.
2. Choose **Add plugin** and point it at this directory (the one containing `package.json`).
3. Or ask the agent to install it:

```text
plugin_manager install_bundle target: "D:\\代码\\dsh插件大全\\dsh-excel"
```

No build step is needed. The bundle inserts one Host plugin row (`xlsx-native`), registers fourteen tools, shadows the bundled `office-xlsx` skill and contributes an Excel default-routing prompt section when those Host services are available, and adds the `/xlsx-rollback` command plus a Client tool-card view for every workbook tool.

### From GitHub

```text
plugin_manager install_bundle target: "github:https://github.com/2908910345/dsh-xlsx-native"
```

or add the repository URL in **Plugins > Add plugin**. The package has no dependencies, so installation only fetches the repository.

If DSH cannot reach `github.com` directly (typical when GitHub needs a proxy), clone the repository with Git configured for that network, then install the cloned directory with the local-directory steps above.

### Configuration (optional)

Every field is editable at **Settings → Plugins → XLSX Native** (they are declared volatile, so a change applies without restarting the plugin). The same keys can be set in the profile row or passed at install time:

```yaml
- id: xlsx-native
  name: dsh-xlsx-native
  config:
    maxFileBytes: 67108864   # refuse larger workbooks
    backup: true             # backup before each successful write
    backupDir: ''            # default: <workspace>/.dsh-xlsx/backups
    keepBackups: 20
    backupMaxAgeDays: 14
    audit: true              # append to <workspace>/.dsh-xlsx/audit.jsonl
    visualMode: compare      # off | compare | capture, after each edit
    jobWaitMs: 15000         # return a job_id after this many milliseconds in the background
    locale: auto             # auto | en | zh
```

All keys have safe defaults. Backups, the audit trail, visual baselines and conversion scratch files live under `<session workspace>/.dsh-xlsx/`, so they are visible and easy to clean. A locale change applies to error messages immediately; tool descriptions and card titles are rebuilt when the plugin reloads (next DSH start or plugin re-enable).

## Quick start

### 1. Look first

```json
{ "path": "reports/Q4.xlsx" }
```

`xlsx_inspect` returns the sheets, used ranges and feature inventory, plus a `file.version` token. Pass that token to edits to reject stale writes.

### 2. Read only what you need

```json
{
  "path": "reports/Q4.xlsx",
  "sheet": "Sales",
  "range": "A1:G20",
  "styleDetail": "compact",
  "include": ["formulas", "merges", "layout"]
}
```

The result contains:

- `values`: row-major 2D array, `null` for blank cells
- `formulas`: sparse map such as `{ "E3": "=C3*D3" }`
- `types`: marks `date` and `error` cells that would otherwise look like text
- `styleDefs` + `cellStyles`: deduplicated styles, referenced by non-default cells
- `merged`, `layout`, and the optional extras you asked for

Dates are ISO strings (`2026-01-01` or `2026-01-01T09:30:00`), based on the cell's number format and the workbook's 1900/1904 date system.

If the range is larger than `maxCells`, the call returns `truncated: true` and a `nextRange` to continue.

### 3. Edit in one call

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

The edit returns:

- `changes`: cell/formula/style/structural counts
- `diff`: up to 50 changed cells with before/after values and style indexes
- `backup`: absolute path of the pre-edit backup
- `version`: the new version token
- `warnings`: formulas not calculated, charts/pivots not refreshed, strict/macro notes
- `featuresBefore` / `featuresAfter`: charts, images, tables, comments, defined names and macros

`dryRun: true` computes and validates the entire edit without touching the file. Its `version` and `bytes` describe the file on disk; `wouldBeVersion` and `wouldBeBytes` describe the result a real edit would produce.

## Operations

| `op` | Fields | Notes |
|---|---|---|
| `set` | `sheet`, `range?`, `values?`, `formulas?`, `styles?`, `cells?`, `style?` | Block write or sparse write. `null`/missing matrix cells are skipped, while `cells[].value:null` clears content. `cells[].clear` clears content/style/all before writing. Strings beginning with `=` in `values` are stored as text with a warning; use `formulas`/`cells[].formula` instead. |
| `style` | `sheet`, `range`, `style`, `mode?` | `merge` (default) keeps existing properties; `replace` starts from the default format. |
| `clear` | `sheet`, `range`, `what?` | `content`, `style` or `all`. |
| `merge` / `unmerge` | `sheet`, `range` | Overlapping merges are rejected; unmerging a missing range is an error. |
| `column` | `sheet`, `columns`, `width?`, `hidden?`, `style?`, `mode?` | Columns accept `"A:C"`, `"A"`, or an array. `style` sets the column default style; `merge` (default) keeps the existing column default and `replace` starts from the default style. Existing explicit cell styles are not overwritten; use the `style` operation for those cells. |
| `row` | `sheet`, `rows`, `height?`, `hidden?`, `style?`, `mode?` | Rows accept `"2:5"`, `"7"`, or an array. `height` is a number in 0–409 or `"auto"` to clear a custom height; `style`/`mode` follow the column default-style semantics. |
| `insertRows` / `deleteRows` | `sheet`, `rows` | Insert or delete rows, e.g. `"3"` or `"5:7"`. Formulas, merges, filters, validations, hyperlinks, defined names, tables and chart series are translated; cutting an array formula is refused. |
| `insertColumns` / `deleteColumns` | `sheet`, `columns` | Insert or delete columns, e.g. `"B"` or `"C:D"`. Column widths, table columns and defined names follow. |
| `append` | `sheet`, `values`, `formulas?`, `styles?`, `style?`, `table?` | Append after the real last row; `table` (name or `true`) extends the table range; styles are inherited from the row above and the auto filter grows. |
| `fillDown` / `fillRight` | `sheet`, `range` | Copy the first row (or first column) of the range down (or right), translating relative A1 references in formulas and copying styles. |
| `sort` | `sheet`, `range`, `keys`, `hasHeader?` | Multi-key sort; `keys` is `[{column: "B", order: "desc"}]`, column as a letter or 1-based offset in range; formulas move with translated references. |
| `dedupe` | `sheet`, `range`, `keys?`, `hasHeader?`, `keep?` | Remove duplicate rows by key columns (`keep` defaults to `first`); rows below shift up. |
| `replace` | `sheet`, `range?`, `find`, `replace`, `target?`, `matchCase?`, `regex?`, `wholeCell?` | Find/replace in values and formulas across the sheet by default; `target` narrows to `values`/`formulas`. |
| `freeze` | `sheet`, `cell` | `B2` freezes one row and one column; omit `cell` to unfreeze. |
| `autofilter` | `sheet`, `range`, `remove?` | Omit `range` or pass `remove:true` to clear the filter. |
| `layout` | `sheet`, `defaultRowHeight?`, `defaultColWidth?`, `showGridLines?`, `tabColor?` | `tabColor: "none"` clears. |
| `sheet` | `action`, `name?`, `newName?`, `sheets?`, `index?` | `add`, `rename`, `swap`, `delete`, `move`, `duplicate`. `name` is the existing sheet for all but `add`, where it is the new name. `swap` atomically exchanges two names via `sheets: ["A", "B"]`. |
| `defineName` | `name`, `refersTo`, `localSheet?` | Creates or updates a defined name. |
| `dataValidation` | `sheet`, `range`, `type`, `list?`, `formula1?`, `formula2?`, `operator?`, `allowBlank?`, `promptTitle?`, `prompt?`, `errorTitle?`, `error?`, `errorStyle?` | Native data validation: dropdown lists (`type:"list"` with a `list` option array or a range/formula in `formula1`), whole/decimal/date/time/textLength/custom checks, input prompts and error alerts. |
| `conditionalFormat` | `sheet`, `range`, `type`, `formula1?`, `formula2?`, `operator?`, `style?`, `colors?`, `color?`, `iconSet?`, `priority?`, `stopIfTrue?` | Native conditional formatting: `expression` formula rules, `cellIs` comparisons (requires `style`), `colorScale`, `dataBar` and `iconSet`. |
| `protect` | `sheet`, `enabled?`, `password?`, `allow?` | Add or remove worksheet protection; `allow` lists permissions left open (selection, sorting and filtering by default). Unlock input cells with style `locked:false`. |
| `hyperlink` | `sheet`, `ref`, `url?`, `location?`, `display?`, `tooltip?` | Write a hyperlink: `location` for in-workbook navigation (e.g. `"'Contents'!A1"`), `url` for an external link; one link per cell. |
| `comment` | `sheet`, `commentCells?`, `ref?`, `text?`, `author?`, `remove?` | Write or remove legacy cell notes (stored in `xl/commentsN.xml` plus a VML drawing and `<legacyDrawing>` relationship). `commentCells` is `[{ref, text, author?, remove?}]`; a single `ref` plus `text`/`remove` also works. Removing every note cleans up the comments/VML parts. |
| `pageSetup` | `sheet`, `orientation?`, `paperSize?`, `scale?`, `fitToPage?`, `fitToWidth?`, `fitToHeight?`, `pageOrder?`, `firstPageNumber?`, `useFirstPageNumber?`, `margins?`, `header?`, `footer?`, `centerHorizontally?`, `centerVertically?`, `gridLines?`, `blackAndWhite?`, `draft?`, `printArea?`, `printTitlesRows?`, `printTitlesColumns?` | Page setup, margins, print options and Excel header/footer codes (`&L/&C/&R/&P/&N/&D`). Print area and print titles are sheet-local `_xlnm.Print_Area` / `_xlnm.Print_Titles` defined names; pass `""` to clear. Scale and fit-to-page are mutually exclusive. |
| `chart` | `sheet`, `chartType`, `series`, `categories?`, `title?`, `anchor?`, `width?`, `height?` | Create a column, bar, line, area or pie chart on the target worksheet, with a data cache so it displays without recalculation. `series` is `[{name?, values, categories?}]`; values/categories are single-row or single-column ranges (sheet-qualified allowed). Existing drawings are reused and preserved; pie takes exactly one series. |
| `sparkline` | `sheet`, `cell`, `dataRange`, `type?`, flags and colors | Create a line/column/winLoss sparkline at one cell from a single-row/column range; supports markers, high/low/negative/first/last points, axis display, hidden data and color options. Existing `extLst` extensions are preserved; replacing a sparkline at the same cell removes the previous one. |
| `autoFitColumns` | `sheet`, `columns?`, `maxCells?` | Widens only columns with `hash` or `truncated` findings; `wrapClipped` and harmless `overflow` are excluded, and row heights are unchanged. |
| `autoFitRows` | `sheet`, `rows?`, `maxHeight?`, `maxCells?` | Gives wrapped text (`wrapClipped`) enough row height; `rows` can restrict the range and `maxHeight` defaults to 409. Column widths stay unchanged and vertical merge spans are accounted for. |

**Every worksheet-scoped write (all operations except `sheet` and `defineName`) must pass an explicit `sheet`; an omitted or empty value is rejected with `INVALID_OPERATION` rather than falling back to the first visible sheet.** A top-level `sheet` is also refused. Executed operations report the resolved sheet name. `rename`/`swap` return `referenceChanges` (sheet, cell/part, before/after) and `referenceChangeSummary`. A preflight rejection reports `committed:false`, `rolledBack:false`, `phase:"preflight"`; a failure after staging reports `rolledBack:true`, `phase:"staged"`, `executedOperations:[]` and `stagedOperations`; a successful commit returns `committed:true`, `phase:"committed"` and `committedOperations`.

Style fields (all optional): `bold`, `italic`, `underline`, `strike`, `size`, `font`, `color`, `bgColor`, `fill`, `border`, `borderColor`, `align`, `valign`, `wrap`, `indent`, `rotation`, `shrink`, `numFmt`, `locked`, `hidden`.

Writing a date string (`YYYY-MM-DD` or `YYYY-MM-DDTHH:mm:ss`) into a cell whose effective number format is a date/time format converts it to the correct Excel serial value.

### Wrapping and layout repair

`wrap:true` only sets the wrap attribute; **it does not change row height**. For long text:

1. Set the style to `{wrap:true, valign:"top"}`.
2. Use `autoFitRows` (or `row.heights`) to give those rows enough height.
3. Check the returned `layoutReview`, then verify with `xlsx_analyze` (`include:["layout"]`) or `xlsx_visual` when needed.

`autoFitColumns` only widens numeric `###` or genuinely truncated columns. It does not blindly widen text that can overflow across empty cells or text that is clipped vertically by wrapping; `overflow` is informational only. `xlsx_analyze` reports width and height advice separately in `widthSuggestions` and `rowHeightSuggestions`.

After a committed write, `xlsx_edit` and `xlsx_create` return a compact `layoutReview` by default (`issueCounts`, up to 20 issues per sheet, and `suggestedAction`: `wrapClipped` → `increaseRowHeight`, `hash`/`truncated` → `widenColumn`). Pass `layout:false` to skip it, or tune the per-sheet budget with `layoutMaxIssues` / `layoutMaxCells`. Automatic visual comparison results also keep `visual.layout`.

## Safety and fidelity

For every edit the plugin:

1. Reads the workbook and hashes it (the `version` token).
2. Checks `expectVersion` if supplied.
3. Applies all operations in memory; only dirty XML parts are re-serialized.
4. Saves to a buffer, reopens it, and checks relationships plus every edited cell.
5. Re-reads the file from disk to detect a concurrent external change.
6. Writes a backup (default: `<workspace>/.dsh-xlsx/backups`, keyed by workbook path hash).
7. Writes a temporary file in the same directory, fsyncs, and renames it over the original.
8. Reopens the committed file and verifies the cells again; on any failure it restores the original bytes.
9. Appends the change to `<workspace>/.dsh-xlsx/audit.jsonl` (actor, path, versions, changed cells, backup id and the exact restore call).

Untouched ZIP parts are compared byte-for-byte in the test suite. Charts, images, pivot caches, table definitions and `vbaProject.bin` are never rebuilt by unrelated edits; a `comment` edit rewrites only that sheet's comments part and its VML note shapes (other VML shapes survive), and a `chart` edit appends to the existing drawing rather than rebuilding it.

### Structured errors and sandbox

Expected failures are returned as data instead of a thrown string, so the model can branch on the code and retry a transient lock:

```json
{ "ok": false, "error": { "code": "FILE_BUSY", "message": "…", "hint": "…", "retryable": true } }
```

Every write is checked against the session's DSH sandbox policy first: `read-only` refuses the write, `workspace-write` allows the workspace and registered extra roots and routes anything else through the Host approval channel, and `danger-full-access` is unrestricted. A denied or unavailable approval returns `SANDBOX_DENIED` / `APPROVAL_REQUIRED` instead of touching the file.

### Visual verification

`xlsx_visual` renders a sheet (or an A1 range) through the Host `officeKit` service to PNG and compares pixels with a baseline stored under `.dsh-xlsx/visual/`:

- `capture` — save the current render as the baseline.
- `compare` — report `identical`, `changedPixels`, `changedRatio`, the changed bounding box and up to 20 merged regions, and write a red-overlay diff PNG. Pass `expected: "reference.png"` to compare with an author-supplied expected image instead of the stored baseline.
- `render` — image only, no baseline change.

Every visual result also carries `layout` diagnostics for the sheet (numeric `###` overflow, truncated/overflowing text, wrapped-text clipping, narrow columns and the print-pagination estimate); pass `layout: false` to skip. Pass `page` (1-based) or `pages: true` (with optional `maxPages`) to render printed pages separately as PNGs; this paginated preview mode does not read or write baselines.

`xlsx_edit` also does this automatically after a committed write (`visualMode: compare` by default): the first edit captures a baseline, later edits report whether the visual result changed. A missing Office engine or a failed render only adds a `visual: { skipped, reason }` note; it never fails the edit.

### Batch and audit

`xlsx_batch` edits up to 100 workbooks in one call. Each file is a full transaction (version guard, backup, atomic write, verification, audit); `continueOnError: false` stops at the first failure and marks the rest `skipped`. `xlsx_audit` reads the JSONL trail with filters for path, session, tool and time, and every entry carries the backup id to restore that version.

## Design, tables, quality gates and rule presets (v1.4)

- **Understand the data**: `xlsx_profile` finds likely headers and table regions (including declared Excel tables), classifies columns, and reports fill rates, distinct values, formula coverage, numeric/date ranges and quality signals (numbers or dates stored as text, duplicate/blank headers, mixed types, error values). `xlsx_inspect include:["theme"]` reads theme colours and fonts.
- **Produce polished sheets**: `style` accepts `preset` (`title/subtitle/header/subheader/body/input/formula/total/note/warning/success/error/kpi/zebra`); `styleFrom` copies an existing cell style; `formatTable` with `preset: business|finance|minimal` applies header/body/zebra/total styling, base widths, freeze, filter, auto-fit and optional print setup in one operation.
- **Native tables**: `table` supports `action: create|update|resize|rename|delete` with real headers, auto filter, table style, banded rows, totals metadata and `totalsFunctions`. Formula parsing/evaluation supports common structured references such as `Table[Column]`, `[#Headers]`, `[#Data]`, `[#Totals]`, `[#All]` and `[@Column]`.
- **Trustworthy formulas**: `xlsx_analyze mode:"delivery"` combines formula error values, parse/circular errors, formula-pattern outliers, stale caches, data-quality issues, layout risks and hard-coded values into `pass/warn/block/not-checked` findings; `visual:true` attaches a rendered check. `xlsx_calc` adds `assertions` and `cases` for repeatable expected-result what-if tests.
- **Safer edits**: `append` fills formulas down and expands adjacent validation/conditional-format ranges when safe; `sort`/`dedupe` auto-detect a high-confidence header when `hasHeader` is omitted and protect trailing Total/合计-style rows.
- **Charts and business rules**: `chart` updates/deletes existing charts and supports series colours, data labels, legends, axis titles/scales/number formats, gridlines, stacking, combo plots and secondary axes. `conditionalFormat` adds duplicate/unique/blanks/errors/top10/bottom10/aboveAverage/textContains/dateWithinDays presets, custom thresholds and `action: remove|replace`; `dataValidation` adds `dropdown/numberRange/dateRange/required` templates.

## Limits

- **Default routing is prompt guidance, not hard isolation.** The skill and system prompt strongly steer the model to the `xlsx_*` tools, but it can still choose another path in unusual cases; if Python must be impossible, use a dedicated preset that removes the shell tools and restricts `load_workspace_dependencies`.
- **Formula caches and the calculation engine.** A written formula starts without a cached value. Content changes invalidate affected downstream formula caches and set `fullCalcOnLoad="1"`, so Excel/WPS calculates on open. `calculate:true` or `calculateAll:true` evaluates the whole workbook and writes the built-in results back as cached values (`recalculateSheets` limits scope when requested); `calculation.sheets` reports per-sheet checked/cached/skipped/failed counts (cells it cannot evaluate are listed in `calculation.unsupported`). `xlsx_edit` results carry `applied`, `committed`, `committedOperations` and `stagedOperations`, and optional `formulaLint` / `sampleCheck` / `dependencyCheck` flags add compatibility, sampled recalculation and dependency reports. `xlsx_calc(persist:true)` writes caches back with backup/audit, supports `filter` / `maxEntries`, and runs as a job with `background`/`waitMs`. `xlsx_read` with `include: ["calculation"]` returns `formulaCache` with formulas whose cache is missing, stale or unsupported. The built-in `xlsx_calc` tool and the `calculation` block of `xlsx_edit` evaluate a common-function subset (including ROW/ROWS/COLUMN/COLUMNS, EDATE/EOMONTH/DATEDIF and SUMPRODUCT) for an immediate sanity check; that engine is not a full Excel implementation, so Excel/WPS remains authoritative. In the delivery gate, builtin formula errors are unconfirmed warnings and coverage gaps, not authoritative blocks; they still prevent `readyToDeliver:true` until Office or a human confirms them. Tool outputs normalize `-0` and non-finite numbers so results stay lossless JSON.
- **Charts and pivot tables are preserved, not refreshed.** Existing charts and drawings are preserved byte for byte (new charts are created as new parts and appended to the worksheet drawing); inserting/deleting rows translates chart series and pivot-cache sources, but newly created/edited data is not re-rendered by Excel until the workbook is opened.
- **Insert/delete rows and columns rewrite references.** Formulas, defined names, merges, filters, validations, hyperlinks, table ranges and chart series are translated or shrunk; what cannot be translated faithfully (an array formula that would be cut, pivot internals, image anchors) is reported or refused.
- **New charts and sparklines are additive; pivot tables, slicers, images and VBA are not editable.** Existing charts/drawings are never rebuilt when other operations run. Created chart families are column, bar, line, area and pie (no scatter, 3D, combo or secondary-axis charts). Sparklines are written into the worksheet `extLst` using the Excel 2009 extension namespace.
- **Comments are legacy notes.** `comment` writes classic `xl/commentsN.xml` comments with a VML note shape (what Excel/WPS shows as Notes). Modern threaded comments are preserved as package parts but not edited.
- **Layout diagnostics and print pagination are estimates.** `xlsx_visual` (with `hideFilterButtons`, `scale` and `fitToWidth` options for clean, readable renders) and `xlsx_analyze` estimate display widths (CJK/full-width characters count as two columns), `###` numeric overflow, truncation/overflow, wrapped-line clipping, narrow columns and page boundaries from column widths, row heights, paper size, margins, fit-to-page and manual page breaks. They are deterministic and dependency-free, not a font-metrics engine; use the Office-rendered PNG or PDF when exact layout matters.
- **PDF export and LibreOffice recalculation need the Host Office engine.** `xlsx_export` converts through `officeKit.convert` (or `convertTo` as a fallback) and validates the returned `%PDF-` header before writing; `xlsx_calc(engine:"office")` calls `officeKit.recalculate` and returns the engine's cached results from a temporary workbook; pass `persist:true` to write those results back. Without the engine both return the structured `OFFICE_UNAVAILABLE` error; nothing is written unless `persist:true` succeeds.
- **Renaming or swapping worksheets rewrites references and reports them.** Formulas (including 3-D spans such as `A:C!A1`), conditional-formatting and validation formulas, internal hyperlinks, defined names, chart series, pivot-cache sources and table formulas are repointed. The result returns exact `referenceChanges` plus a summary; `swap` maps both names in a single simultaneous pass. A case-only rename leaves the text alone because Excel references are case-insensitive.
- **Merged ranges only accept writes on their anchor (top-left) cell.** A write to any other member would be saved but never displayed, so it is refused with the anchor reference in the hint.
- **Shared formulas are handled.** Reading resolves dependent cells to their translated formula. Editing one member expands the whole shared group into ordinary formulas so the remaining cells keep working. Cells covered by an array or data-table formula are refused for single-cell edits.
- **Edits that change nothing are not written.** Re-applying the same freeze, filter, width, style or value returns `unchanged: true`, leaves the file bytes identical, and does not rotate the `version` token.
- **Legacy formats go through the Office engine.** `.xls` and `.ods` are converted to `.xlsx` by the Host `officeKit` service before the OOXML engine sees them; the conversion may normalize formulas, charts and formatting, and the plugin never writes BIFF — editing a `.xls` saves a sibling `.xlsx` (`saveAs` overrides the path) and leaves the source untouched. `.xlsb` is still unsupported, and encrypted or digitally signed workbooks need to be unlocked or copied first.
- **Visual baselines are per workbook/sheet/range/dpi.** Changing the DPI or range creates a separate baseline; deleting an entry in `.dsh-xlsx/visual` recaptures on the next compare. Rendering uses the Host Office engine's limits (at most 16 M pixels per image, 32 MiB PNG) and never blocks an edit.
- **Strict Open XML** files are read and use strict relationship types for newly added sheets, but structural edits may not be accepted by every editor; a warning is returned.
- Default size limits: 64 MiB per workbook, 96 MiB per sheet part, 200 000 cells per `set` block, 50 000 rows per row-layout operation. There is no 200-operation cap, and style/clear ranges and `cells` arrays are processed in full (no 20 000-cell cap); use `row.heights` / `column.widths` maps and `style.ranges` for compact multi-range batches, `autoFitColumns` for genuinely truncated columns, and `autoFitRows` for wrapped text that needs height.
- A workbook with a huge worksheet XML that exceeds the memory guard is refused rather than half-edited.

## How it works

```
index.js                 plugin entry: apply(ctx), volatile Config schema
client.js                Client tool cards: preview, diff highlight, backup timeline, restore
src/tools.js             fourteen tool definitions, sandbox checks, audit, legacy bridge
src/guidance.js          office-xlsx skill shadow and Excel default-routing prompt
src/excel/zip.js         zero-dependency ZIP read/write (zlib + CRC32)
src/excel/xml.js         small XML DOM that preserves unknown elements
src/excel/workbook.js    package model: parts, rels, content types, sheets, styles
src/excel/styles.js      style descriptors and deduplicated style creation
src/excel/sheet.js       streaming reader + targeted sheet XML writer
src/excel/refs.js        A1 references and ranges
src/excel/shift.js       reference translation for insert/delete
src/excel/structure.js   row/column structure edits and part-level patching
src/excel/tables.js      ListObject read/write helpers
src/excel/create.js      new-workbook builder / template copy
src/excel/evaluate.js    formula engine (60+ functions)
src/excel/read.js        xlsx_inspect / xlsx_read output shapes
src/excel/edit.js        operations, transaction, validation, append/sort/dedupe/replace
src/excel/page.js        page setup, print area/titles, print pagination estimate
src/excel/comments.js    legacy comments + VML note shapes
src/excel/charts.js      chart parts and sparkline extension writer
src/excel/layout.js      native layout diagnostics
src/excel/analyze.js     static dependency / hard-coded audit
src/excel/backup.js      backup list/create/restore
src/excel/fsutil.js      atomic write, version hash, per-file lock
src/excel/office.js      Host officeKit bridge for .xls/.ods and rendering
src/excel/visual.js      baseline capture and PNG comparison
src/excel/png.js         PNG decode/encode, pixel diff and overlay (zlib only)
src/excel/audit.js       JSONL audit trail and recovery entries
src/excel/sandbox.js     DSH sandbox policy and approval alignment
src/excel/workspace.js   workspace-visible state paths (.dsh-xlsx)
src/excel/errors.js      codes, retryable classification, structured tool errors
src/excel/locale.js      English/Chinese tool text and hints
```

The XML layer keeps unknown elements, attributes and namespace prefixes, which is why a worksheet with drawings, tables, conditional formatting and extensions survives a targeted cell edit.

## Development

```powershell
# generate rich fixtures with the bundled Python + openpyxl
& "$PYTHON" test/make_fixtures.py

# kernel, reader, writer and transaction tests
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
node test/fixes.test.mjs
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

# independent openpyxl checks of edited / restructured / created workbooks
& "$PYTHON" test/validate_edited.py
& "$PYTHON" test/validate_structural.py
& "$PYTHON" test/validate_created.py
```

`test/fixtures/rich.xlsx` contains charts, an image, a table, comments, hyperlinks, conditional formatting, data validation, defined names, a hidden sheet, a chart sheet and a wide style matrix. `test/fixtures/macro.xlsm` is a byte-preservation fixture for VBA parts.

## License

MIT. See [LICENSE](LICENSE).
