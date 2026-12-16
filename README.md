# dsh-xlsx-native

Native Excel read/edit tools for **DeepSeek Harness**. Stop writing a Python script every time the model needs to look at a spreadsheet: inspect, read and edit `.xlsx` / `.xlsm` workbooks with ten tools, without rebuilding the file.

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
| `xlsx_inspect` | Workbook overview: sheets and visibility, used ranges, tables, charts, images, comments, validations, conditional formats, defined names, style palette, warnings, version token. Read-only. |
| `xlsx_read` | Read one range: 2D values, sparse formulas, deduplicated styles, date typing, merges, layout (freeze/filter/row heights/column widths), optionally validation, comments, hyperlinks, tables and conditional formats. Read-only. |
| `xlsx_create` | Create a new `.xlsx`: blank workbook, multiple sheets, or a byte-identical template copy; optionally populate headers, formulas, styles, widths, freeze, filter, tables and defined names in the same call. |
| `xlsx_edit` | Apply a batch of operations in one transaction: values, formulas, styles, clears, merges, columns, rows, insert/delete rows and columns, append, sort, dedupe, find/replace, freeze, auto filter, layout, worksheet add/rename/delete/move/duplicate, defined names. |
| `xlsx_calc` | Evaluate the workbook's formulas with the built-in engine (SUM/AVERAGE/IF/VLOOKUP/COUNTIF and 52 more) and compare them with the cached values: `calculated`, `mismatch`, `unsupported`. Read-only. |
| `xlsx_backup` | List automatic backups for a workbook or restore one (the current file is backed up again before restoring). The Client card offers a one-click restore through the `/xlsx-rollback` command. |
| `xlsx_batch` | Apply one operation list to many workbooks, or per-file lists, each in its own atomic transaction; per-file results, `continueOnError`, `dryRun`. |
| `xlsx_visual` | Render a sheet/range to PNG through the Host Office engine and compare it with a stored baseline: `render`, `capture`, `compare` with changed-pixel ratio and diff regions. |
| `xlsx_audit` | Read `.dsh-xlsx/audit.jsonl`: who changed which file, when, which cells, and which backup restores that version. |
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

No build step is needed. The bundle inserts one Host plugin row (`xlsx-native`), registers ten tools, shadows the bundled `office-xlsx` skill and contributes an Excel default-routing prompt section when those Host services are available, and adds the `/xlsx-rollback` command plus a Client tool-card view for every workbook tool.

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
| `set` | `sheet?`, `range?`, `values?`, `formulas?`, `styles?`, `cells?`, `style?` | Block write or sparse write. `null`/missing matrix cells are skipped. `cells[].clear` clears content/style/all before writing. |
| `style` | `sheet?`, `range`, `style`, `mode?` | `merge` (default) keeps existing properties; `replace` starts from the default format. |
| `clear` | `sheet?`, `range`, `what?` | `content`, `style` or `all`. |
| `merge` / `unmerge` | `sheet?`, `range` | Overlapping merges are rejected; unmerging a missing range is an error. |
| `column` | `sheet?`, `columns`, `width?`, `hidden?`, `style?` | Columns accept `"A:C"`, `"A"`, or an array. |
| `row` | `sheet?`, `rows`, `height?`, `hidden?`, `style?` | Rows accept `"2:5"`, `"7"`, or an array. |
| `insertRows` / `deleteRows` | `sheet?`, `rows` | Insert or delete rows, e.g. `"3"` or `"5:7"`. Formulas, merges, filters, validations, hyperlinks, defined names, tables and chart series are translated; cutting an array formula is refused. |
| `insertColumns` / `deleteColumns` | `sheet?`, `columns` | Insert or delete columns, e.g. `"B"` or `"C:D"`. Column widths, table columns and defined names follow. |
| `append` | `sheet?`, `values`, `formulas?`, `styles?`, `style?`, `table?` | Append after the real last row; `table` (name or `true`) extends the table range; styles are inherited from the row above and the auto filter grows. |
| `sort` | `sheet?`, `range`, `keys`, `hasHeader?` | Multi-key sort; `keys` is `[{column: "B", order: "desc"}]`, column as a letter or 1-based offset in range; formulas move with translated references. |
| `dedupe` | `sheet?`, `range`, `keys?`, `hasHeader?`, `keep?` | Remove duplicate rows by key columns (`keep` defaults to `first`); rows below shift up. |
| `replace` | `sheet?`, `range?`, `find`, `replace`, `target?`, `matchCase?`, `regex?`, `wholeCell?` | Find/replace in values and formulas across the sheet by default; `target` narrows to `values`/`formulas`. |
| `freeze` | `sheet?`, `cell` | `B2` freezes one row and one column; omit `cell` to unfreeze. |
| `autofilter` | `sheet?`, `range` | Omit `range` to clear. |
| `layout` | `sheet?`, `defaultRowHeight?`, `defaultColWidth?`, `showGridLines?`, `tabColor?` | `tabColor: "none"` clears. |
| `sheet` | `action`, `name?`, `newName?`, `index?` | `add`, `rename`, `delete`, `move`, `duplicate`. `name` is the existing sheet for all but `add`, where it is the new name. |
| `defineName` | `name`, `refersTo`, `localSheet?` | Creates or updates a defined name. |

Style fields (all optional): `bold`, `italic`, `underline`, `strike`, `size`, `font`, `color`, `bgColor`, `fill`, `border`, `borderColor`, `align`, `valign`, `wrap`, `indent`, `rotation`, `shrink`, `numFmt`, `locked`, `hidden`.

Writing a date string (`YYYY-MM-DD` or `YYYY-MM-DDTHH:mm:ss`) into a cell whose effective number format is a date/time format converts it to the correct Excel serial value.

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

Untouched ZIP parts are compared byte-for-byte in the test suite. Charts, images, pivot caches, table definitions, comments, VML drawings and `vbaProject.bin` are never rebuilt.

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

`xlsx_edit` also does this automatically after a committed write (`visualMode: compare` by default): the first edit captures a baseline, later edits report whether the visual result changed. A missing Office engine or a failed render only adds a `visual: { skipped, reason }` note; it never fails the edit.

### Batch and audit

`xlsx_batch` edits up to 100 workbooks in one call. Each file is a full transaction (version guard, backup, atomic write, verification, audit); `continueOnError: false` stops at the first failure and marks the rest `skipped`. `xlsx_audit` reads the JSONL trail with filters for path, session, tool and time, and every entry carries the backup id to restore that version.

## Limits

- **Default routing is prompt guidance, not hard isolation.** The skill and system prompt strongly steer the model to the `xlsx_*` tools, but it can still choose another path in unusual cases; if Python must be impossible, use a dedicated preset that removes the shell tools and restricts `load_workspace_dependencies`.
- **Formulas do not carry cached values.** A written formula has no cached value; the workbook gets `fullCalcOnLoad="1"`, so Excel/WPS calculates on open. The built-in `xlsx_calc` tool and the `calculation` block of `xlsx_edit` evaluate a 56-function subset for an immediate sanity check; that engine is not a full Excel implementation, so Excel/WPS remains authoritative.
- **Charts and pivot tables are preserved, not refreshed.** Inserting/deleting rows translates chart series and pivot-cache sources, but the pivot itself must be refreshed in Excel/WPS.
- **Insert/delete rows and columns rewrite references.** Formulas, defined names, merges, filters, validations, hyperlinks, table ranges and chart series are translated or shrunk; what cannot be translated faithfully (an array formula that would be cut, pivot internals, image anchors) is reported or refused.
- **No chart/pivot/slicer/VBA editing.** Those parts are passthrough-only.
- **Renaming a worksheet rewrites its references.** Formulas, conditional-formatting and validation formulas, internal hyperlinks, defined names, chart series, pivot-cache sources and table formulas are repointed; a warning reports how many references changed. A case-only rename leaves the text alone because Excel references are case-insensitive.
- **Merged ranges only accept writes on their anchor (top-left) cell.** A write to any other member would be saved but never displayed, so it is refused with the anchor reference in the hint.
- **Shared formulas are handled.** Reading resolves dependent cells to their translated formula. Editing one member expands the whole shared group into ordinary formulas so the remaining cells keep working. Cells covered by an array or data-table formula are refused for single-cell edits.
- **Edits that change nothing are not written.** Re-applying the same freeze, filter, width, style or value returns `unchanged: true`, leaves the file bytes identical, and does not rotate the `version` token.
- **Legacy formats go through the Office engine.** `.xls` and `.ods` are converted to `.xlsx` by the Host `officeKit` service before the OOXML engine sees them; the conversion may normalize formulas, charts and formatting, and the plugin never writes BIFF — editing a `.xls` saves a sibling `.xlsx` (`saveAs` overrides the path) and leaves the source untouched. `.xlsb` is still unsupported, and encrypted or digitally signed workbooks need to be unlocked or copied first.
- **Visual baselines are per workbook/sheet/range/dpi.** Changing the DPI or range creates a separate baseline; deleting an entry in `.dsh-xlsx/visual` recaptures on the next compare. Rendering uses the Host Office engine's limits (24 M pixels, 32 MiB PNG) and never blocks an edit.
- **Strict Open XML** files are read and use strict relationship types for newly added sheets, but structural edits may not be accepted by every editor; a warning is returned.
- Default size limits: 64 MiB per workbook, 96 MiB per sheet part, 200 000 cells per `set` block, 20 000 cells per style/clear block, 50 000 rows per row-layout operation.
- A workbook with a huge worksheet XML that exceeds the memory guard is refused rather than half-edited.

## How it works

```
index.js                 plugin entry: apply(ctx), volatile Config schema
client.js                Client tool cards: preview, diff highlight, backup timeline, restore
src/tools.js             ten tool definitions, sandbox checks, audit, legacy bridge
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
src/excel/evaluate.js    formula engine (56 functions)
src/excel/read.js        xlsx_inspect / xlsx_read output shapes
src/excel/edit.js        operations, transaction, validation, append/sort/dedupe/replace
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
node test/png.test.mjs
node test/tools.test.mjs
node test/guidance.test.mjs
node test/p2.test.mjs
node test/client.test.mjs

# independent openpyxl checks of edited / restructured / created workbooks
& "$PYTHON" test/validate_edited.py
& "$PYTHON" test/validate_structural.py
& "$PYTHON" test/validate_created.py
```

`test/fixtures/rich.xlsx` contains charts, an image, a table, comments, hyperlinks, conditional formatting, data validation, defined names, a hidden sheet, a chart sheet and a wide style matrix. `test/fixtures/macro.xlsm` is a byte-preservation fixture for VBA parts.

## License

MIT. See [LICENSE](LICENSE).
