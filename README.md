# dsh-xlsx-native

Native Excel read/edit tools for **DeepSeek Harness**. Stop writing a Python script every time the model needs to look at a spreadsheet: inspect, read and edit `.xlsx` / `.xlsm` workbooks with four tools, without rebuilding the file.

[中文说明](README.zh.md)

## Why

Generic spreadsheet libraries load a workbook into their own model and save everything back. That is convenient, but it is also how charts, pivot tables, slicers, themes, comments and VBA disappear, and how a "small edit" turns into a broken report.

`dsh-xlsx-native` treats the workbook as what it is: a ZIP package of OOXML parts. It edits only the parts an operation actually touches, passes every other part through byte for byte, backs up the original, writes atomically, reopens the result and verifies the edited cells before reporting success.

- **No runtime dependencies** — only Node built-ins (`zlib`, `crypto`, `fs`, `path`, `os`). Nothing to build, no registry downloads beyond the package itself.
- **No Python** — no interpreter discovery, no environment drift, no startup cost.
- **No silent rebuild** — charts, images, pivot caches, comments, tables, defined names and `vbaProject.bin` stay untouched.
- **No blind edits** — styles, dates, merges, freeze panes, filters and widths are readable before writing.
- **No unrecoverable mistakes** — automatic backups, `expectVersion` guards, atomic rename and a restore tool.

## Tools

| Tool | Purpose |
|---|---|
| `xlsx_inspect` | Workbook overview: sheets and visibility, used ranges, tables, charts, images, comments, validations, conditional formats, defined names, style palette, warnings, version token. Read-only. |
| `xlsx_read` | Read one range: 2D values, sparse formulas, deduplicated styles, date typing, merges, layout (freeze/filter/row heights/column widths), optionally validation, comments, hyperlinks, tables and conditional formats. Read-only. |
| `xlsx_edit` | Apply a batch of operations in one transaction: values, formulas, styles, clears, merges, columns, rows, freeze, auto filter, layout, worksheet add/rename/delete/move/duplicate, defined names. |
| `xlsx_backup` | List automatic backups for a workbook or restore one (the current file is backed up again before restoring). |

Supported formats: `.xlsx`, `.xlsm`, `.xltx`, `.xltm`. `.xls`, `.xlsb`, `.ods`, encrypted workbooks and digitally signed workbooks are refused with a concrete next step.

## Install

### From a local directory

1. Open **Plugins** in the DSH sidebar.
2. Choose **Add plugin** and point it at this directory (the one containing `package.json`).
3. Or ask the agent to install it:

```text
plugin_manager install_bundle target: "D:\\代码\\dsh插件大全\\dsh-excel"
```

No build step is needed. The bundle inserts one Host plugin row (`xlsx-native`) and registers the four tools.

### From GitHub

```text
plugin_manager install_bundle target: "github:https://github.com/2908910345/dsh-xlsx-native"
```

or add the repository URL in **Plugins > Add plugin**. The package has no dependencies, so installation only fetches the repository.

If DSH cannot reach `github.com` directly (typical when GitHub needs a proxy), clone the repository with Git configured for that network, then install the cloned directory with the local-directory steps above.

### Configuration (optional)

Edit the row config in your profile patch, or pass config when installing:

```yaml
- id: xlsx-native
  name: dsh-xlsx-native
  config:
    maxFileBytes: 67108864   # refuse larger workbooks
    backup: true             # backup before each successful write
    backupDir: null          # default: <temp>/dsh-xlsx/backups/<file-hash>/
    keepBackups: 20
    backupMaxAgeDays: 14
```

All keys have safe defaults.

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

`dryRun: true` computes and validates the entire edit without touching the file.

## Operations

| `op` | Fields | Notes |
|---|---|---|
| `set` | `sheet?`, `range?`, `values?`, `formulas?`, `styles?`, `cells?`, `style?` | Block write or sparse write. `null`/missing matrix cells are skipped. `cells[].clear` clears content/style/all before writing. |
| `style` | `sheet?`, `range`, `style`, `mode?` | `merge` (default) keeps existing properties; `replace` starts from the default format. |
| `clear` | `sheet?`, `range`, `what?` | `content`, `style` or `all`. |
| `merge` / `unmerge` | `sheet?`, `range` | Overlapping merges are rejected; unmerging a missing range is an error. |
| `column` | `sheet?`, `columns`, `width?`, `hidden?`, `style?` | Columns accept `"A:C"`, `"A"`, or an array. |
| `row` | `sheet?`, `rows`, `height?`, `hidden?`, `style?` | Rows accept `"2:5"`, `"7"`, or an array. |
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
6. Writes a backup (default: system temp, keyed by workbook path hash).
7. Writes a temporary file in the same directory, fsyncs, and renames it over the original.
8. Reopens the committed file and verifies the cells again; on any failure it restores the original bytes.

Untouched ZIP parts are compared byte-for-byte in the test suite. Charts, images, pivot caches, table definitions, comments, VML drawings and `vbaProject.bin` are never rebuilt.

## Limits

- **Formulas are not calculated.** A written formula has no cached value; the workbook gets `fullCalcOnLoad="1"`, so Excel/WPS calculates on open. To refresh values without opening Excel, use DSH's built-in `office_recalculate` tool (load the `office` skill).
- **Charts and pivot tables are preserved, not refreshed.** If they depend on edited cells, refresh them in Excel/WPS.
- **No insert/delete rows or columns.** Writing a shifted block is safer than silently rewriting formulas and merged ranges. Use a `set` block, or duplicate/move a worksheet.
- **No chart/pivot/slicer/VBA editing.** Those parts are passthrough-only.
- **Shared formulas are handled.** Reading resolves dependent cells to their translated formula. Editing one member expands the whole shared group into ordinary formulas so the remaining cells keep working. Cells covered by an array or data-table formula are refused for single-cell edits.
- **Legacy and binary formats are refused**: `.xls`, `.xlsb`, `.ods`; encrypted and signed workbooks need to be unlocked or copied first.
- **Strict Open XML** files are read and use strict relationship types for newly added sheets, but structural edits may not be accepted by every editor; a warning is returned.
- Default size limits: 64 MiB per workbook, 96 MiB per sheet part, 20 000 cells per read/edit style block, 50 000 rows per row-layout operation.
- A workbook with a huge worksheet XML that exceeds the memory guard is refused rather than half-edited.

## How it works

```
index.js                 plugin entry: apply(ctx)
src/tools.js             four tool definitions and request plumbing
src/excel/zip.js         zero-dependency ZIP read/write (zlib + CRC32)
src/excel/xml.js         small XML DOM that preserves unknown elements
src/excel/workbook.js    package model: parts, rels, content types, sheets, styles
src/excel/styles.js      style descriptors and deduplicated style creation
src/excel/sheet.js       streaming reader + targeted sheet XML writer
src/excel/read.js        xlsx_inspect / xlsx_read output shapes
src/excel/edit.js        operations, transaction, validation
src/excel/backup.js      backup list/create/restore
src/excel/fsutil.js      atomic write, version hash, per-file lock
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

# independent openpyxl check of the edited workbook
& "$PYTHON" test/validate_edited.py
```

`test/fixtures/rich.xlsx` contains charts, an image, a table, comments, hyperlinks, conditional formatting, data validation, defined names, a hidden sheet, a chart sheet and a wide style matrix. `test/fixtures/macro.xlsm` is a byte-preservation fixture for VBA parts.

## License

MIT. See [LICENSE](LICENSE).
