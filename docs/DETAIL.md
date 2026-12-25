![A workbook being inspected and edited in place while its chart, styles and comments stay intact](preview.svg)

## What it does

- **Fourteen tools**: inspect, read, profile, create, edit, job, calculate, backup, batch, visual check, audit, export, analyze and convert.
- **Native OOXML editing**: only the touched parts are re-serialized; charts, pivots, comments, tables and VBA stay byte-identical.
- **New native content**: legacy comments with VML, page setup/print areas/titles/headers/footers, column/bar/line/area/pie charts, sparklines, PDF export and LibreOffice recalculation when the Host Office engine is present.
- **Static review and layout repair**: `xlsx_analyze` reports formula dependencies, hard-coded constants/overrides, layout risks (`###`, truncation, overflow, wrap clipping, narrow columns) and an estimated print-pagination plan without Excel. Writes return a compact `layoutReview`; `autoFitRows` gives wrapped text enough height, while `autoFitColumns` widens only clipped/hash columns (`overflow` stays informational).
- **Safe writes**: backup, atomic replace, reopen and verify, `expectVersion` guards, and a rollback command.
- **Workspace-visible state**: backups, `audit.jsonl`, visual baselines and conversion scratch live in `<workspace>/.dsh-xlsx/`.
- **Legacy formats**: `.xls` and `.ods` are read, calculated and converted through the Host Office engine; edits are saved as `.xlsx`.
- **Structured errors** (`{code, message, hint, retryable}`), DSH sandbox/approval alignment, and English/Chinese tool text.
- **Client cards** render the sheet preview, the change diff, the backup timeline and a one-click restore.

## Version history

### v1.4.1 (2026-12-25)

- **Targeted writes**: every worksheet-scoped `xlsx_edit` operation now requires an explicit `sheet`; omissions and top-level defaults are rejected instead of silently using the first visible sheet. Rename/swap results include exact `referenceChanges`, including 3-D references, and failed transactions report rolled-back `stagedOperations` separately from `committedOperations`.
- **Calculation reliability**: content changes invalidate affected downstream formula caches across sheets; `calculate:true` covers the whole workbook. The built-in evaluator supports range comparisons/array arithmetic inside `SUMPRODUCT`, and deep dependency chains no longer fabricate `#VALUE!` results when the call-stack guard fires.
- **Delivery gate**: Host Office recalculation is authoritative in `engine:"auto"` delivery checks, advisory findings no longer veto readiness, and explicit `visualViews` plus print-pagination advisories improve coverage.

### v1.3.1 (2026-12-23)

- **Wrapping and row heights**: added the `autoFitRows` operation to give wrapped, clipped text the row height it needs (optionally limited by `rows`; `maxHeight` defaults to 409 pt; merged ranges are sized across the whole span) without changing column widths. `autoFitColumns` now widens only numeric `###` or truly truncated columns and no longer widens for wrap clipping or harmless overflow; `overflow` stays informational.
- **Layout feedback after writes**: successful `xlsx_edit` and `xlsx_create` calls return a compact `layoutReview` by default, with `issueCounts`, the first 20 issues per sheet, and `suggestedAction` (wrap clipping → increase row height; `###`/truncation → widen column). Pass `layout: false` to skip it; tune budgets with `layoutMaxIssues`/`layoutMaxCells`. Automatic visual comparisons keep `visual.layout`.
- **Styles and validation**: corrected merge semantics for row/column default styles and added `mode` (`merge`/`replace`): column styles build on the column's existing default style and do not override explicit cell styles. `row.height` and `row.heights` accept `"auto"` to clear a custom height. Expanded style validation for alignment, borders, booleans, `numFmt` and more, and recognized OOXML boolean spellings such as `wrapText="true"`.
- **Layout diagnostics**: refined wrapped-text and row-height checks for merged ranges, width/height suggestions and diagnostic output, with added regression tests and documentation.

### v1.3.0 (2026-12-17)

- **Native tools by default**: registers a runtime `office-xlsx` skill that shadows the bundled skill, plus default routing guidance whenever `xlsx_*` tools are visible, so the model uses this plugin by default for `.xlsx`/`.xlsm`/`.xltx`/`.xltm`/`.xls`/`.ods` without repeated reminders. Explicit user requests for Python workflows are still honored.
- **Three new tools (13 total)**: `xlsx_job` polls or waits for background edit/batch jobs; `xlsx_export` exports PDF through the Host Office engine; `xlsx_analyze` runs static audits without Office (formula dependencies, unsupported functions, external references, hard-coded constants/overrides, layout risks and estimated print pagination).
- **Calculation and caching**: `xlsx_calc`'s built-in engine grew to 60+ functions (adding `ROW`/`ROWS`/`COLUMN`/`COLUMNS`, `EDATE`/`EOMONTH`/`DATEDIF`, `SUMPRODUCT` and more), plus `engine: "office"` LibreOffice recalculation, `persist: true` cache write-back, `filter`/`maxEntries` and background calculation. `xlsx_edit` accepts `calculate: true`/`calculateAll`/`recalculateSheets` to store formula results as cached values and adds `formulaLint`/`sampleCheck`/`dependencyCheck`; `xlsx_read` with `include: ["calculation"]` returns `formulaCache`; edit results gain `applied`/`executedOperations`, and numeric output normalizes `-0` and non-finite values.
- **More editing operations**: `xlsx_edit` adds `fillDown`/`fillRight`, `dataValidation`, `conditionalFormat`, `protect`, `hyperlink`, `comment` (legacy notes + VML), `pageSetup` (page/print options, print areas/titles, headers/footers), `chart` (column/bar/line/area/pie) and `sparkline`; `xlsx_read` can return page setup. Adds compact `row.heights`/`column.widths`, `style.ranges` and `autoFitColumns`, and removes old limits on operations per call and on style/clear regions and `cells` arrays.
- **Visual and diagnostic upgrades**: `xlsx_visual` results include sheet layout diagnostics (`###`, truncation/overflow, wrap clipping, narrow columns, estimated print pagination), support `page`/`pages` to render printed pages separately as PNG, and add `hideFilterButtons`, `scale` and `fitToWidth` options; render failures still never block edits.

### v1.2.0 (2026-12-11)

- **From 4 to 10 tools**: added `xlsx_create` (new workbook, multiple sheets or byte-for-byte template copy), `xlsx_calc` (built-in evaluation of 56 common functions compared with cached values), `xlsx_batch` (multi-workbook transactions with `dryRun`/`continueOnError`), `xlsx_visual` (Host Office engine PNG rendering with pixel comparison against a baseline), `xlsx_audit` (query the JSONL audit trail) and `xlsx_convert` (convert `.xls`/`.ods` to `.xlsx` through the Host Office engine).
- **Structural and data operations**: `xlsx_edit` adds `insertRows`/`deleteRows`/`insertColumns`/`deleteColumns` (translating or shrinking formulas, defined names, tables, filters, validations, hyperlinks, chart series and pivot-cache sources; rejecting splits of array formulas), plus `append`, `sort`, `dedupe` and `replace`, with `dryRun` preview. `xlsx_create` can write headers, values, formulas, styles, column widths, freeze panes, filters, tables and defined names in the same call.
- **Client cards and rollback**: added the `/xlsx-rollback` command and a Client card for every tool, showing sheet previews, diff highlighting, a backup timeline and one-click rollback.
- **Settings and workspace-visible state**: backup, audit, visual mode, locale and other settings became volatile Config and take effect immediately from the plugin settings page; backups, `audit.jsonl`, visual baselines and conversion scratch now live under `<workspace>/.dsh-xlsx/`.
- **Errors and compatibility**: structured errors (`{code, message, hint, retryable}`) aligned with DSH sandbox/approval policy, plus English/Chinese tool text. `.xls`/`.ods` are read, calculated and converted through the Host Office engine; edits are saved as `.xlsx` and never modify the source.
- **Automatic visual verification**: after writing, `xlsx_edit` compares against or captures the baseline according to `visualMode`; an unavailable Office engine or failed render never fails the edit.

### v1.0.0 (2026-12-10)

- Initial release: native OOXML reading and in-place editing of Excel workbooks without rebuilding the file; charts, images, pivot caches, comments, tables, defined names and VBA are preserved byte-for-byte, with zero third-party runtime dependencies.
- Four core tools: `xlsx_inspect` (workbook structure, features and styles overview), `xlsx_read` (values, formulas, styles, merges and layout for a range), `xlsx_edit` (batched edits in one transaction) and `xlsx_backup` (list and restore automatic backups).
- `xlsx_edit` supports `set`, `style`, `clear`, `merge`/`unmerge`, `column`, `row`, `freeze`, `autofilter`, `layout`, `sheet` (add/rename/delete/move/duplicate) and `defineName`.
- Every write is guarded by `expectVersion`, backed up before writing, atomically replaced, reopened and verified, and recoverable on failure. Supports `.xlsx`, `.xlsm`, `.xltx` and `.xltm`.
