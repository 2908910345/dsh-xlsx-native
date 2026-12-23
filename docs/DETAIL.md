![A workbook being inspected and edited in place while its chart, styles and comments stay intact](preview.svg)

## What it does

- **Thirteen tools**: inspect, read, create, edit, job, calculate, backup, batch, visual check, audit, export, analyze and convert.
- **Native OOXML editing**: only the touched parts are re-serialized; charts, pivots, comments, tables and VBA stay byte-identical.
- **New native content**: legacy comments with VML, page setup/print areas/titles/headers/footers, column/bar/line/area/pie charts, sparklines, PDF export and LibreOffice recalculation when the Host Office engine is present.
- **Static review and layout repair**: `xlsx_analyze` reports formula dependencies, hard-coded constants/overrides, layout risks (`###`, truncation, overflow, wrap clipping, narrow columns) and an estimated print-pagination plan without Excel. Writes return a compact `layoutReview`; `autoFitRows` gives wrapped text enough height, while `autoFitColumns` widens only clipped/hash columns (`overflow` stays informational).
- **Safe writes**: backup, atomic replace, reopen and verify, `expectVersion` guards, and a rollback command.
- **Workspace-visible state**: backups, `audit.jsonl`, visual baselines and conversion scratch live in `<workspace>/.dsh-xlsx/`.
- **Legacy formats**: `.xls` and `.ods` are read, calculated and converted through the Host Office engine; edits are saved as `.xlsx`.
- **Structured errors** (`{code, message, hint, retryable}`), DSH sandbox/approval alignment, and English/Chinese tool text.
- **Client cards** render the sheet preview, the change diff, the backup timeline and a one-click restore.
