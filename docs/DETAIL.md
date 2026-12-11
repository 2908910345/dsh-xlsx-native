![A workbook being inspected and edited in place while its chart, styles and comments stay intact](preview.svg)

## What it does

- **Ten tools**: inspect, read, create, edit, calculate, backup, batch, visual check, audit and convert.
- **Native OOXML editing**: only the touched parts are re-serialized; charts, pivots, comments, tables and VBA stay byte-identical.
- **Safe writes**: backup, atomic replace, reopen and verify, `expectVersion` guards, and a rollback command.
- **Workspace-visible state**: backups, `audit.jsonl`, visual baselines and conversion scratch live in `<workspace>/.dsh-xlsx/`.
- **Legacy formats**: `.xls` and `.ods` are read, calculated and converted through the Host Office engine; edits are saved as `.xlsx`.
- **Structured errors** (`{code, message, hint, retryable}`), DSH sandbox/approval alignment, and English/Chinese tool text.
- **Client cards** render the sheet preview, the change diff, the backup timeline and a one-click restore.
