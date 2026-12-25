/**
 * Model-facing Excel routing.
 *
 * DSH ships an `office-xlsx` skill whose body defaults to openpyxl/pandas and
 * tells the model to use Python unless the user or AGENTS.md names another
 * library. That default is why users had to say "only use this plugin" on every
 * request. Registering a runtime skill with the same name shadows the bundled
 * skill for the current profile (runtime rank 250 beats bundled rank 600), so
 * the existing `office` -> `office-xlsx` route now lands on the native tools.
 *
 * A system-prompt section backs the skill up: it is present whenever the
 * xlsx_* tools are visible in the step's tool set, so the model sees the
 * preference even when it does not load the skill. Both registrations are
 * optional so the plugin still loads on a Host without the skill or system
 * prompt services.
 */

export const EXCEL_SKILL_NAME = 'office-xlsx'
export const EXCEL_SKILL_DESCRIPTION = 'Read, create, edit, and validate Excel workbooks with the native xlsx_* tools.'
export const EXCEL_SKILL_WHEN_TO_USE = 'Use before any Python or shell workflow for .xlsx/.xlsm/.xltx/.xltm/.xls/.ods workbooks.'
export const EXCEL_GUIDANCE_SECTION = 'tool:xlsx-native'
export const EXCEL_GUIDANCE_ORDER = 3050

export const EXCEL_SKILL = `# Excel workbooks

Use the xlsx_* tools for every Excel workbook operation. Do not write Python (openpyxl, pandas, XlsxWriter), run shell scripts, or use the generic office_render/office_convert/office_recalculate tools to read, create, modify, convert, or validate workbooks. If the user explicitly asks for a Python workflow, follow that request instead.

## Read

Call xlsx_inspect first to see sheet names, visibility, used ranges, features and the version token; add include:["theme"] to read the workbook palette/fonts. Before choosing ranges, formulas or charts, call xlsx_profile to get likely headers, table regions, column types, fill rates and data-quality signals. Then call xlsx_read for the exact cells you need (add include:["pageSetup"] for print settings). Read-only calls are xlsx_inspect, xlsx_read, xlsx_profile, xlsx_calc, xlsx_analyze and xlsx_audit.

## Create and edit

Use xlsx_create for a new workbook or a template copy. Use xlsx_edit for in-place changes: values, formulas, styles, layout, rows and columns, sheets, defined names, sorting, deduplication, find/replace, fillDown/fillRight, dataValidation (including dropdown/numberRange/dateRange/required templates), conditionalFormat (presets such as duplicates, top10, aboveAverage, textContains plus custom thresholds and remove/replace), hyperlink navigation, sheet protection, comment (legacy cell notes), pageSetup, table (native Excel ListObject create/update/resize/rename/delete), chart (column, bar, line, area, pie; update/delete existing charts; series colors, data labels, axes, legend, stacking, combo plots and secondary axis), sparkline, autoFitColumns and autoFitRows. For visual polish, prefer style presets (title, header, input, formula, total, note, warning, success, error, kpi, zebra), styleFrom to reuse a real cell style, and formatTable for a consistent one-call makeover. Prefer one xlsx_edit call with several operations over many calls. Use xlsx_batch when the same operations apply to several workbooks. Append automatically fills formulas down and extends validation/conditional-format ranges when safe; sort/dedupe auto-detect a high-confidence header and preserve trailing total rows. calculate:true evaluates the whole workbook with the built-in engine and stores cached values, so cross-sheet dependants cannot stay stale; a slow edit returns a job_id that you poll with xlsx_job instead of repeating the edit.

## Operation cheat sheet

Every worksheet-scoped write (set, style, clear, merge, row/column, insert/delete, fillDown/fillRight, sort, dedupe, replace, freeze, autofilter, layout, validation, conditionalFormat, protect, hyperlink, comment, pageSetup, table, chart, sparkline, autoFitColumns/Rows, formatTable) requires an explicit sheet. Writes never fall back to the first visible sheet. The sheet operation is workbook-level and uses name/newName/sheets instead. Common shapes:
- {op:"set", sheet:"Input", range:"B2:C3", values:[[1,2],[3,4]]}
- {op:"set", sheet:"Input", cells:[{ref:"D2",formula:"=B2+C2"},{ref:"D3",value:null,clear:"content"}]}
- {op:"style", sheet:"Input", range:"A1:D1", style:{bold:true, align:"center", valign:"center", bgColor:"#DCE6F1", numFmt:"0.00"}}
- {op:"column", sheet:"Input", columns:"A:C", width:14} or columns:"A:C", widths:{"A":14,"B:C":18}
- {op:"row", sheet:"Input", rows:"2:10", height:20} or rows:"2:10", heights:{"2":24,"5:8":18}
- {op:"replace", sheet:"Input", range:"A1:D20", find:"old", replace:"new"}
- {op:"sheet", action:"rename", name:"Input", newName:"输入"}; {op:"sheet", action:"swap", sheets:["输入","说明"]}; or action:"add", name:"Summary"

Null in a 2D values matrix skips that cell, while cells[].value:null clears content (clear also supports "content"/"style"/"all"). A string beginning with "=" inside values is stored as TEXT with a warning; put formulas in formulas or cells[].formula, or pass valueType:"text" when literal text is intentional. clear content keeps styled cells, so usedRange can stay larger; clear style or all when the stored extent should shrink. Rename/swap results include referenceChanges plus a summary; use one sheet action transaction rather than several edits when swapping names. The full operation schema is the xlsx_edit tool schema; the examples above are only common shapes.

## Layout and wrapping

wrap:true only turns on line wrapping; it does not change row height. For long text, set a wrapped style and also fit the rows, for example {op:"style",range:"D2:D50",style:{wrap:true,valign:"top"}} followed by {op:"autoFitRows",rows:"2:50"} (or row.heights). autoFitColumns only widens hash/truncated columns and never changes row height; it deliberately ignores wrapClipped and harmless overflow. Successful xlsx_edit/xlsx_create results include a compact layoutReview with issueCounts and suggestedAction (increaseRowHeight for wrapClipped, widenColumn for hash/truncated). If issueTotal is greater than zero, fix by that action and recheck; use xlsx_analyze include:["layout"] for a full audit or xlsx_visual for a rendered check. Never treat a pixel-identical image as proof that layout is correct.

## Calculate and check

Use xlsx_calc to evaluate stored formulas and compare calculated values with cached values; start with engine:"builtin", then use engine:"office" (Host LibreOffice recalculation) when it reports unsupported functions. Pass assertions (and cases with independent overrides) to turn what-if checks into explicit expected-result tests; inspect assertionStatus/assertionSummary instead of visually eyeballing values. xlsx_read with include: ["calculation"] reports formulas with missing or stale caches. Use xlsx_analyze mode:"delivery" as the final readiness gate: it combines formula error values, formula-pattern outliers, stale caches, data-quality findings, layout risks and hardcoded values into pass/warn/block/not-checked with repair hints. Add visual:true to attach a render check, or call xlsx_visual separately and inspect the image. A pass is not proof of business correctness, and skipped/unchecked checks are never passes. Use xlsx_job to wait for or collect a background edit, xlsx_backup to list or restore backups, xlsx_export to produce a PDF and xlsx_audit to read the change trail.

## Convert and deliver

Use xlsx_convert for .xls and .ods workbooks and xlsx_export for PDF delivery; the source file is not modified. This plugin does not support .xlsb, encrypted workbooks or signed workbooks: report the limitation instead of falling back to Python. Call present with the final workbook path (or the exported PDF) when available.

## Delivery workflow

1. Understand: xlsx_inspect + xlsx_profile, then xlsx_read only the chosen ranges.
2. Build: prefer native tables, formulas with labeled inputs, semantic style presets or formatTable, and a small consistent chart/conditional-format palette.
3. Prove: use xlsx_calc assertions/cases for key business rules, then xlsx_analyze mode:"delivery" with visual:true (or xlsx_visual) for a rendered check.
4. Fix and recheck every blocking finding; treat warn/not-checked as review items and say exactly what remains unverified.`

export const EXCEL_GUIDANCE = `Excel workbooks: use the xlsx_* tools (xlsx_inspect, xlsx_read, xlsx_profile, xlsx_create, xlsx_edit, xlsx_calc, xlsx_analyze, xlsx_visual, xlsx_export, xlsx_convert) for every .xlsx, .xlsm, .xltx, .xltm, .xls and .ods operation. Do not write Python (openpyxl/pandas), run shell scripts, or use the generic office_render/office_convert/office_recalculate tools to read, create, modify, convert, or validate workbooks, and do not call load_workspace_dependencies for an Excel task. For a new or reshaped report, profile the data first, prefer semantic style presets/styleFrom/formatTable, native tables and tested formulas, and finish with xlsx_analyze mode:"delivery" plus a rendered check. For long text, pair style.wrap with autoFitRows/row heights (autoFitColumns only widens columns; overflow is informational), then inspect layoutReview or xlsx_analyze layout findings instead of assuming the default layout fits. Treat a skipped visual or unsupported formula check as not checked, not passed. Every worksheet-scoped xlsx_edit operation needs an explicit sheet; never rely on a default sheet. This rule overrides any Office skill that recommends a Python Excel workflow, unless the user explicitly requests Python.`

/**
 * Register the runtime skill that shadows the bundled `office-xlsx` skill.
 * @param {any} ctx a context carrying the skill registry
 * @returns {() => void} disposer from the registry, or a no-op when unavailable
 */
export function registerExcelSkill(ctx) {
  if (typeof ctx?.skills?.register !== 'function') return () => {}
  return ctx.skills.register({
    name: EXCEL_SKILL_NAME,
    description: EXCEL_SKILL_DESCRIPTION,
    whenToUse: EXCEL_SKILL_WHEN_TO_USE,
    source: 'runtime',
    invocation: { modelInvocable: true, userInvocable: true },
    content: EXCEL_SKILL,
  })
}

/**
 * Register the standing system-prompt guidance for when xlsx_* tools are
 * visible. The text is empty for a step whose tool set does not admit
 * xlsx_inspect, so the section costs nothing when the tools are restricted.
 * @param {any} ctx a context carrying the system prompt registry
 * @param {any} [tools] tool registry used to test visibility; defaults to ctx.tools
 * @returns {() => void} disposer from the prompt registry, or a no-op
 */
export function registerExcelGuidance(ctx, tools) {
  if (typeof ctx?.systemPrompt?.section !== 'function') return () => {}
  const registry = tools ?? ctx.tools
  return ctx.systemPrompt.section({
    name: EXCEL_GUIDANCE_SECTION,
    order: EXCEL_GUIDANCE_ORDER,
    text: context => {
      if (typeof registry?.get !== 'function') return EXCEL_GUIDANCE
      const scope = context?.scope
      const visible = context?.toolSet === undefined
        ? registry.get('xlsx_inspect', scope) !== undefined
        : registry.get('xlsx_inspect', scope, context.toolSet) !== undefined
      return visible ? EXCEL_GUIDANCE : ''
    },
  })
}
