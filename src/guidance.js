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

Call xlsx_inspect first to see sheet names, visibility, used ranges, features and the version token. Then call xlsx_read for the ranges you need. Read-only calls are xlsx_inspect, xlsx_read, xlsx_calc and xlsx_audit.

## Create and edit

Use xlsx_create for a new workbook or a template copy. Use xlsx_edit for in-place changes: values, formulas, styles, layout, rows and columns, sheets, defined names, sorting, deduplication and find/replace. Prefer one xlsx_edit call with several operations over many calls. Use xlsx_batch when the same operations apply to several workbooks.

## Calculate and check

Use xlsx_calc to evaluate stored formulas and compare calculated values with cached values. Use xlsx_visual to render a sheet or range and compare it with a baseline after formatting or layout changes; xlsx_edit can also run a visual comparison automatically. Use xlsx_backup to list or restore backups and xlsx_audit to read the change trail.

## Convert and deliver

Use xlsx_convert for .xls and .ods workbooks; the source file is not modified. This plugin does not support .xlsb, encrypted workbooks or signed workbooks: report the limitation instead of falling back to Python. Call present with the final workbook path when available.`

export const EXCEL_GUIDANCE = `Excel workbooks: use the xlsx_* tools (xlsx_inspect, xlsx_read, xlsx_create, xlsx_edit, xlsx_calc, xlsx_visual, xlsx_convert) for every .xlsx, .xlsm, .xltx, .xltm, .xls and .ods operation. Do not write Python (openpyxl/pandas), run shell scripts, or use the generic office_render/office_convert/office_recalculate tools to read, create, modify, convert, or validate workbooks, and do not call load_workspace_dependencies for an Excel task. This rule overrides any Office skill that recommends a Python Excel workflow, unless the user explicitly requests Python.`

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
