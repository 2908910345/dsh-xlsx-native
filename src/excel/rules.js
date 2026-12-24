/**
 * Pure normalization for conditional-formatting and data-validation operations.
 *
 * This module intentionally imports nothing: it never reads XML, never resolves
 * styles and never touches a workbook. edit.js supplies the parsed range and
 * serializes the returned plain object into OOXML. Validation failures are
 * plain Errors whose message is ready to be prefixed with the operation number
 * and wrapped as INVALID_OPERATION by the caller.
 */

const MAX_ROW = 1_048_576
const MAX_COLUMN = 16_384

const CF_TYPES = new Set(['expression', 'cellIs', 'colorScale', 'dataBar', 'iconSet'])
const CF_CELL_OPERATORS = new Set([
  'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual',
])
const CF_ICON_SETS = new Set([
  '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2',
  '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters',
])
const CF_THRESHOLD_TYPES = new Set(['min', 'max', 'num', 'percent', 'percentile', 'formula'])
const CF_PRESET_TYPES = new Map([
  ['duplicates', 'duplicateValues'],
  ['unique', 'uniqueValues'],
  ['blanks', 'containsBlanks'],
  ['notBlanks', 'notContainsBlanks'],
  ['errors', 'containsErrors'],
  ['notErrors', 'notContainsErrors'],
  ['top10', 'top10'],
  ['bottom10', 'top10'],
  ['aboveAverage', 'aboveAverage'],
  ['belowAverage', 'aboveAverage'],
  ['textContains', 'containsText'],
  ['dateWithinDays', 'expression'],
])

const DV_TYPES = new Set(['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom', 'any'])
const DV_BOUND_TYPES = new Set(['whole', 'decimal', 'date', 'time', 'textLength'])
const DV_OPERATORS = new Set([
  'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual',
])
const DV_ERROR_STYLES = new Set(['stop', 'warning', 'information'])
const DV_TEMPLATES = ['dropdown', 'numberRange', 'dateRange', 'required']

function invalid(message) {
  throw new Error(message)
}

function normalizeRange(range, label) {
  if (range === null || typeof range !== 'object' || Array.isArray(range)) {
    invalid(`${label} needs a parsed range with r1, c1, r2 and c2`)
  }
  const { r1, c1, r2, c2 } = range
  const rowsValid = Number.isInteger(r1) && Number.isInteger(r2)
    && r1 >= 1 && r2 >= 1 && r1 <= MAX_ROW && r2 <= MAX_ROW
  const columnsValid = Number.isInteger(c1) && Number.isInteger(c2)
    && c1 >= 1 && c2 >= 1 && c1 <= MAX_COLUMN && c2 <= MAX_COLUMN
  if (!rowsValid || !columnsValid) {
    invalid(`${label} range must have one-based integer bounds within the worksheet limits`)
  }
  return {
    r1: Math.min(r1, r2),
    c1: Math.min(c1, c2),
    r2: Math.max(r1, r2),
    c2: Math.max(c1, c2),
  }
}

function columnLabel(index) {
  let value = index
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return label
}

/** Relative (no `$`) address of the range's top-left cell, e.g. C2. */
function topLeftCell(range) {
  return `${columnLabel(range.c1)}${range.r1}`
}

function stripLeadingEquals(text) {
  const value = String(text).trim()
  return value.startsWith('=') ? value.slice(1) : value
}

/* ------------------------------------------------------------------ */
/* conditional formatting                                              */
/* ------------------------------------------------------------------ */

function conditionalAction(operation) {
  const action = operation.action
  if (action !== undefined && !['add', 'replace', 'remove'].includes(action)) {
    invalid(`conditionalFormat action must be add, replace or remove, not ${JSON.stringify(action)}`)
  }
  if (operation.remove === true && operation.replace === true) {
    invalid('conditionalFormat cannot be both remove:true and replace:true')
  }
  if (operation.remove === true) {
    if (action !== undefined && action !== 'remove') {
      invalid(`conditionalFormat action "${action}" conflicts with remove:true`)
    }
    return 'remove'
  }
  if (operation.replace === true) {
    if (action !== undefined && action !== 'replace') {
      invalid(`conditionalFormat action "${action}" conflicts with replace:true`)
    }
    return 'replace'
  }
  return action ?? 'add'
}

function resolvePreset(operation) {
  const preset = operation.preset !== undefined && operation.preset !== null ? operation.preset : operation.predicate
  if (operation.preset !== undefined && operation.preset !== null
    && operation.predicate !== undefined && operation.predicate !== null
    && operation.preset !== operation.predicate) {
    invalid(`conditionalFormat preset ${JSON.stringify(operation.preset)} conflicts with predicate ${JSON.stringify(operation.predicate)}`)
  }
  if (preset === undefined || preset === null) return undefined
  if (typeof preset !== 'string' || !CF_PRESET_TYPES.has(preset)) {
    invalid(`unsupported conditionalFormat preset/predicate ${JSON.stringify(preset)}; expected duplicates, unique, blanks, notBlanks, errors, notErrors, top10, bottom10, aboveAverage, belowAverage, textContains or dateWithinDays`)
  }
  return preset
}

function copyConditionalStyle(spec, operation, required) {
  if (operation.style === undefined) {
    if (required) {
      invalid(`conditionalFormat ${spec.type} needs style, such as {"color":"#006100","bgColor":"#C6EFCE"}`)
    }
    return
  }
  const style = operation.style
  if (style === null || typeof style !== 'object' || Array.isArray(style)) {
    invalid(`conditionalFormat ${spec.type} style must be an object`)
  }
  spec.style = { ...style }
}

function applyPreset(spec, operation, preset) {
  const label = `conditionalFormat preset "${preset}"`
  switch (preset) {
    case 'duplicates':
    case 'unique':
    case 'blanks':
    case 'notBlanks':
    case 'errors':
    case 'notErrors':
      copyConditionalStyle(spec, operation, true)
      return
    case 'top10':
    case 'bottom10': {
      const rank = operation.rank ?? 10
      if (!Number.isInteger(rank) || rank < 1 || rank > 1000) {
        invalid(`${label} rank must be an integer between 1 and 1000`)
      }
      if (operation.percent !== undefined && typeof operation.percent !== 'boolean') {
        invalid(`${label} percent must be a boolean`)
      }
      copyConditionalStyle(spec, operation, false)
      spec.rank = rank
      spec.bottom = preset === 'bottom10'
      spec.percent = operation.percent === true
      return
    }
    case 'aboveAverage':
    case 'belowAverage':
      copyConditionalStyle(spec, operation, false)
      spec.aboveAverage = preset === 'aboveAverage'
      return
    case 'textContains': {
      if (typeof operation.text !== 'string' || operation.text.trim() === '') {
        invalid(`${label} needs text`)
      }
      copyConditionalStyle(spec, operation, true)
      const escaped = operation.text.replaceAll('"', '""')
      spec.operator = 'containsText'
      spec.text = operation.text
      spec.formula1 = `NOT(ISERROR(SEARCH("${escaped}",${topLeftCell(spec.range)})))`
      return
    }
    case 'dateWithinDays': {
      const days = operation.days
      if (typeof days !== 'number' || !Number.isFinite(days) || days <= 0) {
        invalid(`${label} needs days as a positive number`)
      }
      copyConditionalStyle(spec, operation, true)
      const cell = topLeftCell(spec.range)
      spec.formula1 = `AND(${cell}>=TODAY(),${cell}<=TODAY()+${days})`
    }
  }
}

function conditionalFormula(value) {
  if (typeof value !== 'string') return undefined
  const text = stripLeadingEquals(value)
  return text === '' ? undefined : text
}

function optionalConditionalFormula(value) {
  return conditionalFormula(value)
}

function normalizeThresholdNumber(value, label, type) {
  let number
  if (typeof value === 'number') number = value
  else if (typeof value === 'string' && value.trim() !== '') number = Number(value.trim())
  if (!Number.isFinite(number)) invalid(`${label} type "${type}" needs a finite numeric value`)
  return number
}

function normalizeThreshold(threshold, label) {
  if (threshold === null || typeof threshold !== 'object' || Array.isArray(threshold)) {
    invalid(`${label} must be an object with a type and optional value`)
  }
  const type = threshold.type
  if (typeof type !== 'string' || !CF_THRESHOLD_TYPES.has(type)) {
    invalid(`${label} type must be min, max, num, percent, percentile or formula`)
  }
  // min/max are implicit worksheet bounds; any supplied value is ignored just
  // as Excel ignores a val attribute on those cfvo types.
  if (type === 'min' || type === 'max') return { type }
  if (type === 'formula') {
    if (typeof threshold.value === 'number' && Number.isFinite(threshold.value)) {
      return { type, value: String(threshold.value) }
    }
    if (typeof threshold.value !== 'string') {
      invalid(`${label} type "formula" needs a formula value`)
    }
    const text = stripLeadingEquals(threshold.value)
    if (text === '') invalid(`${label} type "formula" needs a formula value`)
    return { type, value: text }
  }
  const value = normalizeThresholdNumber(threshold.value, label, type)
  if ((type === 'percent' || type === 'percentile') && (value < 0 || value > 100)) {
    invalid(`${label} type "${type}" value must be between 0 and 100`)
  }
  return { type, value }
}

function normalizeThresholds(input, expected, defaults, label, target) {
  if (input === undefined || input === null) return defaults
  if (!Array.isArray(input)) invalid(`${label} thresholds must be an array`)
  if (input.length !== expected) {
    invalid(`${label} thresholds needs ${expected} entries to match ${target}`)
  }
  return input.map((threshold, index) => normalizeThreshold(threshold, `${label} threshold ${index + 1}`))
}

function colorScaleColors(operation) {
  const colors = operation.colors
  if (!Array.isArray(colors) || (colors.length !== 2 && colors.length !== 3)) {
    invalid('conditionalFormat colorScale needs colors with two or three color strings')
  }
  for (const color of colors) {
    if (typeof color !== 'string' || color.trim() === '') {
      invalid('conditionalFormat colorScale colors must be non-empty color strings')
    }
  }
  return colors.slice()
}

function dataBarColors(operation) {
  const colors = Array.isArray(operation.colors)
    ? operation.colors
    : operation.color !== undefined ? [operation.color] : ['#638EC6']
  if (colors.length !== 1) invalid('conditionalFormat dataBar needs one color')
  if (typeof colors[0] !== 'string' || colors[0].trim() === '') {
    invalid('conditionalFormat dataBar color must be a non-empty color string')
  }
  return colors.slice()
}

function optionalBarLength(value, label) {
  if (value === undefined || value === null) return undefined
  if (!Number.isInteger(value) || value < 0 || value > 100) {
    invalid(`conditionalFormat dataBar ${label} must be an integer between 0 and 100`)
  }
  return value
}

function applyConditionalType(spec, operation) {
  const type = operation.type
  if (!CF_TYPES.has(type)) {
    invalid('conditionalFormat type must be expression, cellIs, colorScale, dataBar or iconSet')
  }
  spec.type = type
  if (type === 'expression' || type === 'cellIs') {
    const formula1 = conditionalFormula(operation.formula1)
    if (formula1 === undefined) {
      invalid(`conditionalFormat ${type} needs formula1`)
    }
    copyConditionalStyle(spec, operation, true)
    spec.formula1 = formula1
    if (type === 'cellIs') {
      const operator = operation.operator ?? 'equal'
      if (!CF_CELL_OPERATORS.has(operator)) {
        invalid(`unsupported conditionalFormat cellIs operator ${JSON.stringify(operator)}`)
      }
      spec.operator = operator
      const formula2 = optionalConditionalFormula(operation.formula2)
      if (['between', 'notBetween'].includes(operator) && formula2 === undefined) {
        invalid(`conditionalFormat operator "${operator}" needs formula2`)
      }
      if (formula2 !== undefined) spec.formula2 = formula2
    }
    return
  }
  if (type === 'colorScale') {
    const colors = colorScaleColors(operation)
    const defaults = colors.length === 2
      ? [{ type: 'min' }, { type: 'max' }]
      : [{ type: 'min' }, { type: 'percent', value: 50 }, { type: 'max' }]
    spec.colors = colors
    spec.thresholds = normalizeThresholds(operation.thresholds, colors.length, defaults, 'conditionalFormat colorScale', `${colors.length} colors`)
    return
  }
  if (type === 'dataBar') {
    const colors = dataBarColors(operation)
    const minLength = optionalBarLength(operation.minLength, 'minLength')
    const maxLength = optionalBarLength(operation.maxLength, 'maxLength')
    if (minLength !== undefined && maxLength !== undefined && minLength > maxLength) {
      invalid('conditionalFormat dataBar minLength cannot exceed maxLength')
    }
    spec.colors = colors
    spec.thresholds = normalizeThresholds(
      operation.thresholds,
      2,
      [{ type: 'min' }, { type: 'max' }],
      'conditionalFormat dataBar',
      'its min/max bars',
    )
    spec.showValue = operation.showValue !== false
    if (minLength !== undefined) spec.minLength = minLength
    if (maxLength !== undefined) spec.maxLength = maxLength
    return
  }
  // iconSet
  const iconSet = operation.iconSet ?? '3TrafficLights1'
  if (!CF_ICON_SETS.has(iconSet)) {
    invalid(`unsupported iconSet ${JSON.stringify(iconSet)}`)
  }
  const levels = Number(iconSet[0])
  const defaults = []
  for (let level = 0; level < levels; level++) {
    defaults.push({ type: 'percent', value: Math.round((level * 100) / levels) })
  }
  spec.iconSet = iconSet
  spec.thresholds = normalizeThresholds(operation.thresholds, levels, defaults, 'conditionalFormat iconSet', `${levels} icon levels`)
}

/**
 * Normalize one conditionalFormat operation.
 *
 * @param {object} operation operation fields
 * @param {{r1:number,c1:number,r2:number,c2:number}} range parsed, one-based range
 * @returns {object} plain normalized specification for edit.js to write as OOXML
 */
export function normalizeConditionalFormat(operation, range) {
  if (operation === null || typeof operation !== 'object' || Array.isArray(operation)) {
    invalid('conditionalFormat operation must be an object')
  }
  const normalizedRange = normalizeRange(range, 'conditionalFormat')
  const action = conditionalAction(operation)
  if (action === 'remove') return { action, range: normalizedRange }

  const preset = resolvePreset(operation)
  let type
  if (preset !== undefined) {
    type = CF_PRESET_TYPES.get(preset)
    if (operation.type !== undefined && operation.type !== null && operation.type !== type) {
      invalid(`conditionalFormat preset "${preset}" implies type "${type}" and cannot be combined with type ${JSON.stringify(operation.type)}`)
    }
  } else {
    type = operation.type
  }
  const spec = { action, type, range: normalizedRange }
  if (preset !== undefined) {
    spec.preset = preset
    applyPreset(spec, operation, preset)
  } else {
    applyConditionalType(spec, operation)
  }

  if (Number.isInteger(operation.priority) && operation.priority > 0) spec.priority = operation.priority
  if (operation.stopIfTrue === true) spec.stopIfTrue = true
  return spec
}

/* ------------------------------------------------------------------ */
/* data validation                                                     */
/* ------------------------------------------------------------------ */

function dataValidationFormula(value) {
  if (typeof value !== 'string') return undefined
  const text = stripLeadingEquals(value)
  return text === '' ? undefined : text
}

function boundFormula(value, template, field) {
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) invalid(`dataValidation ${template} ${field} must be finite`)
    return String(value)
  }
  if (typeof value === 'string') {
    const text = stripLeadingEquals(value)
    if (text === '') invalid(`dataValidation ${template} ${field} must not be empty`)
    return text
  }
  invalid(`dataValidation ${template} ${field} must be a number or formula string`)
}

function quoteList(options) {
  return `"${options.map(option => String(option).replaceAll('"', '""')).join(',')}"`
}

function requiredSuggestions() {
  return {
    suggestedPrompt: {
      zh: { title: '必填项', prompt: '请输入内容' },
      en: { title: 'Required', prompt: 'Please enter a value' },
    },
    suggestedError: {
      zh: { title: '不能为空', error: '此单元格为必填项，请输入内容。' },
      en: { title: 'Required field', error: 'This cell is required; please enter a value.' },
    },
  }
}

/**
 * Normalize one dataValidation operation, including the convenience templates.
 *
 * @param {object} operation operation fields
 * @param {{r1:number,c1:number,r2:number,c2:number}} range parsed, one-based range
 * @returns {object} plain normalized specification for edit.js to write as OOXML
 */
export function normalizeDataValidation(operation, range) {
  if (operation === null || typeof operation !== 'object' || Array.isArray(operation)) {
    invalid('dataValidation operation must be an object')
  }
  const normalizedRange = normalizeRange(range, 'dataValidation')
  let template
  if (operation.template !== undefined && operation.template !== null) {
    if (typeof operation.template !== 'string' || !DV_TEMPLATES.includes(operation.template)) {
      invalid(`unsupported dataValidation template ${JSON.stringify(operation.template)}; expected dropdown, numberRange, dateRange or required`)
    }
    template = operation.template
  }

  let type = operation.type ?? undefined
  if (template === 'dropdown') {
    if (type !== undefined && type !== 'list') {
      invalid('dataValidation template "dropdown" requires type "list"')
    }
    type = 'list'
  } else if (template === 'numberRange') {
    if (operation.integer !== undefined && typeof operation.integer !== 'boolean') {
      invalid('dataValidation template "numberRange" integer must be a boolean')
    }
    const integer = operation.integer === true
    if (type !== undefined && type !== 'whole' && type !== 'decimal') {
      invalid('dataValidation template "numberRange" needs type decimal or whole')
    }
    if (integer && type === 'decimal') {
      invalid('dataValidation template "numberRange" integer:true requires type whole, not decimal')
    }
    if (type === undefined) type = integer ? 'whole' : 'decimal'
  } else if (template === 'dateRange') {
    if (type !== undefined && type !== 'date') {
      invalid('dataValidation template "dateRange" requires type "date"')
    }
    type = 'date'
  } else if (template === 'required') {
    if (type !== undefined && type !== 'custom') {
      invalid('dataValidation template "required" requires type "custom"')
    }
    type = 'custom'
  }
  if (type === undefined) type = 'list'
  if (!DV_TYPES.has(type)) {
    invalid(`unsupported dataValidation type ${JSON.stringify(type)}; expected list, whole, decimal, date, time, textLength, custom or any`)
  }

  let effectiveOperator
  if (DV_BOUND_TYPES.has(type)) {
    effectiveOperator = operation.operator ?? 'between'
    if (!DV_OPERATORS.has(effectiveOperator)) {
      invalid(`unsupported dataValidation operator ${JSON.stringify(effectiveOperator)}`)
    }
  } else if (operation.operator !== undefined) {
    invalid('operator only applies to whole, decimal, date, time and textLength validations')
  }

  let formula1 = dataValidationFormula(operation.formula1)
  let formula2 = dataValidationFormula(operation.formula2)
  if (operation.source !== undefined && type !== 'list') {
    invalid('dataValidation source only applies to list validations')
  }
  if (type === 'list') {
    if (operation.source !== undefined && operation.list !== undefined) {
      invalid('dataValidation accepts either source or list, not both')
    }
    if (operation.source !== undefined) {
      if (Array.isArray(operation.source)) {
        if (operation.source.length === 0) invalid('dataValidation source list must contain at least one option')
        formula1 = quoteList(operation.source)
      } else if (typeof operation.source === 'string') {
        const text = stripLeadingEquals(operation.source)
        if (text === '') invalid('dataValidation source must be a non-empty range/formula string or an array of options')
        formula1 = text
      } else {
        invalid('dataValidation source must be a range/formula string or an array of options')
      }
    } else if (Array.isArray(operation.list)) {
      if (operation.list.length === 0) invalid('dataValidation list must contain at least one option')
      formula1 = quoteList(operation.list)
    }
  }

  if (template === 'numberRange' || template === 'dateRange') {
    if (formula1 === undefined && operation.min !== undefined && operation.min !== null) {
      formula1 = boundFormula(operation.min, template, 'min')
    }
    if (formula2 === undefined && operation.max !== undefined && operation.max !== null) {
      formula2 = boundFormula(operation.max, template, 'max')
    }
  }
  if (template === 'required') {
    formula1 = `LEN(TRIM(${topLeftCell(normalizedRange)}))>0`
    formula2 = undefined
  }

  if (type !== 'any' && formula1 === undefined) {
    let hint = ''
    if (template === 'numberRange' || template === 'dateRange') hint = ` (${template}: provide min or formula1)`
    else if (template === 'dropdown') hint = ' or source/list (an array of options)'
    else if (type === 'list') hint = ' or list (an array of options)'
    invalid(`dataValidation type "${type}" needs formula1${hint}`)
  }
  if (effectiveOperator !== undefined && ['between', 'notBetween'].includes(effectiveOperator) && formula2 === undefined) {
    let hint = ''
    if (template === 'numberRange' || template === 'dateRange') hint = ` (${template}: provide max or formula2)`
    invalid(`dataValidation operator "${effectiveOperator}" needs formula2${hint}`)
  }

  let errorStyle = operation.errorStyle
  if (errorStyle !== undefined && !DV_ERROR_STYLES.has(errorStyle)) {
    invalid('errorStyle must be stop, warning or information')
  }
  if (errorStyle === undefined && template === 'required') errorStyle = 'stop'

  const hasPrompt = operation.prompt !== undefined || operation.promptTitle !== undefined
  const hasError = operation.error !== undefined || operation.errorTitle !== undefined
  let allowBlank
  if (operation.allowBlank !== undefined) allowBlank = Boolean(operation.allowBlank)
  else if (template === 'dropdown') allowBlank = true
  let showInputMessage
  if (operation.showInputMessage !== undefined) showInputMessage = Boolean(operation.showInputMessage)
  else if (template === 'dropdown') showInputMessage = true
  else if (hasPrompt) showInputMessage = true
  let showErrorMessage
  if (operation.showErrorMessage !== undefined) showErrorMessage = Boolean(operation.showErrorMessage)
  else if (template === 'dropdown') showErrorMessage = true
  else if (hasError) showErrorMessage = true

  const spec = { type, range: normalizedRange }
  if (template !== undefined) spec.template = template
  if (effectiveOperator !== undefined) spec.operator = effectiveOperator
  if (allowBlank !== undefined) spec.allowBlank = allowBlank
  if (showInputMessage !== undefined) spec.showInputMessage = showInputMessage
  if (showErrorMessage !== undefined) spec.showErrorMessage = showErrorMessage
  for (const field of ['promptTitle', 'prompt', 'errorTitle', 'error']) {
    if (operation[field] !== undefined) spec[field] = String(operation[field])
  }
  if (errorStyle !== undefined) spec.errorStyle = errorStyle
  if (formula1 !== undefined) spec.formula1 = formula1
  if (formula2 !== undefined) spec.formula2 = formula2
  if (template === 'required') Object.assign(spec, requiredSuggestions())
  return spec
}
