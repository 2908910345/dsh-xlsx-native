import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { normalizeConditionalFormat, normalizeDataValidation } from '../src/excel/rules.js'

/* One-based parsed range C2:C10 (the same shape parseRange returns). */
const range = { r1: 2, c1: 3, r2: 10, c2: 3 }
const style = { color: '#006100', bgColor: '#C6EFCE' }

function throwsMessage(fn, pattern) {
  assert.throws(fn, error => {
    assert.ok(error instanceof Error, 'validation errors are plain Error instances')
    assert.match(error.message, pattern)
    return true
  })
}

/* ------------------------------------------------------------------ */
/* existing conditional formatting types                               */
/* ------------------------------------------------------------------ */

{
  const spec = normalizeConditionalFormat({
    type: 'expression',
    formula1: '=$A1>0',
    style,
    priority: 2,
    stopIfTrue: true,
  }, range)
  assert.deepEqual(spec, {
    action: 'add',
    type: 'expression',
    range,
    style,
    formula1: '$A1>0',
    priority: 2,
    stopIfTrue: true,
  })
  assert.notEqual(spec.style, style, 'the input style object is copied, not shared')
  assert.notEqual(spec.range, range, 'the output range is a new plain object')

  const defaults = normalizeConditionalFormat({
    type: 'expression',
    formula1: 'TRUE',
    style: { bold: true },
    priority: 0,
    stopIfTrue: false,
  }, range)
  assert.equal('priority' in defaults, false)
  assert.equal('stopIfTrue' in defaults, false)

  const between = normalizeConditionalFormat({
    type: 'cellIs',
    operator: 'between',
    formula1: '=1',
    formula2: '=10',
    style,
  }, range)
  assert.deepEqual(between, {
    action: 'add',
    type: 'cellIs',
    range,
    style,
    formula1: '1',
    formula2: '10',
    operator: 'between',
  })

  const defaultOperator = normalizeConditionalFormat({
    type: 'cellIs',
    formula1: '5',
    style: { bold: true },
  }, range)
  assert.equal(defaultOperator.operator, 'equal')
  assert.equal('formula2' in defaultOperator, false)

  const greater = normalizeConditionalFormat({
    type: 'cellIs',
    operator: 'greaterThan',
    formula1: '5',
    style: { bold: true },
  }, range)
  assert.equal(greater.formula2, undefined)

  throwsMessage(
    () => normalizeConditionalFormat({ type: 'expression', formula1: 'TRUE' }, range),
    /needs style/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'cellIs', formula1: '1' }, range),
    /needs style/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'expression', formula1: '= ', style }, range),
    /needs formula1/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'cellIs', operator: 'between', formula1: '1', style }, range),
    /needs formula2/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'cellIs', operator: 'bogus', formula1: '1', style }, range),
    /unsupported conditionalFormat cellIs operator/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'bogus', style }, range),
    /conditionalFormat type must be/u,
  )
}

/* ------------------------------------------------------------------ */
/* conditional formatting presets                                      */
/* ------------------------------------------------------------------ */

{
  const stylePresets = new Map([
    ['duplicates', 'duplicateValues'],
    ['unique', 'uniqueValues'],
    ['blanks', 'containsBlanks'],
    ['notBlanks', 'notContainsBlanks'],
    ['errors', 'containsErrors'],
    ['notErrors', 'notContainsErrors'],
  ])
  for (const [preset, ooxmlType] of stylePresets) {
    const spec = normalizeConditionalFormat({ preset, style }, range)
    assert.deepEqual(spec, { action: 'add', type: ooxmlType, range, preset, style })
    throwsMessage(() => normalizeConditionalFormat({ preset }, range), /needs style/u)

    const alias = normalizeConditionalFormat({ predicate: preset, style }, range)
    assert.equal(alias.preset, preset)
    assert.equal(alias.type, ooxmlType)
  }

  assert.deepEqual(normalizeConditionalFormat({ preset: 'unique', predicate: 'unique', style }, range).preset, 'unique')
  throwsMessage(
    () => normalizeConditionalFormat({ preset: 'unique', predicate: 'duplicates', style }, range),
    /conflicts with predicate/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ preset: 'bogus', style }, range),
    /unsupported conditionalFormat preset\/predicate/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ preset: 'duplicates', type: 'cellIs', style }, range),
    /implies type "duplicateValues"/u,
  )

  assert.deepEqual(normalizeConditionalFormat({ preset: 'top10' }, range), {
    action: 'add',
    type: 'top10',
    range,
    preset: 'top10',
    rank: 10,
    bottom: false,
    percent: false,
  })
  const bottom10 = normalizeConditionalFormat({ predicate: 'bottom10', rank: 3, style: { bold: true } }, range)
  assert.equal(bottom10.type, 'top10')
  assert.equal(bottom10.preset, 'bottom10')
  assert.equal(bottom10.rank, 3)
  assert.equal(bottom10.bottom, true)
  assert.equal(bottom10.percent, false)
  assert.deepEqual(bottom10.style, { bold: true })
  assert.equal(normalizeConditionalFormat({ preset: 'top10', percent: true }, range).percent, true)
  for (const badRank of [0, 1001, 1.5, '10']) {
    throwsMessage(
      () => normalizeConditionalFormat({ preset: 'top10', rank: badRank }, range),
      /rank must be an integer between 1 and 1000/u,
    )
  }

  assert.deepEqual(normalizeConditionalFormat({ preset: 'aboveAverage' }, range), {
    action: 'add',
    type: 'aboveAverage',
    range,
    preset: 'aboveAverage',
    aboveAverage: true,
  })
  const below = normalizeConditionalFormat({ preset: 'belowAverage' }, range)
  assert.equal(below.type, 'aboveAverage')
  assert.equal(below.aboveAverage, false)
  assert.equal('style' in below, false)

  const text = normalizeConditionalFormat({
    predicate: 'textContains',
    text: 'a"b',
    style,
  }, range)
  assert.deepEqual(text, {
    action: 'add',
    type: 'containsText',
    range,
    preset: 'textContains',
    style,
    operator: 'containsText',
    text: 'a"b',
    formula1: 'NOT(ISERROR(SEARCH("a""b",C2)))',
  })
  throwsMessage(
    () => normalizeConditionalFormat({ preset: 'textContains', style }, range),
    /needs text/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ preset: 'textContains', text: 'x' }, range),
    /needs style/u,
  )

  const dated = normalizeConditionalFormat({
    predicate: 'dateWithinDays',
    days: 7,
    style,
  }, range)
  assert.deepEqual(dated, {
    action: 'add',
    type: 'expression',
    range,
    preset: 'dateWithinDays',
    style,
    formula1: 'AND(C2>=TODAY(),C2<=TODAY()+7)',
  })
  for (const badDays of [0, -1, '7', Number.NaN]) {
    throwsMessage(
      () => normalizeConditionalFormat({ preset: 'dateWithinDays', days: badDays, style }, range),
      /needs days as a positive number/u,
    )
  }
  throwsMessage(
    () => normalizeConditionalFormat({ preset: 'dateWithinDays', days: 7 }, range),
    /needs style/u,
  )
}

/* ------------------------------------------------------------------ */
/* thresholds, colours and action                                      */
/* ------------------------------------------------------------------ */

{
  const threeColors = ['#63BE7B', '#FFEB84', '#F8696B']
  const colorScale = normalizeConditionalFormat({ type: 'colorScale', colors: threeColors }, range)
  assert.deepEqual(colorScale, {
    action: 'add',
    type: 'colorScale',
    range,
    colors: threeColors,
    thresholds: [{ type: 'min' }, { type: 'percent', value: 50 }, { type: 'max' }],
  })
  assert.notEqual(colorScale.colors, threeColors)

  const twoColors = normalizeConditionalFormat({ type: 'colorScale', colors: ['#fff', '#000'] }, range)
  assert.deepEqual(twoColors.thresholds, [{ type: 'min' }, { type: 'max' }])

  const customColors = normalizeConditionalFormat({
    type: 'colorScale',
    colors: threeColors,
    thresholds: [
      { type: 'min', value: 0 /* ignored for min */ },
      { type: 'percentile', value: '90' },
      { type: 'formula', value: '=$B$1' },
    ],
  }, range)
  assert.deepEqual(customColors.thresholds, [
    { type: 'min' },
    { type: 'percentile', value: 90 },
    { type: 'formula', value: '$B$1' },
  ])
  const numericColors = normalizeConditionalFormat({
    type: 'colorScale',
    colors: ['#fff', '#000'],
    thresholds: [{ type: 'num', value: 0 }, { type: 'num', value: '100' }],
  }, range)
  assert.deepEqual(numericColors.thresholds, [{ type: 'num', value: 0 }, { type: 'num', value: 100 }])

  throwsMessage(
    () => normalizeConditionalFormat({ type: 'colorScale' }, range),
    /needs colors with two or three color strings/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'colorScale', colors: ['#fff'] }, range),
    /needs colors with two or three color strings/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'colorScale', colors: ['#fff', 7] }, range),
    /colors must be non-empty color strings/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'colorScale', colors: ['#fff', '#000'], thresholds: [{ type: 'min' }] }, range),
    /thresholds needs 2 entries to match 2 colors/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'colorScale', colors: ['#fff', '#000'], thresholds: 'min' }, range),
    /thresholds must be an array/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'colorScale',
      colors: ['#fff', '#000'],
      thresholds: [{ type: 'min' }, { type: 'bogus', value: 1 }],
    }, range),
    /threshold 2 type must be min, max, num, percent, percentile or formula/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'colorScale',
      colors: ['#fff', '#000'],
      thresholds: [{ type: 'num' }, { type: 'max' }],
    }, range),
    /needs a finite numeric value/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'colorScale',
      colors: ['#fff', '#000'],
      thresholds: [{ type: 'percent', value: 101 }, { type: 'max' }],
    }, range),
    /between 0 and 100/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'colorScale',
      colors: ['#fff', '#000'],
      thresholds: [{ type: 'formula', value: '= ' }, { type: 'max' }],
    }, range),
    /needs a formula value/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'colorScale',
      colors: ['#fff', '#000'],
      thresholds: [null, { type: 'max' }],
    }, range),
    /threshold 1 must be an object/u,
  )

  const bar = normalizeConditionalFormat({ type: 'dataBar' }, range)
  assert.deepEqual(bar, {
    action: 'add',
    type: 'dataBar',
    range,
    colors: ['#638EC6'],
    thresholds: [{ type: 'min' }, { type: 'max' }],
    showValue: true,
  })
  const coloredBar = normalizeConditionalFormat({
    type: 'dataBar',
    color: '#123456',
    showValue: false,
    minLength: 5,
    maxLength: 95,
    thresholds: [{ type: 'num', value: 0 }, { type: 'percentile', value: 90 }],
  }, range)
  assert.equal(coloredBar.colors[0], '#123456')
  assert.equal(coloredBar.showValue, false)
  assert.equal(coloredBar.minLength, 5)
  assert.equal(coloredBar.maxLength, 95)
  assert.deepEqual(coloredBar.thresholds, [{ type: 'num', value: 0 }, { type: 'percentile', value: 90 }])
  assert.equal(normalizeConditionalFormat({ type: 'dataBar', colors: ['#abc'], color: '#def' }, range).colors[0], '#abc')

  throwsMessage(
    () => normalizeConditionalFormat({ type: 'dataBar', colors: ['#abc', '#def'] }, range),
    /needs one color/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'dataBar', minLength: 50, maxLength: 10 }, range),
    /minLength cannot exceed maxLength/u,
  )
  for (const badLength of [-1, 101, 1.5]) {
    throwsMessage(
      () => normalizeConditionalFormat({ type: 'dataBar', minLength: badLength }, range),
      /minLength must be an integer between 0 and 100/u,
    )
  }
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'dataBar',
      thresholds: [{ type: 'min' }, { type: 'percent', value: 50 }, { type: 'max' }],
    }, range),
    /thresholds needs 2 entries/u,
  )

  const icons = normalizeConditionalFormat({ type: 'iconSet' }, range)
  assert.deepEqual(icons, {
    action: 'add',
    type: 'iconSet',
    range,
    iconSet: '3TrafficLights1',
    thresholds: [
      { type: 'percent', value: 0 },
      { type: 'percent', value: 33 },
      { type: 'percent', value: 67 },
    ],
  })
  const fiveIcons = normalizeConditionalFormat({ type: 'iconSet', iconSet: '5ArrowsGray' }, range)
  assert.deepEqual(fiveIcons.thresholds.map(threshold => threshold.value), [0, 20, 40, 60, 80])
  const customIcons = normalizeConditionalFormat({
    type: 'iconSet',
    iconSet: '4ArrowsGray',
    thresholds: [
      { type: 'num', value: 0 },
      { type: 'num', value: 10 },
      { type: 'percent', value: 60 },
      { type: 'percentile', value: 90 },
    ],
  }, range)
  assert.deepEqual(customIcons.thresholds, [
    { type: 'num', value: 0 },
    { type: 'num', value: 10 },
    { type: 'percent', value: 60 },
    { type: 'percentile', value: 90 },
  ])
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'iconSet', iconSet: '2Arrows' }, range),
    /unsupported iconSet/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({
      type: 'iconSet',
      iconSet: '5Rating',
      thresholds: [{ type: 'min' }, { type: 'max' }],
    }, range),
    /thresholds needs 5 entries to match 5 icon levels/u,
  )

  assert.deepEqual(normalizeConditionalFormat({ action: 'remove', type: 'bogus', preset: 'bogus' }, range), {
    action: 'remove',
    range,
  })
  assert.deepEqual(normalizeConditionalFormat({ remove: true }, range), { action: 'remove', range })
  const replaced = normalizeConditionalFormat({ preset: 'duplicates', style, action: 'replace' }, range)
  assert.equal(replaced.action, 'replace')
  assert.equal(replaced.type, 'duplicateValues')
  assert.equal('replace' in replaced, false)
  assert.equal(normalizeConditionalFormat({ type: 'dataBar', replace: true }, range).action, 'replace')
  assert.equal(normalizeConditionalFormat({ preset: 'top10' }, range).action, 'add')
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'expression', formula1: 'TRUE', style, action: 'delete' }, range),
    /action must be add, replace or remove/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ type: 'expression', formula1: 'TRUE', style, action: 'add', remove: true }, range),
    /conflicts with remove:true/u,
  )
  throwsMessage(
    () => normalizeConditionalFormat({ remove: true, replace: true }, range),
    /cannot be both remove:true and replace:true/u,
  )
  assert.deepEqual(
    normalizeConditionalFormat({ preset: 'top10' }, { r1: 10, c1: 3, r2: 2, c2: 3 }).range,
    range,
    'reversed input bounds are normalized to the same rectangle',
  )
}

/* ------------------------------------------------------------------ */
/* data validation: existing fields and defaults                       */
/* ------------------------------------------------------------------ */

{
  const list = normalizeDataValidation({
    type: 'list',
    list: ['是', '否'],
    allowBlank: false,
    promptTitle: '是否启用',
    prompt: '请选择是或否',
    errorTitle: '输入无效',
    error: '只能选择是或否',
    errorStyle: 'warning',
  }, range)
  assert.deepEqual(list, {
    type: 'list',
    range,
    allowBlank: false,
    showInputMessage: true,
    showErrorMessage: true,
    promptTitle: '是否启用',
    prompt: '请选择是或否',
    errorTitle: '输入无效',
    error: '只能选择是或否',
    errorStyle: 'warning',
    formula1: '"是,否"',
  })
  assert.equal('list' in list, false)

  const escaped = normalizeDataValidation({ type: 'list', list: ['a"b', 'c'] }, range)
  assert.equal(escaped.formula1, '"a""b,c"')
  assert.equal(normalizeDataValidation({ type: 'list', source: ['x', 'y'] }, range).formula1, '"x,y"')
  assert.equal(normalizeDataValidation({ type: 'list', source: '=Lists!$A$1:$A$3' }, range).formula1, 'Lists!$A$1:$A$3')
  assert.equal('allowBlank' in escaped, false)
  assert.equal('showInputMessage' in escaped, false)
  assert.equal('showErrorMessage' in escaped, false)

  const promptedList = normalizeDataValidation({ type: 'list', formula1: '"a,b"', prompt: '请选择' }, range)
  assert.equal(promptedList.showInputMessage, true)
  assert.equal('showErrorMessage' in promptedList, false)
  const silentList = normalizeDataValidation({
    type: 'list',
    formula1: '"a,b"',
    prompt: '请选择',
    showInputMessage: false,
    allowBlank: true,
  }, range)
  assert.equal(silentList.showInputMessage, false)
  assert.equal(silentList.allowBlank, true)
  assert.equal(normalizeDataValidation({ formula1: '"a,b"' }, range).type, 'list', 'list is the existing default type')

  assert.deepEqual(normalizeDataValidation({ type: 'decimal', formula1: '=0', formula2: '=3' }, range), {
    type: 'decimal',
    range,
    operator: 'between',
    formula1: '0',
    formula2: '3',
  })
  const greater = normalizeDataValidation({ type: 'whole', operator: 'greaterThan', formula1: '3' }, range)
  assert.equal(greater.operator, 'greaterThan')
  assert.equal(greater.formula1, '3')
  assert.equal('formula2' in greater, false)
  assert.equal(normalizeDataValidation({ type: 'textLength', operator: 'lessThanOrEqual', formula1: '10' }, range).operator, 'lessThanOrEqual')
  assert.deepEqual(normalizeDataValidation({ type: 'any' }, range), { type: 'any', range })

  throwsMessage(
    () => normalizeDataValidation({ type: 'bogus' }, range),
    /unsupported dataValidation type/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'decimal', formula1: '1', formula2: '2', operator: 'bogus' }, range),
    /unsupported dataValidation operator/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'list', formula1: '"a,b"', operator: 'equal' }, range),
    /operator only applies to whole, decimal, date, time and textLength validations/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'decimal', formula1: '1' }, range),
    /needs formula2/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'decimal' }, range),
    /needs formula1/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'list', list: [] }, range),
    /at least one option/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'list' }, range),
    /needs formula1 or list/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ type: 'list', formula1: '"a,b"', errorStyle: 'bogus' }, range),
    /errorStyle must be stop, warning or information/u,
  )
}

/* ------------------------------------------------------------------ */
/* data validation templates                                           */
/* ------------------------------------------------------------------ */

{
  assert.deepEqual(normalizeDataValidation({ template: 'dropdown', source: ['Red', 'Green', 'Blue'] }, range), {
    type: 'list',
    range,
    template: 'dropdown',
    allowBlank: true,
    showInputMessage: true,
    showErrorMessage: true,
    formula1: '"Red,Green,Blue"',
  })
  const escapedDropdown = normalizeDataValidation({ template: 'dropdown', source: ['a"b', 'c'] }, range)
  assert.equal(escapedDropdown.formula1, '"a""b,c"')
  const rangeSource = normalizeDataValidation({ template: 'dropdown', source: '=Sheet1!$A$1:$A$3' }, range)
  assert.equal(rangeSource.formula1, 'Sheet1!$A$1:$A$3')
  assert.equal(rangeSource.template, 'dropdown')
  const configured = normalizeDataValidation({
    template: 'dropdown',
    list: ['A', 'B'],
    allowBlank: false,
    showInputMessage: false,
    showErrorMessage: false,
  }, range)
  assert.equal(configured.formula1, '"A,B"')
  assert.equal(configured.allowBlank, false)
  assert.equal(configured.showInputMessage, false)
  assert.equal(configured.showErrorMessage, false)
  assert.equal(normalizeDataValidation({ template: 'dropdown', formula1: '=Status' }, range).formula1, 'Status')

  throwsMessage(
    () => normalizeDataValidation({ template: 'nope' }, range),
    /unsupported dataValidation template/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 7 }, range),
    /unsupported dataValidation template/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown' }, range),
    /needs formula1 or source\/list/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown', source: [] }, range),
    /at least one option/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown', source: '' }, range),
    /source must be a non-empty range\/formula string/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown', source: 7 }, range),
    /source must be a range\/formula string or an array of options/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown', source: ['A'], list: ['B'] }, range),
    /either source or list, not both/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown', type: 'decimal' }, range),
    /requires type "list"/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dropdown', source: ['A'], operator: 'between' }, range),
    /operator only applies/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', source: ['A'] }, range),
    /source only applies to list validations/u,
  )

  assert.deepEqual(normalizeDataValidation({ template: 'numberRange', min: 0, max: 100 }, range), {
    type: 'decimal',
    range,
    template: 'numberRange',
    operator: 'between',
    formula1: '0',
    formula2: '100',
  })
  const integer = normalizeDataValidation({ template: 'numberRange', integer: true, min: 0, max: 100 }, range)
  assert.equal(integer.type, 'whole')
  assert.equal(integer.operator, 'between')
  assert.equal(normalizeDataValidation({ template: 'numberRange', type: 'whole', min: 1, max: 2 }, range).type, 'whole')
  assert.equal(normalizeDataValidation({ template: 'numberRange', integer: false, min: 1, max: 2 }, range).type, 'decimal')
  assert.equal(normalizeDataValidation({ template: 'numberRange', type: 'whole', integer: false, min: 1, max: 2 }, range).type, 'whole')
  const formulaBounds = normalizeDataValidation({
    template: 'numberRange',
    min: '=A1',
    max: '100',
    operator: 'greaterThanOrEqual',
  }, range)
  assert.deepEqual(formulaBounds, {
    type: 'decimal',
    range,
    template: 'numberRange',
    operator: 'greaterThanOrEqual',
    formula1: 'A1',
    formula2: '100',
  })
  const oneSided = normalizeDataValidation({ template: 'numberRange', min: 0, operator: 'greaterThan' }, range)
  assert.equal(oneSided.operator, 'greaterThan')
  assert.equal(oneSided.formula1, '0')
  assert.equal('formula2' in oneSided, false)
  const explicit = normalizeDataValidation({ template: 'numberRange', formula1: '=0', formula2: '=10' }, range)
  assert.equal(explicit.formula1, '0')
  assert.equal(explicit.formula2, '10')

  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange' }, range),
    /numberRange: provide min or formula1/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', min: 0 }, range),
    /needs formula2 \(numberRange: provide max or formula2\)/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', max: 100 }, range),
    /needs formula1 \(numberRange: provide min or formula1\)/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', integer: true, type: 'decimal', min: 0, max: 1 }, range),
    /integer:true requires type whole/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', type: 'date', min: 0, max: 1 }, range),
    /needs type decimal or whole/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', integer: 'yes', min: 0, max: 1 }, range),
    /integer must be a boolean/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', min: {}, max: 1 }, range),
    /min must be a number or formula string/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'numberRange', min: '= ', max: 1 }, range),
    /min must not be empty/u,
  )

  assert.deepEqual(normalizeDataValidation({
    template: 'dateRange',
    min: '2026-01-01',
    max: '=TODAY()',
  }, range), {
    type: 'date',
    range,
    template: 'dateRange',
    operator: 'between',
    formula1: '2026-01-01',
    formula2: 'TODAY()',
  })
  const serialDates = normalizeDataValidation({ template: 'dateRange', min: 46000, max: 47000 }, range)
  assert.equal(serialDates.formula1, '46000')
  assert.equal(serialDates.formula2, '47000')
  const dateBetween = normalizeDataValidation({
    template: 'dateRange',
    operator: 'notBetween',
    min: 'DATE(2026,1,1)',
    max: 'DATE(2026,12,31)',
  }, range)
  assert.equal(dateBetween.operator, 'notBetween')
  assert.equal(dateBetween.formula1, 'DATE(2026,1,1)')

  throwsMessage(
    () => normalizeDataValidation({ template: 'dateRange', min: '2026-01-01' }, range),
    /needs formula2 \(dateRange: provide max or formula2\)/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dateRange', max: 'TODAY()' }, range),
    /needs formula1 \(dateRange: provide min or formula1\)/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'dateRange', type: 'decimal', min: 1, max: 2 }, range),
    /requires type "date"/u,
  )

  const required = normalizeDataValidation({ template: 'required' }, range)
  assert.deepEqual(required, {
    type: 'custom',
    range,
    template: 'required',
    errorStyle: 'stop',
    formula1: 'LEN(TRIM(C2))>0',
    suggestedPrompt: {
      zh: { title: '必填项', prompt: '请输入内容' },
      en: { title: 'Required', prompt: 'Please enter a value' },
    },
    suggestedError: {
      zh: { title: '不能为空', error: '此单元格为必填项，请输入内容。' },
      en: { title: 'Required field', error: 'This cell is required; please enter a value.' },
    },
  })
  const explicitRequired = normalizeDataValidation({
    template: 'required',
    promptTitle: '输入',
    prompt: '请输入内容',
    errorTitle: '错误',
    error: '必填',
    errorStyle: 'warning',
  }, range)
  assert.equal(explicitRequired.promptTitle, '输入')
  assert.equal(explicitRequired.prompt, '请输入内容')
  assert.equal(explicitRequired.errorTitle, '错误')
  assert.equal(explicitRequired.error, '必填')
  assert.equal(explicitRequired.errorStyle, 'warning')
  assert.ok(explicitRequired.suggestedPrompt.en.prompt.includes('value'))
  assert.equal(
    normalizeDataValidation({ template: 'required' }, { r1: 5, c1: 12, r2: 8, c2: 12 }).formula1,
    'LEN(TRIM(L5))>0',
  )
  assert.equal(normalizeDataValidation({ template: 'required', type: 'custom' }, range).type, 'custom')
  throwsMessage(
    () => normalizeDataValidation({ template: 'required', type: 'list' }, range),
    /requires type "custom"/u,
  )
  throwsMessage(
    () => normalizeDataValidation({ template: 'required', operator: 'between' }, range),
    /operator only applies/u,
  )
}

/* ------------------------------------------------------------------ */
/* pure module guarantee                                               */
/* ------------------------------------------------------------------ */

{
  const source = readFileSync(new URL('../src/excel/rules.js', import.meta.url), 'utf8')
  assert.doesNotMatch(source, /^\s*import\s/mu, 'rules.js has no imports')
  assert.doesNotMatch(source, /\brequire\s*\(/u, 'rules.js has no CommonJS dependency')
}

console.log('rules tests passed', {
  presets: 12,
  templates: ['dropdown', 'numberRange', 'dateRange', 'required'],
})
