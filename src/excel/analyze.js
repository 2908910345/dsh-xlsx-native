/**
 * Static workbook audit: formula dependencies, hard-coded numbers and layout
 * diagnostics.
 *
 * This is a read-only review aid. It parses every formula with the same
 * tokenizer/parser the calculator uses, records referenced cells/ranges (cross
 * sheet references included), resolves defined names, lists functions that the
 * built-in engine does not know, and looks for two common model risks:
 *
 *  - numeric literals embedded inside formulas (`=A1*1.05`);
 *  - a raw number sitting between formula cells in a row or column, which is
 *    usually an undocumented hard-coded override.
 *
 * Range references contribute to the reference list but are not expanded into
 * per-cell dependents. Text is returned in bounded samples so a large model
 * does not flood the tool response.
 */

import { fail } from './errors.js'
import { parseFormulaAst, supportedFunctions } from './evaluate.js'
import { clampRangeToCells, formatRange, parseRange } from './refs.js'
import { scanSheetCells, usedRange } from './sheet.js'
import { analyzeSheetLayout } from './layout.js'

const DEFAULT_MAX_CELLS = 200_000
const DEFAULT_MAX_ENTRIES = 200
const DEFAULT_MAX_REFERENCES = 50
const EXTERNAL_REF = /\[[^\]]*\][^!()]*!/u

function limitOptions(options) {
  const maxEntries = Number.isFinite(Number(options.maxEntries)) && Number(options.maxEntries) >= 0
    ? Math.min(Math.floor(Number(options.maxEntries)), 5000)
    : DEFAULT_MAX_ENTRIES
  const maxCells = Number.isFinite(Number(options.maxCells)) && Number(options.maxCells) > 0
    ? Math.floor(Number(options.maxCells))
    : DEFAULT_MAX_CELLS
  const maxIssues = Number.isFinite(Number(options.maxIssues)) && Number(options.maxIssues) >= 0
    ? Math.floor(Number(options.maxIssues))
    : 100
  const maxReferences = Number.isFinite(Number(options.maxReferences)) && Number(options.maxReferences) > 0
    ? Math.min(Math.floor(Number(options.maxReferences)), 500)
    : DEFAULT_MAX_REFERENCES
  return { maxEntries, maxCells, maxIssues, maxReferences }
}

function finiteNumberList(values) {
  if (!Array.isArray(values)) return []
  const output = []
  for (const value of values) {
    const numeric = typeof value === 'number'
      ? value
      : typeof value === 'string' && value.trim() !== '' ? Number(value) : NaN
    if (Number.isFinite(numeric) && !output.includes(numeric)) output.push(numeric)
  }
  return output
}

function finiteThreshold(value) {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  if (typeof value === 'string' && value.trim() !== '') {
    const numeric = Number(value)
    if (Number.isFinite(numeric)) return numeric
  }
  return null
}

function parseIgnoredCellSpec(spec) {
  let sheetName
  let refText = spec.trim()
  const bang = refText.lastIndexOf('!')
  if (bang >= 0) {
    sheetName = refText.slice(0, bang).trim()
    refText = refText.slice(bang + 1).trim()
    if (sheetName.length >= 2
      && ((sheetName.startsWith("'") && sheetName.endsWith("'")) || (sheetName.startsWith('"') && sheetName.endsWith('"')))) {
      sheetName = sheetName.slice(1, -1).replace(/''/gu, "'")
    }
  }
  if (!/^[A-Za-z]{1,3}[1-9]\d*$/u.test(refText)) return null
  if (sheetName !== undefined && sheetName === '') return null
  return { sheetName, ref: refText.toUpperCase() }
}

function constantFilterOptions(options) {
  const ignoreConstantValues = finiteNumberList(options.ignoreConstantValues)
  const ignoreConstantBelow = finiteThreshold(options.ignoreConstantBelow)
  const ignoreConstantCells = Array.isArray(options.ignoreConstantCells)
    ? [...new Set(options.ignoreConstantCells
      .filter(value => typeof value === 'string')
      .map(value => value.trim())
      .filter(value => value !== ''))]
    : []
  const anyCells = new Set()
  const cellsBySheet = new Map()
  for (const spec of ignoreConstantCells) {
    const parsed = parseIgnoredCellSpec(spec)
    if (parsed === null) continue
    if (parsed.sheetName === undefined) {
      anyCells.add(parsed.ref)
    } else {
      const key = parsed.sheetName.toLowerCase()
      if (!cellsBySheet.has(key)) cellsBySheet.set(key, new Set())
      cellsBySheet.get(key).add(parsed.ref)
    }
  }
  return { ignoreConstantValues, ignoreConstantBelow, ignoreConstantCells, anyCells, cellsBySheet }
}

function walkAst(node, visit) {
  if (node === null || typeof node !== 'object') return
  visit(node)
  if (node.type === 'binary') {
    walkAst(node.left, visit)
    walkAst(node.right, visit)
  } else if (node.type === 'unary' || node.type === 'percent') {
    walkAst(node.operand, visit)
  } else if (node.type === 'call') {
    for (const argument of node.args ?? []) walkAst(argument, visit)
  }
}

function columnLabelOf(index) {
  let value = index
  let label = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    value = Math.floor((value - 1) / 26)
  }
  return label
}

function referenceText(node) {
  if (node.wholeColumn === true) return `${columnLabelOf(node.c1)}:${columnLabelOf(node.c2)}`
  if (node.wholeRow === true) return `${node.r1}:${node.r2}`
  return formatRange(node.r1, node.c1, node.r2, node.c2)
}

function referenceKind(node) {
  if (node.wholeColumn === true) return 'wholeColumn'
  if (node.wholeRow === true) return 'wholeRow'
  return node.r1 === node.r2 && node.c1 === node.c2 ? 'cell' : 'range'
}

function stackSample(entries, maxEntries, entry) {
  if (entries.length < maxEntries) entries.push(entry)
}

/**
 * Analyze a workbook. Returns formula dependencies, hard-coded constant/override
 * findings and (unless disabled) per-sheet layout and print pagination.
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{
 *   sheet?: string|number, range?: string, include?: string[], maxEntries?: number,
 *   maxCells?: number, maxIssues?: number, maxReferences?: number,
 *   ignoreConstantValues?: number[], ignoreConstantBelow?: number, ignoreConstantCells?: string[]
 * }} [options]
 */
export function analyzeWorkbook(workbook, options = {}) {
  const { maxEntries, maxCells, maxIssues, maxReferences } = limitOptions(options)
  const constantFilter = constantFilterOptions(options)
  const ignoreConstantValueSet = new Set(constantFilter.ignoreConstantValues)
  const ignoreConstantBelow = constantFilter.ignoreConstantBelow
  const include = new Set(options.include ?? ['dependencies', 'hardcoded', 'layout', 'printPlan'])
  const selectedSheet = options.sheet === undefined ? undefined : workbook.findSheet(options.sheet)
  if (typeof options.range === 'string' && options.range.trim() !== '' && selectedSheet === undefined) {
    fail('INVALID_ARGUMENT', 'analyze range requires sheet (a range only applies to one worksheet)')
  }
  const allSheets = workbook.listSheets().filter(sheet => sheet.kind === 'worksheet')
  const sheets = selectedSheet === undefined ? allSheets : [selectedSheet]
  if (selectedSheet !== undefined && selectedSheet.kind !== 'worksheet') {
    fail('SHEET_NOT_WORKSHEET', `sheet "${selectedSheet.name}" is a ${selectedSheet.kind}, not a cell worksheet`)
  }
  const sheetIndex = new Map(workbook.listSheets().map(sheet => [sheet.name.toLowerCase(), sheet]))
  const definedNames = workbook.getDefinedNames()
  const definedByName = new Map()
  for (const entry of definedNames) {
    const key = entry.name.toLowerCase()
    if (!definedByName.has(key)) definedByName.set(key, [])
    definedByName.get(key).push(entry)
  }
  const supported = new Set(supportedFunctions())
  const functionsUsed = new Map()
  const unsupportedFunctions = new Map()
  const sharedStrings = workbook.getSharedStrings()

  const sheetsScanned = []
  const formulas = []
  const formulaEntries = []
  const parseErrors = []
  const externalReferences = []
  const hardcodedFormulaConstants = []
  const hardcodedOverrides = []
  const dependents = new Map()
  const nameUsage = new Map()
  const scannedCells = []
  let formulaCells = 0
  let parsedFormulaCells = 0
  let constantCells = 0
  let totalScanned = 0
  let referenceOccurrences = 0
  let crossSheetOccurrences = 0
  let numericLiteralCount = 0
  let ignoredFormulaConstantCount = 0
  let ignoredNumericLiteralCount = 0
  let formulasWithConstants = 0
  let overridesCount = 0
  let parseErrorCount = 0
  let unparsedExternalCount = 0
  let truncated = false
  const budgets = Math.max(1, Math.floor(maxCells / Math.max(1, sheets.length)))
  let remainingCells = maxCells

  const resolveName = (name, sheetIndexValue) => {
    const entries = definedByName.get(String(name).toLowerCase()) ?? []
    return entries.find(entry => entry.localSheetId === sheetIndexValue)
      ?? entries.find(entry => entry.localSheetId === undefined)
  }

  const parseNamedReferences = (name, sheet, visited) => {
    const entry = resolveName(name, sheet.index)
    if (entry === undefined) return { references: [], missing: true, error: undefined }
    const key = `${entry.name}\u0000${entry.localSheetId ?? 'global'}`
    if (visited.has(key)) return { references: [], missing: false, error: undefined, circular: true }
    visited.add(key)
    let ast
    try {
      ast = parseFormulaAst(entry.text)
    } catch (error) {
      return { references: [], missing: false, error: error instanceof Error ? error.message : String(error) }
    }
    const references = []
    walkAst(ast, node => {
      if (node.type === 'ref') {
        references.push(resolveRef(node, sheet))
      } else if (node.type === 'name' && node.name !== undefined) {
        // Named ranges may point at other named ranges. Expand recursively so
        // dependents and cache invalidation see the real precedent cells.
        const nested = parseNamedReferences(node.name, sheet, new Set(visited))
        for (const reference of nested.references) references.push(reference)
      }
    })
    return { references, missing: false, error: undefined }
  }

  const resolveRef = (node, formulaSheet) => {
    const hasSheetPrefix = node.sheet !== undefined
    const targetSheet = hasSheetPrefix ? sheetIndex.get(String(node.sheet).toLowerCase()) : formulaSheet
    const targetName = targetSheet?.name ?? (hasSheetPrefix ? String(node.sheet) : formulaSheet.name)
    const reference = {
      sheet: targetName,
      ref: referenceText(node),
      kind: referenceKind(node),
      crossSheet: targetName.toLowerCase() !== formulaSheet.name.toLowerCase(),
    }
    if (hasSheetPrefix && targetSheet === undefined) reference.missingSheet = true
    return reference
  }

  for (const sheet of sheets) {
    const xml = workbook.sheetText(sheet)
    const used = usedRange(xml)
    let wanted = used
    if (typeof options.range === 'string' && options.range.trim() !== '' && selectedSheet !== undefined) {
      const parsed = parseRange(options.range)
      wanted = { r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 }
    }
    if (remainingCells <= 0) {
      truncated = true
      sheetsScanned.push({ sheet: sheet.name, range: '', truncated: true })
      continue
    }
    const clamped = clampRangeToCells(wanted, remainingCells)
    remainingCells -= (clamped.r2 - clamped.r1 + 1) * (clamped.c2 - clamped.c1 + 1)
    if (clamped.truncated || wanted.r1 !== clamped.r1 || wanted.c1 !== clamped.c1) {
      // A range larger than the scan budget still contributes its first cells.
      if (clamped.truncated) truncated = true
    }
    const scan = scanSheetCells(xml, clamped, sharedStrings)
    sheetsScanned.push({ sheet: sheet.name, range: formatRange(clamped.r1, clamped.c1, clamped.r2, clamped.c2), truncated: clamped.truncated })
    totalScanned += scan.cells.size
    scannedCells.push({ sheet, scan })

    for (const cell of scan.cells.values()) {
      const formula = cell.formula
      const isFormula = typeof formula === 'string' && formula !== ''
      if (!isFormula) {
        if (cell.value !== null && cell.value !== undefined && cell.value !== '') constantCells++
        continue
      }
      formulaCells++
      const formulaText = `=${formula}`
      const external = EXTERNAL_REF.test(formula)
      let ast
      try {
        ast = parseFormulaAst(formula)
      } catch (error) {
        parseErrorCount++
        if (external) unparsedExternalCount++
        stackSample(parseErrors, maxEntries, {
          sheet: sheet.name,
          ref: cell.ref,
          formula: formulaText,
          ...(external ? { external: true } : {}),
          error: error instanceof Error ? error.message : String(error),
        })
        stackSample(externalReferences, maxEntries, { sheet: sheet.name, ref: cell.ref, formula: formulaText })
        continue
      }
      parsedFormulaCells++
      const references = []
      const seenReferences = new Set()
      const functions = new Set()
      const names = new Set()
      const numericConstants = []
      let hasConstant = false
      let cellHadIgnoredConstant = false
      let referencesTruncated = false
      const cellRefUpper = cell.ref.toUpperCase()
      const cellIgnored = constantFilter.anyCells.has(cellRefUpper)
        || (constantFilter.cellsBySheet.get(sheet.name.toLowerCase())?.has(cellRefUpper) ?? false)
      walkAst(ast, node => {
        if (node.type === 'ref') {
          const reference = resolveRef(node, sheet)
          referenceOccurrences++
          if (reference.crossSheet) crossSheetOccurrences++
          const key = `${reference.sheet.toLowerCase()}\u0000${reference.ref}`
          if (!seenReferences.has(key)) {
            seenReferences.add(key)
            if (references.length < maxReferences) references.push(reference)
            else referencesTruncated = true
          }
          if (reference.kind === 'cell' && reference.missingSheet !== true) {
            const targetKey = `${reference.sheet}\u0000${reference.ref}`
            if (!dependents.has(targetKey)) dependents.set(targetKey, new Set())
            dependents.get(targetKey).add(`${sheet.name}\u0000${cell.ref}`)
          }
        } else if (node.type === 'call') {
          const name = String(node.name ?? '').toUpperCase()
          if (name !== '') {
            functions.add(name)
            functionsUsed.set(name, (functionsUsed.get(name) ?? 0) + 1)
            if (!supported.has(name)) unsupportedFunctions.set(name, (unsupportedFunctions.get(name) ?? 0) + 1)
          }
        } else if (node.type === 'name') {
          const name = String(node.name ?? '')
          if (name !== '') {
            names.add(name)
            nameUsage.set(name, (nameUsage.get(name) ?? 0) + 1)
            const resolved = parseNamedReferences(name, sheet, new Set())
            for (const reference of resolved.references) {
              referenceOccurrences++
              if (reference.crossSheet) crossSheetOccurrences++
              const key = `${reference.sheet.toLowerCase()}\u0000${reference.ref}`
              if (!seenReferences.has(key)) {
                seenReferences.add(key)
                if (references.length < maxReferences) references.push({ ...reference, viaName: name })
                else referencesTruncated = true
              }
            }
          }
        } else if (node.type === 'literal' && typeof node.value === 'number' && Number.isFinite(node.value)) {
          const value = node.value
          const ignored = cellIgnored
            || ignoreConstantValueSet.has(value)
            || (ignoreConstantBelow !== null && Math.abs(value) < ignoreConstantBelow)
          if (ignored) {
            cellHadIgnoredConstant = true
            ignoredNumericLiteralCount++
          } else {
            hasConstant = true
            numericLiteralCount++
            if (numericConstants.length < 30) numericConstants.push(value)
          }
        }
      })
      if (cellHadIgnoredConstant) ignoredFormulaConstantCount++
      if (external) {
        stackSample(externalReferences, maxEntries, { sheet: sheet.name, ref: cell.ref, formula: formulaText })
      }
      if (hasConstant) {
        formulasWithConstants++
        stackSample(hardcodedFormulaConstants, maxEntries, {
          sheet: sheet.name,
          ref: cell.ref,
          formula: formulaText,
          constants: numericConstants,
        })
      }
      const entry = {
        sheet: sheet.name,
        ref: cell.ref,
        formula: formulaText,
        references,
        ...(referencesTruncated ? { referencesTruncated: true } : {}),
        ...(functions.size > 0 ? { functions: [...functions].sort() } : {}),
        ...(names.size > 0 ? { names: [...names].sort() } : {}),
        ...(hasConstant ? { hasNumericConstant: true } : {}),
      }
      if (formulaEntries.length < maxEntries) formulaEntries.push(entry)
      if (entry.references.some(reference => reference.sheet === sheet.name && reference.ref === cell.ref)) {
        entry.selfReference = true
      }
    }
  }

  // Hard-coded overrides: a numeric constant cell flanked by formulas in the
  // same row or column (or surrounded by three formula neighbours).
  if (include.has('hardcoded')) {
    for (const { sheet, scan } of scannedCells) {
      const hasFormula = reference => {
        const candidate = scan.cells.get(reference)
        return candidate !== undefined && typeof candidate.formula === 'string' && candidate.formula !== ''
      }
      for (const cell of scan.cells.values()) {
        if (typeof cell.formula === 'string' && cell.formula !== '') continue
        if (cell.error === true || typeof cell.value !== 'number' || !Number.isFinite(cell.value)) continue
        const columnRef = index => `${columnLabelOf(index)}${cell.row}`
        const rowRef = index => `${columnLabelOf(cell.column)}${index}`
        const up = cell.row > 1 && hasFormula(rowRef(cell.row - 1))
        const down = hasFormula(rowRef(cell.row + 1))
        const left = cell.column > 1 && hasFormula(columnRef(cell.column - 1))
        const right = hasFormula(columnRef(cell.column + 1))
        const formulaNeighbors = []
        if (up) formulaNeighbors.push(rowRef(cell.row - 1))
        if (down) formulaNeighbors.push(rowRef(cell.row + 1))
        if (left) formulaNeighbors.push(columnRef(cell.column - 1))
        if (right) formulaNeighbors.push(columnRef(cell.column + 1))
        const columnOverride = up && down
        const rowOverride = left && right
        const surrounded = formulaNeighbors.length >= 3
        if (!columnOverride && !rowOverride && !surrounded) continue
        overridesCount++
        stackSample(hardcodedOverrides, maxEntries, {
          sheet: sheet.name,
          ref: cell.ref,
          value: cell.value,
          kind: columnOverride ? 'column' : rowOverride ? 'row' : 'surrounded',
          formulaNeighbors,
        })
      }
    }
  }

  // Defined name resolution details (dependencies report).
  const definedNameDetails = []
  for (const entry of definedNames) {
    let references = []
    let error
    try {
      const ast = parseFormulaAst(entry.text)
      walkAst(ast, node => {
        if (node.type !== 'ref') return
        const targetSheet = node.sheet === undefined ? undefined : sheetIndex.get(String(node.sheet).toLowerCase())
        references.push({
          sheet: targetSheet?.name ?? (node.sheet === undefined ? null : String(node.sheet)),
          ref: referenceText(node),
          kind: referenceKind(node),
          ...(node.sheet !== undefined && targetSheet === undefined ? { missingSheet: true } : {}),
        })
      })
    } catch (caught) {
      error = caught instanceof Error ? caught.message : String(caught)
    }
    stackSample(definedNameDetails, maxEntries, {
      name: entry.name,
      ...(entry.localSheetId === undefined ? {} : { localSheet: workbook.sheets[entry.localSheetId]?.name }),
      refersTo: entry.text,
      references,
      ...(error === undefined ? {} : { error }),
    })
  }

  const dependentsOutput = []
  for (const [target, dependentSet] of dependents) {
    if (dependentsOutput.length >= maxEntries) break
    const [targetSheet, targetRef] = target.split('\u0000')
    const entries = [...dependentSet].slice(0, 20).map(item => {
      const [sheetName, ref] = item.split('\u0000')
      return { sheet: sheetName, ref }
    })
    dependentsOutput.push({ sheet: targetSheet, ref: targetRef, dependents: entries, ...(dependentSet.size > 20 ? { truncated: true } : {}) })
  }

  // Layout / print pagination.
  let layoutOutput
  if (include.has('layout') || include.has('printPlan')) {
    const includeIssues = include.has('layout')
    const sheetResults = sheets.map(sheet => {
      if (includeIssues) {
        const result = analyzeSheetLayout(workbook, sheet, {
          ...(selectedSheet === undefined || typeof options.range !== 'string' ? {} : { range: options.range }),
          maxIssues,
          maxCells: budgets,
        })
        if (!include.has('printPlan') && result.printPlan !== undefined) delete result.printPlan
        return result
      }
      const result = analyzeSheetLayout(workbook, sheet, {
        ...(selectedSheet === undefined || typeof options.range !== 'string' ? {} : { range: options.range }),
        maxIssues: 0,
        maxCells: budgets,
      })
      return { sheet: sheet.name, printPlan: result.printPlan }
    })
    const issueCounts = {}
    for (const result of sheetResults) {
      for (const [type, count] of Object.entries(result.issueCounts ?? {})) {
        issueCounts[type] = (issueCounts[type] ?? 0) + count
      }
    }
    layoutOutput = {
      sheets: sheetResults,
      issueTotal: sheetResults.reduce((total, item) => total + (item.issueTotal ?? 0), 0),
      issueCounts,
      ...(include.has('printPlan') ? { totalPages: sheetResults.reduce((total, item) => total + (item.printPlan?.pageCount ?? 0), 0) } : {}),
    }
  }

  const formulaEntriesTruncated = parsedFormulaCells > formulaEntries.length
  const hardcodedTruncated = formulasWithConstants > maxEntries || overridesCount > maxEntries
  const externalTruncated = externalReferences.length > maxEntries
  const result = {
    scope: {
      ...(selectedSheet === undefined ? {} : { sheet: selectedSheet.name }),
      ...(typeof options.range === 'string' && options.range.trim() !== '' ? { range: options.range } : {}),
      sheets: sheets.map(sheet => sheet.name),
      truncated,
      sheetsScanned,
    },
    constantFilter: {
      ignoreConstantValues: [...constantFilter.ignoreConstantValues],
      ignoreConstantBelow,
      ignoreConstantCells: [...constantFilter.ignoreConstantCells],
    },
    summary: {
      scannedCells: totalScanned,
      formulaCells,
      constantCells,
      formulaConstants: formulasWithConstants,
      numericLiteralCount,
      ignoredFormulaConstants: ignoredFormulaConstantCount,
      ignoredNumericLiteralCount,
      hardcodedOverrides: overridesCount,
      referenceCount: referenceOccurrences,
      crossSheetReferences: crossSheetOccurrences,
      externalReferences: externalReferences.length,
      parseErrors: parseErrorCount,
      unsupportedFunctions: [...unsupportedFunctions.keys()].sort(),
      ...(layoutOutput === undefined ? {} : { layoutIssues: layoutOutput.issueTotal }),
      ...(layoutOutput?.totalPages === undefined ? {} : { printPages: layoutOutput.totalPages }),
    },
    ...(include.has('dependencies') ? {
      dependencies: {
        formulaCells,
        referenceCount: referenceOccurrences,
        crossSheetReferenceCount: crossSheetOccurrences,
        externalReferenceCount: externalReferences.length,
        parseErrorCount,
        functionUsage: Object.fromEntries([...functionsUsed.entries()].sort((a, b) => a[0].localeCompare(b[0]))),
        unsupportedFunctions: [...unsupportedFunctions.keys()].sort(),
        formulas: formulaEntries,
        formulasTruncated: formulaEntriesTruncated,
        dependents: dependentsOutput,
        dependentsTruncated: dependents.size > maxEntries,
        names: [...nameUsage.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([name, count]) => ({ name, uses: count })),
        definedNames: definedNameDetails,
        externalReferences: externalReferences.slice(0, maxEntries),
        externalReferencesTruncated: externalTruncated || unparsedExternalCount > externalReferences.length,
        parseErrors: parseErrors.slice(0, maxEntries),
        parseErrorsTruncated: parseErrorCount > maxEntries,
        note: 'Range references are listed but not expanded into per-cell dependents; dependents lists single-cell references only.',
      },
    } : {}),
    ...(include.has('hardcoded') ? {
      hardcoded: {
        formulaConstants: hardcodedFormulaConstants.slice(0, maxEntries),
        formulaConstantsCount: formulasWithConstants,
        formulaConstantsTruncated: formulasWithConstants > maxEntries,
        ignoredFormulaConstants: ignoredFormulaConstantCount,
        ignoredNumericLiteralCount,
        overrides: hardcodedOverrides.slice(0, maxEntries),
        overridesCount,
        overridesTruncated: overridesCount > maxEntries,
        truncated: hardcodedTruncated,
        note: 'Overrides are numeric constant cells flanked above/below or left/right by formula cells (or surrounded by at least three formula neighbours). Numeric literal filters (ignoreConstantValues, ignoreConstantBelow, ignoreConstantCells) affect formula-constant reporting only, not dependencies, layout or overrides.',
      },
    } : {}),
    ...(layoutOutput === undefined ? {} : { layout: layoutOutput }),
    notes: [
      'Static analysis is read-only and heuristic; verify findings before changing a financial model.',
    ],
  }
  return result
}
