/**
 * Read-only delivery quality gate.
 *
 * `analyzeWorkbook` reports structural audit facts and `xlsx_calc` reports
 * calculation coverage. This module turns those facts plus a data profile into
 * a prioritised go/no-go review: blocking defects, warnings, coverage that
 * could not be checked, and concrete repair hints.
 *
 * Nothing here mutates the workbook. External checks such as an Office render
 * are attached by the tool layer so an unavailable renderer is reported as
 * "not checked" instead of being silently treated as a pass.
 */

import { analyzeWorkbook } from './analyze.js'
import { evaluateWorkbook } from './evaluate.js'
import { profileWorkbook } from './profile.js'
import { columnToIndex, formatCellRef, formatRange } from './refs.js'
import { scanSheetCells, usedRange } from './sheet.js'

const STRUCTURAL_ERRORS = new Set(['#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'])
const SEVERITY_RANK = { block: 0, warn: 1, info: 2 }
const REFERENCE_PATTERN = /(?<![A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.(])/gu

function clampCount(value, fallback, min, max) {
  const numeric = Number(value)
  if (!Number.isFinite(numeric)) return fallback
  return Math.max(min, Math.min(Math.trunc(numeric), max))
}

function finding(code, severity, message, fields = {}) {
  return { code, severity, message, ...fields }
}

/**
 * Turn a formula into a relative R1C1-like pattern so formulas copied across a
 * contiguous range can be compared without chasing changed row numbers.
 * Quoted strings and quoted sheet names are skipped.
 */
export function formulaPattern(formula, row, column) {
  const source = String(formula ?? '').replace(/^=/u, '')
  let output = ''
  let cursor = 0
  while (cursor < source.length) {
    const char = source[cursor]
    if (char === '"') {
      let end = cursor + 1
      while (end < source.length) {
        if (source[end] === '"') {
          if (source[end + 1] === '"') { end += 2; continue }
          end++
          break
        }
        end++
      }
      output += source.slice(cursor, end)
      cursor = end
      continue
    }
    if (char === "'") {
      let end = cursor + 1
      while (end < source.length) {
        if (source[end] === "'") {
          if (source[end + 1] === "'") { end += 2; continue }
          end++
          break
        }
        end++
      }
      output += source.slice(cursor, end)
      cursor = end
      continue
    }
    let end = cursor
    while (end < source.length && source[end] !== '"' && source[end] !== "'") end++
    const chunk = source.slice(cursor, end).replace(REFERENCE_PATTERN, (whole, colAbs, colLabel, rowAbs, rowText) => {
      try {
        const refColumn = columnToIndex(colLabel)
        const refRow = Number(rowText)
        return `R${rowAbs === '$' ? '#' : refRow - row}C${colAbs === '$' ? '#' : refColumn - column}`
      } catch {
        return whole
      }
    })
    output += chunk
    cursor = end
  }
  return output
}

function contiguousRuns(entries, axis) {
  const groups = new Map()
  for (const entry of entries) {
    const key = axis === 'column' ? entry.column : entry.row
    if (!groups.has(key)) groups.set(key, [])
    groups.get(key).push(entry)
  }
  const runs = []
  for (const group of groups.values()) {
    group.sort((a, b) => axis === 'column' ? a.row - b.row : a.column - b.column)
    let run = []
    for (const entry of group) {
      const position = axis === 'column' ? entry.row : entry.column
      const previous = run.at(-1)
      if (previous !== undefined && position !== (axis === 'column' ? previous.row : previous.column) + 1) {
        if (run.length > 0) runs.push(run)
        run = []
      }
      run.push(entry)
    }
    if (run.length > 0) runs.push(run)
  }
  return runs
}

/**
 * Compare adjacent formula blocks vertically and horizontally. A single
 * different formula inside a block of three or more is reported as a warning
 * for human/AI review, never as a proven bug.
 */
function formulaConsistencyFindings(workbook, profile, maxRows, maxFindings) {
  const findings = []
  let outlierCount = 0
  const seen = new Set()
  const sharedStrings = workbook.getSharedStrings()
  for (const sheetProfile of profile.sheets) {
    const sheet = workbook.findSheet(sheetProfile.name)
    if (sheet.kind !== 'worksheet') continue
    const xml = workbook.sheetText(sheet)
    const used = usedRange(xml)
    const totalsRows = new Set(sheetProfile.totalsRows ?? [])
    const range = { r1: used.r1, c1: used.c1, r2: Math.min(used.r2, used.r1 + maxRows - 1), c2: used.c2 }
    const scan = scanSheetCells(xml, range, sharedStrings)
    const entries = []
    for (const cell of scan.cells.values()) {
      if (cell.formula === undefined || cell.formula === '') continue
      if (totalsRows.has(cell.row)) continue
      entries.push({
        sheet: sheet.name, row: cell.row, column: cell.column, ref: cell.ref,
        pattern: formulaPattern(cell.formula, cell.row, cell.column),
      })
    }
    for (const axis of ['column', 'row']) {
      for (const run of contiguousRuns(entries, axis)) {
        if (run.length < 3) continue
        const counts = new Map()
        for (const entry of run) counts.set(entry.pattern, (counts.get(entry.pattern) ?? 0) + 1)
        let modePattern
        let modeCount = 0
        for (const [pattern, count] of counts) {
          if (count > modeCount) { modePattern = pattern; modeCount = count }
        }
        if (modeCount < 2) continue
        for (const entry of run) {
          if (entry.pattern === modePattern) continue
          outlierCount++
          const key = `${entry.sheet}\u0000${entry.ref}`
          if (seen.has(key)) continue
          seen.add(key)
          if (findings.length >= maxFindings) continue
          const neighbor = run.find(item => item.pattern === modePattern)
          findings.push(finding(
            'FORMULA_INCONSISTENCY',
            'warn',
            `${sheet.name}!${entry.ref} differs from the formula pattern used by ${modeCount} adjacent cell(s)`,
            {
              sheet: sheet.name,
              ref: entry.ref,
              ...(neighbor === undefined ? {} : { compareWith: neighbor.ref }),
              hint: `Compare with ${neighbor === undefined ? 'its neighbours' : `${sheet.name}!${neighbor.ref}`}; if this is an intentional total or exception, document it or split it out of the data block.`,
            },
          ))
        }
      }
    }
  }
  return { findings, outlierCount }
}

function statusOfFindings(findings) {
  if (findings.some(item => item.severity === 'block')) return 'block'
  if (findings.some(item => item.severity === 'warn')) return 'warn'
  return 'pass'
}

function checkFor(findings) {
  const relevant = findings
  return {
    status: statusOfFindings(relevant),
    count: relevant.length,
  }
}

/**
 * @param {import('./workbook.js').Workbook} workbook
 * @param {{maxCells?: number, maxEntries?: number, maxFindings?: number, maxRows?: number, profile?: any}} [options]
 */
export function qualityWorkbook(workbook, options = {}) {
  const maxCells = clampCount(options.maxCells, 500_000, 1000, 5_000_000)
  const maxEntries = clampCount(options.maxEntries, 100, 1, 5000)
  const maxFindings = clampCount(options.maxFindings, 200, 1, 2000)
  const maxRows = clampCount(options.maxRows, 50_000, 100, 200_000)
  const profile = options.profile ?? profileWorkbook(workbook, { maxRows })
  const analysis = analyzeWorkbook(workbook, {
    include: ['dependencies', 'hardcoded', 'layout', 'printPlan'],
    maxEntries,
    maxCells,
    maxIssues: Math.min(maxEntries, 100),
  })
  const officeEvidence = options.formulaEvidence?.engine === 'office' ? options.formulaEvidence : undefined
  const formulaEngine = officeEvidence === undefined ? 'builtin' : 'office'
  const formulaAuthoritative = formulaEngine === 'office'
  const evaluation = officeEvidence === undefined
    ? evaluateWorkbook(workbook, { maxCells })
    : { checked: officeEvidence.checked, calculated: [], mismatch: [], unsupported: [], truncated: officeEvidence.truncated === true }
  const findings = []

  /* Formula error values and stale caches. */
  let errorCount = 0
  let errorTruncated = false
  for (const entry of (officeEvidence?.errors ?? evaluation.calculated)) {
    if (entry.value === null || typeof entry.value !== 'object' || typeof entry.value.error !== 'string') continue
    errorCount++
    if (findings.length >= maxFindings) { errorTruncated = true; continue }
    const error = entry.value.error
    // Only an authoritative engine may turn a formula error into a hard block.
    // The built-in evaluator can mis-handle valid array/spill constructs, so
    // its errors stay visible and keep the gate from passing, but are reported
    // as unconfirmed warnings unless Office recalculated the workbook.
    const blocking = formulaAuthoritative && STRUCTURAL_ERRORS.has(error)
    findings.push(finding(
      'FORMULA_ERROR',
      blocking ? 'block' : 'warn',
      `${entry.sheet}!${entry.ref} evaluates to ${error} (${formulaEngine} engine): ${entry.formula}`,
      {
        sheet: entry.sheet, ref: entry.ref, formula: entry.formula, value: entry.value,
        engine: formulaEngine, authoritative: formulaAuthoritative,
        gate: blocking || !formulaAuthoritative,
        ...(formulaAuthoritative ? {} : { confidence: 'unconfirmed' }),
        hint: blocking
          ? 'Fix the failing references, arguments or divisor before delivery; wrap expected lookup misses explicitly if they are intentional.'
          : 'Confirm this missing-value result is expected, or handle it with IFNA/IFERROR and an explanatory label.',
      },
    ))
  }
  /* Parse/circular errors and formulas the native engine cannot evaluate. */
  let unsupportedCount = 0
  let parseOrCircularCount = 0
  if (!formulaAuthoritative) {
    for (const entry of evaluation.unsupported) {
      unsupportedCount++
      const reason = String(entry.reason ?? '')
      if (/parse error|circular reference/iu.test(reason)) {
        parseOrCircularCount++
        if (findings.length < maxFindings) {
          findings.push(finding(
            'FORMULA_INVALID',
            'block',
            `${entry.sheet}!${entry.ref} has a ${reason}: ${entry.formula}`,
            {
              sheet: entry.sheet, ref: entry.ref, formula: entry.formula, reason,
              hint: 'Correct the formula syntax or circular chain, then rerun the check.',
            },
          ))
        } else errorTruncated = true
      }
    }
  }
  let staleCount = 0
  for (const entry of (officeEvidence?.stale ?? evaluation.mismatch)) {
    staleCount++
    if (findings.length >= maxFindings) continue
    findings.push(finding(
      'STALE_FORMULA_CACHE',
      'warn',
      `${entry.sheet}!${entry.ref} stores ${JSON.stringify(entry.cached)} but the ${formulaEngine} engine computes ${JSON.stringify(entry.computed)}`,
      {
        sheet: entry.sheet, ref: entry.ref, formula: entry.formula, cached: entry.cached, computed: entry.computed,
        engine: formulaEngine, authoritative: formulaAuthoritative,
        hint: 'Open in Excel/WPS with fullCalcOnLoad or call xlsx_calc persist:true if the workbook should carry fresh cached results.',
      },
    ))
  }

  /* Data-quality signals from the profile. */
  let dataIssueCount = 0
  for (const sheet of profile.sheets) {
    for (const issue of sheet.issues ?? []) {
      dataIssueCount++
      if (findings.length >= maxFindings) continue
      const severity = issue.code === 'ERROR_VALUES' ? 'block' : 'warn'
      findings.push(finding(
        issue.code,
        severity,
        issue.message,
        {
          sheet: sheet.name,
          ...(severity === 'block' ? { gate: true } : { gate: false, advisory: true }),
          ...(issue.column === undefined ? {} : { column: issue.column }),
          ...(issue.header === undefined || issue.header === '' ? {} : { header: issue.header }),
          ...(issue.hint === undefined ? {} : { hint: issue.hint }),
        },
      ))
    }
  }

  /* Formula pattern consistency. */
  const consistency = formulaConsistencyFindings(
    workbook, profile, maxRows, Math.max(0, maxFindings - findings.length),
  )
  for (const entry of consistency.findings) findings.push({ ...entry, gate: false, advisory: true })

  /* Static layout and hard-coded overrides. */
  const layout = analysis.layout
  if (layout !== undefined && layout.issueTotal > 0) {
    findings.push(finding(
      'LAYOUT_RISK',
      'warn',
      `${layout.issueTotal} estimated layout issue(s) were found: ${Object.entries(layout.issueCounts ?? {}).map(([type, count]) => `${type}=${count}`).join(', ') || 'see layout details'}`,
      {
        gate: false,
        advisory: true,
        hint: 'Use xlsx_analyze include:["layout"] for exact cells, then autoFitRows/autoFitColumns or xlsx_visual for a rendered check.',
        issueCounts: layout.issueCounts ?? {},
      },
    ))
  }
  const hardcoded = analysis.hardcoded
  if (hardcoded !== undefined && (hardcoded.overridesCount > 0 || hardcoded.formulaConstantsCount > 0)) {
    findings.push(finding(
      'HARDCODED_VALUES',
      'warn',
      `${hardcoded.overridesCount} constant override(s) and ${hardcoded.formulaConstantsCount} formula(s) with embedded numeric constants need review`,
      {
        gate: false,
        advisory: true,
        hint: 'If a number is a policy input or documented assumption, move it to a labeled input cell or named range; otherwise replace it with a formula reference.',
        sampleOverrides: (hardcoded.overrides ?? []).slice(0, 5),
      },
    ))
  }
  const estimatedPages = layout?.totalPages
  if (estimatedPages !== undefined && estimatedPages > 50) {
    findings.push(finding(
      'PRINT_PAGINATION',
      'warn',
      `The estimated print plan spans ${estimatedPages} pages; review page setup before delivery`,
      {
        gate: false,
        advisory: true,
        estimatedPages,
        hint: 'Inspect xlsx_analyze include:["printPlan"]. For a tighter report, set an explicit printArea and pageSetup fitToWidth (usually fitToHeight:0), then re-check the estimated page count.',
      },
    ))
  }

  findings.sort((a, b) => (SEVERITY_RANK[a.severity] ?? 9) - (SEVERITY_RANK[b.severity] ?? 9))
  const counts = {
    block: findings.filter(item => item.severity === 'block').length,
    warn: findings.filter(item => item.severity === 'warn').length,
    info: findings.filter(item => item.severity === 'info').length,
  }
  const advisoryCount = findings.filter(item => item.gate === false).length
  const gatingWarnCount = findings.filter(item => item.severity === 'warn' && item.gate !== false).length
  const notChecked = []
  if (unsupportedCount > 0) {
    notChecked.push(`built-in formula coverage: ${unsupportedCount} formula(s) use unsupported functions or features; run xlsx_calc engine:"office" when the Host Office engine is available`)
  }
  if (!formulaAuthoritative && errorCount > 0) {
    notChecked.push(`built-in engine reported formula errors for ${errorCount} cell(s); the result is unconfirmed and must be checked with engine:"office" before treating it as authoritative`)
  }
  if (!formulaAuthoritative && evaluation.truncated) notChecked.push('formula evaluation hit the maxCells cap; some formulas were not evaluated')
  if (officeEvidence?.truncated === true) notChecked.push('Office formula evaluation hit the configured cell cap; some formulas were not checked')
  if (analysis.scope?.truncated) notChecked.push('static audit hit the maxCells cap; some cells were not analysed')
  if (profile.sheets.some(sheet => sheet.truncated)) notChecked.push('data profile hit maxRows/maxColumns; extend the limits or profile a smaller range for full coverage')
  if (layout !== undefined && layout.sheets.some(sheet => sheet.truncated)) notChecked.push('layout heuristic hit maxCells; some sheets were only partially checked')

  const checks = {
    formulaErrors: {
      ...checkFor(findings.filter(item => item.code === 'FORMULA_ERROR')),
      engine: formulaEngine,
      authoritative: formulaAuthoritative,
      evaluated: officeEvidence === undefined ? evaluation.checked : officeEvidence.checked,
      errorCount,
      truncated: errorTruncated || (formulaAuthoritative ? officeEvidence?.truncated === true : evaluation.truncated),
    },
    formulaValidity: {
      ...checkFor(findings.filter(item => item.code === 'FORMULA_INVALID')),
      parseOrCircularCount,
      engine: formulaEngine,
    },
    formulaCoverage: {
      status: (formulaAuthoritative
        ? (officeEvidence?.truncated === true ? 'not-checked' : 'pass')
        : (unsupportedCount === 0 && !evaluation.truncated ? 'pass' : 'not-checked')),
      engine: formulaEngine,
      authoritative: formulaAuthoritative,
      checked: officeEvidence === undefined ? evaluation.checked : officeEvidence.checked,
      calculated: officeEvidence === undefined ? evaluation.calculated.length : officeEvidence.checked,
      unsupported: unsupportedCount,
      unsupportedFunctions: formulaAuthoritative ? [] : (analysis.dependencies?.unsupportedFunctions ?? []),
    },
    formulaConsistency: {
      status: consistency.outlierCount === 0 ? 'pass' : 'warn',
      count: consistency.outlierCount,
      gating: false,
    },
    staleCachedValues: {
      status: staleCount === 0 ? 'pass' : 'warn',
      count: staleCount,
      engine: formulaEngine,
      gating: staleCount > 0,
    },
    dataQuality: {
      status: dataIssueCount === 0 ? 'pass' : (profile.sheets.some(sheet => (sheet.issues ?? []).some(issue => issue.code === 'ERROR_VALUES')) ? 'block' : 'warn'),
      count: dataIssueCount,
      gating: profile.sheets.some(sheet => (sheet.issues ?? []).some(issue => issue.code === 'ERROR_VALUES')),
    },
    layout: {
      status: layout === undefined ? 'not-checked' : (layout.issueTotal > 0 ? 'warn' : 'pass'),
      estimated: true,
      gating: false,
      issueCounts: layout?.issueCounts ?? {},
      issueTotal: layout?.issueTotal ?? 0,
    },
    hardcodedValues: {
      status: (hardcoded?.overridesCount ?? 0) > 0 || (hardcoded?.formulaConstantsCount ?? 0) > 0 ? 'warn' : 'pass',
      gating: false,
      overrides: hardcoded?.overridesCount ?? 0,
      formulaConstants: hardcoded?.formulaConstantsCount ?? 0,
    },
    printPlan: {
      status: estimatedPages === undefined ? 'not-checked' : (estimatedPages > 50 ? 'warn' : 'pass'),
      gating: false,
      estimated: true,
      pages: estimatedPages,
    },
  }
  const status = counts.block > 0 ? 'block' : (gatingWarnCount > 0 || notChecked.length > 0 ? 'warn' : 'pass')
  return {
    status,
    readyToDeliver: status === 'pass',
    summary: {
      ...counts,
      totalFindings: counts.block + counts.warn + counts.info,
      advisory: advisoryCount,
      gatingWarn: gatingWarnCount,
      notChecked: notChecked.length,
      formulasChecked: officeEvidence === undefined ? evaluation.checked : officeEvidence.checked,
      formulasUnsupported: unsupportedCount,
      formulaEngine,
      sheetsProfiled: profile.sheets.length,
    },
    checks,
    findings: findings.slice(0, maxFindings),
    findingsTruncated: findings.length > maxFindings || errorTruncated,
    notChecked,
    profile,
    analysis: {
      scope: analysis.scope,
      summary: analysis.summary,
    },
    notes: [
      'The delivery gate is read-only. "pass" means no blocking findings, no gating warnings and no mandatory checks left uncovered; advisory findings stay visible without vetoing delivery. It is not proof of business correctness.',
      'Formula errors are authoritative when engine is office; builtin results cover only the native evaluator subset.',
      'Layout findings are deterministic estimates. Render with xlsx_visual and inspect the image for typography, overlap, charts and print appearance.',
    ],
  }
}

export { formatRange }
