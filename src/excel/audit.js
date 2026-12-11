/**
 * Operation audit trail.
 *
 * Every committed mutation appends one JSON line to
 * `<cwd>/.dsh-xlsx/audit.jsonl`: who ran it (session, agent, OS user), when,
 * which file, which cells changed (bounded sample), the version before/after,
 * the backup that can restore the previous version, and the exact recovery
 * call. The file rotates to `audit-<date>.jsonl` above 8 MiB so it never grows
 * without bound.
 */

import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { auditFile, stateDirectory } from './workspace.js'

const ROTATE_BYTES = 8 * 1024 * 1024
const MAX_CELL_SAMPLES = 60

/**
 * The actor behind one tool call, as far as it is knowable.
 * @param {{agent?: any, session?: any}} [exec]
 */
export function actorOf(exec) {
  const session = exec?.session ?? exec?.agent?.session
  const agent = exec?.agent
  /** @type {{sessionId?: string, agentId?: string, agentName?: string, user: string}} */
  const actor = { user: safeUserName() }
  if (session?.id !== undefined) actor.sessionId = String(session.id)
  if (agent?.id !== undefined) actor.agentId = String(agent.id)
  const name = agent?.name ?? agent?.preset ?? agent?.agentPreset
  if (typeof name === 'string' && name !== '') actor.agentName = name
  return actor
}

function safeUserName() {
  try {
    return os.userInfo().username
  } catch {
    return 'unknown'
  }
}

/**
 * Append one audit record. Never throws: auditing must not fail an edit that
 * already committed.
 * @param {string} cwd
 * @param {Record<string, unknown>} record
 */
export async function appendAudit(cwd, record) {
  const target = auditFile(cwd)
  try {
    await fs.mkdir(stateDirectory(cwd), { recursive: true })
    await rotateIfNeeded(target)
    const line = `${JSON.stringify({ ts: new Date().toISOString(), ...record })}\n`
    await fs.appendFile(target, line, 'utf8')
  } catch {
    // An unavailable audit directory (read-only workspace) must not mask the
    // edit result; the tool still reports the committed change.
  }
}

async function rotateIfNeeded(target) {
  try {
    const stat = await fs.stat(target)
    if (stat.size < ROTATE_BYTES) return
    const stamp = new Date().toISOString().slice(0, 10)
    await fs.rename(target, path.join(path.dirname(target), `audit-${stamp}-${Date.now()}.jsonl`))
  } catch { /* no existing file */ }
}

/**
 * Read the audit trail newest-first, applying bounded filters.
 * @param {string} cwd
 * @param {{path?: string, sessionId?: string, tool?: string, since?: string, limit?: number}} [filter]
 */
export async function readAudit(cwd, filter = {}) {
  const directory = stateDirectory(cwd)
  /** @type {string[]} */
  let names
  try {
    names = await fs.readdir(directory)
  } catch {
    return { entries: [], total: 0, file: auditFile(cwd) }
  }
  const files = names.filter(name => name === 'audit.jsonl' || /^audit-.*\.jsonl$/u.test(name))
  /** @type {any[]} */
  const entries = []
  for (const name of files) {
    let text
    try {
      text = await fs.readFile(path.join(directory, name), 'utf8')
    } catch {
      continue
    }
    for (const line of text.split('\n')) {
      if (line.trim() === '') continue
      try {
        entries.push(JSON.parse(line))
      } catch { /* a torn tail line after a crash */ }
    }
  }
  const ordered = entries.map((entry, index) => ({ entry, index }))
  ordered.sort((a, b) => {
    const byTime = String(b.entry.ts ?? '').localeCompare(String(a.entry.ts ?? ''))
    return byTime !== 0 ? byTime : b.index - a.index
  })
  entries.length = 0
  for (const item of ordered) entries.push(item.entry)
  const normalizedPath = value => (process.platform === 'win32' ? String(value).toLowerCase() : String(value))
  const wanted = filter.path === undefined ? undefined : normalizedPath(path.resolve(cwd, filter.path))
  const matched = entries.filter(entry => {
    if (wanted !== undefined && normalizedPath(entry.path ?? '') !== wanted) return false
    if (filter.sessionId !== undefined && entry.actor?.sessionId !== filter.sessionId) return false
    if (filter.tool !== undefined && entry.tool !== filter.tool) return false
    if (filter.since !== undefined && String(entry.ts ?? '') < filter.since) return false
    return true
  })
  const limit = Math.min(Math.max(Number(filter.limit ?? 50), 1), 500)
  return {
    entries: matched.slice(0, limit),
    total: matched.length,
    file: auditFile(cwd),
  }
}

/**
 * Build the audit record for one committed edit.
 * @param {{tool: string, actor: Record<string, unknown>, filePath: string, result: any, extra?: Record<string, unknown>}} input
 */
export function editAuditRecord(input) {
  const { tool, actor, filePath, result } = input
  const diff = Array.isArray(result?.diff) ? result.diff : []
  const cells = diff.slice(0, MAX_CELL_SAMPLES).map(entry => ({
    sheet: entry.sheet,
    ref: entry.ref,
    from: entry.from,
    to: entry.to,
  }))
  return {
    tool,
    actor,
    path: filePath,
    version: result?.version,
    previousVersion: result?.previousVersion ?? input.extra?.previousVersion,
    changes: result?.changes,
    cells,
    cellsTruncated: Math.max(0, (result?.changes?.cells ?? 0) - cells.length),
    backup: result?.backup ?? null,
    restore: result?.backup === null || result?.backup === undefined
      ? null
      : { tool: 'xlsx_backup', action: 'restore', path: filePath, backup: path.basename(String(result.backup)) },
    convertedFrom: input.extra?.convertedFrom,
    savedAs: input.extra?.savedAs,
    dryRun: result?.dryRun === true,
  }
}
