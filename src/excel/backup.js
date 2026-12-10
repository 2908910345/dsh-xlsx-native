/**
 * Backup and restore.
 *
 * Backups live outside the user's folders by default
 * (`<tmp>/dsh-xlsx/backups/<file-hash>/`), keep the newest 20 copies for 14
 * days, and are written with the same atomic publication as the workbook.
 */

import { createHash } from 'node:crypto'
import { promises as fs } from 'node:fs'
import path from 'node:path'
import { backupRoot, writeFileAtomic } from './fsutil.js'
import { fail } from './errors.js'

const DEFAULT_KEEP = 20
const DEFAULT_MAX_AGE_DAYS = 14

function backupDirectory(filePath, options) {
  const identity = process.platform === 'win32' ? path.resolve(filePath).toLowerCase() : path.resolve(filePath)
  const key = createHash('sha256').update(identity).digest('hex').slice(0, 16)
  return path.join(backupRoot(options.backupDir), key)
}

function stamp(date = new Date()) {
  const pad = value => String(value).padStart(2, '0')
  return `${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}-${pad(date.getHours())}${pad(date.getMinutes())}${pad(date.getSeconds())}`
}

/**
 * Create one backup copy.
 * @param {string} filePath
 * @param {Buffer} bytes
 * @param {{version?: string, backupDir?: string, keep?: number, maxAgeDays?: number}} options
 * @returns {Promise<{path: string, id: string, version: string, bytes: number, createdAt: string}>}
 */
export async function createBackup(filePath, bytes, options = {}) {
  const directory = backupDirectory(filePath, options)
  await fs.mkdir(directory, { recursive: true })
  const extension = path.extname(filePath) || '.xlsx'
  const stem = path.basename(filePath, extension)
  const version = options.version ?? createHash('sha256').update(bytes).digest('hex').slice(0, 16)
  const name = `${stem}.${stamp()}.${version}.bak${extension}`
  const destination = path.join(directory, name)
  await writeFileAtomic(destination, bytes)
  await prune(directory, options.keep ?? DEFAULT_KEEP, options.maxAgeDays ?? DEFAULT_MAX_AGE_DAYS)
  return {
    path: destination,
    id: name,
    version,
    bytes: bytes.length,
    createdAt: new Date().toISOString(),
  }
}

/** Remove a backup created for a failed write so failures leave no artifact. */
export async function removeBackup(backupPath) {
  if (backupPath === undefined) return
  await fs.unlink(backupPath).catch(() => {})
}

async function prune(directory, keep, maxAgeDays) {
  let entries
  try {
    entries = await fs.readdir(directory)
  } catch {
    return
  }
  const records = []
  for (const name of entries) {
    if (!name.endsWith('.bak.xlsx') && !name.endsWith('.bak.xlsm') && !name.endsWith('.bak.xltx') && !name.endsWith('.bak.xltm')) continue
    const full = path.join(directory, name)
    try {
      const stat = await fs.stat(full)
      records.push({ full, mtime: stat.mtimeMs })
    } catch { /* ignore a disappearing file */ }
  }
  records.sort((a, b) => b.mtime - a.mtime)
  const cutoff = Date.now() - maxAgeDays * 86_400_000
  for (let index = 0; index < records.length; index++) {
    if (index >= keep || records[index].mtime < cutoff) {
      await fs.unlink(records[index].full).catch(() => {})
    }
  }
}

/**
 * List backups for one workbook, newest first.
 * @param {string} filePath
 * @param {{backupDir?: string}} options
 */
export async function listBackups(filePath, options = {}) {
  const directory = backupDirectory(filePath, options)
  let entries
  try {
    entries = await fs.readdir(directory)
  } catch {
    return []
  }
  const records = []
  for (const name of entries) {
    if (!/\.bak\.(xlsx|xlsm|xltx|xltm)$/iu.test(name)) continue
    const full = path.join(directory, name)
    let stat
    try { stat = await fs.stat(full) } catch { continue }
    const match = /\.([0-9a-f]{16})\.bak\.[^.]+$/u.exec(name)
    records.push({
      id: name,
      path: full,
      bytes: stat.size,
      createdAt: stat.mtime.toISOString(),
      version: match?.[1],
    })
  }
  records.sort((a, b) => b.createdAt.localeCompare(a.createdAt))
  return records
}

/** Resolve a backup identifier (full path or basename) for a workbook. */
export async function resolveBackup(filePath, identifier, options = {}) {
  const text = String(identifier ?? '').trim()
  if (text.length === 0) fail('BACKUP_NOT_FOUND', 'backup must be a backup id or absolute path')
  if (path.isAbsolute(text)) {
    try {
      const stat = await fs.stat(text)
      if (!stat.isFile()) fail('BACKUP_NOT_FOUND', `backup "${text}" is not a regular file`)
      return text
    } catch (error) {
      if (error instanceof Error && error.code === 'ENOENT') fail('BACKUP_NOT_FOUND', `backup "${text}" does not exist`)
      throw error
    }
  }
  const directory = backupDirectory(filePath, options)
  const candidate = path.join(directory, text)
  try {
    const stat = await fs.stat(candidate)
    if (stat.isFile()) return candidate
  } catch { /* fall through */ }
  fail('BACKUP_NOT_FOUND', `backup "${text}" does not exist for this workbook; call xlsx_backup with action="list"`)
}

/** Read one backup's bytes with a size bound. */
export async function readBackup(backupPath, maxBytes) {
  const stat = await fs.stat(backupPath)
  if (stat.size > maxBytes) fail('FILE_TOO_LARGE', `backup is ${stat.size} bytes; the configured limit is ${maxBytes} bytes`)
  return fs.readFile(backupPath)
}
