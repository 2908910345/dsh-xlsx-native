/**
 * dsh-xlsx-native — native OOXML read/edit tools for DeepSeek Harness.
 *
 * The plugin has no runtime npm dependencies. It imports only Node built-ins
 * and its own modules, registers fourteen model-facing tools on the Host
 * (inspect/read/profile/create/edit/job/calc/backup/batch/visual/audit/export/analyze/convert), one
 * `xlsx-rollback` slash command, and a workspace-visible state directory
 * (`.dsh-xlsx/`) for backups, the audit trail and visual baselines.
 *
 * When the Host carries the skill and system prompt services, it also shadows
 * the bundled `office-xlsx` skill with a runtime skill that routes Excel work
 * through these tools, and contributes a standing prompt section that prefers
 * them over Python. Both are optional services; the tool layer still loads
 * without them.
 *
 * `Config` adds a schema so Settings > Plugins can edit the live knobs. The
 * schema is built with the schemastery copy shipped with this DSH installation
 * (resolved from `DSH_INSTALL_DIR`); when that copy cannot be imported — plain
 * Node tests, an SDK embedding without the harness packages — the plugin loads
 * without a schema and keeps the same defaults.
 */

import path from 'node:path'
import { pathToFileURL } from 'node:url'
import { registerTools } from './src/tools.js'
import { registerExcelGuidance, registerExcelSkill } from './src/guidance.js'

export const name = 'xlsx-native'
export const inject = ['tools']

let Config
try {
  const z = await loadSchema()
  if (z !== undefined) {
    Config = z.object({
      backup: z.boolean().default(true).description('Create a backup before every write (写入前自动备份)').volatile(),
      backupDir: z.string().default('').description('Backup directory; empty means <workspace>/.dsh-xlsx/backups (空值表示工作区 .dsh-xlsx/backups)').volatile(),
      keepBackups: z.number().min(1).max(200).default(20).description('Newest backups kept per workbook (每个工作簿保留的备份数)').volatile(),
      backupMaxAgeDays: z.number().min(0).max(3650).default(14).description('Delete backups older than this many days (备份保留天数)').volatile(),
      maxFileBytes: z.number().min(1024).max(536870912).default(67108864).description('Refuse workbooks larger than this many bytes (最大工作簿字节数)').volatile(),
      locale: z.union([z.const('auto'), z.const('en'), z.const('zh')]).default('auto').description('Tool descriptions and error messages: auto, en or zh (工具与错误消息语言)').volatile(),
      audit: z.boolean().default(true).description('Append every committed change to .dsh-xlsx/audit.jsonl (记录审计日志)').volatile(),
      visualMode: z.union([z.const('off'), z.const('compare'), z.const('capture')]).default('compare').description('After an edit: compare the render with its baseline, capture a baseline, or skip (编辑后视觉校验模式)').volatile(),
      jobWaitMs: z.number().min(0).max(300000).default(15000).description('How long xlsx_edit waits before returning a background job id (等待超时后转后台任务的毫秒数)').volatile(),
    })
  }
} catch {
  // A missing schema must never prevent the tools from loading.
  Config = undefined
}

export { Config }

/**
 * Register the XLSX tools. Returning the disposer lets Cordis unload the
 * plugin cleanly with HMR.
 * @param {any} ctx
 * @param {any} [config]
 */
export function apply(ctx, config) {
  const disposeTools = registerTools(ctx, config)

  // Skills and the system prompt are optional: waiting for them in child
  // fibers keeps the tool layer usable on a Host that mounts neither.
  if (typeof ctx.inject === 'function') {
    ctx.inject(['skills'], child => {
      registerExcelSkill(child)
    })
    ctx.inject(['systemPrompt'], child => {
      registerExcelGuidance(child, ctx.tools)
    })
  } else {
    if (ctx.skills !== undefined) registerExcelSkill(ctx)
    if (ctx.systemPrompt !== undefined) registerExcelGuidance(ctx, ctx.tools)
  }

  return disposeTools
}

/**
 * Import the schemastery copy owned by this DSH installation.
 * @returns {Promise<any>}
 */
async function loadSchema() {
  const candidates = []
  const install = process.env.DSH_INSTALL_DIR
  if (typeof install === 'string' && install !== '') {
    // <app root>/dsh/node_modules/@deepseek-ai/dsh  ->  @deepseek-ai/schemastery
    candidates.push(path.resolve(install, '..', 'schemastery', 'lib', 'index.mjs'))
  }
  try {
    const resolved = import.meta.resolve?.('@deepseek-ai/schemastery')
    if (typeof resolved === 'string') candidates.push(resolved)
  } catch { /* not installed next to this package */ }
  for (const candidate of candidates) {
    try {
      const url = candidate.startsWith('file:') ? candidate : pathToFileURL(candidate).href
      const module = await import(url)
      const z = module.default ?? module
      if (typeof z?.object === 'function') return z
    } catch { /* try the next candidate */ }
  }
  return undefined
}
