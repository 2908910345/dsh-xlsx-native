/**
 * DSH sandbox and approval alignment.
 *
 * The plugin writes through Node's filesystem, so it cannot rely on the tool
 * executor to confine it. Instead it asks the Host's `sandboxPolicy` service
 * for the effective mode of the calling Session and refuses writes outside the
 * allowed roots, or routes them through the approval channel, exactly like the
 * built-in file tools do:
 *
 * - `danger-full-access` — no extra checks.
 * - `workspace-write` — writes inside the workspace root, an extra writable
 *   root or a Session-registered root are allowed; anything else asks the user
 *   once through `ctx.approval`.
 * - `read-only` — every write is refused.
 *
 * When the profile has no sandbox service (SDK embeddings, tests) the plugin
 * keeps its historical behaviour and allows the write.
 */

import path from 'node:path'
import { XlsxError } from './errors.js'

/**
 * True when `target` is the same as, or below, `root`.
 * @param {string} root
 * @param {string} target
 */
export function containsPath(root, target) {
  const normalizedRoot = path.resolve(root)
  const normalizedTarget = path.resolve(target)
  if (process.platform === 'win32') {
    const a = normalizedRoot.toLowerCase()
    const b = normalizedTarget.toLowerCase()
    if (a === b) return true
    return b.startsWith(a.endsWith(path.sep) ? a : `${a}${path.sep}`)
  }
  if (normalizedRoot === normalizedTarget) return true
  return normalizedTarget.startsWith(normalizedRoot.endsWith(path.sep) ? normalizedRoot : `${normalizedRoot}${path.sep}`)
}

/** @param {any} ctx */
export function sandboxPolicyOf(ctx) {
  const service = ctx?.get?.('sandboxPolicy')
  return typeof service?.resolve === 'function' ? service : undefined
}

/**
 * Resolve the effective policy for a tool call, if the Host exposes one.
 * @param {any} ctx
 * @param {{agent?: any, session?: any}} exec
 * @returns {{mode: string, workspaceRoot: string, additionalWritableRoots?: readonly string[]} | undefined}
 */
export function effectivePolicy(ctx, exec) {
  const service = sandboxPolicyOf(ctx)
  if (service === undefined) return undefined
  const session = exec?.session ?? exec?.agent?.session
  try {
    return service.resolve(session === undefined ? {} : { session })
  } catch (error) {
    // Fail closed: an unresolvable policy must not silently allow a write.
    throw new XlsxError('SANDBOX_DENIED', `cannot resolve the sandbox policy for this session: ${error instanceof Error ? error.message : String(error)}`, {
      cause: error,
      hint: 'Check the session working directory, then retry.',
      retryable: false,
      zh: `无法解析当前会话的沙箱策略：${error instanceof Error ? error.message : String(error)}`,
      zhHint: '检查会话工作目录后重试。',
    })
  }
}

/**
 * Decide whether writing `filePath` is allowed, asking for approval when the
 * policy requires it. Throws `SANDBOX_DENIED` / `APPROVAL_REQUIRED` otherwise.
 * @param {any} ctx
 * @param {{agent?: any, session?: any, callId?: string, name?: string, signal?: AbortSignal}} exec
 * @param {string} filePath
 * @param {{reason?: string}} [options]
 */
export async function authorizeWrite(ctx, exec, filePath, options = {}) {
  const policy = effectivePolicy(ctx, exec)
  if (policy === undefined) return
  const mode = policy.mode
  if (mode === 'danger-full-access') return
  if (mode === 'read-only') {
    throw new XlsxError('SANDBOX_DENIED', `the session is in read-only sandbox mode; refusing to write "${filePath}"`, {
      hint: 'Switch the session to workspace-write (or ask the user to) and retry.',
      retryable: false,
      zh: `当前会话处于只读沙箱模式，拒绝写入 "${filePath}"`,
      zhHint: '把会话切换为 workspace-write（或请用户切换）后重试。',
    })
  }
  // workspace-write: allowed inside the workspace or a registered extra root.
  const roots = [policy.workspaceRoot, ...(policy.additionalWritableRoots ?? [])].filter(root => typeof root === 'string')
  if (roots.some(root => containsPath(root, filePath))) return

  const approval = ctx?.get?.('approval')
  if (typeof approval?.request !== 'function' || exec?.agent === undefined || exec?.callId === undefined) {
    throw new XlsxError('APPROVAL_REQUIRED', `writing "${filePath}" outside the workspace requires user approval, but the approval channel is unavailable`, {
      hint: 'Write inside the session workspace, or enable workspace-write with approvals.',
      retryable: false,
      zh: `写入工作区外的 "${filePath}" 需要用户批准，但审批通道不可用`,
      zhHint: '请写入会话工作区，或启用 workspace-write 与审批。',
    })
  }
  let outcome
  try {
    outcome = await approval.request({
      agent: exec.agent,
      toolName: exec.name ?? 'xlsx_edit',
      callId: exec.callId,
      reason: options.reason ?? `Write "${filePath}" outside the workspace`,
      signal: exec.signal,
    })
  } catch (error) {
    throw new XlsxError('APPROVAL_REQUIRED', `cannot ask for approval to write "${filePath}": ${error instanceof Error ? error.message : String(error)}`, {
      cause: error,
      hint: 'Retry from inside an active turn, or write inside the workspace.',
      retryable: true,
      zh: `无法为写入 "${filePath}" 申请审批：${error instanceof Error ? error.message : String(error)}`,
      zhHint: '在活动回合内重试，或写入工作区内。',
    })
  }
  if (outcome === 'allowed-once') return
  const reasonText = outcome === 'rejected' ? 'the user rejected the write' : outcome === 'cancelled' ? 'the approval was cancelled' : 'approval is unavailable'
  throw new XlsxError('SANDBOX_DENIED', `writing "${filePath}" was not approved: ${reasonText}`, {
    hint: 'Write inside the session workspace, or ask the user to approve.',
    retryable: false,
    zh: `写入 "${filePath}" 未获批准：${outcome === 'rejected' ? '用户拒绝' : outcome === 'cancelled' ? '审批被取消' : '审批不可用'}`,
    zhHint: '写入会话工作区，或请用户批准。',
  })
}
