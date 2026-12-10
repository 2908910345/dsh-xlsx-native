/**
 * dsh-xlsx-native — native OOXML read/edit tools for DeepSeek Harness.
 *
 * The plugin has no runtime npm dependencies. It imports only Node built-ins
 * and its own modules, registers four model-facing tools on the Host, and
 * preserves every package part it does not intentionally edit.
 */

import { registerTools } from './src/tools.js'

export const name = 'xlsx-native'
export const inject = ['tools']

/**
 * Register the XLSX tools. Returning the disposer lets Cordis unload the
 * plugin cleanly with HMR.
 * @param {any} ctx
 * @param {any} [config]
 */
export function apply(ctx, config) {
  return registerTools(ctx, config)
}
