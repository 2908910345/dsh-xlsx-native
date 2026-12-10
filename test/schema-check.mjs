import path from 'node:path'
import { pathToFileURL } from 'node:url'
import { registerTools } from '../src/tools.js'

const packageRoot = path.join(process.env.DSH_INSTALL_DIR, '..', 'dsh-tools')
const toolsModule = await import(pathToFileURL(path.join(packageRoot, 'lib', 'index.js')).href)
const { assertSupportedJsonSchema } = toolsModule

const definitions = []
const ctx = { tools: { register(definition) { definitions.push(definition); return () => {} } }, get() { return undefined } }
registerTools(ctx, {})
for (const tool of definitions) {
  assertSupportedJsonSchema(tool.parameters)
  assertSupportedJsonSchema(tool.output.schema)
  console.log('schema ok:', tool.name)
}
