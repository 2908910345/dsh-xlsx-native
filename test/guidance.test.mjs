import assert from 'node:assert/strict'
import {
  EXCEL_GUIDANCE,
  EXCEL_GUIDANCE_ORDER,
  EXCEL_GUIDANCE_SECTION,
  EXCEL_SKILL_DESCRIPTION,
  EXCEL_SKILL_NAME,
  registerExcelGuidance,
  registerExcelSkill,
} from '../src/guidance.js'

const skills = []
const skillDisposers = []
const skillCtx = {
  skills: {
    register(skill) {
      skills.push(skill)
      return () => { skillDisposers.push('disposed') }
    },
  },
}
const disposeSkill = registerExcelSkill(skillCtx)

assert.equal(typeof disposeSkill, 'function')
assert.equal(skills.length, 1)
const skill = skills[0]
assert.equal(skill.name, EXCEL_SKILL_NAME)
assert.equal(skill.name, 'office-xlsx')
assert.equal(skill.description, EXCEL_SKILL_DESCRIPTION)
assert.equal(skill.source, 'runtime')
assert.deepEqual(skill.invocation, { modelInvocable: true, userInvocable: true })
assert.match(skill.content, /xlsx_inspect/)
assert.match(skill.content, /xlsx_edit/)
assert.match(skill.content, /xlsx_convert/)
assert.match(skill.content, /openpyxl/)
assert.match(skill.content, /pandas/)
assert.match(skill.content, /xlsb/)
assert.match(skill.content, /office_render/)
assert.doesNotMatch(skill.content, /Use `openpyxl` and `pandas` unless/)
disposeSkill()
assert.equal(skillDisposers.length, 1)

// A context without the skill service must not throw or register anything.
assert.equal(typeof registerExcelSkill({}), 'function')

let section
let visible = true
let probed = []
const tools = {
  get(name, scope, toolSet) {
    probed.push({ name, scope, toolSet })
    return visible ? { name } : undefined
  },
}
const promptCtx = {
  systemPrompt: {
    section(value) {
      section = value
      return () => {}
    },
  },
}
const disposeGuidance = registerExcelGuidance(promptCtx, tools)

assert.equal(typeof disposeGuidance, 'function')
assert.equal(section.name, EXCEL_GUIDANCE_SECTION)
assert.equal(section.name, 'tool:xlsx-native')
assert.equal(section.order, EXCEL_GUIDANCE_ORDER)
assert.equal(section.text({ scope: undefined, toolSet: {} }), EXCEL_GUIDANCE)
assert.ok(section.text({ scope: undefined, toolSet: {} }).includes('Do not write Python'))
assert.ok(section.text({ scope: undefined, toolSet: {} }).includes('load_workspace_dependencies'))
assert.ok(section.text({ scope: undefined, toolSet: {} }).includes('office_render'))

visible = false
assert.equal(section.text({ scope: undefined, toolSet: {} }), '')
visible = true

// Without a tool set, visibility falls back to the registered definition.
section.text({ scope: 'agent-scope' })
assert.equal(probed.at(-1).name, 'xlsx_inspect')
assert.equal(probed.at(-1).scope, 'agent-scope')
assert.equal(probed.at(-1).toolSet, undefined)

// A context without the system-prompt service must also be harmless.
assert.equal(typeof registerExcelGuidance({}), 'function')

// The plugin entry wires both optional registrations through child fibers.
const { apply } = await import('../index.js')
const injected = []
const toolDefinitions = []
const injectedSkills = []
const injectedSections = []
const fakeCtx = {
  tools: {
    register(definition) {
      toolDefinitions.push(definition)
      return () => {}
    },
    get() {
      return { name: 'xlsx_inspect' }
    },
  },
  get() {
    return undefined
  },
  inject(services, callback) {
    injected.push(services)
    callback({
      skills: { register(def) { injectedSkills.push(def); return () => {} } },
      systemPrompt: { section(def) { injectedSections.push(def); return () => {} } },
    })
  },
}
const dispose = apply(fakeCtx, {})
assert.equal(toolDefinitions.length, 14)
assert.deepEqual(injected, [['skills'], ['systemPrompt']])
assert.equal(injectedSkills.length, 1)
assert.equal(injectedSkills[0].name, 'office-xlsx')
assert.equal(injectedSections.length, 1)
assert.equal(injectedSections[0].name, 'tool:xlsx-native')
assert.equal(typeof dispose, 'function')
dispose()

console.log('guidance ok')
