/**
 * Plugin contract tests: the three ways this repository can be silently broken
 * as a DeepSeek Harness plugin — a frontmatter the registry cannot route on, a
 * provider that does not honour the registry contract, and a cited resource
 * that is not actually in the package.
 *
 * Run with `npm test`. No dependency install is required: the module
 * has no runtime dependencies, so the tests exercise exactly what ships.
 */

import assert from 'node:assert/strict'
import { existsSync, readFileSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { test } from 'node:test'
import { apply, parseSkill, PROVIDER_NAME, SKILL_NAME, SKILL_PATH, RESOURCE_BASE } from '../index.js'

const RESOURCE_DIR = RESOURCE_BASE.path
const read = (path) => readFileSync(path, 'utf8')

/** Collect the provider the plugin registers on a stub skill registry. */
function mount() {
  const providers = []
  apply({ skills: { registerProvider: (create) => providers.push(create({})) } })
  assert.equal(providers.length, 1, 'apply must register exactly one provider')
  return providers[0]
}

test('the skill body carries a name and a routable description', () => {
  const raw = read(SKILL_PATH)
  const parsed = parseSkill(raw, SKILL_PATH)
  assert.match(raw, new RegExp(`^name: ${SKILL_NAME}$`, 'm'))
  assert.ok(parsed.description.length > 40, 'description must be long enough to route on')
  assert.ok(!parsed.content.startsWith('---'), 'body must not include the frontmatter')
  assert.match(parsed.content, /^# /u, 'body starts at the first heading')
})

test('a missing description fails loudly instead of publishing an unroutable skill', () => {
  assert.throws(() => parseSkill('# no frontmatter\n', 'x/SKILL.md'), /no YAML frontmatter/u)
  assert.throws(() => parseSkill('---\nname: x\n---\nbody\n', 'x/SKILL.md'), /no description/u)
})

test('the provider lists one bundled candidate pointing at this package', async () => {
  const provider = mount()
  assert.equal(provider.name, PROVIDER_NAME)
  const listed = await provider.list({})
  assert.equal(listed.length, 1)
  const [entry] = listed
  assert.equal(entry.name, SKILL_NAME)
  assert.equal(entry.source, 'bundled')
  assert.equal(entry.rank, 600)
  assert.deepEqual(entry.invocation, { modelInvocable: true, userInvocable: true })
  assert.deepEqual(entry.resourceBase, { kind: 'directory', path: RESOURCE_DIR })
  assert.equal(entry.locator, SKILL_PATH)
})

test('the provider loads the instruction body for the listed candidate', async () => {
  const provider = mount()
  const [entry] = await provider.list({})
  const definition = await provider.get(entry, {})
  assert.equal(definition.name, SKILL_NAME)
  assert.equal(definition.provider, PROVIDER_NAME)
  assert.equal(definition.description, entry.description)
  assert.match(definition.content, /文种速判表/u)
  assert.match(definition.content, /references\/wenzhong-handbook\.md/u)
})

test('every resource the body cites is packaged', () => {
  const body = parseSkill(read(SKILL_PATH), SKILL_PATH).content
  const cited = [...body.matchAll(/`((?:references|templates|scripts|agents)\/[^`\s]+)`/gu)]
    .map((match) => match[1])
  assert.ok(cited.length >= 10, `expected the body to cite its resources, got ${cited.length}`)
  for (const relative of cited) {
    assert.ok(existsSync(join(RESOURCE_DIR, relative)), `missing cited resource: ${relative}`)
  }
})

test('the packaged references, templates and exporter are all present', () => {
  assert.deepEqual(readdirSync(join(RESOURCE_DIR, 'references')).sort(), [
    'argument-and-logic.md',
    'audience-and-scenario.md',
    'citations-and-notes.md',
    'craft-principles.md',
    'export-docx-notes.md',
    'format-gbt9704.md',
    'material-analysis.md',
    'negative-checklist.md',
    'policy-verification.md',
    'style-and-diction.md',
    'substantive-review.md',
    'wenzhong-handbook.md',
    'xingwen-rules.md',
  ])
  assert.equal(readdirSync(join(RESOURCE_DIR, 'templates')).length, 2)
  assert.match(read(join(RESOURCE_DIR, 'scripts', 'export_docx.py')), /from docx import/u)
  assert.match(read(join(RESOURCE_DIR, 'scripts', 'requirements.txt')), /python-docx/u)
})

test('package.json declares the bundle patch the plugin manager mounts', () => {
  const pkg = JSON.parse(read(join(RESOURCE_DIR, 'package.json')))
  assert.equal(pkg.name, SKILL_NAME)
  assert.equal(pkg.dsh.bundle.patch, './cordis.patch.yml')
  assert.ok(existsSync(join(RESOURCE_DIR, 'cordis.patch.yml')), 'the declared patch file must exist')
  const patch = read(join(RESOURCE_DIR, 'cordis.patch.yml'))
  assert.match(patch, new RegExp(`name: ${pkg.name}`, 'u'))
})

test('new and legacy DSH installers see the same compatibility range', () => {
  const pkg = JSON.parse(read(join(RESOURCE_DIR, 'package.json')))
  assert.equal(pkg.engines.dsh, '>=0.0.1-rc.1')
  assert.equal(pkg.engines.dsh, pkg.peerDependencies['@deepseek-ai/dsh-skill'])
})
