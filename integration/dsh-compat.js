// npm run test:dsh -- <current DSH app directory> [older registry directories...]
// Each directory supplies its own node_modules. No host packages ship with the plugin.
import assert from 'node:assert/strict'
import { createRequire } from 'node:module'
import { resolve } from 'node:path'
import * as plugin from '../index.js'
import manifest from '../package.json' with { type: 'json' }

const roots = process.argv.slice(2)
assert.ok(roots.length, 'Pass the DSH install directory containing node_modules')
const fromRoot = root => createRequire(resolve(root, 'package.json'))
const { evaluatePluginCompatibility } = fromRoot(roots[0])('@deepseek-ai/dsh-app-boot')
const legacy = { ...manifest }
delete legacy.engines

// The current installer prefers engines.dsh. Older installers only check peers.
for (const pkg of [manifest, legacy]) {
  assert.equal(evaluatePluginCompatibility(pkg), undefined)
  // Future versions exercise the installer's range check only, not the runtime API.
  for (const version of [
    '0.0.1-rc.1', '0.1.0-rc.6', '0.1.7-rc.2', '0.2.0-rc.1', '0.2.2-rc.5',
    '0.3.0-rc.2', '0.4.0-rc.1', '1.0.0', '2.0.0',
  ]) {
    assert.equal(evaluatePluginCompatibility(pkg, {}, version), undefined, version)
  }
  assert.ok(evaluatePluginCompatibility(pkg, {}, '0.0.1-rc.0'))
}

for (const root of roots) {
  const load = fromRoot(root)
  const { version } = load('@deepseek-ai/dsh-skill/package.json')
  const { Context } = load('@deepseek-ai/cordis')
  const { default: Registry, BUNDLED_SKILL_RANK } = load('@deepseek-ai/dsh-skill')
  assert.equal(evaluatePluginCompatibility(manifest, {}, version), undefined, version)
  assert.equal(plugin.BUNDLED_SKILL_RANK, BUNDLED_SKILL_RANK)
  const ctx = new Context()
  const registry = ctx.plugin(Registry)
  await registry
  try {
    const mounted = ctx.plugin(plugin)
    await mounted
    try {
      assert.deepEqual((await ctx.skills.list()).map(skill => skill.name), [plugin.name])
      const skill = await ctx.skills.get(plugin.name)
      assert.match(skill.content, /文种速判表/u)
      assert.deepEqual(skill.resourceBase, plugin.RESOURCE_BASE)
    } finally {
      await mounted.dispose()
    }
    assert.deepEqual(await ctx.skills.list(), [])
    console.log(`dsh-skill ${version} OK`)
  } finally {
    await registry.dispose()
  }
}
