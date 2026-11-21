/**
 * DeepSeek Harness skill provider for `wow-gongwen-writing`.
 *
 * The repository root *is* the agent skill: `SKILL.md` carries the name and
 * description frontmatter plus the instruction body, and the body reaches
 * `references/`, `templates/`, `scripts/` and `agents/` by relative path. This
 * module registers that folder with the host skill registry and loads the body
 * on demand, so installing the plugin puts 公文写作 in the agent's skill
 * catalog without copying anything into `~/.dsh/skills`.
 *
 * There is no build step and no runtime dependency — the module imports Node
 * builtins only, which is what lets `dsh plugin add` install it from git
 * without an install-script approval. It reads files from its own package
 * directory and nothing else: no network, no telemetry, no state on disk.
 *
 * @module wow-gongwen-writing
 */

import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

/** Skill identifier; also the name the catalog and the `/`-gesture use. */
const SKILL_NAME = 'wow-gongwen-writing'
/** Provider identity recorded on every candidate and definition. */
const PROVIDER_NAME = 'wow-gongwen-writing'
/**
 * Precedence rank for packaged skill providers. Mirrors `BUNDLED_SKILL_RANK`
 * in `@deepseek-ai/dsh-skill` (600), repeated here so this package needs no
 * runtime dependency on the harness packages.
 */
const BUNDLED_SKILL_RANK = 600
/** Absolute package folder, which is also the skill's resource base. */
const RESOURCE_DIR = fileURLToPath(new URL('./', import.meta.url)).replace(/[\\/]+$/u, '')
/** Absolute path of the instruction body. */
const SKILL_PATH = join(RESOURCE_DIR, 'SKILL.md')
/** Base handed to consumers so `references/...` resolves against this package. */
const RESOURCE_BASE = { kind: 'directory', path: RESOURCE_DIR }
/** Both the model and the user may invoke this skill. */
const INVOCATION = { modelInvocable: true, userInvocable: true }

/**
 * Split a skill file into its frontmatter description and instruction body.
 *
 * Only top-level scalar keys are read: the body is what the model sees, the
 * description is what routing sees. A missing frontmatter or description is an
 * authoring error worth failing loudly, because the registry would otherwise
 * publish an unroutable skill.
 *
 * @param raw - complete `SKILL.md` text.
 * @param path - file path used in diagnostics.
 * @returns the frontmatter description and the body after the frontmatter.
 */
export function parseSkill(raw, path) {
  const match = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/u.exec(raw)
  if (match === null || match[1] === undefined) {
    throw new Error(`wow-gongwen-writing: ${path} has no YAML frontmatter`)
  }
  const line = /^description:[ \t]*(.+)$/mu.exec(match[1])
  if (line === null || line[1] === undefined) {
    throw new Error(`wow-gongwen-writing: ${path} has no description in its frontmatter`)
  }
  const quoted = /^(['"])([\s\S]*)\1$/u.exec(line[1].trim())
  const description = (quoted?.[2] ?? line[1]).trim()
  if (description.length === 0) {
    throw new Error(`wow-gongwen-writing: ${path} has an empty description`)
  }
  return { description, content: raw.slice(match[0].length).trim() }
}

/**
 * Build the candidate the registry merges into its catalog.
 *
 * @param description - routing text read from the skill frontmatter.
 * @returns one bundled-skill candidate pointing at this package.
 */
function candidate(description) {
  return {
    name: SKILL_NAME,
    description,
    invocation: INVOCATION,
    provider: PROVIDER_NAME,
    source: 'bundled',
    rank: BUNDLED_SKILL_RANK,
    resourceBase: RESOURCE_BASE,
    locator: SKILL_PATH,
    path: SKILL_PATH,
  }
}

/** The provider this package contributes to `ctx.skills`. */
const provider = {
  name: PROVIDER_NAME,
  /**
   * List the packaged skill.
   * @param options - lookup options; only `signal` is honoured.
   * @returns the single candidate this package owns.
   */
  async list(options) {
    const raw = await readFile(SKILL_PATH, { encoding: 'utf8', signal: options?.signal })
    return [candidate(parseSkill(raw, SKILL_PATH).description)]
  },
  /**
   * Load the instruction body for a listed candidate.
   * @param _candidate - the candidate previously returned by `list`.
   * @param options - lookup options; only `signal` is honoured.
   * @returns the complete skill definition, body without frontmatter.
   */
  async get(_candidate, options) {
    const raw = await readFile(SKILL_PATH, { encoding: 'utf8', signal: options?.signal })
    const { description, content } = parseSkill(raw, SKILL_PATH)
    return {
      name: SKILL_NAME,
      description,
      invocation: INVOCATION,
      provider: PROVIDER_NAME,
      source: 'bundled',
      resourceBase: RESOURCE_BASE,
      content,
      path: SKILL_PATH,
    }
  },
}

/** Cordis plugin name. */
export const name = 'wow-gongwen-writing'

/** Service this plugin needs before it mounts. */
export const inject = ['skills']

/**
 * Register the bundled skill provider.
 * @param ctx - host context carrying the skill registry.
 */
export function apply(ctx) {
  ctx.skills.registerProvider(() => provider)
}

export { SKILL_NAME, PROVIDER_NAME, BUNDLED_SKILL_RANK, SKILL_PATH, RESOURCE_BASE }
