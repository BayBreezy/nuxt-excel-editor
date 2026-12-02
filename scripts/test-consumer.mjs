#!/usr/bin/env node
/**
 * Install the packed module into a real Nuxt app, then typecheck, build and run
 * browser tests against the production server.
 *
 *   node scripts/test-consumer.mjs --nuxt 3 --variant plain
 *   node scripts/test-consumer.mjs --nuxt 4 --variant nuxt-ui
 *
 * --nuxt     npm version range for Nuxt (default: latest)
 * --variant  plain | nuxt-ui (default: plain)
 * --tarball  use an existing tarball instead of running `npm pack`
 *
 * Apps are built in $CONSUMER_WORKDIR (default: the OS temp folder).
 */
import { execFileSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const { values } = parseArgs({
  options: {
    nuxt: { type: 'string', default: 'latest' },
    variant: { type: 'string', default: 'plain' },
    tarball: { type: 'string' },
  },
})
if (!['plain', 'nuxt-ui'].includes(values.variant)) throw new Error(`Unknown variant "${values.variant}"`)

const npm = process.platform === 'win32' ? 'npm.cmd' : 'npm'
const npx = process.platform === 'win32' ? 'npx.cmd' : 'npx'
const run = (command, args, options = {}) => {
  console.log(`\n$ ${command} ${args.join(' ')}`)
  return execFileSync(command, args, { stdio: 'inherit', ...options })
}

// Outside the repo, so Node cannot fall back to the repo's own node_modules.
const cache = resolve(process.env.CONSUMER_WORKDIR ?? join(tmpdir(), 'nuxt-excel-editor-consumer'))
if (cache.startsWith(`${root}/`)) throw new Error('CONSUMER_WORKDIR must be outside the repository.')
mkdirSync(cache, { recursive: true })

let tarball = values.tarball && resolve(values.tarball)
if (!tarball) {
  // Build first, then pack into an empty folder and pick the tarball up from disk.
  // Lifecycle scripts (husky) print to stdout on some npm versions, so the JSON report is unreliable.
  run(npm, ['run', 'prepack'], { cwd: root })
  const packDir = mkdtempSync(join(cache, 'pack-'))
  run(npm, ['pack', '--ignore-scripts', '--pack-destination', packDir], { cwd: root })
  const [file] = readdirSync(packDir).filter((name) => name.endsWith('.tgz'))
  if (!file) throw new Error('npm pack did not produce a tarball.')
  tarball = join(packDir, file)
}
if (!existsSync(tarball)) throw new Error(`Tarball not found: ${tarball}`)

const dir = join(cache, `nuxt-${values.nuxt}-${values.variant}`.replace(/[^\w.-]/g, '_'))
rmSync(dir, { recursive: true, force: true })
cpSync(join(root, 'test/consumer/fixture'), dir, { recursive: true })

const dependencies = {
  nuxt: values.nuxt,
  '@baybreezy/nuxt-excel-editor': `file:${tarball}`,
  vue: '^3.5.0',
  // Nuxt UI 4 needs Nuxt 4.1+; Nuxt 3 apps use Nuxt UI 3.
  ...(values.variant === 'nuxt-ui' && {
    '@nuxt/ui': /^[~^]?3(?:\.|$)/.test(values.nuxt) ? '^3' : 'latest',
    tailwindcss: '^4',
  }),
}
writeFileSync(
  join(dir, 'package.json'),
  `${JSON.stringify({ name: 'consumer', private: true, type: 'module', dependencies, devDependencies: { typescript: '^5.9.3', 'vue-tsc': '^3.0.0' } }, null, 2)}\n`,
)

const env = { ...process.env, CONSUMER_VARIANT: values.variant, NUXT_TELEMETRY_DISABLED: '1' }
// Installing resolves the newest releases from the live registry, which can briefly fail
// right after a publish (missing tarballs, partial metadata). Retry before giving up.
for (let attempt = 1; ; attempt++) {
  try {
    run(npm, ['install', '--no-audit', '--no-fund', '--loglevel=error'], { cwd: dir, env })
    break
  } catch (error) {
    if (attempt === 3) throw error
    console.log(`\nnpm install failed (attempt ${attempt} of 3), retrying in ${attempt * 15}s`)
    rmSync(join(dir, 'node_modules'), { recursive: true, force: true })
    execFileSync('node', ['-e', `setTimeout(() => {}, ${attempt * 15_000})`])
  }
}
run(npm, ['ls', ...Object.keys(dependencies), '--depth=0'], { cwd: dir, env })
run(npx, ['nuxt', 'typecheck'], { cwd: dir, env })
run(npx, ['nuxt', 'build'], { cwd: dir, env })
run(npx, ['playwright', 'test', '-c', 'test/consumer/playwright.config.ts'], {
  cwd: root,
  env: { ...env, CONSUMER_DIR: dir },
})
