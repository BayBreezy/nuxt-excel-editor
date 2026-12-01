import { defineConfig } from '@playwright/test'

const dir = process.env.CONSUMER_DIR
if (!dir) throw new Error('Run this through scripts/test-consumer.mjs, which sets CONSUMER_DIR.')
const port = Number(process.env.CONSUMER_PORT ?? 3490)

export default defineConfig({
  testDir: '.',
  testMatch: 'consumer.spec.ts',
  use: { baseURL: `http://127.0.0.1:${port}` },
  webServer: {
    command: 'node .output/server/index.mjs',
    cwd: dir,
    url: `http://127.0.0.1:${port}`,
    env: { PORT: String(port), HOST: '127.0.0.1', NITRO_PORT: String(port), NITRO_HOST: '127.0.0.1' },
    timeout: 60_000,
  },
})
