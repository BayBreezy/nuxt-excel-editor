import { defineConfig } from '@playwright/test'

export default defineConfig({
  testDir: './test/browser',
  use: { baseURL: 'http://127.0.0.1:3473' },
  webServer: {
    command: 'npm run dev -- --host 127.0.0.1 --port 3473',
    url: 'http://127.0.0.1:3473',
    timeout: 120_000,
    reuseExistingServer: false,
    env: { NUXT_TELEMETRY_DISABLED: '1', NEE_DOCS_TEST_BUILD: '1' },
  },
})
