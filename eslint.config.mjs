import { createConfigForNuxt } from '@nuxt/eslint-config/flat'
import prettier from 'eslint-config-prettier'

export default createConfigForNuxt({
  // Prettier owns formatting.
  features: { tooling: true, stylistic: false },
  dirs: { src: ['./docs/app'] },
})
  .append({
    ignores: [
      'dist',
      'docs/.nuxt',
      'docs/.nuxt-test',
      'docs/.output',
      'docs/.data',
      'test-results',
      'playwright-report',
    ],
  })
  .append(prettier)
  .append({
    rules: {
      // Optional props are undefined on purpose: undefined means "use the module default".
      'vue/require-default-prop': 'off',
    },
  })
