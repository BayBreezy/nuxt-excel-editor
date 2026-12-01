// A plain consumer app that installs the packed module from npm's tarball.
// `CONSUMER_VARIANT=nuxt-ui` adds Nuxt UI and Tailwind, so the editor has to
// pick up Nuxt UI's tokens and lose to Tailwind utilities.
const nuxtUi = process.env.CONSUMER_VARIANT === 'nuxt-ui'

export default defineNuxtConfig({
  srcDir: 'app',
  modules: ['@baybreezy/nuxt-excel-editor', ...(nuxtUi ? ['@nuxt/ui'] : [])],
  css: nuxtUi ? ['~/assets/nuxt-ui.css'] : [],
  runtimeConfig: { public: { variant: nuxtUi ? 'nuxt-ui' : 'plain' } },
  devtools: { enabled: false },
  telemetry: false,
  compatibilityDate: '2025-07-15',
})
