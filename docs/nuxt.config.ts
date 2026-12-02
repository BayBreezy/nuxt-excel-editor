// The browser tests start their own dev server. A separate build directory and
// Vite cache let it run next to `npm run dev` without sharing its lock or files.
const testBuild = process.env.NEE_DOCS_TEST_BUILD === '1'
const netlify = process.env.NETLIFY === 'true' || process.env.NITRO_PRESET === 'netlify'

export default defineNuxtConfig({
  ...(testBuild && {
    buildDir: '.nuxt-test',
    vite: { cacheDir: 'node_modules/.cache/vite-test' },
  }),
  // Off by default: Nuxt DevTools 4 bundles Vue DevTools 9 (a release candidate), while
  // vue-router 5 still uses Vue DevTools 8. Vite pre-bundles `@vue/devtools-kit` once, so
  // one side loses and the page renders blank. Set NUXT_DEVTOOLS=1 to try it again.
  devtools: { enabled: process.env.NUXT_DEVTOOLS === '1' && !testBuild },
  extends: ['@baybreezy/docd'],
  // The SVG favicon comes from the Docd logo config. These cover browsers without SVG icon support.
  app: {
    head: {
      link: [
        { rel: 'icon', href: '/favicon.ico', sizes: '32x32' },
        { rel: 'apple-touch-icon', href: '/apple-touch-icon.png' },
      ],
    },
  },
  modules: ['../src/module'],
  // Use the system fallbacks in Docd's font stacks for offline builds.
  fonts: {
    families: ['Geist', 'Geist Mono', 'Inter', 'Fira Code'].map((name) => ({ name, provider: 'none' as const })),
  },
  // Netlify sets URL to the site's primary address during builds.
  site: { name: 'Nuxt Excel Editor', url: process.env.NUXT_SITE_URL ?? process.env.URL },
  // MCP server at /mcp so coding agents can list and read these docs.
  mcp: {
    name: 'Nuxt Excel Editor',
    description: 'Documentation for @baybreezy/nuxt-excel-editor, a spreadsheet editor module for Nuxt.',
    instructions:
      'Use list-pages to find guides, API reference and examples for the @baybreezy/nuxt-excel-editor Nuxt module, then get-page to read one. The component is <NuxtExcelEditor>; module options live under `excelEditor` in nuxt.config.',
  },
  nitro: {
    // Pages are prerendered and served as static files. The server only runs
    // the MCP endpoint (/mcp) that lets coding agents search these docs.
    prerender: { crawlLinks: true, routes: ['/'] },
    // Nitro writes Netlify functions under its root (docs/), but Netlify reads
    // them from the repository root. Static files stay in docs/.output/public.
    ...(netlify && { output: { dir: '../.netlify/functions-internal', publicDir: '.output/public' } }),
  },
  // Every optional feature is on so the examples can show them.
  excelEditor: {
    features: { hyperlink: true, note: true, drawing: true, table: true, comment: true, crosshair: true },
  },
})
