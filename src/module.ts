import {
  addComponent,
  addImports,
  addTemplate,
  addTypeTemplate,
  addVitePlugin,
  createResolver,
  defineNuxtModule,
} from '@nuxt/kit'

import {
  coreFeature,
  defaultFeatures,
  featureSources,
  scopeUniverGlobalCss,
  univerLocaleKey,
  type ExcelEditorFeature,
  type ExcelEditorLocale,
  type FeatureSource,
} from './features'
import type { EditorAppearance, EditorTheme } from './runtime/types'

export type * from './runtime/types'
export type { NuxtExcelEditorInstance } from './runtime/composables/useExcelEditor'
export type {
  UseExcelWorkbookOptions,
  UseExcelWorkbookReturn,
  ExcelStorage,
} from './runtime/composables/useExcelWorkbook'
export type { RecordsSnapshotOptions } from './runtime/records'
export type { FeatureOptions } from './runtime/presets'
export type { ExcelEditorFeature, ExcelEditorLocale } from './features'

export interface ModuleOptions {
  /**
   * Prefix for the registered component name.
   * @default 'Nuxt' (registers `<NuxtExcelEditor>`)
   */
  prefix: string
  /**
   * Inject the editor stylesheet. Set to `false` to ship your own styles; the
   * stylesheet is available at `@baybreezy/nuxt-excel-editor/style.css`.
   * @default true
   */
  css: boolean
  /** Default `theme` prop for every editor. @default 'auto' */
  theme: EditorTheme
  /** Default `appearance` prop for every editor. @default 'auto' */
  appearance: EditorAppearance
  /**
   * Univer UI languages to bundle. The first entry is the default `locale` prop.
   * @default ['en-US']
   */
  locales: ExcelEditorLocale[]
  /** Largest file the editor imports, in bytes. @default 33554432 (32 MiB) */
  maxFileSize: number
  /**
   * Scope Univer's global `* { scrollbar-* }` reset to editors so it cannot
   * restyle host scrollbars.
   * @default true
   */
  scopeUniverCss: boolean
  /**
   * Spreadsheet features to bundle. Disabled features are not imported.
   * `filter`, `sort`, `findReplace`, `dataValidation` and `conditionalFormatting`
   * are on by default.
   */
  features: Partial<Record<ExcelEditorFeature, boolean>>
}

export interface ExcelEditorPublicConfig {
  theme: EditorTheme
  appearance: EditorAppearance
  locale: ExcelEditorLocale
  maxFileSize: number
  features: ExcelEditorFeature[]
}

declare module '@nuxt/schema' {
  interface PublicRuntimeConfig {
    excelEditor: ExcelEditorPublicConfig
  }
}

function presetsTemplate(features: ExcelEditorFeature[], locales: ExcelEditorLocale[]) {
  const sources: [string, FeatureSource][] = [
    ['core', coreFeature],
    ...features.map((f) => [f, featureSources[f]] as [string, FeatureSource]),
  ]
  const lines: string[] = []
  const factories: string[] = []
  const plugins: string[] = []
  const localeEntries: string[] = []
  sources.forEach(([feature, source], index) => {
    const name = `${source.exportName} as feature${index}`
    lines.push(`import { ${name} } from ${JSON.stringify(source.pkg)}`)
    if (source.facade) lines.push(`import ${JSON.stringify(source.facade)}`)
    lines.push(`import ${JSON.stringify(source.css)}`)
    if (feature === 'core') return
    if (source.kind === 'preset')
      factories.push(`  ${JSON.stringify(feature)}: options => feature${index}(options?.[${JSON.stringify(feature)}]),`)
    else
      plugins.push(
        `  ${JSON.stringify(feature)}: options => [feature${index}, options?.[${JSON.stringify(feature)}] ?? {}],`,
      )
  })
  for (const locale of locales) {
    const imports = sources.map(([, source], index) => {
      const id = `locale_${univerLocaleKey(locale)}_${index}`
      lines.push(`import ${id} from ${JSON.stringify(`${source.locales}/${locale}`)}`)
      return id
    })
    localeEntries.push(`  ${JSON.stringify(univerLocaleKey(locale))}: [${imports.join(', ')}],`)
  }
  return `${lines.join('\n')}
export { feature0 as UniverSheetsCorePreset }
export const presetFactories = {
${factories.join('\n')}
}
export const pluginFactories = {
${plugins.join('\n')}
}
export const localeMessages = {
${localeEntries.join('\n')}
}
`
}

export default defineNuxtModule<ModuleOptions>({
  meta: {
    name: '@baybreezy/nuxt-excel-editor',
    configKey: 'excelEditor',
    compatibility: { nuxt: '>=3.13.0' },
  },
  defaults: {
    prefix: 'Nuxt',
    css: true,
    theme: 'auto',
    appearance: 'auto',
    locales: ['en-US'],
    maxFileSize: 32 * 1024 * 1024,
    scopeUniverCss: true,
    features: {},
  },
  setup(options, nuxt) {
    const { resolve } = createResolver(import.meta.url)
    const enabled = { ...defaultFeatures, ...options.features }
    const features = (Object.keys(enabled) as ExcelEditorFeature[]).filter((feature) => enabled[feature])
    const locales = options.locales.length ? [...new Set(options.locales)] : ['en-US' as const]

    nuxt.options.runtimeConfig.public.excelEditor = {
      theme: options.theme,
      appearance: options.appearance,
      locale: locales[0]!,
      maxFileSize: options.maxFileSize,
      features,
    }

    const presets = addTemplate({
      filename: 'nuxt-excel-editor/presets.mjs',
      getContents: () => presetsTemplate(features, locales),
      write: true,
    })
    nuxt.options.alias['#nuxt-excel-editor/presets'] = presets.dst
    addTypeTemplate({
      filename: 'types/nuxt-excel-editor-presets.d.ts',
      getContents: () => `declare module '#nuxt-excel-editor/presets' {
  export * from ${JSON.stringify(resolve('./runtime/presets'))}
}
`,
    })

    if (options.css) nuxt.options.css.push(resolve('./runtime/nuxt-excel-editor.css'))

    if (options.scopeUniverCss) {
      addVitePlugin({
        name: 'nuxt-excel-editor:scope-univer-css',
        enforce: 'pre',
        transform(code: string, id: string) {
          if (!/@univerjs[\\/]preset-sheets-core[\\/]lib[\\/]index\.css(?:\?|$)/.test(id)) return
          return { code: scopeUniverGlobalCss(code), map: null }
        },
      })
    }

    // The editor is lazy-loaded. Pre-bundle its entry points so opening it
    // for the first time cannot trigger a Vite page reload. Vite merges the
    // returned list into the app's own `optimizeDeps.include`.
    const sources = [coreFeature, ...features.map((feature) => featureSources[feature])]
    const prebundle = [
      ...new Set([
        '@univerjs/core',
        '@univerjs/engine-formula',
        '@univerjs/presets',
        ...sources.flatMap((source) => [
          source.pkg,
          ...(source.facade ? [source.facade] : []),
          ...locales.map((locale) => `${source.locales}/${locale}`),
        ]),
        'hucre',
        'hucre/csv',
        'hucre/xlsx',
      ]),
    ]
    addVitePlugin(
      {
        name: 'nuxt-excel-editor:prebundle',
        config: () => ({ optimizeDeps: { include: prebundle } }),
      },
      { server: false },
    )

    addComponent({
      name: `${options.prefix}ExcelEditor`,
      filePath: resolve('./runtime/ExcelEditor.vue'),
    })
    addImports([
      { name: 'useExcelWorkbook', from: resolve('./runtime/composables/useExcelWorkbook') },
      { name: 'useExcelEditor', from: resolve('./runtime/composables/useExcelEditor') },
      { name: 'recordsToSnapshot', from: resolve('./runtime/records') },
      { name: 'snapshotToRecords', from: resolve('./runtime/records') },
    ])
  },
})
