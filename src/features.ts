import type { ExcelEditorFeature, ExcelEditorLocale } from './runtime/types'

export type { ExcelEditorFeature, ExcelEditorLocale }

export interface FeatureSource {
  /** Package that provides the preset or plugin. */
  pkg: string
  /** Exported factory. Presets are called; plugins are registered. */
  exportName: string
  kind: 'preset' | 'plugin'
  /** Import path prefix for locale files, joined with `/<locale>`. */
  locales: string
  css: string
  /** Facade side-effect import that adds methods to `univerAPI`. */
  facade?: string
}

const preset = (name: string, exportName: string): FeatureSource => ({
  pkg: `@univerjs/preset-sheets-${name}`,
  exportName,
  kind: 'preset',
  locales: `@univerjs/preset-sheets-${name}/locales`,
  css: `@univerjs/preset-sheets-${name}/lib/index.css`,
})

export const coreFeature = preset('core', 'UniverSheetsCorePreset')

export const featureSources: Record<ExcelEditorFeature, FeatureSource> = {
  filter: preset('filter', 'UniverSheetsFilterPreset'),
  sort: preset('sort', 'UniverSheetsSortPreset'),
  findReplace: preset('find-replace', 'UniverSheetsFindReplacePreset'),
  dataValidation: preset('data-validation', 'UniverSheetsDataValidationPreset'),
  conditionalFormatting: preset('conditional-formatting', 'UniverSheetsConditionalFormattingPreset'),
  hyperlink: preset('hyper-link', 'UniverSheetsHyperLinkPreset'),
  note: preset('note', 'UniverSheetsNotePreset'),
  drawing: preset('drawing', 'UniverSheetsDrawingPreset'),
  table: preset('table', 'UniverSheetsTablePreset'),
  comment: preset('thread-comment', 'UniverSheetsThreadCommentPreset'),
  crosshair: {
    pkg: '@univerjs/sheets-crosshair-highlight',
    exportName: 'UniverSheetsCrosshairHighlightPlugin',
    kind: 'plugin',
    locales: '@univerjs/sheets-crosshair-highlight/locale',
    css: '@univerjs/sheets-crosshair-highlight/lib/index.css',
    facade: '@univerjs/sheets-crosshair-highlight/facade',
  },
}

export const defaultFeatures: Record<ExcelEditorFeature, boolean> = {
  filter: true,
  sort: true,
  findReplace: true,
  dataValidation: true,
  conditionalFormatting: true,
  hyperlink: false,
  note: false,
  drawing: false,
  table: false,
  comment: false,
  crosshair: false,
}

/** Univer's `LocaleType` values drop the hyphen: `en-US` -> `enUS`. */
export function univerLocaleKey(locale: ExcelEditorLocale) {
  return locale.replace('-', '')
}

/**
 * Univer's core stylesheet resets `scrollbar-color` and `scrollbar-width` on
 * every element. Scope that rule to editors so host scrollbars keep their style.
 */
export function scopeUniverGlobalCss(code: string) {
  return code.replace(
    /(^|\})(\s*)\*\s*\{(\s*scrollbar-color:\s*initial;\s*scrollbar-width:\s*initial;?\s*)\}/,
    '$1$2:where(.nee-editor, .nee-editor *) {$3}',
  )
}
