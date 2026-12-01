// Type declarations for the `#nuxt-excel-editor/presets` template that the
// module generates from the enabled features and locales.
import type { UniverSheetsCorePreset as CorePreset } from '@univerjs/preset-sheets-core'
import type { IPreset, IPresetPlugin } from '@univerjs/presets'

import type { ExcelEditorFeature } from './types'

export type FeatureOptions = Partial<Record<ExcelEditorFeature, Record<string, unknown>>>

export declare const UniverSheetsCorePreset: typeof CorePreset
export declare const presetFactories: Partial<Record<ExcelEditorFeature, (options?: FeatureOptions) => IPreset>>
export declare const pluginFactories: Partial<Record<ExcelEditorFeature, (options?: FeatureOptions) => IPresetPlugin>>
export declare const localeMessages: Record<string, Record<string, unknown>[]>
