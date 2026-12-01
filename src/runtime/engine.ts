import {
  IContextService,
  InterceptorEffectEnum,
  IUniverInstanceService,
  UniverInstanceType,
  type LocaleType,
  type Nullable,
  type Univer,
  type Workbook,
} from '@univerjs/core'
import {
  AFTER_CELL_EDIT,
  CalculationMode,
  INTERCEPTOR_POINT,
  IRenderManagerService,
  SheetInterceptorService,
  SheetSkeletonManagerService,
} from '@univerjs/preset-sheets-core'
import { createUniver, mergeLocales, type IPreset, type IPresetPlugin } from '@univerjs/presets'

import { localeMessages, pluginFactories, presetFactories, UniverSheetsCorePreset } from '#nuxt-excel-editor/presets'

import type { FeatureOptions } from './presets'
import { resolveColor } from './theme'
import type { EditorToolbar, ExcelEditorFeature } from './types'

export { CommandType } from '@univerjs/core'
export { detectDark, readCellText, readTheme } from './theme'

export interface EditorOptions {
  container: HTMLElement
  theme: ReturnType<typeof import('./theme').readTheme>
  locale: string
  toolbar: EditorToolbar
  formulaBar: boolean
  sheetTabs: boolean
  contextMenu: boolean
  features?: ExcelEditorFeature[]
  featureOptions?: FeatureOptions
}

/**
 * Editors start with Univer's auto focus off, so mounting one never steals focus
 * or scrolls the page. Univer also skips wiring its cell editor focus while the
 * flag is set, which stops typing into a selected cell. Clear it once the user
 * interacts with the editor.
 */
export function enableKeyboardEditing(univer: Univer, unitId?: string) {
  const injector = univer.__getInjector()
  injector.get(IContextService).setContextValue('DISABLE_AUTO_FOCUS', false)
  if (unitId) injector.get(IUniverInstanceService).focusUnit(unitId)
}

interface CellTextState {
  color: string
  /** Text color chosen for each fill color, cached. */
  onFill: Map<string, string>
}

const cellText = new WeakMap<Univer, CellTextState>()

function channels(color: string) {
  return (resolveColor(color, 'rgb(0, 0, 0)').match(/[\d.]+/g) ?? []).slice(0, 3).map(Number)
}

// WCAG relative luminance and contrast ratio.
function luminance(color: string) {
  const [r = 0, g = 0, b = 0] = channels(color).map((value) => {
    const c = value / 255
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
  })
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

function contrast(a: string, b: string) {
  const [high, low] = [luminance(a), luminance(b)].sort((x, y) => y - x)
  return (high! + 0.05) / (low! + 0.05)
}

/** Keep the theme text color on a fill when it is readable, else black or white. */
function textOnFill(state: CellTextState, fill: string) {
  let color = state.onFill.get(fill)
  if (!color) {
    color =
      contrast(state.color, fill) >= 4.5
        ? state.color
        : contrast('#000000', fill) >= contrast('#ffffff', fill)
          ? '#000000'
          : '#ffffff'
    state.onFill.set(fill, color)
  }
  return color
}

function repaintCells(univer: Univer) {
  const injector = univer.__getInjector()
  const workbook = injector.get(IUniverInstanceService).getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
  if (!workbook) return
  const render = injector.get(IRenderManagerService).getRenderUnitById(workbook.getUnitId())
  const skeletons = render?.with(SheetSkeletonManagerService)
  if (!render || !skeletons) return
  for (const sheet of workbook.getSheets()) skeletons.getSkeleton(sheet.getSheetId())?.resetCache()
  skeletons.reCalculate()
  render.mainComponent?.makeDirty()
}

/**
 * Give text with no color of its own a readable color. Univer paints such text
 * black, and the canvas is out of reach of CSS. Any text color set on the cell,
 * row or column, or by conditional formatting or a table style, is kept. On a
 * cell with a fill, the text takes `color` if it is readable there, else black
 * or white. Only rendering changes: the workbook data gets no color.
 */
export function setCellTextColor(univer: Univer, color: string) {
  const existing = cellText.get(univer)
  if (existing) {
    if (existing.color === color) return
    existing.color = color
    existing.onFill.clear()
    repaintCells(univer)
    return
  }
  const state: CellTextState = { color, onFill: new Map() }
  cellText.set(univer, state)
  const interceptors = univer.__getInjector().get(SheetInterceptorService)
  const injected = (rgb: Nullable<string>) => !!rgb && (rgb === state.color || [...state.onFill.values()].includes(rgb))
  // The cell editor starts from the rendered cell, so it would save the color
  // given above. Drop it again, as Univer does for conditional formatting.
  interceptors.writeCellInterceptor.intercept(AFTER_CELL_EDIT, {
    handler: (value, context, next) => {
      if (!value) return next(value)
      const worksheet = context.workbook.getSheetBySheetId(context.subUnitId)
      const before = worksheet?.getComposedCellStyleByCellData(
        context.row,
        context.col,
        worksheet.getCellRaw(context.row, context.col),
      )
      if (!worksheet || before?.cl?.rgb) return next(value)
      for (const run of value.p?.body?.textRuns ?? []) {
        if (run.ts && injected(run.ts.cl?.rgb)) delete run.ts.cl
      }
      const own = typeof value.s === 'string' ? context.workbook.getStyles().get(value.s) : value.s
      if (!own || !injected(own.cl?.rgb)) return next(value)
      const { cl: _cl, ...rest } = own
      return next({ ...value, s: rest })
    },
  })
  interceptors.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    effect: InterceptorEffectEnum.Style,
    // Run after conditional formatting, table styles and the other built-in
    // interceptors (all >= 0) so their colors count, but before Univer's
    // terminal interceptor at -1, which ends the chain.
    priority: -0.5,
    handler: (cell, context, next) => {
      if (!cell || (cell.v == null && !cell.p)) return next(cell)
      const composed = context.worksheet.getComposedCellStyleByCellData(context.row, context.col, cell)
      if (composed.cl?.rgb) return next(cell)
      const fill = composed.bg?.rgb
      const own = typeof cell.s === 'string' ? context.workbook.getStyles().get(cell.s) : cell.s
      return next({ ...cell, s: { ...own, cl: { rgb: fill ? textOnFill(state, fill) : state.color } } })
    },
  })
}

export function availableLocales() {
  return Object.keys(localeMessages)
}

export function createEditor(options: EditorOptions) {
  const locale = (localeMessages[options.locale] ? options.locale : availableLocales()[0]) as LocaleType
  const presets: IPreset[] = [
    UniverSheetsCorePreset({
      container: options.container,
      ribbonType: typeof options.toolbar === 'string' ? options.toolbar : 'simple',
      toolbar: options.toolbar !== false,
      formulaBar: options.formulaBar,
      footer: options.sheetTabs ? undefined : false,
      contextMenu: options.contextMenu,
      disableAutoFocus: true,
      formula: { initialFormulaComputing: CalculationMode.FORCED },
    }),
  ]
  const plugins: IPresetPlugin[] = []
  const wanted = options.features ? new Set(options.features) : undefined
  for (const [feature, factory] of Object.entries(presetFactories) as [
    ExcelEditorFeature,
    NonNullable<(typeof presetFactories)[ExcelEditorFeature]>,
  ][]) {
    if (!wanted || wanted.has(feature)) presets.push(factory(options.featureOptions))
  }
  for (const [feature, factory] of Object.entries(pluginFactories) as [
    ExcelEditorFeature,
    NonNullable<(typeof pluginFactories)[ExcelEditorFeature]>,
  ][]) {
    if (!wanted || wanted.has(feature)) plugins.push(factory(options.featureOptions))
  }
  return createUniver({
    locale,
    locales: Object.fromEntries(
      Object.keys(localeMessages).map((key) => [
        key,
        mergeLocales(...(localeMessages[key] as Parameters<typeof mergeLocales>)),
      ]),
    ),
    theme: options.theme,
    presets,
    plugins,
  })
}
