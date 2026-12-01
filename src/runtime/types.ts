import type { IRange, IWorkbookData } from '@univerjs/core'

export type ExcelEditorFeature =
  | 'filter'
  | 'sort'
  | 'findReplace'
  | 'dataValidation'
  | 'conditionalFormatting'
  | 'hyperlink'
  | 'note'
  | 'drawing'
  | 'table'
  | 'comment'
  | 'crosshair'

export type ExcelEditorLocale =
  | 'en-US'
  | 'fr-FR'
  | 'de-DE'
  | 'es-ES'
  | 'ca-ES'
  | 'it-IT'
  | 'pt-BR'
  | 'pl-PL'
  | 'ru-RU'
  | 'sk-SK'
  | 'ja-JP'
  | 'ko-KR'
  | 'zh-CN'
  | 'zh-TW'
  | 'zh-HK'
  | 'vi-VN'
  | 'id-ID'
  | 'fa-IR'
  | 'ar-SA'

export interface WorkbookSnapshot {
  version: 1
  workbook: IWorkbookData
  activeSheetId?: string
}

export type WorkbookFileFormat = 'xlsx' | 'csv'

export interface WorkbookFileNotice {
  sheet?: string
  feature: string
}

/**
 * Design-token preset the editor reads its colors, radius and fonts from.
 * `auto` tries UI Thing / shadcn, then Nuxt UI, then Tailwind tokens, then built-in defaults.
 */
export type EditorTheme = 'auto' | 'none' | 'ui-thing' | 'shadcn' | 'nuxt-ui' | 'tailwind'

/** `auto` follows a `.dark` class, `data-theme`, `color-scheme`, or the OS preference. */
export type EditorAppearance = 'auto' | 'light' | 'dark'

export type EditorToolbar = boolean | 'simple' | 'classic' | 'collapsed'

export interface CellPosition {
  sheetId: string
  row: number
  column: number
}

export interface SelectionChangeEvent {
  sheetId: string
  ranges: IRange[]
}

export interface CellChangeEvent {
  sheetId: string
  /** The changed ranges. Paste and fill can change many cells in one edit. */
  ranges: IRange[]
}

export interface ActiveSheetChangeEvent {
  sheetId: string
  name: string
}

// Records mode

export type ExcelColumnType = 'string' | 'number' | 'currency' | 'percent' | 'boolean' | 'date' | 'datetime' | 'select'

export interface ExcelColumnOption {
  label: string
  value: string | number | boolean
}

export type ExcelRecord = Record<string, unknown>

export interface ExcelColumn<Row extends ExcelRecord = ExcelRecord> {
  /** Row object key. */
  field: keyof Row & string
  /** Header text. Defaults to `field`. */
  label?: string
  /** @default 'string' */
  type?: ExcelColumnType
  /** Number format pattern, for example `$#,##0.00` or `yyyy-mm-dd`. Overrides the type's format. */
  format?: string
  /** Width in pixels. */
  width?: number
  align?: 'left' | 'center' | 'right'
  readonly?: boolean
  hidden?: boolean
  /** A blank value is reported as a validation error. */
  required?: boolean
  /** Choices for a `select` column. Shown as an in-cell dropdown. */
  options?: (string | ExcelColumnOption)[]
  /** Return an error message for an invalid value. */
  validate?: (value: unknown, row: Row) => string | undefined | null
  /** Convert a row value to the cell value. */
  toCell?: (value: unknown, row: Row) => string | number | boolean | null | undefined
  /** Convert a cell value back to a row value. */
  fromCell?: (value: unknown) => unknown
}

export interface RecordValidationError {
  /** Zero-based record index. */
  index: number
  field: string
  message: string
}

export interface RecordChangeEvent<Row extends ExcelRecord = ExcelRecord> {
  added: Row[]
  updated: Row[]
  removed: Row[]
}
