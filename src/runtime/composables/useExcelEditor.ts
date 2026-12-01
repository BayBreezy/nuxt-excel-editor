import { useTemplateRef, type ShallowRef } from 'vue'

import type { ExcelRecord, RecordValidationError, WorkbookFileFormat, WorkbookSnapshot } from '../types'

/** Methods exposed by `<NuxtExcelEditor>` through a template ref. */
export interface NuxtExcelEditorInstance<Row extends ExcelRecord = ExcelRecord> {
  getSnapshot(): WorkbookSnapshot
  importFile(file: File): Promise<unknown>
  exportFile(format: WorkbookFileFormat): Promise<Blob>
  download(format: WorkbookFileFormat, filename?: string): Promise<void>
  refreshTheme(): Promise<void>
  undo(): Promise<boolean>
  redo(): Promise<boolean>
  /** Univer's facade API (`FUniver`). Typed loosely to keep Univer out of your type graph. */
  // eslint-disable-next-line @typescript-eslint/no-explicit-any -- see above
  getUniverAPI(): any
  /** Univer's facade for the current workbook (`FWorkbook`). */
  // eslint-disable-next-line @typescript-eslint/no-explicit-any -- see above
  getWorkbook(): any
  getRows(): Row[]
  setRows(rows: Row[]): void
  getErrors(): RecordValidationError[]
}

/**
 * Typed template ref for an editor.
 *
 * ```vue
 * const editor = useExcelEditor('editor')
 * await editor.value?.download('xlsx')
 * <NuxtExcelEditor ref="editor" />
 * ```
 */
export function useExcelEditor<Row extends ExcelRecord = ExcelRecord>(ref: string) {
  return useTemplateRef<NuxtExcelEditorInstance<Row>>(ref) as Readonly<ShallowRef<NuxtExcelEditorInstance<Row> | null>>
}
