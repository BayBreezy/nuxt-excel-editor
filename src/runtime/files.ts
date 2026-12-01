import {
  CellValueType,
  DateSystem,
  FormulaType,
  generateRandomId,
  LocaleType,
  type ICellData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
} from '@univerjs/core'
import { LexerTreeBuilder } from '@univerjs/engine-formula'
import { dateToSerial } from 'hucre'
import { parseCsv, writeCsv } from 'hucre/csv'
import { readXlsx, writeXlsx, type Cell, type Sheet, type Workbook, type WriteSheet } from 'hucre/xlsx'

import type { ExcelEditorFeature, WorkbookFileNotice, WorkbookSnapshot } from './types'
import {
  conditionalRules,
  enabled,
  filterResource,
  hasStyledText,
  hyperlinkCell,
  linkUrl,
  noteFromComment,
  readHyperlink,
  RESOURCE,
  validationRules,
  xlsxConditionalRules,
  xlsxFilter,
  xlsxLink,
  xlsxValidations,
  type UniverNote,
} from './xlsx-features'
import { fromXlsxStyle, toXlsxStyle } from './xlsx-styles'

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
const MiB = 1024 * 1024
const MAX_FILE_SIZE = 32 * MiB
const FORMULA_ERRORS = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#SPILL!',
  '#CALC!',
  '#GETTING_DATA',
])

function readValue(value: Cell['value']): ICellData {
  if (value === null) return {}
  if (value instanceof Date)
    return {
      v: dateToSerial(value),
      t: CellValueType.NUMBER,
      s: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } },
    }
  if (typeof value === 'boolean') return { v: value, t: CellValueType.BOOLEAN }
  if (typeof value === 'number') return { v: value, t: CellValueType.NUMBER }
  return { v: value, t: CellValueType.STRING }
}

function stripExcelFormulaPrefixes(text: string) {
  return text
    .split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/g)
    .map((part, index) => (index % 2 ? part : part.replace(/\b(?:(?:_xlfn|_xlws|_xlpm|_xlop)\.)+/gi, '')))
    .join('')
}

function importNotices(source: Workbook, enabledFeatures?: readonly ExcelEditorFeature[]): WorkbookFileNotice[] {
  const notices: WorkbookFileNotice[] = []
  if (source.namedRanges?.length) notices.push({ feature: 'Named ranges were omitted.' })
  if (source.externalLinks?.length) notices.push({ feature: 'External workbook links will not be refreshed.' })
  if (source.workbookProtection) notices.push({ feature: 'Workbook protection was omitted.' })
  if (source.cellImages?.length) notices.push({ feature: 'Embedded cell images were omitted.' })
  for (const sheet of source.sheets) {
    const features = [
      [sheet.kind && sheet.kind !== 'worksheet', 'Special sheet contents'],
      [sheet.charts?.length, 'Charts'],
      [sheet.pivotTables?.length, 'Pivot tables'],
      [sheet.slicers?.length || sheet.timelines?.length, 'Slicers and timelines'],
      [sheet.images?.length || sheet.backgroundImage || sheet.textBoxes?.length, 'Images and shapes'],
      [sheet.sparklines?.length, 'Sparklines'],
      [sheet.tables?.length, 'Excel tables'],
      [sheet.autoFilter && !enabled(enabledFeatures, 'filter'), 'Excel filters'],
      [sheet.dataValidations?.length && !enabled(enabledFeatures, 'dataValidation'), 'Excel validation rules'],
      [
        sheet.conditionalRules?.length && !enabled(enabledFeatures, 'conditionalFormatting'),
        'Excel conditional formatting rules',
      ],
      [sheet.protection, 'Sheet protection'],
      [sheet.splitPane, 'Split panes'],
      [
        sheet.pageSetup?.printArea ||
          sheet.pageSetup?.orientation ||
          sheet.pageSetup?.paperSize ||
          sheet.pageSetup?.printTitlesRow ||
          sheet.pageSetup?.printTitlesColumn ||
          sheet.headerFooter ||
          sheet.rowBreaks?.length ||
          sheet.colBreaks?.length,
        'Print settings',
      ],
      [sheet.threadedComments?.length, 'Threaded comments'],
    ] as const
    const cellFeatures = new Set<string>()
    for (const cell of sheet.cells?.values() ?? []) {
      if (cell.comment && !enabled(enabledFeatures, 'note')) cellFeatures.add('Cell notes')
      if (cell.checkbox) cellFeatures.add('Excel checkbox formatting')
      if (cell.richText?.length) cellFeatures.add('Rich text formatting')
      if (cell.style?.fill?.type === 'gradient' || cell.style?.border?.diagonal) {
        cellFeatures.add('Gradient fills and diagonal borders')
      }
    }
    for (const [present, feature] of features) {
      if (present) notices.push({ sheet: sheet.name, feature: `${feature} omitted.` })
    }
    for (const feature of cellFeatures) notices.push({ sheet: sheet.name, feature: `${feature} omitted.` })
  }
  return notices
}

interface ReadContext {
  palette: string[]
  lexer: LexerTreeBuilder
  notices: WorkbookFileNotice[]
  sheetIds: Map<string, string>
  features?: readonly ExcelEditorFeature[]
  resources: {
    dataValidation: Record<string, unknown[]>
    conditionalFormatting: Record<string, unknown[]>
    filter: Record<string, unknown>
    note: Record<string, Record<number, Record<number, UniverNote>>>
  }
}

function readSheet(source: Sheet, id: string, context: ReadContext): Partial<IWorksheetData> {
  const { palette, lexer, notices, features, resources } = context
  const sharedFormulas = new Map<number, { row: number; column: number; formula: string }>()
  for (const [key, cell] of source.cells ?? []) {
    if (cell.formulaType !== 'shared' || cell.formulaSharedIndex === undefined || !cell.formula) continue
    const [row, column] = key.split(',').map(Number)
    sharedFormulas.set(cell.formulaSharedIndex, { row, column, formula: cell.formula })
  }
  let unresolvedSharedFormula = false
  const cellData: IWorksheetData['cellData'] = {}
  const mergeData = (source.merges ?? []).map(({ startRow, endRow, startCol, endCol }) => ({
    startRow,
    endRow,
    startColumn: startCol,
    endColumn: endCol,
  }))
  const columnData: IWorksheetData['columnData'] = {}
  const rowData: IWorksheetData['rowData'] = {}
  const xSplit = source.freezePane?.columns ?? 0
  const ySplit = source.freezePane?.rows ?? 0
  let rowCount = Math.max(100, ySplit + 1)
  let columnCount = Math.max(26, xSplit + 1)

  for (const merge of mergeData) {
    rowCount = Math.max(rowCount, merge.endRow + 1)
    columnCount = Math.max(columnCount, merge.endColumn + 1)
  }
  source.columns?.forEach((column, index) => {
    if (!column) return
    const { width, hidden, style } = column
    if (width === undefined && !hidden && !style) return
    columnData[index] = {
      w: width === undefined ? undefined : Math.round(width * 7),
      hd: hidden ? 1 : undefined,
      s: fromXlsxStyle(style, palette),
    }
    columnCount = Math.max(columnCount, index + 1)
  })
  for (const [index, { height, hidden, style }] of source.rowDefs ?? []) {
    rowData[index] = {
      h: height === undefined ? undefined : (height * 4) / 3,
      hd: hidden ? 1 : undefined,
      s: fromXlsxStyle(style, palette),
    }
    rowCount = Math.max(rowCount, index + 1)
  }
  for (const [key, cell] of source.cells ?? []) {
    const [row, column] = key.split(',').map(Number)
    const data = readValue(cell.formula === undefined ? cell.value : (cell.formulaResult ?? cell.value))
    data.s = fromXlsxStyle(cell.style, palette) ?? data.s
    if (cell.formula) {
      data.f = `=${stripExcelFormulaPrefixes(cell.formula.replace(/^=/, ''))}`
    } else if (cell.formulaType === 'shared' && cell.formulaSharedIndex !== undefined) {
      const master = sharedFormulas.get(cell.formulaSharedIndex)
      if (master) {
        const formula = `=${stripExcelFormulaPrefixes(master.formula.replace(/^=/, ''))}`
        data.f = lexer.moveFormulaRefOffset(formula, column - master.column, row - master.row)
      } else {
        unresolvedSharedFormula = true
      }
    }
    if (data.f && cell.formulaType === 'array') {
      data.ft = FormulaType.ARRAY
      data.ref = cell.formulaRef
    }
    if (data.f && cell.formulaDynamic) data.fd = 1
    if (cell.type === 'error' && typeof cell.value === 'string') data.custom = { xlsxError: cell.value }
    if (cell.formulaResultType === 'error') data.custom = { xlsxFormulaError: cell.formulaResult }
    if (cell.hyperlink && !data.f) {
      const url = linkUrl(cell.hyperlink, context.sheetIds)
      if (url)
        Object.assign(data, hyperlinkCell(String(data.v ?? cell.hyperlink.display ?? url), url, cell.hyperlink.tooltip))
    }
    if (cell.comment && enabled(features, 'note')) {
      ;((resources.note[id] ??= {})[row] ??= {})[column] = noteFromComment(row, column, cell.comment)
    }
    if (Object.values(data).some((value) => value !== undefined)) (cellData[row] ??= {})[column] = data
    rowCount = Math.max(rowCount, row + 1)
    columnCount = Math.max(columnCount, column + 1)
  }
  if (unresolvedSharedFormula)
    notices.push({
      sheet: source.name,
      feature: 'Shared formulas with missing definitions retained their cached values.',
    })
  if (source.dataValidations?.length && enabled(features, 'dataValidation')) {
    resources.dataValidation[id] = validationRules(source.dataValidations)
  }
  if (source.conditionalRules?.length && enabled(features, 'conditionalFormatting')) {
    const result = conditionalRules(source.conditionalRules, palette)
    if (result.rules.length) resources.conditionalFormatting[id] = result.rules
    if (result.skipped)
      notices.push({
        sheet: source.name,
        feature: 'Some conditional formatting rules (icon sets, top/bottom, averages) omitted.',
      })
  }
  if (source.autoFilter && enabled(features, 'filter')) {
    const filter = filterResource(source.autoFilter)
    if (filter) resources.filter[id] = filter
  }
  return {
    id,
    name: source.name,
    hidden: source.hidden || source.veryHidden ? 1 : 0,
    rowCount,
    columnCount,
    cellData,
    mergeData,
    rowData,
    columnData,
    freeze: { xSplit, ySplit, startRow: ySplit || -1, startColumn: xSplit || -1 },
    defaultRowHeight: source.defaultRowHeight === undefined ? undefined : (source.defaultRowHeight * 4) / 3,
    defaultColumnWidth: source.defaultColWidth === undefined ? undefined : Math.round(source.defaultColWidth * 7),
    showGridlines: source.view?.showGridLines === false ? 0 : 1,
  }
}

function createSnapshot(
  source: Workbook,
  name: string,
  notices: WorkbookFileNotice[],
  features?: readonly ExcelEditorFeature[],
): WorkbookSnapshot {
  const workbook: IWorkbookData = {
    id: `nee-${generateRandomId(16)}`,
    name,
    appVersion: '1.6.2',
    locale: LocaleType.EN_US,
    dateSystem: source.dateSystem === '1904' ? DateSystem.Date1904 : DateSystem.Date1900,
    styles: {},
    sheetOrder: [],
    sheets: {},
  }
  if (!source.sheets.length) throw new Error('The file contains no worksheets.')
  const lexer = new LexerTreeBuilder()
  const context: ReadContext = {
    palette: source.themeColors ?? [],
    lexer,
    notices,
    features,
    sheetIds: new Map(source.sheets.map((sheet, index) => [sheet.name, `sheet-${index + 1}`])),
    resources: { dataValidation: {}, conditionalFormatting: {}, filter: {}, note: {} },
  }
  try {
    for (const [index, sheet] of source.sheets.entries()) {
      const id = `sheet-${index + 1}`
      workbook.sheetOrder.push(id)
      workbook.sheets[id] = readSheet(sheet, id, context)
    }
  } finally {
    lexer.dispose()
  }
  const resources = [
    [RESOURCE.dataValidation, context.resources.dataValidation],
    [RESOURCE.conditionalFormatting, context.resources.conditionalFormatting],
    [RESOURCE.filter, context.resources.filter],
    [RESOURCE.note, context.resources.note],
  ] as const
  workbook.resources = resources
    .filter(([, data]) => Object.keys(data).length)
    .map(([resource, data]) => ({ name: resource, data: JSON.stringify(data) }))
  return { version: 1, workbook, activeSheetId: workbook.sheetOrder[source.activeSheet ?? 0] }
}

export interface ReadWorkbookOptions {
  /** Largest accepted file in bytes. @default 32 MiB */
  maxFileSize?: number
  /** Features enabled in the editor. Content for disabled features is reported as omitted. Default: all. */
  features?: readonly ExcelEditorFeature[]
}

export async function readWorkbookFile(file: File, options: ReadWorkbookOptions = {}) {
  const ext = file.name.toLowerCase().split('.').pop()
  if (ext !== 'xlsx' && ext !== 'csv') throw new Error('Choose an .xlsx or .csv file.')
  const maxFileSize = options.maxFileSize ?? MAX_FILE_SIZE
  if (file.size > maxFileSize) {
    throw new Error(`Choose a file that is ${Math.floor((maxFileSize / MiB) * 10) / 10} MB or smaller.`)
  }
  const bytes = new Uint8Array(await file.arrayBuffer())
  const name = file.name.replace(/\.[^.]+$/, '')
  const notices: WorkbookFileNotice[] = []
  let source: Workbook
  if (ext === 'csv') {
    const rows = parseCsv(bytes, { typeInference: true })
    const cells = new Map<string, Cell>()
    for (const [row, values] of rows.entries()) {
      if (row >= 1_048_576 || values.length > 16_384) throw new Error('The CSV exceeds worksheet dimensions.')
      for (const [col, value] of values.entries()) {
        if (value === null || value === '') continue
        const type =
          value instanceof Date
            ? 'date'
            : typeof value === 'number'
              ? 'number'
              : typeof value === 'boolean'
                ? 'boolean'
                : 'string'
        cells.set(`${row},${col}`, { type, value })
      }
    }
    source = { sheets: [{ name: 'Sheet 1', rows: [], cells }] }
  } else {
    source = await readXlsx(bytes, {
      readStyles: true,
      dates: 'serial',
      sparse: true,
      maxDecompressedBytes: 64 * MiB,
      onWarning: (warning) => notices.push({ sheet: warning.sheet, feature: warning.message }),
    })
    notices.push(...importNotices(source, options.features))
  }
  return { snapshot: createSnapshot(source, name, notices, options.features), notices }
}

function cellValue(data: ICellData): Cell['value'] {
  if (data.v == null) return null
  return data.t === CellValueType.BOOLEAN ? Boolean(data.v) : data.v
}

interface WriteContext {
  sheetNames: Map<string, string>
  dataValidation: Record<string, Parameters<typeof xlsxValidations>[0]>
  conditionalFormatting: Record<string, Parameters<typeof xlsxConditionalRules>[0]>
  filter: Record<string, Parameters<typeof xlsxFilter>[0]>
  note: Record<string, Record<string, Record<string, UniverNote>>>
}

function parseResource<T>(workbook: IWorkbookData, name: string): Record<string, T> {
  const data = workbook.resources?.find((resource) => resource.name === name)?.data
  if (!data) return {}
  try {
    return JSON.parse(data) ?? {}
  } catch {
    return {}
  }
}

function writeSheet(
  sheet: Partial<IWorksheetData>,
  workbook: IWorkbookData,
  notices: WorkbookFileNotice[],
  context: WriteContext,
): WriteSheet {
  const id = sheet.id ?? ''
  function style(value?: Nullable<string | IStyleData>) {
    return toXlsxStyle((typeof value === 'string' ? workbook.styles[value] : value) || undefined)
  }

  const cells: NonNullable<WriteSheet['cells']> = new Map()
  let hasRichText = false
  for (const [row, cellsInRow] of Object.entries(sheet.cellData ?? ({} as IWorksheetData['cellData']))) {
    for (const [col, data] of Object.entries(cellsInRow as Record<string, ICellData | undefined>)) {
      if (!data) continue
      const value = cellValue(data)
      const cell: Partial<Cell> = { value, style: style(data.s) }
      if (data.f) {
        cell.formula = data.f.replace(/^=/, '')
        cell.formulaResult = value
        cell.formulaDynamic = data.fd === 1 || undefined
        if (data.ft === FormulaType.ARRAY && data.ref) {
          cell.formulaType = 'array'
          cell.formulaRef = data.ref
        }
        if (typeof value === 'string' && (data.custom?.xlsxFormulaError === value || FORMULA_ERRORS.has(value))) {
          cell.formulaResultType = 'error'
        }
      } else if (data.custom?.xlsxError === value) {
        cell.type = 'error'
      }
      const link = readHyperlink(data)
      if (link) {
        cell.hyperlink = xlsxLink(link.url, context.sheetNames, link.tooltip)
        if (cell.value === null && link.text) cell.value = link.text
      }
      const note = context.note[id]?.[row]?.[col]
      if (note?.note) cell.comment = { text: note.note }
      hasRichText ||= hasStyledText(data)
      if (cell.value !== null || cell.style || cell.formula || cell.hyperlink || cell.comment || data.p)
        cells.set(`${row},${col}`, cell)
    }
  }
  const columns: NonNullable<WriteSheet['columns']> = []
  for (const [index, column] of Object.entries(sheet.columnData ?? {})) {
    if (!column) continue
    columns[Number(index)] = {
      width: column.w === undefined ? undefined : column.w / 7,
      hidden: !!column.hd,
      style: style(column.s),
    }
  }
  // Hucre indexes column definitions by position.
  const denseColumns = Array.from(columns, (column) => column ?? {})
  const rowDefs: NonNullable<WriteSheet['rowDefs']> = new Map()
  for (const [index, row] of Object.entries(sheet.rowData ?? {})) {
    if (!row) continue
    const height = row.ia && row.ah !== undefined ? row.ah : row.h
    rowDefs.set(Number(index), {
      height: height === undefined ? undefined : (height * 3) / 4,
      hidden: !!row.hd,
      style: style(row.s),
    })
  }
  // Notes on cells without data still need a cell to carry them.
  for (const [row, columns] of Object.entries(context.note[id] ?? {})) {
    for (const [col, note] of Object.entries(columns)) {
      const key = `${row},${col}`
      if (!cells.has(key) && note.note) cells.set(key, { value: null, comment: { text: note.note } })
    }
  }
  if (hasRichText) notices.push({ sheet: sheet.name, feature: 'Rich text formatting omitted.' })
  const validations = xlsxValidations(context.dataValidation[id] ?? [])
  if (validations.skipped)
    notices.push({ sheet: sheet.name, feature: 'Checkbox and multi-select validation omitted from XLSX.' })
  const formatting = xlsxConditionalRules(context.conditionalFormatting[id] ?? [])
  if (formatting.skipped)
    notices.push({ sheet: sheet.name, feature: 'Some conditional formatting rules omitted from XLSX.' })
  const filter = context.filter[id]
  return {
    dataValidations: validations.rules.length ? validations.rules : undefined,
    conditionalRules: formatting.rules.length ? formatting.rules : undefined,
    autoFilter: filter?.ref ? xlsxFilter(filter) : undefined,
    name: sheet.name ?? 'Sheet',
    cells,
    columns: denseColumns,
    rowDefs,
    defaultRowHeight: sheet.defaultRowHeight === undefined ? undefined : (sheet.defaultRowHeight * 3) / 4,
    defaultColWidth: sheet.defaultColumnWidth === undefined ? undefined : sheet.defaultColumnWidth / 7,
    merges: sheet.mergeData?.map(({ startRow, endRow, startColumn, endColumn }) => ({
      startRow,
      endRow,
      startCol: startColumn,
      endCol: endColumn,
    })),
    freezePane:
      sheet.freeze && (sheet.freeze.xSplit || sheet.freeze.ySplit)
        ? { columns: sheet.freeze.xSplit, rows: sheet.freeze.ySplit }
        : undefined,
    hidden: !!sheet.hidden,
    view: { showGridLines: sheet.showGridlines !== 0 },
  }
}

export async function writeWorkbookFile(snapshot: WorkbookSnapshot) {
  const { workbook, activeSheetId } = snapshot
  const notices: WorkbookFileNotice[] = []
  for (const resource of workbook.resources ?? []) {
    if (!resource.data || ['{}', '[]', 'null', '""'].includes(resource.data)) continue
    const names: Record<string, string> = {
      SHEET_DEFINED_NAME_PLUGIN: 'Named ranges',
      SHEET_TABLE_PLUGIN: 'Tables',
      SHEET_DRAWING_PLUGIN: 'Images',
      SHEET_UNIVER_THREAD_COMMENT_PLUGIN: 'Comment threads',
    }
    const name = names[resource.name]
    if (name) notices.push({ feature: `${name} omitted from XLSX.` })
  }
  const context: WriteContext = {
    sheetNames: new Map(workbook.sheetOrder.map((id) => [id, workbook.sheets[id]?.name ?? id])),
    dataValidation: parseResource(workbook, RESOURCE.dataValidation),
    conditionalFormatting: parseResource(workbook, RESOURCE.conditionalFormatting),
    filter: parseResource(workbook, RESOURCE.filter),
    note: parseResource(workbook, RESOURCE.note),
  }
  const sheets = workbook.sheetOrder.map((id) => writeSheet(workbook.sheets[id]!, workbook, notices, context))
  const bytes = await writeXlsx({
    sheets,
    activeSheet: activeSheetId === undefined ? undefined : Math.max(0, workbook.sheetOrder.indexOf(activeSheetId)),
    dateSystem: workbook.dateSystem === DateSystem.Date1904 ? '1904' : '1900',
  })
  return { file: new Blob([Uint8Array.from(bytes)], { type: XLSX_MIME }), notices }
}

export function writeCsvFile(rows: string[][]) {
  return new Blob([writeCsv(rows, { delimiter: ',' })], { type: 'text/csv;charset=utf-8' })
}
