import {
  CellValueType,
  HorizontalAlign,
  LocaleType,
  type ICellData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
} from '@univerjs/core'

import type {
  ExcelColumn,
  ExcelColumnOption,
  ExcelColumnType,
  ExcelRecord,
  RecordChangeEvent,
  RecordValidationError,
  WorkbookSnapshot,
} from './types'

export const RECORDS_SHEET_ID = 'records'
const DATA_VALIDATION_RESOURCE = 'SHEET_DATA_VALIDATION_PLUGIN'
const KEY = 'neeKey'
const MS_PER_DAY = 86_400_000
// 1899-12-30, the serial date epoch used by Excel and Univer (1900 date system).
const SERIAL_EPOCH = Date.UTC(1899, 11, 30)

const formats: Partial<Record<ExcelColumnType, string>> = {
  currency: '$#,##0.00',
  percent: '0.00%',
  date: 'yyyy-mm-dd',
  datetime: 'yyyy-mm-dd hh:mm',
}

const aligns = { left: HorizontalAlign.LEFT, center: HorizontalAlign.CENTER, right: HorizontalAlign.RIGHT }

export interface RecordsSnapshotOptions {
  /** Sheet tab name. @default 'Records' */
  sheetName?: string
  /** Workbook name, used for downloads. @default sheetName */
  name?: string
  /** Field used for row identity. Rows without it are matched by order. */
  rowKey?: string
  /** Extra empty rows below the data for new records. @default 50 */
  spareRows?: number
}

function option(value: string | ExcelColumnOption): ExcelColumnOption {
  return typeof value === 'string' ? { label: value, value } : value
}

function isNumeric(type: ExcelColumnType) {
  return type === 'number' || type === 'currency' || type === 'percent'
}

export function dateToSerial(value: Date) {
  return (value.getTime() - value.getTimezoneOffset() * 60_000 - SERIAL_EPOCH) / MS_PER_DAY
}

export function serialToDate(serial: number) {
  const utc = new Date(SERIAL_EPOCH + Math.round(serial * MS_PER_DAY))
  return new Date(utc.getTime() + utc.getTimezoneOffset() * 60_000)
}

function pad(value: number) {
  return String(value).padStart(2, '0')
}

function formatDate(date: Date, withTime: boolean) {
  const day = `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`
  return withTime ? `${day}T${pad(date.getHours())}:${pad(date.getMinutes())}` : day
}

function parseDate(value: unknown) {
  if (value instanceof Date) return Number.isNaN(value.getTime()) ? undefined : value
  if (typeof value === 'number') return serialToDate(value)
  if (typeof value === 'string' && value.trim()) {
    // A bare yyyy-mm-dd is read as a local date, not as UTC midnight.
    const date = /^\d{4}-\d{2}-\d{2}$/.test(value.trim()) ? new Date(`${value.trim()}T00:00`) : new Date(value)
    return Number.isNaN(date.getTime()) ? undefined : date
  }
}

function toCell<Row extends ExcelRecord>(column: ExcelColumn<Row>, row: Row): ICellData {
  const type = column.type ?? 'string'
  const raw = column.toCell ? column.toCell(row[column.field], row) : row[column.field]
  if (raw === null || raw === undefined || raw === '') return {}
  if (column.toCell) {
    if (typeof raw === 'number') return { v: raw, t: CellValueType.NUMBER }
    if (typeof raw === 'boolean') return { v: raw ? 1 : 0, t: CellValueType.NUMBER }
    return { v: String(raw), t: CellValueType.STRING }
  }
  if (type === 'boolean') return { v: raw ? 1 : 0, t: CellValueType.NUMBER }
  if (isNumeric(type)) {
    const number = typeof raw === 'number' ? raw : Number(raw)
    return Number.isFinite(number)
      ? { v: number, t: CellValueType.NUMBER }
      : { v: String(raw), t: CellValueType.STRING }
  }
  if (type === 'date' || type === 'datetime') {
    const date = parseDate(raw)
    return date ? { v: dateToSerial(date), t: CellValueType.NUMBER } : { v: String(raw), t: CellValueType.STRING }
  }
  if (type === 'select' && column.options) {
    const match = column.options.map(option).find((choice) => choice.value === raw)
    if (match) return { v: match.label, t: CellValueType.STRING }
  }
  return { v: String(raw), t: CellValueType.STRING }
}

/** Convert a cell value back to the column's row value. */
export function fromCell<Row extends ExcelRecord>(
  column: ExcelColumn<Row>,
  cell: ICellData | undefined,
  previous?: unknown,
): unknown {
  const value = cell?.v ?? undefined
  if (column.fromCell) return column.fromCell(value)
  if (value === undefined || value === '') return undefined
  switch (column.type ?? 'string') {
    case 'number':
    case 'currency':
    case 'percent': {
      const number = typeof value === 'number' ? value : Number(String(value).replace(/[,$%\s]/g, ''))
      return Number.isFinite(number) ? number : value
    }
    case 'boolean':
      return value === true || value === 1 || String(value).toLowerCase() === 'true' || value === '1'
    case 'date':
    case 'datetime': {
      const date = parseDate(value)
      if (!date) return value
      if (previous instanceof Date) return date
      if (typeof previous === 'number') return date.getTime()
      return formatDate(date, column.type === 'datetime')
    }
    case 'select': {
      const match = column.options
        ?.map(option)
        .find((choice) => choice.label === String(value) || String(choice.value) === String(value))
      return match ? match.value : value
    }
    default:
      return String(value)
  }
}

function headerStyle(): IStyleData {
  return { bl: 1 }
}

function columnStyle(column: ExcelColumn): IStyleData | undefined {
  const type = column.type ?? 'string'
  const style: IStyleData = {}
  const pattern = column.format ?? formats[type]
  if (pattern) style.n = { pattern }
  const align = column.align ?? (isNumeric(type) ? 'right' : type === 'boolean' ? 'center' : undefined)
  if (align) style.ht = aligns[align]
  return Object.keys(style).length ? style : undefined
}

function validationRules(columns: ExcelColumn[], lastRow: number) {
  const rules: Record<string, unknown>[] = []
  columns.forEach((column, index) => {
    const ranges = [{ startRow: 1, endRow: lastRow, startColumn: index, endColumn: index }]
    const base = { uid: `nee-${column.field}`, ranges, allowBlank: !column.required, showErrorMessage: true }
    const type = column.type ?? 'string'
    if (type === 'select' && column.options?.length) {
      rules.push({
        ...base,
        type: 'list',
        renderMode: 1,
        formula1: column.options.map((choice) => option(choice).label).join(','),
        errorStyle: 1,
        error: `Choose a ${column.label ?? column.field} from the list.`,
      })
    } else if (type === 'boolean') {
      rules.push({ ...base, type: 'checkbox', allowBlank: true })
    } else if (isNumeric(type)) {
      rules.push({
        ...base,
        type: 'decimal',
        operator: 'between',
        formula1: '-1e308',
        formula2: '1e308',
        errorStyle: 1,
        error: `${column.label ?? column.field} must be a number.`,
      })
    } else if (type === 'date' || type === 'datetime') {
      rules.push({
        ...base,
        type: 'date',
        operator: 'greaterThan',
        formula1: '1900-01-01',
        errorStyle: 1,
        error: `${column.label ?? column.field} must be a date.`,
      })
    }
  })
  return rules
}

function recordKey(row: ExcelRecord, index: number, rowKey?: string) {
  const key = rowKey ? row[rowKey] : undefined
  return key === undefined || key === null ? `#${index}` : String(key)
}

// The sheet-row key each record is tied to. Rows created in the editor have no
// key and are matched by order until the host replaces `rows`.
const sheetKeys = new WeakMap<object, string>()

/** Build a single-sheet workbook snapshot from row objects and column definitions. */
export function recordsToSnapshot<Row extends ExcelRecord>(
  rows: readonly Row[],
  columns: readonly ExcelColumn<Row>[],
  options: RecordsSnapshotOptions = {},
): WorkbookSnapshot {
  const sheetName = options.sheetName ?? 'Records'
  const rowCount = rows.length + 1 + (options.spareRows ?? 50)
  const cellData: IWorksheetData['cellData'] = {
    0: Object.fromEntries(
      columns.map((column, index) => [
        index,
        {
          v: column.label ?? column.field,
          t: CellValueType.STRING,
          s: headerStyle(),
        },
      ]),
    ),
  }
  const columnStyles = columns.map((column) => columnStyle(column as ExcelColumn))
  const rowData: IWorksheetData['rowData'] = {}
  rows.forEach((row, index) => {
    const cells: Record<number, ICellData> = {}
    columns.forEach((column, columnIndex) => {
      const cell = toCell(column, row)
      // Univer does not apply a column's number format to cells that hold a value, so the style
      // goes on each cell as well as on the column (which still styles new, empty rows).
      if (cell.v !== undefined) cells[columnIndex] = { ...cell, s: columnStyles[columnIndex] }
    })
    cellData[index + 1] = cells
    const key = recordKey(row, index, options.rowKey)
    sheetKeys.set(row, key)
    rowData[index + 1] = { custom: { [KEY]: key } }
  })
  const columnData: IWorksheetData['columnData'] = {}
  columns.forEach((column, index) => {
    columnData[index] = {
      w: column.width ?? (column.type === 'boolean' ? 80 : 140),
      hd: column.hidden ? 1 : 0,
      s: columnStyles[index],
    }
  })
  const workbook: IWorkbookData = {
    id: `nee-records-${Math.random().toString(36).slice(2, 10)}`,
    name: options.name ?? sheetName,
    appVersion: '1.6.2',
    locale: LocaleType.EN_US,
    styles: {},
    sheetOrder: [RECORDS_SHEET_ID],
    sheets: {
      [RECORDS_SHEET_ID]: {
        id: RECORDS_SHEET_ID,
        name: sheetName,
        rowCount,
        columnCount: Math.max(columns.length, 1),
        cellData,
        rowData,
        columnData,
        freeze: { xSplit: 0, ySplit: 1, startRow: 1, startColumn: -1 },
      },
    },
    resources: [
      {
        name: DATA_VALIDATION_RESOURCE,
        data: JSON.stringify({ [RECORDS_SHEET_ID]: validationRules(columns as ExcelColumn[], rowCount - 1) }),
      },
    ],
  }
  return { version: 1, workbook, activeSheetId: RECORDS_SHEET_ID }
}

export interface RecordsResult<Row extends ExcelRecord> extends RecordChangeEvent<Row> {
  rows: Row[]
}

function sameValue(a: unknown, b: unknown) {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime()
  return Object.is(a, b) || (a == null && b == null)
}

/**
 * Read row objects back from a records snapshot. Rows keep fields that have no
 * column, and blank rows are dropped. Pass the rows from the previous call (or
 * the rows given to `recordsToSnapshot`) to report what was added, updated and removed.
 */
export function snapshotToRecords<Row extends ExcelRecord>(
  snapshot: WorkbookSnapshot,
  columns: readonly ExcelColumn<Row>[],
  previous: readonly Row[] = [],
  rowKey?: string,
): RecordsResult<Row> {
  // When the key field is a column, its cell value identifies the row, even after a sort.
  const keyColumn = rowKey ? columns.findIndex((column) => column.field === rowKey) : -1
  const sheet = snapshot.workbook.sheets[RECORDS_SHEET_ID] ?? snapshot.workbook.sheets[snapshot.workbook.sheetOrder[0]!]
  const byKey = new Map<string, Row>()
  const unkeyed: Row[] = []
  for (const row of previous) {
    const key = sheetKeys.get(row)
    if (key === undefined) unkeyed.push(row)
    else byKey.set(key, row)
  }
  const used = new Set<Row>()
  const seen = new Set<string>()
  const result: RecordsResult<Row> = { rows: [], added: [], updated: [], removed: [] }
  const lastRow = Math.max(0, ...Object.keys(sheet?.cellData ?? {}).map(Number))
  let nextUnkeyed = 0
  for (let index = 1; index <= lastRow; index++) {
    const cells = sheet?.cellData?.[index] ?? {}
    const blank = columns.every((_, column) => {
      const value = cells[column]?.v
      return value === undefined || value === null || value === ''
    })
    if (blank) continue
    const keyValue = keyColumn >= 0 ? fromCell(columns[keyColumn]!, cells[keyColumn]) : undefined
    let key =
      keyValue !== undefined && keyValue !== null && keyValue !== ''
        ? String(keyValue)
        : (sheet?.rowData?.[index]?.custom?.[KEY] as string | undefined)
    // A pasted or duplicated row can repeat a key. Only the first keeps it.
    if (key !== undefined && seen.has(key)) key = undefined
    if (key !== undefined) seen.add(key)
    const base = key !== undefined ? byKey.get(key) : unkeyed[nextUnkeyed++]
    const record = { ...(base ?? {}) } as Row
    let changed = false
    columns.forEach((column, columnIndex) => {
      const value = fromCell(column, cells[columnIndex], base?.[column.field])
      if (!sameValue(value, base?.[column.field])) changed = true
      if (value === undefined) Reflect.deleteProperty(record, column.field)
      else (record as ExcelRecord)[column.field] = value
    })
    if (key !== undefined) sheetKeys.set(record, key)
    result.rows.push(record)
    if (base) {
      used.add(base)
      if (changed) result.updated.push(record)
    } else {
      result.added.push(record)
    }
  }
  result.removed = previous.filter((row) => !used.has(row))
  return result
}

/** Run `required` and `validate` checks for every row. */
export function validateRecords<Row extends ExcelRecord>(
  rows: readonly Row[],
  columns: readonly ExcelColumn<Row>[],
): RecordValidationError[] {
  const errors: RecordValidationError[] = []
  rows.forEach((row, index) => {
    for (const column of columns) {
      const value = row[column.field]
      let message: string | undefined | null
      if (column.required && (value === undefined || value === null || value === '')) {
        message = `${column.label ?? column.field} is required.`
      }
      message ||= column.validate?.(value, row)
      if (message) errors.push({ index, field: column.field, message })
    }
  })
  return errors
}
