import { CellValueType } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import {
  dateToSerial,
  RECORDS_SHEET_ID,
  recordsToSnapshot,
  serialToDate,
  snapshotToRecords,
  validateRecords,
} from '../src/runtime/records'
import type { ExcelColumn, WorkbookSnapshot } from '../src/runtime/types'

interface Task extends Record<string, unknown> {
  id: number
  title: string
  hours?: number
  status?: string
  done?: boolean
  due?: string
}

const columns: ExcelColumn<Task>[] = [
  { field: 'title', label: 'Title', required: true },
  {
    field: 'hours',
    type: 'number',
    validate: (value) => (typeof value === 'number' && value < 0 ? 'Hours cannot be negative.' : undefined),
  },
  {
    field: 'status',
    type: 'select',
    options: [
      { label: 'To do', value: 'todo' },
      { label: 'Done', value: 'done' },
    ],
  },
  { field: 'done', type: 'boolean' },
  { field: 'due', type: 'date' },
]

const rows: Task[] = [
  { id: 1, title: 'Design', hours: 4, status: 'todo', done: false, due: '2026-12-01', owner: 'sam' },
  { id: 2, title: 'Build', hours: 6, status: 'done', done: true },
]

function sheet(snapshot: WorkbookSnapshot) {
  return snapshot.workbook.sheets[RECORDS_SHEET_ID]!
}

function edit(snapshot: WorkbookSnapshot, change: (data: ReturnType<typeof sheet>) => void) {
  const next = structuredClone(snapshot)
  change(sheet(next))
  return next
}

describe('records mode', () => {
  it('builds a typed sheet with a frozen header, formats and validation', () => {
    const snapshot = recordsToSnapshot(rows, columns, { rowKey: 'id', sheetName: 'Tasks' })
    const data = sheet(snapshot)
    expect(data.name).toBe('Tasks')
    expect(data.freeze).toMatchObject({ ySplit: 1 })
    expect(data.cellData?.[0]?.[0]).toMatchObject({ v: 'Title', s: { bl: 1 } })
    expect(data.cellData?.[1]?.[1]).toMatchObject({ v: 4, t: CellValueType.NUMBER })
    expect(data.cellData?.[1]?.[2]).toMatchObject({ v: 'To do' })
    expect(data.cellData?.[2]?.[3]).toMatchObject({ v: 1 })
    expect(serialToDate(data.cellData?.[1]?.[4]?.v as number).getDate()).toBe(1)
    expect(data.columnData?.[4]?.s).toMatchObject({ n: { pattern: 'yyyy-mm-dd' } })
    // The date format must be on the cell too, or Univer shows the raw serial number.
    expect(data.cellData?.[1]?.[4]).toMatchObject({ s: { n: { pattern: 'yyyy-mm-dd' } } })
    const rules = JSON.parse(snapshot.workbook.resources![0]!.data)[RECORDS_SHEET_ID]
    expect(rules.map((rule: { type: string }) => rule.type)).toEqual(['decimal', 'list', 'checkbox', 'date'])
    expect(rules[1]).toMatchObject({ formula1: 'To do,Done' })
  })

  it('round-trips rows and keeps fields without a column', () => {
    const snapshot = recordsToSnapshot(rows, columns, { rowKey: 'id' })
    const result = snapshotToRecords(snapshot, columns, rows)
    expect(result.rows).toEqual(rows)
    expect(result).toMatchObject({ added: [], updated: [], removed: [] })
  })

  it('reports edited, added and deleted rows', () => {
    const snapshot = recordsToSnapshot(rows, columns, { rowKey: 'id' })
    const edited = edit(snapshot, (data) => {
      data.cellData![1]![2] = { v: 'Done' }
      data.cellData![1]![3] = { v: 1 }
      data.cellData![2] = {}
      data.cellData![3] = { 0: { v: 'Test' }, 1: { v: '2.5' } }
    })
    const result = snapshotToRecords(edited, columns, rows)
    expect(result.rows).toEqual([
      { ...rows[0], status: 'done', done: true },
      { title: 'Test', hours: 2.5 },
    ])
    expect(result.updated).toEqual([result.rows[0]])
    expect(result.added).toEqual([result.rows[1]])
    expect(result.removed).toEqual([rows[1]])

    // The new row is matched by order on the next edit, not reported again.
    const again = edit(edited, (data) => {
      data.cellData![3]![1] = { v: 3 }
    })
    const next = snapshotToRecords(again, columns, result.rows)
    expect(next.added).toEqual([])
    expect(next.updated).toEqual([{ title: 'Test', hours: 3 }])
  })

  it('follows rows when rows are inserted above them', () => {
    const snapshot = recordsToSnapshot(rows, columns)
    const moved = edit(snapshot, (data) => {
      data.cellData = { 0: data.cellData![0]!, 1: { 0: { v: 'New' } }, 2: data.cellData![1]!, 3: data.cellData![2]! }
      data.rowData = { 2: data.rowData![1]!, 3: data.rowData![2]! }
    })
    const result = snapshotToRecords(moved, columns, rows)
    expect(result.rows.map((row) => row.title)).toEqual(['New', 'Design', 'Build'])
    expect(result.rows[1]).toEqual(rows[0])
    expect(result).toMatchObject({ added: [{ title: 'New' }], updated: [], removed: [] })
  })

  it('uses the row-key column to follow rows after a sort', () => {
    const keyed: ExcelColumn<Task>[] = [{ field: 'id', type: 'number', readonly: true }, ...columns]
    const snapshot = recordsToSnapshot(rows, keyed, { rowKey: 'id' })
    // A sort moves cell values but leaves row metadata in place.
    const sorted = edit(snapshot, (data) => {
      const [first, second] = [data.cellData![1]!, data.cellData![2]!]
      data.cellData![1] = second
      data.cellData![2] = first
    })
    const result = snapshotToRecords(sorted, keyed, rows, 'id')
    expect(result.rows).toEqual([rows[1], rows[0]])
    expect(result.rows[1]!.owner).toBe('sam')
    expect(result).toMatchObject({ added: [], updated: [], removed: [] })
  })

  it('validates required fields and custom rules', () => {
    expect(validateRecords([{ id: 3, title: '', hours: -1 }], columns)).toEqual([
      { index: 0, field: 'title', message: 'Title is required.' },
      { index: 0, field: 'hours', message: 'Hours cannot be negative.' },
    ])
  })

  it('converts local dates to serial numbers and back', () => {
    const date = new Date(2026, 0, 15, 12, 30)
    expect(serialToDate(dateToSerial(date)).getTime()).toBe(date.getTime())
  })
})
