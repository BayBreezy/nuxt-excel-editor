import { CellValueType, LocaleType } from '@univerjs/core'

import type { ExcelColumn, WorkbookSnapshot } from '../../../src/runtime/types'

const bold = { bl: 1 } as const
const money = { n: { pattern: '$#,##0.00' } }

/** A two-sheet budget with a cross-sheet formula. */
export function budgetWorkbook(): WorkbookSnapshot {
  return {
    version: 1,
    workbook: {
      id: 'demo',
      appVersion: '1.6.2',
      name: 'Project budget',
      locale: LocaleType.EN_US,
      sheetOrder: ['budget', 'rates'],
      styles: {},
      sheets: {
        budget: {
          id: 'budget',
          name: 'Budget',
          rowCount: 100,
          columnCount: 26,
          cellData: {
            0: { 0: { v: 'Item', s: bold }, 1: { v: 'Hours', s: bold }, 2: { v: 'Cost', s: bold } },
            1: {
              0: { v: 'Design' },
              1: { v: 4, t: CellValueType.NUMBER },
              2: { f: '=B2*Rates!$B$2', s: money },
            },
          },
        },
        rates: {
          id: 'rates',
          name: 'Rates',
          rowCount: 100,
          columnCount: 26,
          cellData: {
            0: { 0: { v: 'Service' }, 1: { v: 'Hourly rate' } },
            1: { 0: { v: 'Design' }, 1: { v: 100, t: CellValueType.NUMBER } },
          },
        },
      },
    },
  }
}

/** A richer single-sheet workbook for the landing page. */
export function showcaseWorkbook(): WorkbookSnapshot {
  const rows: [string, string, number, number][] = [
    ['Discovery', 'Research', 12, 110],
    ['Wireframes', 'Design', 18, 120],
    ['Visual design', 'Design', 26, 120],
    ['API', 'Build', 40, 140],
    ['Frontend', 'Build', 46, 140],
    ['QA', 'Test', 20, 100],
  ]
  const cellData: Record<number, Record<number, object>> = {
    0: Object.fromEntries(
      ['Task', 'Phase', 'Hours', 'Rate', 'Cost', 'Share'].map((label, index) => [index, { v: label, s: bold }]),
    ),
  }
  rows.forEach(([task, phase, hours, rate], index) => {
    const row = index + 2
    cellData[index + 1] = {
      0: { v: task },
      1: { v: phase },
      2: { v: hours, t: CellValueType.NUMBER },
      3: { v: rate, t: CellValueType.NUMBER, s: money },
      4: { f: `=C${row}*D${row}`, s: money },
      5: { f: `=E${row}/$E$9`, s: { n: { pattern: '0.0%' } } },
    }
  })
  cellData[8] = {
    0: { v: 'Total', s: bold },
    2: { f: '=SUM(C2:C7)', s: bold },
    4: { f: '=SUM(E2:E7)', s: { ...bold, ...money } },
  }
  cellData[10] = {
    0: { v: 'Build share', s: bold },
    4: { f: '=SUMIFS(E2:E7,B2:B7,"Build")/E9', s: { n: { pattern: '0.0%' } } },
  }
  return {
    version: 1,
    workbook: {
      id: 'showcase',
      appVersion: '1.6.2',
      name: 'Launch plan',
      locale: LocaleType.EN_US,
      sheetOrder: ['plan'],
      styles: {},
      sheets: {
        plan: {
          id: 'plan',
          name: 'Launch plan',
          rowCount: 60,
          columnCount: 12,
          cellData,
          columnData: { 0: { w: 160 }, 1: { w: 110 }, 4: { w: 120 } },
          freeze: { xSplit: 0, ySplit: 1, startRow: 1, startColumn: -1 },
        },
      },
      resources: [
        {
          name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
          data: JSON.stringify({
            plan: [
              {
                cfId: 'share-scale',
                stopIfTrue: false,
                ranges: [{ startRow: 1, endRow: 6, startColumn: 5, endColumn: 5 }],
                rule: {
                  type: 'dataBar',
                  isShowValue: true,
                  config: {
                    min: { type: 'min' },
                    max: { type: 'max' },
                    isGradient: true,
                    positiveColor: '#22c55e',
                    nativeColor: '#ef4444',
                  },
                },
              },
            ],
          }),
        },
      ],
    },
  }
}

export interface Task extends Record<string, unknown> {
  id: number
  title: string
  owner: string
  status: 'todo' | 'doing' | 'done'
  estimate: number
  due: string
  billable: boolean
}

export const sampleTasks = (): Task[] => [
  { id: 1, title: 'Write the brief', owner: 'Ava', status: 'done', estimate: 3, due: '2026-12-01', billable: true },
  {
    id: 2,
    title: 'Design the import flow',
    owner: 'Ben',
    status: 'doing',
    estimate: 8,
    due: '2026-12-04',
    billable: true,
  },
  { id: 3, title: 'Build CSV export', owner: 'Chen', status: 'todo', estimate: 5, due: '2026-12-08', billable: false },
  { id: 4, title: 'Usability test', owner: 'Dee', status: 'todo', estimate: 6, due: '2026-12-11', billable: true },
]

export const taskColumns: ExcelColumn<Task>[] = [
  { field: 'id', label: 'ID', type: 'number', readonly: true, width: 60 },
  { field: 'title', label: 'Task', required: true, width: 220 },
  { field: 'owner', label: 'Owner', width: 110 },
  {
    field: 'status',
    label: 'Status',
    type: 'select',
    options: [
      { label: 'To do', value: 'todo' },
      { label: 'Doing', value: 'doing' },
      { label: 'Done', value: 'done' },
    ],
  },
  {
    field: 'estimate',
    label: 'Hours',
    type: 'number',
    validate: (value) => (typeof value === 'number' && value > 40 ? 'Split tasks over 40 hours.' : undefined),
  },
  { field: 'due', label: 'Due', type: 'date' },
  { field: 'billable', label: 'Billable', type: 'boolean' },
]
