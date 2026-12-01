import { readXlsx, writeXlsx } from 'hucre/xlsx'
import { describe, expect, it } from 'vitest'

import { readWorkbookFile, writeCsvFile, writeWorkbookFile } from '../src/runtime/files'

const xlsxFile = (bytes: Uint8Array) => new File([Uint8Array.from(bytes)], 'Budget.xlsx')

describe('workbook files', () => {
  it('round-trips workbook values, formula results, styles and layout', async () => {
    const input = xlsxFile(
      await writeXlsx({
        dateSystem: '1904',
        activeSheet: 1,
        sheets: [
          {
            name: 'Budget',
            rows: [
              ['Item', 'Rate', 'Cost'],
              ['Design', 25, null],
              [true, '0012', null],
            ],
            cells: new Map([
              ['1,2', { formula: "'Rate card'!B2*4", formulaResult: 100, style: { numFmt: '$0.00' } }],
              ['2,2', { formula: "XLOOKUP(\"Design\",'Rate card'!A2:A3,'Rate card'!B2:B3)", formulaResult: 25 }],
              [
                '0,0',
                {
                  style: {
                    font: { bold: true, color: { rgb: 'FFFFFF' } },
                    fill: {
                      type: 'pattern',
                      pattern: 'solid',
                      fgColor: { rgb: '225566' },
                    },
                    border: { bottom: { style: 'thin', color: { rgb: '111111' } } },
                  },
                },
              ],
            ]),
            columns: [{ width: 15 }],
            rowDefs: new Map([[0, { height: 30 }]]),
            merges: ['A5:B5'],
            freezePane: { rows: 1, columns: 1 },
            dataValidations: [{ type: 'list', formula1: '"Design,Build"', range: 'A2:A3' }],
          },
          {
            name: 'Rate card',
            rows: [
              ['Item', 'Rate'],
              ['Design', 25],
              ['Build', 40],
            ],
          },
        ],
      }),
    )
    const { snapshot, notices } = await readWorkbookFile(input)
    expect(snapshot.activeSheetId).toBe('sheet-2')
    expect(notices).not.toContainEqual({ sheet: 'Budget', feature: 'Excel validation rules omitted.' })
    const validation = JSON.parse(
      snapshot.workbook.resources!.find((r) => r.name === 'SHEET_DATA_VALIDATION_PLUGIN')!.data,
    )
    expect(validation['sheet-1'][0]).toMatchObject({
      type: 'list',
      formula1: 'Design,Build',
      ranges: [{ startRow: 1, endRow: 2, startColumn: 0, endColumn: 0 }],
    })
    expect(snapshot.workbook.sheets['sheet-1'].cellData?.[2]?.[2]?.f).toMatch(/^=XLOOKUP/)
    const { file } = await writeWorkbookFile(JSON.parse(JSON.stringify(snapshot)))
    const reopened = await readXlsx(await file.arrayBuffer(), { readStyles: true, dates: 'serial' })
    const [budget] = reopened.sheets
    expect(reopened.activeSheet).toBe(1)
    expect(reopened.dateSystem).toBe('1904')
    expect(reopened.sheets.map((sheet) => sheet.name)).toEqual(['Budget', 'Rate card'])
    expect(budget.rows[2].slice(0, 2)).toEqual([true, '0012'])
    expect(budget.cells?.get('1,2')).toMatchObject({
      formula: "'Rate card'!B2*4",
      formulaResult: 100,
      style: { numFmt: '$0.00' },
    })
    expect(budget.cells?.get('0,0')?.style).toMatchObject({
      font: { bold: true, color: { rgb: 'FFFFFF' } },
      fill: { fgColor: { rgb: '225566' } },
      border: { bottom: { style: 'thin' } },
    })
    expect(budget.rowDefs?.get(0)?.height).toBe(30)
    expect(budget.columns?.[0]?.width).toBe(15)
    expect(budget.merges).toEqual([{ startRow: 4, startCol: 0, endRow: 4, endCol: 1 }])
    expect(budget.freezePane).toEqual({ rows: 1, columns: 1 })
    expect(budget.dataValidations?.[0]).toMatchObject({ type: 'list', range: 'A2:A3' })
  })

  it('round-trips hyperlinks, notes, autofilters and conditional formatting', async () => {
    const input = xlsxFile(
      await writeXlsx({
        sheets: [
          {
            name: 'Links',
            rows: [
              ['Site', 'Score'],
              ['Docs', 5],
              ['Jump', 12],
              ['Plain', 30],
            ],
            cells: new Map([
              ['1,0', { hyperlink: { target: 'https://example.com/docs', tooltip: 'Open docs' } }],
              ['2,0', { hyperlink: { target: '', location: "'Other sheet'!B2" } }],
              ['3,1', { comment: { text: 'Check this score' } }],
            ]),
            autoFilter: { range: 'A1:B4' },
            conditionalRules: [
              {
                type: 'cellIs',
                operator: 'greaterThan',
                formula: '10',
                priority: 1,
                range: 'B2:B4',
                style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { rgb: 'FFC7CE' } } },
              },
              {
                type: 'colorScale',
                priority: 2,
                range: 'B2:B4',
                colorScale: {
                  cfvo: [{ type: 'min' }, { type: 'max' }],
                  colors: ['FFF8696B', 'FF63BE7B'],
                },
              },
            ],
          },
          { name: 'Other sheet', rows: [['A', 'B']] },
        ],
      }),
    )
    const { snapshot, notices } = await readWorkbookFile(input)
    expect(notices).toEqual([])
    const links = snapshot.workbook.sheets['sheet-1']!.cellData!
    expect(links[1]![0]!.p?.body?.customRanges?.[0]?.properties).toMatchObject({
      url: 'https://example.com/docs',
      tooltip: 'Open docs',
    })
    expect(links[2]![0]!.p?.body?.customRanges?.[0]?.properties?.url).toBe('#gid=sheet-2&range=B2')
    const resource = (name: string) => JSON.parse(snapshot.workbook.resources!.find((r) => r.name === name)!.data)
    expect(resource('SHEET_NOTE_PLUGIN')['sheet-1'][3][1]).toMatchObject({ row: 3, col: 1, note: 'Check this score' })
    expect(resource('SHEET_FILTER_PLUGIN')['sheet-1'].ref).toEqual({
      startRow: 0,
      endRow: 3,
      startColumn: 0,
      endColumn: 1,
    })
    const [highlight, scale] = resource('SHEET_CONDITIONAL_FORMATTING_PLUGIN')['sheet-1']
    expect(highlight.rule).toMatchObject({
      type: 'highlightCell',
      subType: 'number',
      operator: 'greaterThan',
      value: 10,
      style: { bg: { rgb: '#FFC7CE' } },
    })
    expect(scale.rule.config.map((item: { color: string }) => item.color)).toEqual(['#F8696B', '#63BE7B'])

    const { file, notices: exportNotices } = await writeWorkbookFile(JSON.parse(JSON.stringify(snapshot)))
    expect(exportNotices).toEqual([])
    const [sheet] = (await readXlsx(await file.arrayBuffer())).sheets
    expect(sheet!.cells?.get('1,0')).toMatchObject({ value: 'Docs', hyperlink: { target: 'https://example.com/docs' } })
    expect(sheet!.cells?.get('2,0')?.hyperlink).toMatchObject({ location: "'Other sheet'!B2" })
    expect(sheet!.cells?.get('3,1')?.comment?.text).toBe('Check this score')
    expect(sheet!.autoFilter?.range).toBe('A1:B4')
    expect(sheet!.conditionalRules?.map((rule) => rule.type)).toEqual(['cellIs', 'colorScale'])
  })

  it('reports content for features the editor has not enabled', async () => {
    const input = xlsxFile(
      await writeXlsx({
        sheets: [
          {
            name: 'Sheet',
            rows: [['A']],
            cells: new Map([['0,0', { comment: { text: 'note' } }]]),
            dataValidations: [{ type: 'whole', operator: 'greaterThan', formula1: '0', range: 'A1' }],
          },
        ],
      }),
    )
    const { snapshot, notices } = await readWorkbookFile(input, { features: ['filter'] })
    expect(notices).toEqual([
      { sheet: 'Sheet', feature: 'Excel validation rules omitted.' },
      { sheet: 'Sheet', feature: 'Cell notes omitted.' },
    ])
    expect(snapshot.workbook.resources).toEqual([])
  })

  it('enforces the configured file size limit', async () => {
    const file = new File(['a,b\n1,2'], 'big.csv')
    await expect(readWorkbookFile(file, { maxFileSize: 4 })).rejects.toThrow(/or smaller/)
  })

  it('imports CSV values and formula-like strings and exports quoted display text', async () => {
    const input = new File(['Item,Count,Code\r\n"Design, review",3,0012\r\n"=SUM(1,2)",4,AB'], 'Budget.csv')
    const { snapshot } = await readWorkbookFile(input)
    const cells = snapshot.workbook.sheets['sheet-1'].cellData
    expect(cells?.[1]?.[0]?.v).toBe('Design, review')
    expect(cells?.[1]?.[1]?.v).toBe(3)
    expect(cells?.[1]?.[2]?.v).toBe('0012')
    expect(cells?.[2]?.[0]).toMatchObject({ v: '=SUM(1,2)' })
    expect(cells?.[2]?.[0]?.f).toBeUndefined()
    expect(await writeCsvFile([['Design, review', '$25.00']]).text()).toBe('"Design, review",$25.00')
  })

  it('rejects corrupt and unsupported files', async () => {
    await expect(readWorkbookFile(new File(['invalid'], 'broken.xlsx'))).rejects.toThrow()
    await expect(readWorkbookFile(new File(['invalid'], 'broken.ods'))).rejects.toThrow(/\.xlsx or \.csv/)
  })
})

const externalSamples = process.env.NEE_EXTERNAL_FIXTURES

it.skipIf(!externalSamples)('round-trips Excel and Google Sheets XLSX samples', async () => {
  const { readFile } = await import('node:fs/promises')
  for (const [filename, expectedFormulas] of [
    ['excel.xlsx', true],
    ['google.xlsx', false],
  ] as const) {
    const source = await readFile(`${externalSamples}/${filename}`)
    const original = await readXlsx(source, { sparse: true, readStyles: true, dates: 'serial' })
    const { snapshot } = await readWorkbookFile(xlsxFile(source))
    const { file } = await writeWorkbookFile(snapshot)
    const reopened = await readXlsx(await file.arrayBuffer(), { sparse: true, readStyles: true, dates: 'serial' })
    expect(reopened.sheets.map((sheet) => sheet.name)).toEqual(original.sheets.map((sheet) => sheet.name))
    let formulaCount = 0
    for (const [index, sheet] of original.sheets.entries()) {
      for (const [address, data] of sheet.cells ?? []) {
        const output = reopened.sheets[index]?.cells?.get(address)
        if (data.value !== null) expect(output?.value).toEqual(data.value)
        if (data.formula !== undefined) {
          formulaCount++
          expect(output?.formula).toBeTruthy()
        }
      }
    }
    if (expectedFormulas) expect(formulaCount).toBeGreaterThan(0)
  }
})
