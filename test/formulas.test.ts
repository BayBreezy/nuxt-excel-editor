import { LocaleType, Univer } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, describe, expect, it } from 'vitest'

import '@univerjs/engine-formula/facade'
import '@univerjs/sheets/facade'
import '@univerjs/sheets-formula/facade'

let univer: Univer | undefined

function createFormulaFixture() {
  univer = new Univer({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: {} } })
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  const api = FUniver.newAPI(univer)
  const workbook = api.createWorkbook({
    id: 'formula-fixture',
    sheetOrder: ['work', 'rates'],
    sheets: {
      work: {
        id: 'work',
        name: 'Work',
        cellData: {
          0: { 0: { v: 'Design' }, 1: { v: 4 } },
          1: { 0: { v: 'Build' }, 1: { v: 6 } },
          2: { 0: { v: 'Design' }, 1: { v: 2 } },
        },
      },
      rates: {
        id: 'rates',
        name: 'Rates',
        cellData: {
          0: { 0: { v: 'Design' }, 1: { v: 100 } },
          1: { 0: { v: 'Build' }, 1: { v: 150 } },
        },
      },
    },
  })
  return { api, workbook, sheet: workbook.getSheetByName('Work')! }
}

afterEach(() => {
  univer?.dispose()
  univer = undefined
})

describe('documented formula compatibility', () => {
  it('calculates common aggregation, lookup, logic, text and date formulas', async () => {
    const { api, sheet } = createFormulaFixture()
    const formulas: [string, string | number][] = [
      ['SUM(B1:B3)', 12],
      ['AVERAGE(B1:B3)', 4],
      ['MIN(B1:B3)', 2],
      ['MAX(B1:B3)', 6],
      ['COUNT(B1:B3)', 3],
      ['SUMIFS(B1:B3,A1:A3,"Design")', 6],
      ['COUNTIFS(A1:A3,"Design",B1:B3,">2")', 1],
      ['IF(B1>3,"yes","no")', 'yes'],
      ['IFERROR(1/0,"fallback")', 'fallback'],
      ['XLOOKUP(A1,Rates!A1:A2,Rates!B1:B2)', 100],
      ['VLOOKUP(A2,Rates!A1:B2,2,FALSE)', 150],
      ['INDEX(Rates!B1:B2,MATCH(A2,Rates!A1:A2,0))', 150],
      ['MATCH(A2,Rates!A1:A2,0)', 2],
      ['TEXTJOIN(", ",TRUE,A1:A2)', 'Design, Build'],
      ['ROUND(3.14159,2)', 3.14],
      ['DATE(2024,1,1)', 45292],
      ['TODAY()-INT(TODAY())', 0],
    ]
    const range = sheet.getRange(0, 3, formulas.length, 1)
    range.setFormulas(formulas.map(([formula]) => [`=${formula}`]))
    await api.getFormula().onCalculationResultApplied(5000)
    expect(range.getValues().flat()).toEqual(formulas.map(([, result]) => result))
  })

  it('spills arrays, reports a blocked spill, and recalculates dependent references', async () => {
    const { api, workbook, sheet } = createFormulaFixture()
    sheet.getRange('D1').setFormula('=FILTER(B1:B3,A1:A3="Design")')
    sheet.getRange('E1').setFormula('=SORT(B1:B3)')
    sheet.getRange('F1').setFormula('=UNIQUE(A1:A3)')
    sheet.getRange('G1').setFormula('=SEQUENCE(3)')
    sheet.getRange('H2').setValue('occupied')
    sheet.getRange('H1').setFormula('=SEQUENCE(2)')
    sheet.getRange('I1').setFormula('=$B$1*Rates!B1')
    sheet.getRange('J1').setFormula('=DOESNOTEXIST(B1)')
    await api.getFormula().onCalculationResultApplied(5000)
    expect(sheet.getRange('D1:G3').getValues()).toEqual([
      [4, 2, 'Design', 1],
      [2, 4, 'Build', 2],
      [null, 6, null, 3],
    ])
    expect(sheet.getRange('H1').getValue()).toBe('#SPILL!')
    expect(sheet.getRange('J1').getValue()).toBe('#NAME?')
    expect(sheet.getRange('J1').getFormula()).toBe('=DOESNOTEXIST(B1)')
    expect(sheet.getRange('I1').getValue()).toBe(400)
    workbook.getSheetByName('Rates')!.getRange('B1').setValue(125)
    await api.getFormula().onCalculationResultApplied(5000)
    expect(sheet.getRange('I1').getValue()).toBe(500)
  })
})

it('adjusts relative and absolute references after filling and inserting rows', async () => {
  const { api, sheet } = createFormulaFixture()
  const formula = '=$B$1+B1'
  sheet.getRange('D1').setFormula(formula)
  await sheet.getRange('D1').autoFill(sheet.getRange('D1:D3'), 'COPY')
  await api.getFormula().onCalculationResultApplied(5000)
  expect(sheet.getRange('D1:D3').getFormulas().flat()).toEqual([formula, '=$B$1+B2', '=$B$1+B3'])
  expect(sheet.getRange('D1:D3').getValues().flat()).toEqual([8, 10, 6])
  sheet.insertRowsBefore(0, 1)
  await api.getFormula().onCalculationResultApplied(5000)
  expect(sheet.getRange('D2:D4').getFormulas().flat()).toEqual(['=$B$2+B2', '=$B$2+B3', '=$B$2+B4'])
  expect(sheet.getRange('D2:D4').getValues().flat()).toEqual([8, 10, 6])
})
