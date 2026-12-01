// Maps XLSX hyperlinks, notes, data validation, autofilters and conditional
// formatting to Univer cell data and plugin resources, and back.
import {
  CustomRangeType,
  generateRandomId,
  type ICellData,
  type IDocumentData,
  type IRange,
  type IStyleData,
} from '@univerjs/core'
import type { Cell, CellStyle, ConditionalRule, DataValidation, Sheet, WriteSheet } from 'hucre/xlsx'

import type { ExcelEditorFeature } from './types'
import { fromXlsxStyle, toXlsxStyle } from './xlsx-styles'

export const RESOURCE = {
  dataValidation: 'SHEET_DATA_VALIDATION_PLUGIN',
  conditionalFormatting: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
  filter: 'SHEET_FILTER_PLUGIN',
  note: 'SHEET_NOTE_PLUGIN',
} as const

// A1 references

function columnIndex(letters: string) {
  let index = 0
  for (const letter of letters.toUpperCase()) index = index * 26 + letter.charCodeAt(0) - 64
  return index - 1
}

function columnLetters(index: number) {
  let letters = ''
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26))
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters
  return letters
}

const MAX_ROW = 1_048_575
const MAX_COLUMN = 16_383

/** Parse `A1`, `A1:C9`, `A:A` or `1:1`. Space-separated lists give several ranges. */
export function parseA1(ref: string): IRange[] {
  return ref
    .trim()
    .split(/[\s,]+/)
    .filter(Boolean)
    .flatMap((part) => {
      const [start, end = start] = part.replace(/\$/g, '').replace(/^.*!/, '').split(':') as [string, string?]
      const a = /^([A-Z]*)(\d*)$/i.exec(start)
      const b = /^([A-Z]*)(\d*)$/i.exec(end!)
      if (!a || !b || (!a[1] && !a[2])) return []
      return [
        {
          startRow: a[2] ? Number(a[2]) - 1 : 0,
          endRow: b[2] ? Number(b[2]) - 1 : MAX_ROW,
          startColumn: a[1] ? columnIndex(a[1]) : 0,
          endColumn: b[1] ? columnIndex(b[1]) : MAX_COLUMN,
        },
      ]
    })
}

export function toA1(range: IRange) {
  const start = `${columnLetters(range.startColumn)}${range.startRow + 1}`
  const end = `${columnLetters(range.endColumn)}${range.endRow + 1}`
  return start === end ? start : `${start}:${end}`
}

function hex(color: string | undefined) {
  const match = color && /([\da-f]{6})$/i.exec(color.replace(/^#/, ''))
  return match ? `#${match[1]}` : undefined
}

// Hyperlinks: Univer keeps them as a HYPERLINK custom range in the cell's rich text.

export function hyperlinkCell(text: string, url: string, tooltip?: string): Pick<ICellData, 'p'> {
  const display = text || url
  const body = {
    dataStream: `${display}\r\n`,
    textRuns: [],
    paragraphs: [{ startIndex: display.length, paragraphId: generateRandomId(6) }],
    customRanges: [
      {
        startIndex: 0,
        endIndex: display.length - 1,
        rangeType: CustomRangeType.HYPERLINK,
        rangeId: generateRandomId(),
        properties: { url, ...(tooltip ? { tooltip } : {}) },
      },
    ],
  }
  return { p: { id: generateRandomId(6), documentStyle: {}, body } as unknown as IDocumentData }
}

/** The link in a cell, if its rich text holds one. */
export function readHyperlink(data: ICellData) {
  const range = data.p?.body?.customRanges?.find((custom) => custom.rangeType === CustomRangeType.HYPERLINK)
  const url = range?.properties?.url as string | undefined
  if (!url) return
  return {
    url,
    tooltip: range?.properties?.tooltip as string | undefined,
    text: data.p?.body?.dataStream.replace(/\r?\n$/, ''),
  }
}

/** Rich text beyond a plain hyperlink is not exported. */
export function hasStyledText(data: ICellData) {
  const body = data.p?.body
  if (!body) return false
  return !!body.textRuns?.some((run) => run.ts && Object.keys(run.ts).length) || (body.paragraphs?.length ?? 0) > 1
}

export function linkUrl(link: NonNullable<Cell['hyperlink']>, sheetIds: Map<string, string>) {
  if (link.location) {
    const [sheet, ref] = link.location.includes('!')
      ? [
          link.location.slice(0, link.location.lastIndexOf('!')).replace(/^'|'$/g, '').replace(/''/g, "'"),
          link.location.slice(link.location.lastIndexOf('!') + 1),
        ]
      : [undefined, link.location]
    const id = sheet ? sheetIds.get(sheet) : undefined
    return id ? `#gid=${id}&range=${ref.replace(/\$/g, '')}` : `#${link.location}`
  }
  return link.target
}

export function xlsxLink(
  url: string,
  sheetNames: Map<string, string>,
  tooltip?: string,
): NonNullable<Cell['hyperlink']> {
  const internal = /^#gid=([^&]+)(?:&range=(.+))?$/.exec(url)
  if (internal) {
    const name = sheetNames.get(internal[1]!) ?? internal[1]!
    return { target: '', location: `'${name.replace(/'/g, "''")}'!${internal[2] ?? 'A1'}`, tooltip }
  }
  if (url.startsWith('#')) return { target: '', location: url.slice(1), tooltip }
  return { target: url, tooltip }
}

// Notes

export interface UniverNote {
  id: string
  row: number
  col: number
  width: number
  height: number
  note: string
  show?: boolean
}

export function noteFromComment(row: number, col: number, comment: NonNullable<Cell['comment']>): UniverNote {
  return {
    id: generateRandomId(),
    row,
    col,
    width: 160,
    height: 72,
    note: comment.author ? `${comment.author}:\n${comment.text}` : comment.text,
  }
}

// Data validation

const errorStyles = { information: 0, stop: 1, warning: 2 } as const

function listFormula(rule: DataValidation) {
  if (rule.values?.length) return rule.values.join(',')
  const formula = rule.formula1 ?? ''
  if (/^".*"$/.test(formula)) return formula.slice(1, -1)
  return formula.startsWith('=') ? formula : `=${formula}`
}

export function validationRules(rules: DataValidation[]) {
  return rules.flatMap((rule, index) => {
    if (rule.type === 'none') return []
    const ranges = parseA1(rule.range)
    if (!ranges.length) return []
    return [
      {
        uid: `xlsx-dv-${index}-${generateRandomId(6)}`,
        type: rule.type,
        operator: rule.type === 'list' ? undefined : (rule.operator ?? 'between'),
        formula1: rule.type === 'list' ? listFormula(rule) : rule.formula1,
        formula2: rule.formula2,
        ranges,
        allowBlank: rule.allowBlank ?? true,
        showDropDown: true,
        showErrorMessage: rule.showErrorMessage ?? true,
        errorStyle: errorStyles[rule.errorStyle ?? 'stop'],
        errorTitle: rule.errorTitle,
        error: rule.errorMessage,
        showInputMessage: rule.showInputMessage,
        promptTitle: rule.inputTitle,
        prompt: rule.inputMessage,
      },
    ]
  })
}

interface UniverValidationRule {
  type: string
  operator?: string
  formula1?: string
  formula2?: string
  ranges: IRange[]
  allowBlank?: boolean
  showErrorMessage?: boolean
  errorStyle?: number
  errorTitle?: string
  error?: string
  showInputMessage?: boolean
  promptTitle?: string
  prompt?: string
}

const xlsxValidationTypes = new Set(['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'])

export function xlsxValidations(rules: UniverValidationRule[]): { rules: DataValidation[]; skipped: boolean } {
  let skipped = false
  const result = rules.flatMap((rule): DataValidation[] => {
    // Checkbox and multi-select lists have no XLSX equivalent.
    if (!xlsxValidationTypes.has(rule.type)) {
      skipped = true
      return []
    }
    const errorStyle = (['information', 'stop', 'warning'] as const)[rule.errorStyle ?? 1]
    const list = rule.type === 'list' && rule.formula1 && !rule.formula1.startsWith('=')
    return [
      {
        type: rule.type as DataValidation['type'],
        operator: rule.type === 'list' ? undefined : (rule.operator as DataValidation['operator']),
        ...(list ? { values: rule.formula1!.split(',') } : { formula1: rule.formula1?.replace(/^=/, '') }),
        formula2: rule.formula2?.replace(/^=/, ''),
        allowBlank: rule.allowBlank,
        showErrorMessage: rule.showErrorMessage,
        showInputMessage: rule.showInputMessage,
        errorStyle,
        errorTitle: rule.errorTitle,
        errorMessage: rule.error,
        inputTitle: rule.promptTitle,
        inputMessage: rule.prompt,
        range: rule.ranges.map(toA1).join(' '),
      },
    ]
  })
  return { rules: result, skipped }
}

// Autofilter

export function filterResource(filter: NonNullable<Sheet['autoFilter']>) {
  const [ref] = parseA1(filter.range)
  if (!ref) return
  const filterColumns = (filter.columns ?? []).flatMap((column) =>
    column.filters?.length || column.blank
      ? [
          {
            colId: column.colIndex,
            filters: {
              ...(column.filters?.length ? { filters: column.filters } : {}),
              ...(column.blank ? { blank: true } : {}),
            },
          },
        ]
      : [],
  )
  return { ref, filterColumns }
}

export function xlsxFilter(filter: {
  ref: IRange
  filterColumns?: { colId: number; filters?: { filters?: string[]; blank?: boolean } }[]
}): WriteSheet['autoFilter'] {
  return {
    range: toA1(filter.ref),
    columns: filter.filterColumns?.flatMap((column) =>
      column.filters ? [{ colIndex: column.colId, filters: column.filters.filters, blank: column.filters.blank }] : [],
    ),
  }
}

// Conditional formatting

const textOperators = {
  containsText: 'containsText',
  notContainsText: 'notContainsText',
  beginsWith: 'beginsWith',
  endsWith: 'endsWith',
  containsBlanks: 'containsBlanks',
  notContainsBlanks: 'notContainsBlanks',
} as const

/** Excel differential formats put solid fills in `bgColor`. */
function dxfStyle(style: CellStyle | undefined, palette: string[]): IStyleData {
  const result = fromXlsxStyle(style, palette) ?? {}
  const fill = style?.fill
  if (fill?.type === 'pattern') {
    const color = fill.bgColor ?? fill.fgColor
    const rgb = color?.rgb ? hex(color.rgb) : undefined
    if (rgb) result.bg = { rgb }
  }
  // Only keep properties the rule sets; a dxf font without bold is not "not bold".
  if (style?.font) {
    if (!style.font.bold) delete result.bl
    if (!style.font.italic) delete result.it
    if (!style.font.underline) delete result.ul
    if (!style.font.strikethrough) delete result.st
  }
  return result
}

function valueConfig(cfvo: { type: string; value?: string }) {
  const type =
    cfvo.type === 'num' ||
    cfvo.type === 'min' ||
    cfvo.type === 'max' ||
    cfvo.type === 'percent' ||
    cfvo.type === 'percentile'
      ? cfvo.type
      : 'num'
  const number = Number(cfvo.value)
  return { type, value: cfvo.value === undefined ? undefined : Number.isFinite(number) ? number : cfvo.value }
}

function numeric(formula: string | undefined) {
  const number = Number(formula)
  return formula !== undefined && formula !== '' && Number.isFinite(number) ? number : undefined
}

export function conditionalRules(rules: ConditionalRule[], palette: string[]) {
  let skipped = false
  const result = [...rules]
    .sort((a, b) => a.priority - b.priority)
    .flatMap((rule): UniverCfRule[] => {
      const ranges = parseA1(rule.range)
      if (!ranges.length) return []
      const base = { cfId: `xlsx-cf-${generateRandomId(8)}`, ranges, stopIfTrue: !!rule.stopIfTrue }
      const style = dxfStyle(rule.style, palette)
      const formulas = Array.isArray(rule.formula) ? rule.formula : rule.formula === undefined ? [] : [rule.formula]
      switch (rule.type) {
        case 'cellIs': {
          const values = formulas.map(numeric)
          if (!values.length || values.includes(undefined)) break
          const between = rule.operator === 'between' || rule.operator === 'notBetween'
          return [
            {
              ...base,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: rule.operator ?? 'equal',
                style,
                value: between ? [values[0], values[1] ?? values[0]] : values[0],
              },
            },
          ]
        }
        case 'expression':
          if (!formulas[0]) break
          return [
            {
              ...base,
              rule: { type: 'highlightCell', subType: 'formula', style, value: `=${formulas[0].replace(/^=/, '')}` },
            },
          ]
        case 'duplicateValues':
        case 'uniqueValues':
          return [{ ...base, rule: { type: 'highlightCell', subType: rule.type, style } }]
        case 'containsText':
        case 'notContainsText':
        case 'beginsWith':
        case 'endsWith':
        case 'containsBlanks':
        case 'notContainsBlanks':
          return [
            {
              ...base,
              rule: {
                type: 'highlightCell',
                subType: 'text',
                operator: textOperators[rule.type],
                value: rule.text,
                style,
              },
            },
          ]
        case 'colorScale': {
          const scale = rule.colorScale
          if (!scale?.colors.length) break
          return [
            {
              ...base,
              rule: {
                type: 'colorScale',
                config: scale.cfvo.map((cfvo, index) => ({
                  index,
                  color: hex(scale.colors[index]) ?? '#ffffff',
                  value: valueConfig(cfvo),
                })),
              },
            },
          ]
        }
        case 'dataBar': {
          const bar = rule.dataBar
          if (!bar || bar.cfvo.length < 2) break
          return [
            {
              ...base,
              rule: {
                type: 'dataBar',
                isShowValue: true,
                config: {
                  min: valueConfig(bar.cfvo[0]!),
                  max: valueConfig(bar.cfvo[1]!),
                  isGradient: true,
                  positiveColor: hex(bar.color) ?? '#638ec6',
                  nativeColor: '#ff0000',
                },
              },
            },
          ]
        }
      }
      skipped = true
      return []
    })
  return { rules: result, skipped }
}

interface UniverCfRule {
  cfId?: string
  ranges: IRange[]
  stopIfTrue?: boolean
  rule: {
    type: string
    subType?: string
    operator?: string
    value?: unknown
    style?: IStyleData
    config?: unknown
    isShowValue?: boolean
  }
}

function xlsxCfvo(value: { type: string; value?: number | string }) {
  return {
    type: (value.type === 'formula' ? 'num' : value.type) as 'num',
    value: value.value === undefined ? undefined : String(value.value).replace(/^=/, ''),
  }
}

function argb(color: string) {
  return `FF${(hex(color) ?? '#000000').slice(1).toUpperCase()}`
}

export function xlsxConditionalRules(rules: UniverCfRule[]): { rules: ConditionalRule[]; skipped: boolean } {
  let skipped = false
  const result = rules.flatMap((rule, index): ConditionalRule[] => {
    const base = {
      priority: index + 1,
      stopIfTrue: rule.stopIfTrue || undefined,
      range: rule.ranges.map(toA1).join(' '),
    }
    const { type, subType, operator, value } = rule.rule
    const style = toXlsxStyle(rule.rule.style)
    if (type === 'highlightCell') {
      if (subType === 'number') {
        const values = Array.isArray(value) ? value : [value]
        return [
          {
            ...base,
            type: 'cellIs',
            operator: operator as ConditionalRule['operator'],
            formula: values.map(String),
            style,
          },
        ]
      }
      if (subType === 'formula' && typeof value === 'string') {
        return [{ ...base, type: 'expression', formula: value.replace(/^=/, ''), style }]
      }
      if (subType === 'duplicateValues' || subType === 'uniqueValues') return [{ ...base, type: subType, style }]
      if (subType === 'text' && operator && operator in textOperators) {
        return [
          {
            ...base,
            type: operator as ConditionalRule['type'],
            text: value === undefined ? undefined : String(value),
            style,
          },
        ]
      }
    }
    if (type === 'colorScale' && Array.isArray(rule.rule.config)) {
      const config = rule.rule.config as { color: string; value: { type: string; value?: number | string } }[]
      return [
        {
          ...base,
          type: 'colorScale',
          colorScale: {
            cfvo: config.map((item) => xlsxCfvo(item.value)),
            colors: config.map((item) => argb(item.color)),
          },
        },
      ]
    }
    if (type === 'dataBar' && rule.rule.config) {
      const config = rule.rule.config as {
        min: { type: string; value?: number }
        max: { type: string; value?: number }
        positiveColor: string
      }
      return [
        {
          ...base,
          type: 'dataBar',
          dataBar: { cfvo: [xlsxCfvo(config.min), xlsxCfvo(config.max)], color: argb(config.positiveColor) },
        },
      ]
    }
    skipped = true
    return []
  })
  return { rules: result, skipped }
}

export function enabled(features: readonly ExcelEditorFeature[] | undefined, feature: ExcelEditorFeature) {
  return !features || features.includes(feature)
}
