import {
  BaselineOffset,
  BorderStyleTypes,
  HorizontalAlign,
  TextDecoration,
  VerticalAlign,
  WrapStrategy,
  type IColorStyle,
  type IStyleData,
  type Nullable,
} from '@univerjs/core'
import { resolveThemeColor, type CellStyle } from 'hucre/xlsx'

type Font = NonNullable<CellStyle['font']>
type Color = NonNullable<Font['color']>
type Border = NonNullable<CellStyle['border']>

const horizontal: Record<string, HorizontalAlign> = {
  left: HorizontalAlign.LEFT,
  center: HorizontalAlign.CENTER,
  right: HorizontalAlign.RIGHT,
  justify: HorizontalAlign.JUSTIFIED,
  distributed: HorizontalAlign.DISTRIBUTED,
}
const vertical: Record<string, VerticalAlign> = {
  top: VerticalAlign.TOP,
  center: VerticalAlign.MIDDLE,
  bottom: VerticalAlign.BOTTOM,
}
const borderStyles = {
  thin: BorderStyleTypes.THIN,
  hair: BorderStyleTypes.HAIR,
  dotted: BorderStyleTypes.DOTTED,
  dashed: BorderStyleTypes.DASHED,
  dashDot: BorderStyleTypes.DASH_DOT,
  dashDotDot: BorderStyleTypes.DASH_DOT_DOT,
  double: BorderStyleTypes.DOUBLE,
  medium: BorderStyleTypes.MEDIUM,
  mediumDashed: BorderStyleTypes.MEDIUM_DASHED,
  mediumDashDot: BorderStyleTypes.MEDIUM_DASH_DOT,
  mediumDashDotDot: BorderStyleTypes.MEDIUM_DASH_DOT_DOT,
  slantDashDot: BorderStyleTypes.SLANT_DASH_DOT,
  thick: BorderStyleTypes.THICK,
}
const sides = { top: 't', right: 'r', bottom: 'b', left: 'l' } as const

function lookupKey<K extends string, V>(table: Record<K, V>, value: V | undefined | null): K | undefined {
  return (Object.keys(table) as K[]).find((key) => table[key] === value)
}

function fromColor(color: Color | undefined, palette: string[]): IColorStyle | undefined {
  if (!color) return
  const hex = color.rgb ?? (color.theme === undefined ? undefined : resolveThemeColor(palette, color.theme, color.tint))
  if (hex) return { rgb: `#${hex.slice(-6)}` }
}

/**
 * Excel saves default text as theme color 1 ("Text 1") or system color 64. That
 * is the automatic color, not a choice, so it stays unset and follows the theme.
 */
function isAutomaticFontColor(color: Color | undefined) {
  return !!color && !color.rgb && ((color.theme === 1 && !color.tint) || color.indexed === 64)
}

function toColor(color?: Nullable<IColorStyle>): Color | undefined {
  const rgb = color?.rgb
  if (!rgb) return
  if (/^#[\da-f]{3}$/i.test(rgb)) return { rgb: Array.from(rgb.slice(1), (c) => c.repeat(2)).join('') }
  if (/^#[\da-f]{6}$/i.test(rgb)) return { rgb: rgb.slice(1) }
  const channels = rgb.match(/^rgba?\(\s*(\d+)[ ,]+(\d+)[ ,]+(\d+)\b/)
  if (channels)
    return {
      rgb: channels
        .slice(1, 4)
        .map((c) => Number(c).toString(16).padStart(2, '0'))
        .join(''),
    }
}

export function fromXlsxStyle(style: CellStyle | undefined, palette: string[]): IStyleData | undefined {
  if (!style) return
  const { font, alignment, border, fill, numFmt } = style
  const result: IStyleData = {}
  if (font) {
    result.ff = font.name
    result.fs = font.size
    result.bl = font.bold ? 1 : 0
    result.it = font.italic ? 1 : 0
    result.ul = {
      s: font.underline ? 1 : 0,
      t: font.underline === 'double' ? TextDecoration.DOUBLE : TextDecoration.SINGLE,
    }
    result.st = { s: font.strikethrough ? 1 : 0 }
    if (!isAutomaticFontColor(font.color)) result.cl = fromColor(font.color, palette)
    if (font.vertAlign)
      result.va = font.vertAlign === 'superscript' ? BaselineOffset.SUPERSCRIPT : BaselineOffset.SUBSCRIPT
  }
  if (fill?.type === 'pattern' && fill.pattern === 'solid') result.bg = fromColor(fill.fgColor, palette)
  if (border) {
    result.bd = {}
    for (const [name, key] of Object.entries(sides) as [keyof typeof sides, (typeof sides)[keyof typeof sides]][]) {
      const side = border[name]
      if (side)
        result.bd[key] = { s: borderStyles[side.style], cl: fromColor(side.color, palette) ?? { rgb: '#000000' } }
    }
  }
  if (alignment) {
    result.ht = horizontal[alignment.horizontal ?? '']
    result.vt = vertical[alignment.vertical ?? '']
    if (alignment.wrapText) result.tb = WrapStrategy.WRAP
    if (alignment.shrinkToFit) result.stf = 1
  }
  if (numFmt) result.n = { pattern: numFmt }
  return result
}

export function toXlsxStyle(style?: IStyleData | null): CellStyle | undefined {
  if (!style) return
  const result: CellStyle = {}
  if (style.ff || style.fs || style.bl || style.it || style.ul?.s || style.st?.s || style.cl || style.va) {
    result.font = {
      name: style.ff ?? undefined,
      size: style.fs,
      bold: !!style.bl,
      italic: !!style.it,
      underline: style.ul?.s ? (style.ul.t === TextDecoration.DOUBLE ? 'double' : true) : undefined,
      strikethrough: !!style.st?.s,
      color: toColor(style.cl),
      vertAlign:
        style.va === BaselineOffset.SUPERSCRIPT
          ? 'superscript'
          : style.va === BaselineOffset.SUBSCRIPT
            ? 'subscript'
            : undefined,
    }
  }
  const fill = toColor(style.bg)
  if (fill) result.fill = { type: 'pattern', pattern: 'solid', fgColor: fill }
  if (style.bd) {
    const border: Border = {}
    for (const [name, key] of Object.entries(sides) as [keyof typeof sides, (typeof sides)[keyof typeof sides]][]) {
      const side = style.bd[key]
      const line = lookupKey(borderStyles, side?.s)
      if (line) border[name] = { style: line, color: toColor(side?.cl) }
    }
    if (Object.keys(border).length) result.border = border
  }
  if (style.ht || style.vt || style.tb === WrapStrategy.WRAP || style.stf) {
    const ht = lookupKey(horizontal, style.ht) as NonNullable<CellStyle['alignment']>['horizontal']
    const vt = lookupKey(vertical, style.vt) as NonNullable<CellStyle['alignment']>['vertical']
    result.alignment = {
      horizontal: ht,
      vertical: vt,
      wrapText: style.tb === WrapStrategy.WRAP,
      shrinkToFit: !!style.stf,
    }
  }
  if (style.n?.pattern) result.numFmt = style.n.pattern
  return Object.keys(result).length ? result : undefined
}
