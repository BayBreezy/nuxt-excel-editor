import { defaultTheme } from '@univerjs/presets'

export type UniverTheme = typeof defaultTheme

let canvasContext: CanvasRenderingContext2D | null | undefined

function context2d() {
  if (canvasContext === undefined) {
    const canvas = document.createElement('canvas')
    canvas.width = canvas.height = 1
    canvasContext = canvas.getContext('2d', { willReadFrequently: true })
  }
  return canvasContext
}

/**
 * Resolve any CSS color (OKLCH, color-mix(), named colors…) to sRGB. Univer
 * parses colors itself in places and only understands rgb()/hex.
 */
export function resolveColor(value: string, fallback: string) {
  const context = context2d()
  if (!value || !context || !CSS.supports('color', value)) return fallback
  context.clearRect(0, 0, 1, 1)
  context.fillStyle = fallback
  context.fillStyle = value
  context.fillRect(0, 0, 1, 1)
  const [red, green, blue, alpha] = context.getImageData(0, 0, 1, 1).data
  return alpha === 255
    ? `rgb(${red}, ${green}, ${blue})`
    : `rgba(${red}, ${green}, ${blue}, ${Math.round((alpha! / 255) * 1000) / 1000})`
}

function mix(color: string, amount: number, base: string, fallback: string) {
  return resolveColor(`color-mix(in srgb, ${color} ${amount}%, ${base})`, fallback)
}

// Percent of the foreground mixed into the surface for each neutral shade
// that has no token of its own. Close to Univer's default ramp.
const neutralMix = { 400: 40, 600: 72, 700: 80, 800: 88, 1000: 100 } as const
// Percent of the accent mixed into the surface for light accent shades.
const accentTints = { 50: 6, 100: 12, 200: 23, 300: 42, 400: 68 } as const
// Percent of the accent mixed into the text for deep accent shades.
const accentShades = { 800: 75, 900: 62 } as const

/**
 * Build a Univer theme from the editor's resolved CSS tokens and write it to
 * `--univer-*` properties on the container. Any `--nee-univer-<path>` token
 * overrides the matching palette entry.
 */
export function readTheme(container: HTMLElement, probe: HTMLElement) {
  const properties = getComputedStyle(probe)
  const token = (name: string) => properties.getPropertyValue(name).trim()
  const color = (name: string, fallback: string) => resolveColor(token(name), fallback)

  const theme = structuredClone(defaultTheme) as UniverTheme
  const gray = theme.gray as Record<number, string>
  const primary = theme.primary as Record<number, string>
  const surface = (gray[0] = color('--nee-resolved-surface', gray[0]!))
  const text = (gray[900] = color('--nee-resolved-text', gray[900]!))
  gray[50] = color('--nee-resolved-header-surface', gray[50]!)
  gray[100] = color('--nee-resolved-hover-surface', gray[100]!)
  gray[200] = color('--nee-resolved-grid-line', gray[200]!)
  gray[300] = color('--nee-resolved-border', gray[300]!)
  gray[500] = color('--nee-resolved-muted-text', gray[500]!)
  for (const [shade, amount] of Object.entries(neutralMix)) {
    gray[Number(shade)] = mix(text, amount, surface, gray[Number(shade)]!)
  }

  const accent = color('--nee-resolved-accent', primary[600]!)
  primary[500] = primary[600] = accent
  primary[700] = color('--nee-resolved-accent-hover', primary[700]!)
  for (const [shade, amount] of Object.entries(accentTints)) {
    primary[Number(shade)] = mix(accent, amount, surface, primary[Number(shade)]!)
  }
  for (const [shade, amount] of Object.entries(accentShades)) {
    primary[Number(shade)] = mix(accent, amount, text, primary[Number(shade)]!)
  }

  const tone = (palette: Record<number, string>, name: string) => {
    const value = color(name, palette[600]!)
    palette[500] = palette[600] = value
    palette[50] = mix(value, 8, surface, palette[50]!)
    palette[100] = mix(value, 14, surface, palette[100]!)
  }
  tone(theme.red as Record<number, string>, '--nee-resolved-destructive')
  tone(theme.green as Record<number, string>, '--nee-resolved-success')
  tone(theme.yellow as Record<number, string>, '--nee-resolved-warning')

  function applyPalette(palette: Record<string, unknown>, prefix = '') {
    for (const [key, value] of Object.entries(palette)) {
      const path = prefix ? `${prefix}-${key}` : key
      const override = `--nee-univer-${path}`
      if (typeof value === 'object' && value !== null) {
        applyPalette(value as Record<string, unknown>, path)
      } else if (typeof value === 'string') {
        // Palette references such as `purple.500` stay as written unless overridden.
        const resolved = token(override) ? color(override, value) : value
        palette[key] = resolved
        container.style.setProperty(`--univer-${path}`, resolved)
      } else if (typeof value === 'number') {
        const raw = token(override)
        const resolved = raw && Number.isFinite(Number(raw)) ? Number(raw) : value
        palette[key] = resolved
        container.style.setProperty(`--univer-${path}`, String(resolved))
      }
    }
  }

  applyPalette(theme as unknown as Record<string, unknown>)
  return theme
}

/**
 * Color for cell text that has no color of its own (`--nee-cell-text`, the
 * editor text color by default).
 */
export function readCellText(probe: HTMLElement) {
  const value = getComputedStyle(probe).getPropertyValue('--nee-resolved-cell-text').trim()
  return resolveColor(value, 'rgb(0, 0, 0)')
}

const DARK_THEME = /\bdark\b/i

/**
 * Detect whether the host renders `element` in dark mode: a `.dark` class or a
 * `data-theme`/`data-mode`/`data-color-mode` containing "dark" on the element or
 * an ancestor, a `.light` marker, an explicit `color-scheme`, and finally the OS preference.
 */
export function detectDark(element: HTMLElement) {
  for (let node: HTMLElement | null = element.parentElement; node; node = node.parentElement) {
    if (node.classList.contains('dark')) return true
    if (node.classList.contains('light')) return false
    for (const attribute of ['data-theme', 'data-mode', 'data-color-mode', 'data-color-scheme']) {
      const value = node.getAttribute(attribute)
      if (value && DARK_THEME.test(value)) return true
      if (value && /\blight\b/i.test(value)) return false
    }
  }
  const scheme = getComputedStyle(element.parentElement ?? document.documentElement).colorScheme
  if (scheme === 'dark') return true
  if (scheme === 'light') return false
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false
}
