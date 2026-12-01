import { expect, test, type Locator } from '@playwright/test'

const variant = process.env.CONSUMER_VARIANT ?? 'plain'

function grid(editor: Locator) {
  return editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
}

async function ready(editor: Locator) {
  await expect(editor).toHaveAttribute('aria-busy', 'false', { timeout: 60_000 })
  await expect(grid(editor)).toBeVisible()
}

function univerVar(editor: Locator, name: string) {
  return editor
    .locator('.nee-workbook')
    .evaluate((el, prop) => getComputedStyle(el).getPropertyValue(prop).trim(), name)
}

test('server-renders the editor shell', async ({ request }) => {
  const html = await (await request.get('/')).text()
  expect(html).toContain('class="nee-editor')
  expect(html).toContain('aria-label="Workbook"')
})

test('mounts, edits a workbook and saves it with the composables', async ({ page }) => {
  const errors: string[] = []
  page.on('pageerror', (error) => errors.push(error.message))
  await page.goto('/')
  const editor = page.getByRole('region', { name: 'Workbook' })
  await ready(editor)

  await grid(editor).click({ position: { x: 80, y: 30 } })
  await page.keyboard.type('Hello')
  await page.keyboard.press('Enter')
  await expect.poll(() => page.evaluate(() => localStorage.getItem('nee:consumer') ?? '')).toContain('Hello')

  await page.getByRole('button', { name: 'Count sheets' }).click()
  await expect(page.getByTestId('sheets')).toHaveText('1')
  expect(errors).toEqual([])
})

test('edits records through v-model:rows', async ({ page }) => {
  await page.goto('/')
  const editor = page.getByRole('region', { name: 'Items' })
  await ready(editor)
  await grid(editor).click({ position: { x: 150, y: 56 } })
  await page.keyboard.type('Plums')
  await page.keyboard.press('Enter')
  await expect(page.getByTestId('rows')).toContainText('"name":"Plums"')
})

test('takes its colors from the host app', async ({ page }) => {
  await page.goto('/')
  const editor = page.getByRole('region', { name: 'Workbook' })
  await ready(editor)
  if (variant === 'nuxt-ui') {
    // Nuxt UI's primary drives the accent, and Tailwind utilities win.
    const primary = await page.evaluate(() => {
      // Resolve Nuxt UI's OKLCH primary to the rgb() the editor hands Univer.
      const context = document.createElement('canvas').getContext('2d', { willReadFrequently: true })!
      context.fillStyle = getComputedStyle(document.documentElement).getPropertyValue('--ui-primary')
      context.fillRect(0, 0, 1, 1)
      const [red, green, blue] = context.getImageData(0, 0, 1, 1).data
      return `rgb(${red}, ${green}, ${blue})`
    })
    expect(primary).not.toBe('')
    await expect.poll(() => univerVar(editor, '--univer-primary-600')).toBe(primary)
    await expect(editor).toHaveCSS('height', '420px')
    await expect(editor).toHaveCSS('border-top-left-radius', '0px')
  } else {
    await expect.poll(() => univerVar(editor, '--univer-primary-600')).toBe('rgb(200, 30, 90)')
  }
})
