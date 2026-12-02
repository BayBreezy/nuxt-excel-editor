import { expect, test, type Locator, type Page } from '@playwright/test'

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

function rootVar(page: Page, name: string) {
  return page.evaluate((prop) => getComputedStyle(document.documentElement).getPropertyValue(prop).trim(), name)
}

test('renders the Docd landing hero with a live editor in the iframe', async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('heading', { level: 1 })).toContainText(
    'Spreadsheets that look like the rest of your app',
  )
  await expect(page.getByRole('link', { name: 'Get started' })).toHaveAttribute(
    'href',
    '/docs/getting-started/installation',
  )
  const frame = page.frameLocator('iframe')
  const editor = frame.getByRole('region', { name: 'Launch plan workbook' })
  await ready(editor)
  // Tailwind utilities on the component beat the editor's own styles.
  await expect(editor).toHaveCSS('border-top-width', '0px')
  await expect(editor).toHaveCSS('border-top-left-radius', '0px')
})

test('only the chromeless embed page locks page scrolling', async ({ page }) => {
  // In dev every page's global CSS is loaded, so an unscoped rule would leak here.
  for (const path of ['/', '/docs/getting-started/configuration']) {
    await page.goto(path)
    await expect(page.locator('html')).not.toHaveCSS('overflow-y', 'hidden')
    await expect(page.locator('body')).not.toHaveCSS('overflow-y', 'hidden')
  }
  await page.goto('/embed/hero')
  await expect(page.locator('html')).toHaveCSS('overflow-y', 'hidden')
})

test('follows the host theme class and dark mode without a reload', async ({ page }) => {
  await page.goto('/docs/guide/workbook-mode')
  const editor = page.getByRole('region', { name: 'Budget workbook' })
  await ready(editor)
  await page.evaluate(() => {
    document.documentElement.classList.remove('dark')
    for (const name of [...document.documentElement.classList])
      if (name.startsWith('theme-')) document.documentElement.classList.remove(name)
    document.documentElement.classList.add('theme-zinc')
  })
  await expect.poll(() => univerVar(editor, '--univer-gray-0')).toBe('rgb(255, 255, 255)')
  const zincAccent = await univerVar(editor, '--univer-primary-600')

  await page.evaluate(() => document.documentElement.classList.replace('theme-zinc', 'theme-rose'))
  await expect.poll(() => univerVar(editor, '--univer-primary-600')).not.toBe(zincAccent)

  await page.evaluate(() => document.documentElement.classList.add('dark'))
  await expect(editor).toHaveAttribute('data-nee-appearance', 'dark')
  await expect
    .poll(async () => {
      const [r, g, b] = (await univerVar(editor, '--univer-gray-0')).match(/\d+/g)!.map(Number)
      return (r! + g! + b!) / 3
    })
    .toBeLessThan(80)
})

test('paints unstyled cell text with the --nee-cell-text color', async ({ page }) => {
  await page.goto('/docs/guide/workbook-mode')
  const editor = page.getByRole('region', { name: 'Budget workbook' })
  await ready(editor)
  // Count canvas pixels close to magenta; nothing else in the grid uses it.
  const magentaPixels = () =>
    grid(editor).evaluate((canvas: HTMLCanvasElement) => {
      const { data } = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height)
      let count = 0
      for (let index = 0; index < data.length; index += 4) {
        if (data[index]! > 180 && data[index + 1]! < 90 && data[index + 2]! > 180) count++
      }
      return count
    })
  expect(await magentaPixels()).toBe(0)
  await editor.evaluate((el) => el.style.setProperty('--nee-cell-text', 'rgb(255, 0, 255)'))
  await expect.poll(magentaPixels).toBeGreaterThan(20)
})

test('keeps chosen colors and never saves the theme text color', async ({ page }) => {
  await page.goto('/docs/guide/workbook-mode')
  const editor = page.getByRole('region', { name: 'Budget workbook' })
  await ready(editor)
  // The component's exposed API, reached through Vue's dev-mode instance handle.
  type Exposed = { getUniverAPI(): unknown; getSnapshot(): unknown }
  const api = (body: string, arg?: unknown) =>
    editor.evaluate(
      (el, [code, value]) => {
        const exposed = (el as unknown as { __vueParentComponent: { exposed: Exposed } }).__vueParentComponent.exposed
        return new Function('exposed', 'value', code as string)(exposed, value)
      },
      [body, arg] as const,
    )
  await api(`
    const sheet = exposed.getUniverAPI().getActiveWorkbook().getActiveSheet()
    sheet.getRange('A4').setValue('Plain')
    sheet.getRange('A5').setValue('Black').setFontColor('#000000')
    sheet.getRange('A6').setValue('Navy fill').setBackgroundColor('#1e3a8a')`)
  const rendered = (a1: string) =>
    api(
      `
    const workbook = exposed.getUniverAPI().getActiveWorkbook()
    const sheet = workbook.getActiveSheet()
    const range = sheet.getRange(value)
    const cell = sheet.getSheet().getCell(range.getRow(), range.getColumn())
    const style = typeof cell.s === 'string' ? workbook.getWorkbook().getStyles().get(cell.s) : cell.s
    return style?.cl?.rgb ?? null`,
      a1,
    )
  expect(await rendered('A5')).toBe('#000000')
  expect(await rendered('A6')).toBe('#ffffff')
  expect(await rendered('A4')).not.toBeNull()

  // Type into the plain and filled cells; the rendered color must not be saved.
  // A real click switches on keyboard editing.
  await grid(editor).click({ position: { x: 300, y: 120 } })
  for (const a1 of ['A4', 'A6']) {
    await api(`exposed.getUniverAPI().getActiveWorkbook().getActiveSheet().getRange(value).activate()`, a1)
    await page.keyboard.type('edited')
    await page.keyboard.press('Enter')
  }
  const saved = await api(`
    const { workbook } = exposed.getSnapshot()
    const sheet = Object.values(workbook.sheets)[0]
    const color = cell => (typeof cell.s === 'string' ? workbook.styles[cell.s] : cell.s)?.cl?.rgb ?? null
    return { A4: [sheet.cellData[3][0].v, color(sheet.cellData[3][0])], A5: color(sheet.cellData[4][0]), A6: [sheet.cellData[5][0].v, color(sheet.cellData[5][0])] }`)
  expect(saved).toEqual({ A4: ['edited', null], A5: '#000000', A6: ['edited', null] })
})

test('reads Nuxt UI, Tailwind and plain CSS tokens', async ({ page }) => {
  await page.goto('/docs/examples/stacks')
  const nuxtUi = page.getByRole('region', { name: 'Nuxt UI workbook' })
  await ready(nuxtUi)
  expect(await univerVar(nuxtUi, '--univer-primary-600')).toBe('rgb(0, 161, 85)')
  await expect(nuxtUi).toHaveCSS('border-top-left-radius', '8px')

  await page.getByRole('tab', { name: 'Tailwind' }).click()
  const tailwind = page.getByRole('region', { name: 'Tailwind workbook' })
  await ready(tailwind)
  expect(await univerVar(tailwind, '--univer-primary-600')).toBe('rgb(225, 29, 72)')

  await page.getByRole('tab', { name: 'Plain CSS' }).click()
  const plain = page.getByRole('region', { name: 'Plain CSS workbook' })
  await ready(plain)
  expect(await univerVar(plain, '--univer-gray-0')).toBe('rgb(253, 251, 247)')
  expect(await univerVar(plain, '--univer-primary-600')).toBe('rgb(180, 83, 9)')
})

test('gives body-level menus the palette of the last focused editor', async ({ page }) => {
  await page.goto('/demo')
  const primary = page.locator('.budget-editor')
  await ready(primary)
  await page.getByRole('checkbox', { name: 'Second editor' }).check()
  const second = page.getByRole('region', { name: 'Second workbook' })
  await ready(second)
  await grid(second).click({ position: { x: 120, y: 80 } })
  await expect.poll(() => rootVar(page, '--univer-primary-600')).toBe('rgb(213, 136, 245)')
  await grid(primary).click({ position: { x: 120, y: 80 } })
  await expect.poll(() => rootVar(page, '--univer-primary-600')).toBe('rgb(39, 109, 99)')
})

test('does not reset the host page scrollbar color', async ({ page }) => {
  await page.goto('/demo')
  await ready(page.locator('.budget-editor'))
  const color = await page.evaluate(() => {
    const style = document.createElement('style')
    style.textContent = 'html { scrollbar-color: rgb(255, 0, 0) rgb(0, 0, 255); }'
    document.head.append(style)
    const probe = document.createElement('div')
    document.body.append(probe)
    return getComputedStyle(probe).scrollbarColor
  })
  expect(color).toBe('rgb(255, 0, 0) rgb(0, 0, 255)')
})

test('edits records, protects read-only columns, and reports changes', async ({ page }) => {
  await page.goto('/docs/guide/records-mode')
  const editor = page.getByRole('region', { name: 'Task records' })
  await ready(editor)
  const rows = page.getByLabel('Rows')
  await expect(rows).toContainText('"title": "Write the brief"')

  // Row headers are about 46px wide and rows 24px tall; ID is 60px and Task 220px.
  await grid(editor).click({ position: { x: 200, y: 56 } })
  await page.keyboard.type('Draft the brief')
  await page.keyboard.press('Enter')
  await expect(rows).toContainText('"title": "Draft the brief"')
  await expect(page.getByRole('status').filter({ hasText: 'updated' })).toContainText('1 updated')

  await grid(editor).click({ position: { x: 75, y: 56 } })
  await page.keyboard.type('99')
  await page.keyboard.press('Enter')
  await page.waitForTimeout(300)
  await expect(rows).not.toContainText('"id": 99')
  await expect(rows).toContainText('"id": 1,')

  await page.getByRole('button', { name: 'Add task' }).click()
  await expect(rows).toContainText('"title": "New task"')
})

// Read a cell through the editor's exposed Univer API.
function cell(editor: Locator, address: string, display = false) {
  return editor.evaluate(
    (element, [a, d]) => {
      type ExposedApi = {
        getActiveWorkbook(): {
          getActiveSheet(): { getRange(a: string): { getValue(): unknown; getDisplayValue(): string } }
        }
      }
      type Instance = { exposed?: { getUniverAPI?: () => ExposedApi }; parent?: Instance }
      let component = (element as unknown as { __vueParentComponent?: Instance }).__vueParentComponent
      while (component && !component.exposed?.getUniverAPI) component = component.parent
      const range = component.exposed.getUniverAPI().getActiveWorkbook().getActiveSheet().getRange(a)
      return d ? range.getDisplayValue() : range.getValue()
    },
    [address, display] as const,
  )
}

test('read-only editors reject typing and clearing cells', async ({ page }) => {
  await page.goto('/docs/examples/report')
  const editor = page.getByRole('region', { name: 'Launch plan report' })
  await ready(editor)
  // A 20px column header, then 24px rows: y=80 is row 3. Column A starts after a 46px row header.
  await grid(editor).click({ position: { x: 120, y: 80 } })
  await page.keyboard.press('Delete')
  await page.keyboard.type('zz')
  await page.keyboard.press('Enter')
  await page.waitForTimeout(300)
  expect(await cell(editor, 'A3')).toBe('Wireframes')
})

test('records mode shows dates with their format and accepts them as valid', async ({ page }) => {
  await page.goto('/docs/examples/crud-grid')
  const editor = page.getByRole('region', { name: 'Task records' })
  await ready(editor)
  expect(await cell(editor, 'F2', true)).toBe('2026-12-01')
  await expect(page.getByText('All rows are valid.')).toBeVisible()
})

test('mounting editors does not steal focus or scroll the page', async ({ page }) => {
  await page.goto('/docs/guide/files')
  await ready(page.getByRole('region', { name: 'File exchange workbook' }))
  expect(await page.evaluate(() => [document.activeElement?.tagName, window.scrollY])).toEqual(['BODY', 0])
})

test('imports a dropped CSV file', async ({ page }) => {
  await page.goto('/docs/guide/files')
  const editor = page.getByRole('region', { name: 'File exchange workbook' })
  await ready(editor)
  await editor.evaluate((element) => {
    const transfer = new DataTransfer()
    transfer.items.add(new File(['Product,Count\nPencils,12'], 'stock.csv', { type: 'text/csv' }))
    for (const type of ['dragenter', 'dragover', 'drop']) {
      element
        .querySelector('.nee-workbook')!
        .dispatchEvent(new DragEvent(type, { bubbles: true, cancelable: true, dataTransfer: transfer }))
    }
  })
  await expect(editor.getByText('Sheet 1', { exact: true })).toBeVisible()
  await expect(editor.locator('[data-nee-slot="dropzone"]')).toHaveCount(0)
})
