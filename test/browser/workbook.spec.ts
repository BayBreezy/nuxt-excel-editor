import { readFile } from 'node:fs/promises'
import { expect, test, type Locator } from '@playwright/test'
import { readXlsx } from 'hucre/xlsx'

async function download(editor: Locator, format: 'CSV' | 'XLSX') {
  const pending = editor.page().waitForEvent('download')
  await editor.getByRole('button', { name: `Download ${format}` }).click()
  return readFile(await (await pending).path())
}

async function downloadCsv(editor: Locator) {
  return (await download(editor, 'CSV')).toString('utf8')
}

function grid(editor: Locator) {
  return editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
}

test('renders the Nuxt route and downloads a recalculated workbook', async ({ page, request }) => {
  const response = await request.get('/demo')
  expect(await response.text()).toContain('Loading spreadsheet')
  await page.goto('/demo')
  const editor = page.locator('.budget-editor')
  await expect(editor.getByRole('button', { name: 'Open file' })).toBeEnabled({ timeout: 60_000 })
  await expect(editor.getByText('Budget', { exact: true })).toBeVisible()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Design,4,$400.00')
  const xlsx = await readXlsx(await download(editor, 'XLSX'), { readStyles: true })
  expect(xlsx.sheets[0]?.cells?.get('1,2')).toMatchObject({ formula: 'B2*Rates!$B$2', formulaResult: 400 })
  await editor.getByRole('tab', { name: 'Rates' }).click()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Design,100')
  await grid(editor).dblclick({ position: { x: 168, y: 49 } })
  await expect(editor.locator('[data-u-comp="formula-bar"] input').first()).toHaveValue('B2')
  await expect(editor.locator('[data-u-comp="formula-bar-actions"] .univer-text-green-600')).toBeVisible()
  await page.keyboard.press('ControlOrMeta+a')
  await page.keyboard.insertText('125')
  await page.keyboard.press('Enter')
  await editor.getByRole('tab', { name: 'Budget' }).click()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Design,4,$500.00')
  await grid(editor).click({ position: { x: 55, y: 28 } })
  await page.keyboard.press('ControlOrMeta+z')
  await editor.getByRole('tab', { name: 'Budget' }).click()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Design,4,$400.00')
  await grid(editor).click({ position: { x: 55, y: 28 } })
  // Univer binds redo to Cmd+Shift+Z on macOS and Ctrl+Y elsewhere.
  await page.keyboard.press(process.platform === 'darwin' ? 'Meta+Shift+z' : 'Control+y')
  await editor.getByRole('tab', { name: 'Budget' }).click()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Design,4,$500.00')
})

test('imports atomically, persists snapshots and remounts across Nuxt routes', async ({ page }) => {
  await page.goto('/demo')
  const editor = page.locator('.budget-editor')
  await expect(editor.getByRole('button', { name: 'Open file' })).toBeEnabled({ timeout: 60_000 })
  await editor.locator('input[type=file]').setInputFiles({
    name: 'invalid.xlsx',
    mimeType: 'application/octet-stream',
    buffer: Buffer.from('broken'),
  })
  await expect(editor.getByRole('alert')).toBeVisible()
  await expect(editor.getByText('Budget', { exact: true })).toBeVisible()
  await editor.locator('input[type=file]').setInputFiles({
    name: 'inventory.csv',
    mimeType: 'text/csv',
    buffer: Buffer.from('Product,Count\nPencils,12'),
  })
  await expect(editor.getByText('Sheet 1', { exact: true })).toBeVisible()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Pencils,12')
  await page.getByRole('button', { name: 'Save snapshot' }).click()
  await page.getByRole('link', { name: 'Read the docs' }).click()
  await expect(page.getByRole('heading', { name: 'Installation', exact: true })).toBeVisible()
  await page.getByRole('link', { name: 'Playground', exact: true }).first().click()
  await expect(editor.getByText('Budget', { exact: true })).toBeVisible()
  await page.getByRole('button', { name: 'Restore snapshot' }).click()
  await expect(editor.getByText('Sheet 1', { exact: true })).toBeVisible()
  await expect.poll(() => downloadCsv(editor), { timeout: 30_000 }).toContain('Pencils,12')
})

test('scopes themes and read-only access to individual editors', async ({ page }) => {
  await page.goto('/demo')
  const primary = page.locator('.budget-editor')
  await expect(primary.getByText('Budget', { exact: true })).toBeVisible({ timeout: 60_000 })
  await page.getByRole('checkbox', { name: 'Second editor' }).check()
  const second = page.getByRole('region', { name: 'Second workbook' })
  await expect(second.getByRole('button', { name: 'Download CSV' })).toBeEnabled()
  await expect(grid(primary)).toBeVisible()
  await expect(grid(second)).toBeVisible()
  await expect(primary).toHaveAttribute('data-nee-theme', 'ui-thing')
  await expect(primary.getByRole('button', { name: 'Open file' })).toHaveClass(/\bbg-primary\b/)
  await primary.evaluate((el) => {
    el.style.setProperty('--nee-file-bar-padding', '13px')
    el.style.setProperty('--nee-grid-line', 'oklch(1 0 0)')
    el.style.setProperty('--nee-univer-blue-500', '#223344')
  })
  await expect(primary.locator('[data-nee-slot="file-bar"]')).toHaveCSS('padding', '13px')
  const hostCard = await primary.evaluate((el) => getComputedStyle(el).getPropertyValue('--card').trim())
  expect(hostCard).toBeTruthy()
  await expect(primary).toHaveCSS('background-color', hostCard)
  await expect(second).toHaveCSS('background-color', 'rgb(23, 32, 40)')
  await expect(primary.locator('.nee-workbook')).toHaveCSS('--univer-primary-600', 'rgb(39, 109, 99)')
  await expect(primary.locator('.nee-workbook')).toHaveCSS('--univer-primary-100', 'rgb(229, 237, 236)')
  await expect(second.locator('.nee-workbook')).toHaveCSS('--univer-primary-600', 'rgb(213, 136, 245)')
  await page.getByRole('checkbox', { name: 'Read-only' }).check()
  await expect(primary.getByRole('button', { name: 'Open file' })).toHaveCount(0)
  await expect(second.getByRole('button', { name: 'Open file' })).toBeEnabled()
  await grid(primary).dblclick({ position: { x: 168, y: 49 } })
  await page.keyboard.type('12')
  await page.keyboard.press('Enter')
  await expect.poll(() => downloadCsv(primary), { timeout: 30_000 }).toContain('Design,4,$400.00')
  await page.getByRole('checkbox', { name: 'Dark theme' }).check()
  await expect(primary).toHaveAttribute('data-nee-appearance', 'dark')
  await expect(primary.locator('.nee-workbook')).toHaveCSS('--univer-primary-600', 'rgb(101, 201, 175)')
  await expect(primary.locator('.nee-workbook')).toHaveCSS('--univer-gray-200', 'rgb(255, 255, 255)')
  await expect(primary.locator('.nee-workbook')).toHaveCSS('--univer-blue-500', 'rgb(34, 51, 68)')
  await expect(second.locator('.nee-workbook')).toHaveCSS('--univer-primary-600', 'rgb(213, 136, 245)')
})

test('serves the Docd theme guide and the demo on a narrow viewport', async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 812 })
  await page.goto('/docs/theming/overview')
  await expect(page.getByRole('heading', { name: 'How theming works', exact: true })).toBeVisible()
  await expect(page.getByRole('region', { name: 'Theme playground workbook' }).locator('canvas').first()).toBeVisible({
    timeout: 60_000,
  })
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(375)
  await page.goto('/demo')
  await expect(page.getByRole('tab', { name: 'Budget' })).toBeVisible({ timeout: 60_000 })
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(375)
})
