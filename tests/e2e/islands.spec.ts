import { test, expect } from '@playwright/test'
import { uploadFiles, waitForNodes } from './helpers'

test.beforeEach(async ({ page }) => {
  await page.goto('/')
})

// E2E-50: Sheets are grouped in one island per workbook, external files dashed apart.
test('E2E-50: each workbook gets an island', async ({ page }) => {
  await uploadFiles(page, ['cross-sheet.xlsx', 'external-ref.xlsx'])
  await waitForNodes(page)
  await expect(page.getByTestId('island').filter({ hasText: 'cross-sheet.xlsx' })).toContainText('2 sheets')
  await expect(page.getByTestId('island').filter({ hasText: 'external-ref.xlsx' })).toContainText('1 sheet')
  await expect(page.getByTestId('island').filter({ hasText: 'not loaded' })).toHaveCount(1)
})

// E2E-51: Hover peeks at a sheet; clicking opens its card, and Close shuts it.
test('E2E-51: hover peeks, click opens the card, Close closes it', async ({ page }) => {
  await uploadFiles(page, ['cross-sheet.xlsx'])
  await waitForNodes(page)
  const node = page.getByTestId('sheet-node').filter({ hasText: 'Sheet1' })

  await node.hover()
  await expect(page.getByTestId('sheet-peek')).toContainText('Click for details')

  await node.click()
  const card = page.getByTestId('sheet-card')
  await expect(card).toContainText('cross-sheet.xlsx')
  await expect(page.getByTestId('detail-panel')).toBeVisible()

  await card.getByRole('button', { name: 'Close' }).click()
  await expect(card).toBeHidden()
  await expect(page.getByTestId('stats-panel')).toBeVisible()
})

// E2E-53: Focus lines up what feeds a sheet and what reads from it; Back and Exit focus undo it.
test('E2E-53: focus columns, Back and Exit focus', async ({ page }) => {
  await uploadFiles(page, ['finance-model.xlsx'])
  await waitForNodes(page)
  const sheet = (name: string) => page.getByTestId('sheet-node').filter({ hasText: name }).first()
  const bar = page.getByTestId('focus-panel')

  await sheet('Balance').click()
  await page.getByTestId('sheet-card').getByRole('button', { name: 'Focus' }).click()
  await expect(bar).toContainText('Focused on Balance')
  await expect(page.getByTestId('focus-label')).toHaveText(['Feeds it', 'Reads from it'])
  await expect(page.getByTestId('island')).toHaveCount(0)

  await sheet('CashFlow').click()
  await page.getByTestId('sheet-card').getByRole('button', { name: 'Focus' }).click()
  await expect(bar).toContainText('Focused on CashFlow')

  await page.getByTestId('focus-back').click()
  await expect(bar).toContainText('Focused on Balance')

  await bar.getByRole('button', { name: 'Exit focus' }).click()
  await expect(bar).toBeHidden()
  await expect(page.getByTestId('island').first()).toBeVisible()

  // Escape leaves focus too.
  await sheet('Balance').click()
  await page.getByTestId('sheet-card').getByRole('button', { name: 'Focus' }).click()
  await expect(bar).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(bar).toBeHidden()
})

// E2E-54: picking a layout while focused leaves focus and lays the whole graph out again.
test('E2E-54: Reset during focus returns to islands', async ({ page }) => {
  await uploadFiles(page, ['finance-model.xlsx'])
  await waitForNodes(page)
  await page.getByTestId('sheet-node').filter({ hasText: 'Balance' }).first().click()
  await page.getByTestId('sheet-card').getByRole('button', { name: 'Focus' }).click()
  await expect(page.getByTestId('focus-panel')).toBeVisible()
  await expect(page.getByTestId('island')).toHaveCount(0)

  await page.getByTestId('reorganize').click()
  await page.getByTestId('layout-reset').click()
  await expect(page.getByTestId('focus-panel')).toBeHidden()
  await expect(page.getByTestId('focus-label')).toHaveCount(0)
  await expect(page.getByTestId('island').first()).toBeVisible()
})

// E2E-63: Focus shows the longest chain through the sheet; clicking a step focuses it.
test('E2E-63: focus chain strip', async ({ page }) => {
  await uploadFiles(page, ['finance-model.xlsx'])
  await waitForNodes(page)
  await page.getByTestId('sheet-node').filter({ hasText: 'Balance' }).first().click()
  await page.getByTestId('sheet-card').getByRole('button', { name: 'Focus' }).click()

  const strip = page.getByTestId('focus-chain')
  await expect(strip).toContainText('Longest chain through Balance')
  await expect(strip.locator('[aria-current="step"]')).toHaveText('Balance')
  const steps = strip.getByTestId('focus-chain-step')
  expect(await steps.count()).toBeGreaterThanOrEqual(2)

  const other = steps.filter({ hasNotText: 'Balance' }).first()
  const name = (await other.textContent())!
  await other.click()
  await expect(page.getByTestId('focus-panel')).toContainText(`Focused on ${name}`)
  await expect(strip.locator('[aria-current="step"]')).toHaveText(name)
})

// E2E-65: On a busy graph links rest faint; hovering a sheet lights its own links and fades the rest.
test('E2E-65: busy graph links rest faint and light up on hover', async ({ page }) => {
  const dir = 'models/three-statement/'
  await uploadFiles(page, ['Board-Pack.xlsx', 'DCF-Valuation.xlsx', 'Drivers.xlsx', 'Operating-Model.xlsx'].map((f) => dir + f))
  await waitForNodes(page)
  const opacities = () => page.locator('.react-flow__edge-path').evaluateAll((paths) => paths.map((p) => (p as SVGPathElement).style.opacity))

  await expect.poll(async () => new Set(await opacities())).toEqual(new Set(['0.7']))

  await page.getByTestId('sheet-node').filter({ hasText: 'DCF' }).first().hover()
  await expect.poll(async () => (await opacities()).filter((o) => o === '1').length).toBeGreaterThan(0)
  const after = await opacities()
  expect(after.every((o) => o === '1' || o === '0.12')).toBe(true)

  await page.mouse.move(5, 890)
  await expect.poll(async () => new Set(await opacities())).toEqual(new Set(['0.7']))
})
