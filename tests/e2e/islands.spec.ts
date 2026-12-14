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

// E2E-52: Overview draws loaded workbooks as workbooks, not as external files.
test('E2E-52: overview does not draw loaded workbooks as external', async ({ page }) => {
  await uploadFiles(page, ['cross-sheet.xlsx', 'external-ref.xlsx'])
  await waitForNodes(page)
  await page.getByTestId('view-overview').click()
  await expect(page.locator('[data-testid="sheet-node"][data-kind="workbook"]')).toHaveCount(2)
  await expect(page.locator('[data-testid="sheet-node"][data-kind="file"]')).toHaveCount(1)
})
