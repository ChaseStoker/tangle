import { test, expect } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { fixturePath, waitForNodes } from './helpers'

// A first visit: nothing saved, so the sidebar's default applies.
test.use({ storageState: { cookies: [], origins: [] } })

// E2E-61: The workbook sidebar starts closed, so the graph gets the whole window; the button opens it.
test('E2E-61: sidebar starts closed and opens from the top-left button', async ({ page }) => {
  await page.goto('/')
  const toggle = page.getByTestId('sidebar-toggle')
  await expect(toggle).toHaveAttribute('aria-expanded', 'false')
  await toggle.click()
  await expect(toggle).toHaveAttribute('aria-expanded', 'true')
  await expect(page.getByRole('complementary', { name: 'Workbooks' })).toBeVisible()
})

// E2E-62: Files dropped on the window, outside the sidebar, load like picked ones.
test('E2E-62: dropping a file anywhere loads it', async ({ page }) => {
  await page.goto('/')
  const bytes = [...readFileSync(fixturePath('cross-sheet.xlsx'))]
  const transfer = await page.evaluateHandle((data) => {
    const dt = new DataTransfer()
    dt.items.add(new File([new Uint8Array(data)], 'cross-sheet.xlsx'))
    return dt
  }, bytes)
  await page.locator('.app-shell').dispatchEvent('dragover', { dataTransfer: transfer })
  await page.locator('.app-shell').dispatchEvent('drop', { dataTransfer: transfer })
  await waitForNodes(page)
  await expect(page.getByTestId('graph-subtitle')).toContainText('1 workbook')
})
