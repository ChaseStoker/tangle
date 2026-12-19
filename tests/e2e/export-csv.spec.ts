import { test, expect } from '@playwright/test'
import { openViewOptions, uploadFile, waitForNodes } from './helpers'

test.beforeEach(async ({ page }) => {
  await page.goto('/')
})

test('E2E-70: View options exports the shown links as CSV', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await waitForNodes(page)

  await openViewOptions(page)
  const downloadPromise = page.waitForEvent('download')
  await page.getByTestId('export-csv').click()
  const download = await downloadPromise
  expect(download.suggestedFilename()).toMatch(/^tangle-links-.*\.csv$/)

  const path = await download.path()
  const { readFileSync } = await import('node:fs')
  const text = readFileSync(path, 'utf8').replace(/^\uFEFF/, '')
  const lines = text.trimEnd().split('\r\n')
  expect(lines[0]).toBe('Link kind,From workbook,From sheet,Cells read,To workbook,To sheet,Formula cell,Formula')
  expect(lines.length).toBeGreaterThan(1)
  expect(lines[1]).toContain('cross-sheet.xlsx')
})
