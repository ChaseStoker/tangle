import { test, expect } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { fixturePath, uploadFile, waitForNodes } from './helpers'

test.beforeEach(async ({ page }) => {
  await page.goto('/')
})

// E2E-27: Unicode filename (财务数据.xlsx) appears in sidebar after upload
test('E2E-27: unicode filename appears in sidebar after upload', async ({ page }) => {
  await uploadFile(page, '财务数据.xlsx')
  await waitForNodes(page)

  // The filename should appear in the file list
  await expect(
    page.getByTestId('file-list-item').filter({ hasText: '财务数据' })
  ).toBeVisible()
})

// E2E-28: Unicode filename fixture renders graph nodes
test('E2E-28: unicode filename fixture renders graph nodes', async ({ page }) => {
  await uploadFile(page, '财务数据.xlsx')
  await waitForNodes(page)

  // At least one node should be visible
  await expect(page.getByTestId('sheet-node').first()).toBeVisible()
})

// E2E-29: Adding a file that is already loaded changes nothing and says so
test('E2E-29: adding the same file again keeps one copy', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await waitForNodes(page)
  await uploadFile(page, 'cross-sheet.xlsx')

  await expect(page.getByTestId('upload-notice')).toContainText('cross-sheet.xlsx is already loaded')
  await expect(page.getByTestId('file-list-item').filter({ hasText: 'cross-sheet.xlsx' })).toHaveCount(1)
  await expect(page.getByTestId('island').filter({ hasText: 'cross-sheet (2)' })).toHaveCount(0)
})

// E2E-30: Two different files of one name in one upload both stay, numbered; a changed
// version added later replaces the loaded one
test('E2E-30: same-named files of one upload are numbered, a later version replaces', async ({ page }) => {
  const input = page.locator('input[type="file"]')
  const a = readFileSync(fixturePath('cross-sheet.xlsx'))
  const b = readFileSync(fixturePath('circular.xlsx'))
  await input.setInputFiles([
    { name: 'TB.xlsx', mimeType: 'application/octet-stream', buffer: a },
    { name: 'TB.xlsx', mimeType: 'application/octet-stream', buffer: b },
  ])
  await waitForNodes(page)
  await expect(page.getByTestId('file-list-item').filter({ hasText: 'TB.xlsx' })).toHaveCount(2)
  await expect(page.getByTestId('island').filter({ hasText: 'TB (2)' })).toBeVisible()

  await input.setInputFiles([{ name: 'Other.xlsx', mimeType: 'application/octet-stream', buffer: a }])
  await input.setInputFiles([{ name: 'Other.xlsx', mimeType: 'application/octet-stream', buffer: b }])
  await expect(page.getByTestId('upload-notice')).toContainText('Replaced Other.xlsx')
  await expect(page.getByTestId('file-list-item').filter({ hasText: 'Other.xlsx' })).toHaveCount(1)
})

// E2E-30b: Lock files and other files are skipped with a notice; a damaged workbook is refused
test('E2E-30b: lock, unsupported and damaged files are reported, not loaded', async ({ page }) => {
  const input = page.locator('input[type="file"]')
  await input.setInputFiles([
    { name: '~$Budget.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from('\u0005chase                                               ') },
    { name: 'comps.csv', mimeType: 'text/csv', buffer: Buffer.from('a,b\n1,2\n') },
    { name: 'Damaged.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from('not a zip at all') },
    { name: 'cross-sheet.xlsx', mimeType: 'application/octet-stream', buffer: readFileSync(fixturePath('cross-sheet.xlsx')) },
  ])
  await waitForNodes(page)
  await expect(page.getByTestId('upload-notice')).toContainText('Skipped ~$Budget.xlsx')
  await expect(page.getByTestId('upload-notice')).toContainText('Skipped comps.csv')
  await expect(page.getByTestId('upload-error')).toContainText("Damaged.xlsx isn't a valid Excel file")
  await expect(page.getByTestId('file-list-item')).toHaveCount(1)
})

// E2E-31: Structured-ref fixture uploads without error
test('E2E-31: structured-ref fixture uploads without error', async ({ page }) => {
  await uploadFile(page, 'structured-ref.xlsx')
  await waitForNodes(page)

  // No error shown
  await expect(page.getByTestId('upload-error')).not.toBeVisible()

  // Filename in sidebar
  await expect(
    page.getByTestId('file-list-item').filter({ hasText: 'structured-ref' })
  ).toBeVisible()
})

// E2E-32: Empty workbook uploads without error and shows filename
test('E2E-32: empty workbook uploads without error', async ({ page }) => {
  await uploadFile(page, 'empty.xlsx')

  // Empty workbook may not render nodes (0 cross-sheet refs), but no error should appear
  await expect(page.getByTestId('upload-error')).not.toBeVisible()

  // Filename should appear in sidebar
  await expect(
    page.getByTestId('file-list-item').filter({ hasText: 'empty.xlsx' })
  ).toBeVisible()
})

// E2E-33: Circular reference fixture uploads without crashing
test('E2E-33: circular reference fixture uploads without crash', async ({ page }) => {
  await uploadFile(page, 'circular.xlsx')
  await waitForNodes(page)

  // App should not crash — nodes should still render
  await expect(page.getByTestId('sheet-node').first()).toBeVisible()
  await expect(page.getByTestId('upload-error')).not.toBeVisible()
})

// E2E-34: Hub-and-spoke uploads and renders external reference nodes
test('E2E-34: hub-and-spoke renders external reference nodes', async ({ page }) => {
  await uploadFile(page, 'hub-and-spoke.xlsx')
  await waitForNodes(page)

  // hub-and-spoke has 5 external file refs — should render multiple nodes
  const count = await page.getByTestId('sheet-node').count()
  expect(count).toBeGreaterThan(1)
})

// E2E-35: Non-Excel file shows error and upload input remains available
test('E2E-35: non-excel file shows error, input still available', async ({ page }) => {
  await uploadFile(page, 'not-excel.txt')

  const error = page.getByTestId('upload-error')
  await error.waitFor({ state: 'visible' })
  await expect(error).toContainText('Excel')

  // File input still present — app not crashed
  await expect(page.locator('input[type="file"]')).toBeAttached()
})
