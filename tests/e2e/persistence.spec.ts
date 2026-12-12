import { test, expect, type Page } from '@playwright/test'
import { uploadFile, waitForNodes } from './helpers'

// Runs against the Vite dev server, so React StrictMode's double-invoked
// effects are exercised on every restore.

const fileItems = (page: Page) => page.getByTestId('file-list-item')

// Saves commit a few tens of ms after the file list updates, and a reload
// aborts any write still in flight. Wait for the store itself before reloading.
// This read queues behind pending writes, so it sees them once they commit.
const savedCount = (page: Page) => page.evaluate(() => new Promise<number>((resolve, reject) => {
  const open = indexedDB.open('tangle-files', 1)
  open.onerror = () => reject(open.error)
  open.onsuccess = () => {
    const db = open.result
    const req = db.transaction('files').objectStore('files').count()
    req.onsuccess = () => { db.close(); resolve(req.result) }
    req.onerror = () => reject(req.error)
  }
}))

test.beforeEach(async ({ page }) => {
  await page.goto('/')
})

test('PERSIST-01: uploaded file is restored after reload', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await waitForNodes(page)
  await expect.poll(() => savedCount(page)).toBe(1)

  await page.reload()
  await expect(fileItems(page)).toHaveCount(1)
  await expect(page.getByTestId('restored-notice')).toBeVisible()
  await waitForNodes(page)
})

test('PERSIST-02: removed file stays removed after reload', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await uploadFile(page, 'circular.xlsx')
  await expect(fileItems(page)).toHaveCount(2)

  await fileItems(page).filter({ hasText: 'cross-sheet.xlsx' }).hover()
  await fileItems(page).filter({ hasText: 'cross-sheet.xlsx' }).getByRole('button', { name: 'Remove file' }).click()
  await expect(fileItems(page)).toHaveCount(1)
  await expect.poll(() => savedCount(page)).toBe(1)

  await page.reload()
  await expect(fileItems(page)).toHaveCount(1)
  await expect(fileItems(page).first()).toContainText('circular.xlsx')
})

test('PERSIST-03: Clear all leaves nothing to restore', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await expect(fileItems(page)).toHaveCount(1)
  await page.getByTestId('clear-all-files').click()
  await expect(fileItems(page)).toHaveCount(0)
  await expect.poll(() => savedCount(page)).toBe(0)

  await page.reload()
  await expect(page.getByText('No files yet.')).toBeVisible()
  await expect(fileItems(page)).toHaveCount(0)
})

test('PERSIST-04: back-to-back uploads both survive and persist', async ({ page }) => {
  // Second upload starts before the first finishes reading/parsing.
  await Promise.all([uploadFile(page, 'cross-sheet.xlsx'), uploadFile(page, 'circular.xlsx')])
  await expect(fileItems(page)).toHaveCount(2)
  await expect.poll(() => savedCount(page)).toBe(2)

  await page.reload()
  await expect(fileItems(page)).toHaveCount(2)
})

test('PERSIST-05: a corrupt saved file does not block restoring the others', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await expect(fileItems(page)).toHaveCount(1)

  // Seed a record whose bytes are a truncated ZIP (plain text would parse as CSV).
  await page.evaluate(() => new Promise<void>((resolve, reject) => {
    const open = indexedDB.open('tangle-files', 1)
    open.onerror = () => reject(open.error)
    open.onsuccess = () => {
      const db = open.result
      const tx = db.transaction('files', 'readwrite')
      tx.objectStore('files').put({ id: 'corrupt', name: 'broken.xlsx', data: new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3]).buffer })
      tx.oncomplete = () => { db.close(); resolve() }
      tx.onerror = () => reject(tx.error)
    }
  }))

  await page.reload()
  await expect(fileItems(page)).toHaveCount(1)
  await expect(page.getByTestId('storage-error')).toContainText('broken.xlsx')

  // The unreadable copy is dropped, so the warning does not repeat on every load.
  await expect.poll(() => savedCount(page)).toBe(1)
  await page.reload()
  await expect(fileItems(page)).toHaveCount(1)
  await expect(page.getByTestId('storage-error')).toHaveCount(0)
})
