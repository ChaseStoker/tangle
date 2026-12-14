import { test, expect } from '@playwright/test'
import { uploadFile, waitForNodes } from './helpers'

test.describe('Themes', () => {
  test('toggles light → dark → light via toolbar button', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'light' })
    await page.goto('/')
    await uploadFile(page, 'cross-sheet.xlsx')
    await waitForNodes(page)

    const cycle = page.getByTestId('theme-cycle')
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'light')
    await expect(cycle).toHaveAttribute('aria-label', 'Theme: Light')

    await cycle.click()
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark')

    await cycle.click()
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'light')
  })

  test('starts in Dark when the system is dark', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'dark' })
    await page.goto('/')
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark')
  })

  test('Ctrl+\\ hotkey cycles themes', async ({ page, browserName }) => {
    // WebKit dispatches Meta on Mac runners; on Linux CI Control is correct.
    const mod = browserName === 'webkit' ? 'Meta' : 'Control'
    await page.emulateMedia({ colorScheme: 'light' })
    await page.goto('/')
    await uploadFile(page, 'cross-sheet.xlsx')
    await waitForNodes(page)

    await expect(page.locator('html')).toHaveAttribute('data-theme', 'light')
    await page.keyboard.press(`${mod}+Backslash`)
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark')
    await page.keyboard.press(`${mod}+Backslash`)
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'light')
  })

  test('theme choice persists across reload', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'light' })
    await page.goto('/')
    await uploadFile(page, 'cross-sheet.xlsx')
    await waitForNodes(page)

    await page.getByTestId('theme-cycle').click()
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark')

    await page.reload()
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark')
    expect(await page.evaluate(() => localStorage.getItem('tangle.theme'))).toBe('dark')
  })

  test('a retired theme saved by an older version falls back to the system theme', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'dark' })
    await page.goto('/')
    await page.evaluate(() => localStorage.setItem('tangle.theme', 'cinematic'))
    await page.reload()
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark')
  })
})
