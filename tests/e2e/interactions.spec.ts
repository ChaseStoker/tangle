import { test, expect } from '@playwright/test'
import { uploadFile, waitForNodes, waitForDetailPanel } from './helpers'

test.beforeEach(async ({ page }) => {
  await page.goto('/')
})

// E2E-05: The Matrix tab shows one row per sheet and one cell per link
test('E2E-05: Matrix shows a row per sheet and a cell per link', async ({ page }) => {
  // cross-sheet.xlsx has 2 sheets, and Sheet1 reads from Sheet2
  await uploadFile(page, 'cross-sheet.xlsx')
  await waitForNodes(page)

  await page.getByTestId('view-matrix').click()
  await expect(page.getByTestId('matrix-row')).toHaveCount(2)
  await expect(page.getByTestId('matrix-cell')).toHaveCount(1)
  await expect(page.getByTestId('matrix-cell')).toHaveAccessibleName(/^Sheet1 reads Sheet2, \d+ references?$/)
})

// E2E-06: Toggling edge kind filter removes those edges from graph
test('E2E-06: toggling edge filter removes edges from graph', async ({ page }) => {
  await uploadFile(page, 'external-ref.xlsx')
  await waitForNodes(page)

  // Capture edge count before toggle (external edges visible by default)
  const edgesBefore = await page.locator('.react-flow__edge').count()
  expect(edgesBefore).toBeGreaterThan(0)

  // Toggle external edges off
  await page.getByTestId('edge-filter-external').click()

  // After toggle, edge count should decrease (React Flow removes edge elements from DOM)
  // Use not.toHaveCount — Playwright retries until assertion passes
  await expect(page.locator('.react-flow__edge')).not.toHaveCount(edgesBefore)

  // Toggle back on — edges should be restored
  await page.getByTestId('edge-filter-external').click()

  // Edge count should return to the original count
  await expect(page.locator('.react-flow__edge')).toHaveCount(edgesBefore)
})

// E2E-07: Eye icon hides file's nodes from graph
test('E2E-07: clicking eye icon hides file nodes from graph', async ({ page }) => {
  await uploadFile(page, 'external-ref.xlsx')
  await waitForNodes(page)

  const nodesBefore = await page.getByTestId('sheet-node').count()
  expect(nodesBefore).toBeGreaterThan(0)

  // Eye button is opacity-0 group-hover:opacity-100 — hover the file row first
  const fileRow = page.getByTestId('file-list-item').first()
  await fileRow.hover()
  await fileRow.getByTestId('eye-toggle').click()

  // After hiding, nodes from that file should be gone
  // external-ref.xlsx is the only uploaded file, so 0 nodes expected
  await expect(page.getByTestId('sheet-node')).toHaveCount(0)
})

// E2E-08: Eye icon re-show restores hidden nodes
test('E2E-08: clicking eye icon again restores hidden nodes', async ({ page }) => {
  await uploadFile(page, 'external-ref.xlsx')
  await waitForNodes(page)

  const nodesBefore = await page.getByTestId('sheet-node').count()

  // Hide
  const fileRow = page.getByTestId('file-list-item').first()
  await fileRow.hover()
  await fileRow.getByTestId('eye-toggle').click()
  await expect(page.getByTestId('sheet-node')).toHaveCount(0)

  // Re-show (hover again before clicking toggle)
  await fileRow.hover()
  await fileRow.getByTestId('eye-toggle').click()

  // Nodes should return to original count
  await expect(page.getByTestId('sheet-node')).toHaveCount(nodesBefore)
})

// E2E-09: Focus mode activates when clicking Focus on the sheet's card
test('E2E-09: clicking Focus activates focus mode panel', async ({ page }) => {
  await uploadFile(page, 'external-ref.xlsx')
  await waitForNodes(page)

  // Click first sheet node (may need force: true for RF canvas overlay)
  const firstNode = page.getByTestId('sheet-node').first()

  // Wait for detail panel to appear (retries click on slower browsers)
  await waitForDetailPanel(page, firstNode)

  // Click Focus on the sheet's card
  await page.getByTestId('sheet-card').getByRole('button', { name: 'Focus' }).click()

  // Focus panel should appear (data-testid="focus-panel")
  await expect(page.getByTestId('focus-panel')).toBeVisible()
})

// E2E-10: Reorganize button is visible and clickable without losing nodes
test('E2E-10: Reorganize button preserves nodes when clicked', async ({ page }) => {
  await uploadFile(page, 'cross-sheet.xlsx')
  await waitForNodes(page)

  // Reorganize button must be present in the toolbar
  const reorganizeBtn = page.getByTestId('reorganize')
  await expect(reorganizeBtn).toBeVisible()

  // Capture node count before reorganize
  const nodesBeforeCount = await page.getByTestId('sheet-node').count()
  expect(nodesBeforeCount).toBeGreaterThan(0)

  // Click Reorganize — should not throw and graph should still show same number of nodes
  await reorganizeBtn.click()

  // Nodes should still be present after reorganize (no nodes lost)
  await expect(page.getByTestId('sheet-node')).toHaveCount(nodesBeforeCount)
})

// E2E-66: The loops menu lists cell-level circular references apart from sheet loops
test('E2E-66: a cell that depends on itself is listed as a circular reference', async ({ page }) => {
  // circular.xlsx: Sheet1!A1 reads Sheet2!A1, which reads Sheet1!A1
  await uploadFile(page, 'circular.xlsx')
  await waitForNodes(page)

  const badge = page.getByTestId('cycle-warning-badge')
  await expect(badge).toHaveAttribute('aria-label', '1 circular reference')
  await badge.click()
  const panel = page.getByTestId('cycle-warning-panel')
  await expect(panel).toContainText('Circular references (1)')
  await expect(page.getByTestId('cycle-item-0')).toHaveAttribute('data-kind', 'circular')
  await expect(page.getByTestId('cycle-item-0')).toContainText('Sheet1!A1 → Sheet2!A1 → Sheet1!A1')
})
