import { test, expect } from '@playwright/test'
import { uploadFiles, waitForNodes, waitForDetailPanel } from './helpers'

test.beforeEach(async ({ page }) => {
  await page.goto('/')
})

// E2E-ACC-01: an Access front end, its back end and a linked workbook load as one graph
test('E2E-ACC-01: Access databases show tables, queries and their SQL', async ({ page }) => {
  await uploadFiles(page, [
    'access/claims-system/Claims_FE.accdb',
    'access/claims-system/Claims_BE.accdb',
    'models/actuarial-reserving/Claims-Data.xlsx',
  ])
  await waitForNodes(page)
  await expect(page.getByTestId('upload-error')).toHaveCount(0)

  const query = page.getByTestId('sheet-node').filter({ hasText: 'qupd_ReserveLoad' })
  await expect(query.getByTestId('access-chip')).toHaveText('Update query')

  await waitForDetailPanel(page, query)
  await expect(page.getByTestId('detail-panel-title')).toContainText('Update query')
  await expect(page.getByTestId('access-sql')).toContainText('UPDATE tblReserve INNER JOIN tmpClaimSummary')
})
