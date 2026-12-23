const { test, expect } = require('@playwright/test');

test('Collapse closes manually opened PASS poles even without active findings', async ({ page }) => {
  await page.goto('/');
  await page.evaluate(() => {
    const review = window.ExcelReview.getReviewState();
    review.reviewedAt = new Date().toISOString();
    review.results = Array.from({ length: 49 }, (_, i) => ({
      poleId: 'P' + (i + 1), checks: [], overallStatus: 'PASS',
      hoaStatus: 'PASS', finalStatus: 'NOT_APPLICABLE'
    }));
    review.summary = { passed: 49 };
  });
  const tab = page.locator('[data-view-tab="excelReview"]');
  await tab.click();
  const toggle = page.locator('#expandExcelReviewIssuesBtn');
  await expect(toggle).toBeDisabled();
  const rows = page.locator('details[data-review-result-pole]');
  await expect(rows).toHaveCount(49);
  for (const i of [0, 1, 2]) await rows.nth(i).locator('summary').click();
  await expect(toggle).toHaveAccessibleName(/Collapse/);
  await toggle.click();
  await expect(page.locator('details[data-review-result-pole][open]')).toHaveCount(0);
  await expect(toggle).toBeDisabled();
  await page.locator('[data-view-tab="calculator"]').click();
  await tab.click();
  await expect(page.locator('details[data-review-result-pole][open]')).toHaveCount(0);
});
