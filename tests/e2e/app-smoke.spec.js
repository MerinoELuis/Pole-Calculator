const { test, expect } = require('@playwright/test');

test('calculator starts and its view tabs remain usable without a job', async ({ page }) => {
  const pageErrors = [];
  page.on('pageerror', error => pageErrors.push(error.message));
  await page.goto('/');
  await expect(page.getByRole('heading', { name: 'Pole Span MR Calculator' })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Save', exact: true })).toBeVisible();

  for (const name of ['Calculator', 'Pole Type Check', 'Fiber Assignment', 'PLA Existing', 'Excel Review']) {
    const tab = page.getByRole('button', { name, exact: false }).first();
    await expect(tab).toBeVisible();
    await tab.click();
  }
  expect(pageErrors).toEqual([]);
});

test('theme toggle updates the accessible state', async ({ page }) => {
  await page.goto('/');
  const toggle = page.getByRole('button', { name: /switch to dark mode/i });
  await toggle.click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await expect(page.getByRole('button', { name: /switch to light mode/i })).toBeVisible();
});
