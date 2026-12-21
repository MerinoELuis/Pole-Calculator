const { test, expect } = require('@playwright/test');
const fs = require('node:fs');
const path = require('node:path');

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

test('synthetic saved job loads and can be saved back through browser fallback', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
  await page.goto('/');
  const state = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'compact-normal-state.json'), 'utf8'));
  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Load', exact: true }).click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles({
    name: 'Synthetic_INTEC_Poles_Pole_Calculator.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify({ app: 'pole-calculator', state }))
  });
  await expect(page.locator('#poleIndexDrawer')).toContainText('P1');
  await expect(page.locator('#poleIndexDrawer')).toContainText('P2');

  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('button', { name: /^Save/ }).click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toContain('Pole_Calculator.json');
});
