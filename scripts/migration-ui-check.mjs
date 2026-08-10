import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { chromium } = require('playwright');

const base = process.env.DASHBOARD_BASE_URL || 'http://localhost:8000';
const executablePath = process.env.DASHBOARD_CHROME_EXECUTABLE;
const browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}) });
const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
const errors = [];
const httpErrors = [];
const diagnostics = {};
const progress = (message) => process.stdout.write(`[ui-check] ${message}\n`);
page.on('pageerror', (error) => errors.push(`pageerror: ${error.message}`));
page.on('console', (message) => {
  if (message.type() === 'error' && !message.text().includes('Failed to load resource')) errors.push(`console: ${message.text()}`);
});
page.on('response', (response) => {
  if (response.status() >= 400 && !response.url().endsWith('/favicon.ico')) httpErrors.push(`${response.status()} ${response.url()}`);
});

const checks = {};
try {
  progress('login and sales sheet');
  await page.goto(`${base}/local-dev-login`, { waitUntil: 'domcontentloaded' });
  await page.goto(`${base}/`, { waitUntil: 'domcontentloaded' });
  await page.waitForSelector('#top-cards-region .card', { timeout: 90000 });
  checks.salesSheet = await page.locator('.dashboard-sidebar a[href="/"]').filter({ hasText: '销售明细' }).count() === 1;

  const ownerTrigger = page.locator('[data-filter-trigger="category_purchase_owner"]');
  await ownerTrigger.waitFor({ timeout: 90000 });
  await ownerTrigger.click();
  const ownerOptions = page.locator('[data-filter-option="category_purchase_owner"]');
  const ownerOptionCount = await ownerOptions.count();
  checks.categoryPurchaseOwnerOptions = ownerOptionCount > 0;
  if (ownerOptionCount > 0) {
    progress('category purchase owner filter');
    await ownerOptions.first().click();
    const responsePromise = page.waitForResponse((response) => response.url().includes('/api/summary') && response.url().includes('category_purchase_owner') && response.status() === 200, { timeout: 90000 });
    await page.locator('#apply').click();
    await responsePromise;
    checks.categoryPurchaseOwnerFilter = (await ownerTrigger.textContent()).trim() !== '全部';
    await ownerTrigger.click();
    await page.locator('[data-filter-clear="category_purchase_owner"]').click();
    const clearResponse = page.waitForResponse((response) => response.url().includes('/api/summary') && response.status() === 200, { timeout: 90000 });
    await page.locator('#apply').click();
    await clearResponse;
    await page.waitForSelector('#dashboard-deferred #sku-detail-panel [data-load-detail="skuDetail"]', { timeout: 90000 });
    await page.waitForTimeout(500);
  } else {
    checks.categoryPurchaseOwnerFilter = false;
  }

  progress('SKU detail');
  await page.evaluate(() => document.querySelector('[data-load-detail="skuDetail"]')?.click());
  await page.waitForSelector('[data-virtual-table="skuDetail"] tbody tr', { timeout: 90000 });
  diagnostics.skuDetailHeaders = await page.locator('[data-virtual-table="skuDetail"] thead th').allTextContents();
  checks.skuDetail = diagnostics.skuDetailHeaders.some((text) => text.includes('品类采购负责人'));

  progress('SKU sales detail');
  await page.evaluate(() => document.querySelector('[data-load-detail="skuSales"]')?.click());
  await page.waitForSelector('[data-virtual-table="skuSales"] tbody tr', { timeout: 90000 });
  diagnostics.skuSalesHeaders = await page.locator('[data-virtual-table="skuSales"] thead th').allTextContents();
  checks.skuSalesDetail = diagnostics.skuSalesHeaders.some((text) => text.includes('品类采购负责人'));

  progress('inventory sheet');
  await page.goto(`${base}/inventory.html`, { waitUntil: 'domcontentloaded' });
  await page.waitForFunction(() => document.getElementById('inventory-status')?.textContent.includes('已加载'), null, { timeout: 90000 });
  checks.inventorySheet = await page.locator('[data-inventory-virtual] tbody tr').count() > 0;

  progress('update center');
  await page.goto(`${base}/update-center.html`, { waitUntil: 'domcontentloaded' });
  await page.getByRole('heading', { name: '正式数据更新中心', exact: true }).waitFor({ timeout: 90000 });
  await page.getByRole('heading', { name: 'A. 当前正式版本', exact: true }).waitFor({ timeout: 90000 });
  diagnostics.updateCenterHeadings = await page.locator('h2').allTextContents();
  checks.updateCenter = ['A. 当前正式版本', 'B. 数据源', 'C. 校验流程'].every((expected) => diagnostics.updateCenterHeadings.some((text) => text.includes(expected)));
} finally {
  await browser.close();
}

checks.noBrowserErrors = errors.length === 0 && httpErrors.length === 0;
process.stdout.write(`${JSON.stringify({ checks, errors, httpErrors, diagnostics }, null, 2)}\n`);
if (!Object.values(checks).every(Boolean)) process.exitCode = 1;
