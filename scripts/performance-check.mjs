import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const { chromium } = require('playwright');

const executablePath = process.env.DASHBOARD_CHROME_EXECUTABLE;
const browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}) });
const page = await browser.newPage({ viewport: { width: 1366, height: 768 } });
const api = [];
const errors = [];
page.on('response', async (response) => {
  if (response.url().includes('/api/')) api.push({ url: new URL(response.url()).pathname, status: response.status() });
});
page.on('pageerror', (error) => errors.push(error.message));
page.on('console', (message) => { if (message.type() === 'error') errors.push(message.text()); });
await page.addInitScript(() => {
  window.__longTasks = [];
  new PerformanceObserver((list) => window.__longTasks.push(...list.getEntries().map((e) => e.duration))).observe({ entryTypes: ['longtask'] });
});
const started = Date.now();
await page.goto('http://localhost:8000/', { waitUntil: 'domcontentloaded' });
await page.waitForSelector('#top-cards-region .card', { timeout: 90000 });
const coreMs = Date.now() - started;
const initial = await page.evaluate(() => ({
  detailPlaceholders: document.querySelectorAll('[data-lazy-detail]').length,
  rows: document.querySelectorAll('#sku-detail-panel tbody tr, #sku-sales-panel tbody tr').length,
  longTasks: window.__longTasks,
  navigation: performance.getEntriesByType('navigation')[0]?.duration || 0,
  scrollWidth: document.documentElement.scrollWidth,
  viewport: innerWidth,
}));
const initialApi = [...api];
await page.locator('#sku-detail-panel').scrollIntoViewIfNeeded();
await page.waitForSelector('#sku-detail-panel [data-virtual-table="skuDetail"]', { timeout: 90000 });
const detailMs = Date.now() - started - coreMs;
const result = { coreMs, detailMs, initial, initialApi, allApi: api, errors };
console.log(JSON.stringify(result));
await browser.close();
