import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const { chromium } = require('playwright');
const executablePath = process.env.DASHBOARD_CHROME_EXECUTABLE;
const browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}) });
const page = await browser.newPage({ viewport: { width: 1366, height: 768 } });
const errors = [];
page.on('pageerror', (error) => errors.push(error.message));
page.on('console', (message) => { if (message.type() === 'error') errors.push(message.text()); });
const started = Date.now();
await page.goto('http://localhost:8000/', { waitUntil: 'domcontentloaded' });
await page.waitForSelector('#top-cards-region .card', { timeout: 90000 });
const coreMs = Date.now() - started;
await page.evaluate(() => document.querySelector('[data-load-detail="skuDetail"]')?.click());
await page.waitForSelector('[data-virtual-table="skuDetail"] .column-filter[data-field="product_name"]', { timeout: 90000 });
const detail = await page.evaluate(async () => {
  const input = document.querySelector('[data-virtual-table="skuDetail"] .column-filter[data-field="product_name"]');
  const table = input.closest('table');
  const before = { input, width: table.getBoundingClientRect().width, inputWidth: input.getBoundingClientRect().width };
  input.focus();
  input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '甘' }));
  input.value = '甘精';
  input.dispatchEvent(new InputEvent('input', { bubbles: true, data: '甘精', isComposing: true }));
  await new Promise((resolve) => setTimeout(resolve, 350));
  const duringSame = input === document.activeElement && input === document.querySelector('[data-virtual-table="skuDetail"] .column-filter[data-field="product_name"]');
  input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '甘精' }));
  await new Promise((resolve) => setTimeout(resolve, 500));
  const afterInput = document.querySelector('[data-virtual-table="skuDetail"] .column-filter[data-field="product_name"]');
  const product = document.querySelector('[data-virtual-table="skuDetail"] .product-name-cell > span');
  return {
    duringSame,
    afterSame: afterInput === input,
    focused: document.activeElement === input,
    tableWidthStable: before.width === table.getBoundingClientRect().width,
    inputWidthStable: before.inputWidth === input.getBoundingClientRect().width,
    inputValue: input.value,
    productWidth: product?.parentElement.getBoundingClientRect().width,
    productTitle: product?.title || '',
    productText: product?.textContent || '',
    productEllipsis: product ? product.scrollWidth >= product.clientWidth : false,
    technicalNoteVisible: document.body.innerText.includes('当前正式数据通过版本指针读取'),
    virtualRows: document.querySelectorAll('[data-virtual-table="skuDetail"] tbody tr').length,
  };
});
process.stdout.write(JSON.stringify({ coreMs, detail, errors }) + '\n');
await Promise.race([browser.close(), new Promise((resolve) => setTimeout(resolve, 3000))]);
process.exit(0);
