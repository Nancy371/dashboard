import fs from 'node:fs';

const required = ['src/App.tsx', 'src/api/client.ts', 'src/styles.css'];
for (const file of required) {
  if (!fs.existsSync(new URL(`../${file}`, import.meta.url))) {
    throw new Error(`Missing ${file}`);
  }
}
const app = fs.readFileSync(new URL('../src/App.tsx', import.meta.url), 'utf8');
for (const forbidden of ['动销率为0', '动销率低于50%', 'SKU动销率', '区域动销率', '门店动销率']) {
  if (app.includes(forbidden)) {
    throw new Error(`Frontend must not display forbidden wording: ${forbidden}`);
  }
}
const inventory = fs.readFileSync(new URL('../src/inventory.js', import.meta.url), 'utf8');
const updateCenter = fs.readFileSync(new URL('../src/update-center.js', import.meta.url), 'utf8');
for (const requiredUpdateBehavior of [
  '查看校验错误',
  '校验失败，暂不能生成指标差异',
  's.formal_pointer.batch_id === batchId',
  'data.validation_report.overall_status',
  '明细差异加载失败：',
  'validated_with_warnings',
  '重新校验',
  '校验警告（不阻断后续流程）',
  'data.staging_batches[0].batch_id',
  'var canApply = passed && preview && diff',
]) {
  if (!updateCenter.includes(requiredUpdateBehavior)) throw new Error(`Missing update-center failure behavior: ${requiredUpdateBehavior}`);
}
for (const forbidden of ['inv-page-size', 'inventory-pager', 'inv-prev', 'inv-next', 'inv-status-filter']) {
  if (inventory.includes(forbidden)) throw new Error(`Inventory must not retain removed paging/status control: ${forbidden}`);
}
for (const requiredInventory of ['data-inventory-virtual', 'OVERSCAN = 15', 'data-inventory-sort', 'attentionPriority', 'all", "1']) {
  if (!inventory.includes(requiredInventory)) throw new Error(`Missing inventory virtual/sort behavior: ${requiredInventory}`);
}
for (const requiredMonthFilter of ['过会月份', 'approval_month', 'approvalMonthKey', '未匹配过会时间']) {
  if (!inventory.includes(requiredMonthFilter)) throw new Error(`Missing dynamic approval-month filter behavior: ${requiredMonthFilter}`);
}
console.log('frontend smoke ok');
