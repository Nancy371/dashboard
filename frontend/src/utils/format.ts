export function pct(value?: number | null) {
  if (value === null || value === undefined || Number.isNaN(value)) return '数据暂缺';
  return `${(value * 100).toFixed(2)}%`;
}

export function num(value?: number | string | null) {
  if (value === null || value === undefined || value === '') return '-';
  const n = Number(value);
  if (Number.isNaN(n)) return String(value);
  return n.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
}
