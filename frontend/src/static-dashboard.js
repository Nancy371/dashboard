const API = "/api";
const root = document.getElementById("root");

const CN = {
  title: "\u65b0\u54c1\u76d1\u63a7\u770b\u677f",
  subtitle: "\u5f53\u524d\u73b0\u8d27\u7387\u57fa\u4e8e\u5468\u4e94\u9500\u552e\u660e\u7ec6\u6570\u636e\u8ba1\u7b97\uff0c\u6240\u6709\u7ecf\u8425\u533a\u57df\u7edf\u4e00\u53e3\u5f84\u3002",
  dataPending: "\u6570\u636e\u6682\u7f3a",
  loading: "\u52a0\u8f7d\u4e2d...",
  backendError: "\u540e\u7aef\u672a\u542f\u52a8\u6216\u6570\u636e\u52a0\u8f7d\u5931\u8d25",
  allProc: "\u5168\u90e8\u91c7\u8d2d\u7c7b\u578b",
  allRegion: "\u5168\u90e8\u533a\u57df",
  allPurchaser: "\u5168\u90e8\u91c7\u8d2d\u8d1f\u8d23\u4eba",
  allIssue: "\u5168\u90e8\u95ee\u9898",
  allMonth: "\u5168\u90e8\u8fc7\u4f1a\u6708\u4efd",
  jc: "\u96c6\u91c7",
  dc: "\u5730\u91c7",
  lowRate: "\u73b0\u8d27\u7387\u4f4e\u4e8e50%\u603b\u6570",
  zeroRate: "\u73b0\u8d27\u7387\u4e3a0",
  posLow: "0<\u73b0\u8d27\u7387<50%",
  stockNoSales: "\u5f53\u524d\u6709\u5e93\u5b58\u4f465\u6708\u9500\u91cf\u4e3a0",
  invPending: "\u5e93\u5b58\u6570\u636e\u5f85\u8865\u5145",
  search: "SKU/\u5546\u54c1\u540d\u79f0",
  apply: "\u5e94\u7528\u7b5b\u9009",
  reset: "\u91cd\u7f6e\u7b5b\u9009",
  exportCurrent: "\u5bfc\u51fa\u5f53\u524d\u7ed3\u679c",
  exportIssues: "\u5bfc\u51fa\u95ee\u9898\u6e05\u5355",
  exportCitySummary: "导出城市汇总表",
  dataUpdate: "\u6570\u636e\u66f4\u65b0",
  recalc: "\u91cd\u65b0\u8ba1\u7b97",
  formula: "\u67e5\u770b\u6570\u636e\u53e3\u5f84",
  update: "\u6570\u636e\u66f4\u65b0\u65f6\u95f4",
  fullMonth: "\u6700\u8fd1\u5b8c\u6574\u9500\u552e\u6708",
  salesEnd: "\u9500\u552e\u6570\u636e\u622a\u81f3",
  version: "\u7248\u672c",
  skuCount: "\u65b0\u54c1SKU\u6570",
  validRateSku: "\u6709\u6548\u8ba1\u7b97SKU",
  weightedRate: "\u603b\u4f53\u52a0\u6743\u73b0\u8d27\u7387",
  sellThroughRate: "\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387",
  eachRegionRate: "\u5404\u7ecf\u8425\u533a\u57df\u95e8\u5e97\u73b0\u8d27\u7387\u4e0e\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387",
  salesTrend: "1-6\u6708\u65b0\u54c1\u9500\u91cf\u8d8b\u52bf",
  juneNote: "6\u6708\u622a\u81f317\u65e5\uff0c\u975e\u5b8c\u6574\u6708",
  issueDist: "\u95ee\u9898\u5546\u54c1\u5206\u5e03",
  citySummary: "全量新品城市汇总",
  detail: "SKU\u660e\u7ec6",
  blank: "--",
  empty: "\u7b5b\u9009\u7ed3\u679c\u4e3a\u7a7a",
  prev: "\u4e0a\u4e00\u9875",
  next: "\u4e0b\u4e00\u9875",
  page: "\u9875",
  total: "\u5171",
  skuRegion: "SKU\u7ecf\u8425\u533a\u57df\u660e\u7ec6",
  close: "\u5173\u95ed",
  exportOk: "\u5bfc\u51fa\u8bf7\u6c42\u5df2\u53d1\u8d77\uff0c\u6587\u4ef6\u5c06\u7531\u6d4f\u89c8\u5668\u4e0b\u8f7d\u3002",
  formulaText1: "\u6709\u5e93\u5b58\u95e8\u5e97\u6570 = \u542f\u7528\u95e8\u5e97\u6570 - \u7f3a\u8d27\u95e8\u5e97\u6570\u3002",
  formulaText2: "\u73b0\u8d27\u7387 = \u6709\u5e93\u5b58\u95e8\u5e97\u6570 / \u542f\u7528\u95e8\u5e97\u6570\uff1b\u6c47\u603b\u4f7f\u7528\u52a0\u6743\u8ba1\u7b97\u3002",
  formulaText3: "\u73b0\u8d27\u7387\u4e3a0\u5305\u542b\u5728\u4f4e\u73b0\u8d27\u7387\u603b\u6570\u4e2d\u3002",
  formulaText4: "\u4e0d\u8ba1\u7b97\u672a\u542f\u7528\u6307\u6807\uff0c\u4e0d\u5236\u4f5c\u5386\u53f2\u73b0\u8d27\u7387\u8d8b\u52bf\u3002",
  formulaText5: "\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387 = MIN(\u539f\u59cb\u52a8\u9500\u95e8\u5e97\u6570, \u6709\u5e93\u5b58\u95e8\u5e97\u6570) / \u6709\u5e93\u5b58\u95e8\u5e97\u6570\uff1b\u52a8\u9500\u7387\u4e0d\u8d85\u8fc7100%\u3002",
  formulaText6: "\u96c6\u91c7/\u5730\u91c7\u6210\u529f\u7387 = \u6210\u529f\u7684\u96c6\u91c7/\u5730\u91c7\u552f\u4e00SKU\u6570 / \u96c6\u91c7/\u5730\u91c7\u63d0\u62a5\u552f\u4e00SKU\u603b\u6570\u3002",
  formulaText7: "\u6210\u529f = \u5468\u4e94\u6570\u636e\u5df2\u5339\u914d \u4e14 \u542f\u7528\u95e8\u5e97\u6570\u5408\u8ba1>0\uff1b\u5931\u8d25 = \u5468\u4e94\u6570\u636e\u672a\u5339\u914d \u6216 \u542f\u7528\u95e8\u5e97\u6570\u5408\u8ba1=0\u3002"
};

const state = {
  filters: {},
  page: 1,
  pageSize: 20,
  sortField: "overall_issue_level",
  sortOrder: "descend",
  lastProducts: null
};

const pct = (value) => {
  if (value === null || value === undefined || value === "") return CN.dataPending;
  const n = Number(value);
  return Number.isFinite(n) ? `${(n * 100).toFixed(2)}%` : CN.dataPending;
};

const num = (value) => {
  if (value === null || value === undefined || value === "") return "-";
  const n = Number(value);
  return Number.isFinite(n) ? n.toLocaleString("zh-CN", { maximumFractionDigits: 2 }) : String(value);
};

const pctDash = (value) => {
  if (value === null || value === undefined || value === "") return CN.blank;
  const n = Number(value);
  return Number.isFinite(n) ? `${(n * 100).toFixed(2)}%` : CN.blank;
};

const intDash = (value) => {
  if (value === null || value === undefined || value === "") return CN.blank;
  const n = Number(value);
  return Number.isFinite(n) ? Math.round(n).toLocaleString("zh-CN") : String(value);
};

const esc = (value) => String(value ?? "").replace(/[&<>"']/g, (ch) => ({
  "&": "&amp;",
  "<": "&lt;",
  ">": "&gt;",
  '"': "&quot;",
  "'": "&#39;"
}[ch]));

const apiUrl = (path, params = {}) => {
  const url = new URL(`${API}${path}`, location.origin);
  Object.entries(params).forEach(([key, value]) => {
    if (value !== undefined && value !== null && value !== "") url.searchParams.set(key, value);
  });
  return url;
};

async function getJson(path, params = {}) {
  const res = await fetch(apiUrl(path, params));
  if (!res.ok) throw new Error(await res.text());
  return res.json();
}

async function load() {
  root.innerHTML = `<div class="loading">${CN.loading}</div>`;
  try {
    const productParams = {
      ...state.filters,
      page: state.page,
      page_size: state.pageSize,
      sort_field: state.sortField,
      sort_order: state.sortOrder
    };
    const [health, summary, regions, citySummary, purchasers, products, trend, approvalMonths] = await Promise.all([
      getJson("/health"),
      getJson("/summary", state.filters),
      getJson("/regions"),
      getJson("/city-summary", state.filters),
      getJson("/purchasers"),
      getJson("/products", productParams),
      getJson("/sales-trend", state.filters),
      getJson("/approval-months")
    ]);
    state.lastProducts = products;
    state.approvalMonths = approvalMonths;
    render({ health, summary, regions, citySummary, purchasers, products, trend, approvalMonths });
  } catch (err) {
    root.innerHTML = `<div class="error">${CN.backendError}: ${esc(err.message)}</div>`;
  }
}

function option(value, label, selected) {
  return `<option value="${esc(value)}" ${value === selected ? "selected" : ""}>${esc(label)}</option>`;
}

function render({ health, summary, regions, citySummary, purchasers, products, trend, approvalMonths }) {
  root.innerHTML = `
    <header class="topbar">
      <div>
        <h1>${CN.title}</h1>
        <p>${CN.subtitle}</p>
      </div>
      <div class="actions">
        <button id="recalc">${CN.recalc}</button>
        <button id="data-update">${CN.dataUpdate}</button>
        <button id="export-current">${CN.exportCurrent}</button>
        <button id="export-issues">${CN.exportIssues}</button>
        <button id="export-city-summary">${CN.exportCitySummary}</button>
        <button id="formula">${CN.formula}</button>
      </div>
    </header>
    <section class="meta">
      <span>${CN.update}: ${esc(health.loaded_at)}</span>
      <span>${CN.fullMonth}: ${esc(health.recent_full_month)}</span>
      <span>${CN.salesEnd}: ${esc(health.latest_sales_end_date)}</span>
      <span>${CN.version}: ${esc(health.data_version)}</span>
    </section>
    <section class="filters">
      <select id="proc">
        ${option("", CN.allProc, state.filters.procurement_type || "")}
        ${option(CN.jc, CN.jc, state.filters.procurement_type || "")}
        ${option(CN.dc, CN.dc, state.filters.procurement_type || "")}
      </select>
      <select id="region">
        ${option("", CN.allRegion, state.filters.region || "")}
        ${regions.map((r) => option(r.region_standard, r.region_standard, state.filters.region || "")).join("")}
      </select>
      <select id="purchaser">
        ${option("", CN.allPurchaser, state.filters.purchaser || "")}
        ${purchasers.map((p) => option(p.purchaser || "-", p.purchaser || "-", state.filters.purchaser || "")).join("")}
      </select>
      <select id="issue">
        ${option("", CN.allIssue, state.filters.issue_type || "")}
        ${option("low_rate", CN.lowRate, state.filters.issue_type || "")}
        ${option("rate_zero", CN.zeroRate, state.filters.issue_type || "")}
        ${option("positive_low_rate", CN.posLow, state.filters.issue_type || "")}
        ${option("stock_no_sales", CN.stockNoSales, state.filters.issue_type || "")}
        ${option("inventory_pending", CN.invPending, state.filters.issue_type || "")}
      </select>
      <select id="month">
        ${option("", CN.allMonth, state.filters.approval_month || "")}
        ${(approvalMonths || []).map((m) => option(m, m, state.filters.approval_month || "")).join("")}
      </select>
      <input id="keyword" placeholder="${CN.search}" value="${esc(state.filters.keyword || "")}" />
      <button id="apply">${CN.apply}</button>
      <button id="reset">${CN.reset}</button>
    </section>
    <section class="cards">
      ${card(CN.skuCount, summary.sku_count)}
      ${dualCard(CN.validRateSku, summary.valid_stock_rate_sku_count, summary.valid_sell_through_rate_sku_count)}
      ${card("\u73b0\u8d27\u7387\u4f4e\u4e8e50%\u603b\u6570", summary.low_stock_rate_total_sku_count)}
      ${card("\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387\u4f4e\u4e8e50%\u603b\u6570", summary.low_sell_through_rate_total_sku_count)}
      ${successCard("\u96c6\u91c7\u6210\u529f\u7387", summary.central_procurement_success?.rate, summary.central_procurement_success?.success_sku_count, summary.central_procurement_success?.total_sku_count)}
      ${successCard("\u5730\u91c7\u6210\u529f\u7387", summary.local_procurement_success?.rate, summary.local_procurement_success?.success_sku_count, summary.local_procurement_success?.total_sku_count)}
    </section>
    <section class="grid">
      <div class="panel"><h2>${CN.eachRegionRate}</h2><div class="chart-legend"><span class="legend-stock">\u95e8\u5e97\u73b0\u8d27\u7387</span><span class="legend-sell">\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387</span></div>${barRegions(regions)}</div>
      <div class="panel"><h2>${CN.salesTrend}</h2>${lineTrend(trend)}</div>
      <div class="panel wide"><h2>${CN.issueDist}</h2>${issueBars(summary)}</div>
    </section>
    <section class="panel">
      <div class="panel-title"><h2>${CN.citySummary}</h2></div>
      ${citySummaryTable(citySummary || [])}
    </section>
    <section class="panel">
      <div class="panel-title"><h2>${CN.detail}</h2><span>${CN.total} ${products.total} ${CN.page} ${products.page}</span></div>
      ${table(products.items)}
      ${pager(products)}
    </section>
    <dialog id="formulaDialog">${formulaDialog()}</dialog>
    <dialog id="skuDialog"><div id="skuDetail"></div></dialog>
    <div id="toast" class="toast" hidden></div>
  `;
  bind();
}

function card(label, value) {
  return `<div class="card"><span>${label}</span><strong>${value ?? "-"}</strong></div>`;
}

function dualCard(label, stockSku, sellThroughSku) {
  return `<div class="card dual-card"><span>${label}</span><div class="dual-values"><div class="dual-item"><em>\u73b0\u8d27\u7387</em><strong>${stockSku ?? "-"}</strong></div><div class="dual-item"><em>\u52a8\u9500\u7387</em><strong>${sellThroughSku ?? "-"}</strong></div></div></div>`;
}

function successCard(label, rate, successCount, totalCount) {
  const rateStr = rate == null ? "--" : `${(rate * 100).toFixed(2)}%`;
  const countStr = (successCount != null && totalCount != null) ? `${successCount} / ${totalCount}` : "--";
  return `<div class="card success-card"><span>${label}</span><strong>${rateStr}</strong><small>${countStr}</small></div>`;
}

function barRegions(rows) {
  return `<div class="bars">${rows.map((r) => {
    // P0修复: 不再按广深强制"数据暂缺"，改为通用空值判断
    const noStockData = !r.store_in_stock_rate && r.store_in_stock_rate !== 0;
    const noSellData = !r.store_sell_through_rate_90d_with_yipan && r.store_sell_through_rate_90d_with_yipan !== 0;
    const sw = noStockData ? 0 : (r.store_in_stock_rate == null ? 0 : Math.max(0, Math.min(100, Number(r.store_in_stock_rate) * 100)));
    const tw = noSellData ? 0 : (r.store_sell_through_rate_90d_with_yipan == null ? 0 : Math.max(0, Math.min(100, Number(r.store_sell_through_rate_90d_with_yipan) * 100)));
    const sLabel = noStockData ? "--" : pct(r.store_in_stock_rate);
    const tLabel = noSellData ? "--" : pct(r.store_sell_through_rate_90d_with_yipan);
    return `<button class="bar-row dual-bar-row" data-region="${esc(r.region_standard)}"><label>${esc(r.region_standard)}</label><div class="bar-group"><div class="bar bar-stock"><i style="width:${sw}%"></i></div><div class="bar bar-sell"><i style="width:${tw}%"></i></div></div><div class="bar-labels"><em class="lbl-stock">${sLabel}</em><em class="lbl-sell">${tLabel}</em></div></button>`;
  }).join("")}</div>`;
}

function lineTrend(trend) {
  const max = Math.max(...trend.values.map(Number), 1);
  return `<div class="trend">${trend.labels.map((label, index) => {
    const value = Number(trend.values[index] || 0);
    return `<div><b style="height:${Math.max(2, value / max * 180)}px"></b><span>${esc(label)}</span><em>${num(value)}</em></div>`;
  }).join("")}</div>`;
}

function issueBars(summary) {
  const data = [
    [CN.zeroRate, summary.zero_stock_rate_sku_count, "rate_zero"],
    [CN.posLow, summary.positive_low_stock_rate_sku_count, "positive_low_rate"],
    [CN.stockNoSales, summary.has_stock_no_recent_sales_sku_count, "stock_no_sales"],
    [CN.invPending, summary.gz_sz_inventory_pending_sku_count, "inventory_pending"]
  ];
  const max = Math.max(...data.map((row) => Number(row[1] || 0)), 1);
  return `<div class="issue-bars">${data.map(([label, value, issue]) => `<button data-issue="${issue}"><label>${label}</label><b style="width:${Number(value || 0) / max * 100}%"></b><em>${num(value)}</em></button>`).join("")}</div>`;
}

function citySummaryTable(rows) {
  if (!rows.length) return `<div class="empty">${CN.empty}</div>`;
  const headers = [
    ["region_standard", "城市", "text"],
    ["city_sku_count", "过会SKU数量 / 城市×SKU过会数", "int"],
    ["coded_sku_count", "已建码", "int"],
    ["in_stock_sku_count", "有现货", "int"],
    ["sku_stock_rate", "SKU现货率", "rate"],
    ["sell_through_sku_count", "已动销", "int"],
    ["sku_sell_through_rate", "SKU动销率", "rate"],
    ["enabled_store_sum", "已启用门店", "int"],
    ["in_stock_store_sum", "有库存门店", "int"],
    ["store_stock_rate", "门店现货率", "rate"],
    ["sell_through_store_90d_with_yipan_sum", "含一盘货近90天动销门店数", "int"],
    ["store_sell_through_rate_90d_with_yipan", "含一盘货近90天门店动销率", "rate"],
    ["not_enabled_sku_count", "未启用", "int"]
  ];
  const format = (row, field, type) => {
    if (type === "rate") return pctDash(row[field]);
    if (type === "int") return intDash(row[field]);
    return esc(row[field] || CN.blank);
  };
  return `<div class="table-wrap city-summary-table"><table><thead><tr>${headers.map(([, label]) => `<th>${esc(label)}</th>`).join("")}</tr></thead><tbody>${rows.map((r) => `<tr class="${r.region_standard === "总计" ? "total-row" : ""}">${headers.map(([field, , type]) => `<td>${format(r, field, type)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}

function table(rows) {
  if (!rows.length) return `<div class="empty">${CN.empty}</div>`;
  const headers = [
    ["overall_issue_level", "\u7b49\u7ea7"],
    ["sku_code", "SKU\u7f16\u7801"],
    ["product_name", "\u5546\u54c1\u540d\u79f0"],
    ["region_standard", "\u533a\u57df"],
    ["procurement_type_standard", "\u91c7\u8d2d\u7c7b\u578b"],
    ["purchaser", "\u91c7\u8d2d\u8d1f\u8d23\u4eba"],
    ["approval_month", "\u8fc7\u4f1a\u6708\u4efd"],
    ["store_in_stock_rate", "\u73b0\u8d27\u7387"],
    ["enabled_store_count", "\u542f\u7528\u95e8\u5e97"],
    ["in_stock_store_count", "\u6709\u5e93\u5b58\u95e8\u5e97"],
    ["may_qty", "5\u6708\u9500\u91cf"],
    ["jun_until_17_qty", "6\u6708\u622a\u81f317\u65e5"],
    ["business_issue_tags", "\u4e1a\u52a1\u95ee\u9898"]
  ];
  return `<div class="table-wrap"><table><thead><tr>${headers.map(([field, label]) => `<th><button class="sort" data-sort="${field}">${label}${state.sortField === field ? (state.sortOrder === "ascend" ? " ▲" : " ▼") : ""}</button></th>`).join("")}</tr></thead><tbody>${rows.map((r) => `<tr>
    <td>${esc(r.overall_issue_level)}</td>
    <td><button class="link" data-sku="${esc(r.sku_code)}">${esc(r.sku_code)}</button></td>
    <td>${esc(r.product_name)}</td>
    <td>${esc(r.region_standard)}</td>
    <td>${esc(r.procurement_type_standard)}</td>
    <td>${esc(r.purchaser)}</td>
    <td>${r.approval_month && r.approval_month !== "\u4e0d\u9002\u7528" && r.approval_month !== "" ? esc(r.approval_month) : "--"}</td>
    <td>${pct(r.store_in_stock_rate)}</td>
    <td>${num(r.enabled_store_count)}</td>
    <td>${num(r.in_stock_store_count)}</td>
    <td>${num(r.may_qty)}</td>
    <td>${num(r.jun_until_17_qty)}</td>
    <td>${esc(r.business_issue_tags)}</td>
  </tr>`).join("")}</tbody></table></div>`;
}

function pager(products) {
  const maxPage = Math.max(1, Math.ceil(products.total / products.page_size));
  return `<div class="pager">
    <button id="prev" ${products.page <= 1 ? "disabled" : ""}>${CN.prev}</button>
    <span>${CN.page} ${products.page} / ${maxPage}</span>
    <button id="next" ${products.page >= maxPage ? "disabled" : ""}>${CN.next}</button>
  </div>`;
}

function formulaDialog() {
  return `<h3>${CN.formula}</h3><p>${CN.formulaText1}</p><p>${CN.formulaText2}</p><p>${CN.formulaText3}</p><p>${CN.formulaText5}</p><p>${CN.formulaText6}</p><p>${CN.formulaText7}</p><button onclick="document.getElementById('formulaDialog').close()">${CN.close}</button>`;
}

function collectFilters() {
  return {
    procurement_type: document.getElementById("proc").value,
    region: document.getElementById("region").value,
    purchaser: document.getElementById("purchaser").value,
    issue_type: document.getElementById("issue").value,
    approval_month: document.getElementById("month").value,
    keyword: document.getElementById("keyword").value.trim()
  };
}

function showToast(text) {
  const toast = document.getElementById("toast");
  toast.textContent = text;
  toast.hidden = false;
  setTimeout(() => { toast.hidden = true; }, 2600);
}

function exportFile(exportType) {
  const params = { ...state.filters, export_type: exportType };
  window.location.href = apiUrl("/export", params).toString();
  showToast(CN.exportOk);
}

async function showSkuDetail(sku) {
  const rows = await getJson(`/products/${encodeURIComponent(sku)}/regions`);
  const html = `<h3>${CN.skuRegion}: ${esc(sku)}</h3>${table(rows)}<button onclick="document.getElementById('skuDialog').close()">${CN.close}</button>`;
  document.getElementById("skuDetail").innerHTML = html;
  document.getElementById("skuDialog").showModal();
}

function bind() {
  document.getElementById("apply").onclick = () => {
    state.filters = collectFilters();
    state.page = 1;
    load();
  };
  document.getElementById("reset").onclick = () => {
    state.filters = {};
    state.page = 1;
    load();
  };
  document.getElementById("formula").onclick = () => document.getElementById("formulaDialog").showModal();
  document.getElementById("data-update").onclick = () => { location.href = "/update-center.html"; };
  document.getElementById("export-current").onclick = () => exportFile("products");
  document.getElementById("export-issues").onclick = () => exportFile(state.filters.issue_type || "low_stock_rate");
  document.getElementById("export-city-summary").onclick = () => exportFile("city_summary");
  document.getElementById("recalc").onclick = async () => {
    const res = await fetch(`${API}/recalculate`, { method: "POST" });
    const data = await res.json();
    showToast(data.success ? "\u91cd\u65b0\u8ba1\u7b97\u5b8c\u6210" : "\u91cd\u65b0\u8ba1\u7b97\u672a\u901a\u8fc7\u6821\u9a8c");
    await load();
  };
  document.getElementById("prev").onclick = () => {
    state.page = Math.max(1, state.page - 1);
    load();
  };
  document.getElementById("next").onclick = () => {
    state.page += 1;
    load();
  };
  document.querySelectorAll("[data-region]").forEach((btn) => {
    btn.onclick = () => {
      state.filters = { ...state.filters, region: btn.dataset.region };
      state.page = 1;
      load();
    };
  });
  document.querySelectorAll("[data-issue]").forEach((btn) => {
    btn.onclick = () => {
      state.filters = { ...state.filters, issue_type: btn.dataset.issue };
      state.page = 1;
      load();
    };
  });
  document.querySelectorAll("[data-sort]").forEach((btn) => {
    btn.onclick = () => {
      const field = btn.dataset.sort;
      state.sortOrder = state.sortField === field && state.sortOrder === "descend" ? "ascend" : "descend";
      state.sortField = field;
      load();
    };
  });
  document.querySelectorAll("[data-sku]").forEach((btn) => {
    btn.onclick = () => showSkuDetail(btn.dataset.sku);
  });
}

load();
