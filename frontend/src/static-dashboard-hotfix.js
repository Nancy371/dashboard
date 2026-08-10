const API = "/api";
const root = document.getElementById("root");

const state = {
  filters: {},
  selectedSalesMonth: "2026-08",
  selectedSalesChannel: "all",
  trendCache: new Map(),
  trendRequest: null,
  trendRequestSequence: 0,
  tableSort: {
    citySummary: { field: "", order: "desc" },
    skuDetail: { field: "", order: "" },
    skuSales: { field: "", order: "" },
  },
  columnFilters: { skuDetail: {}, skuSales: {} },
  issueDimension: "sku",
  issuePreview: null,
  issueCache: new Map(),
  issueRequestSequence: 0,
  issueAbortController: null,
  issueVirtualTable: null,
  expandedCards: {
    gmv: "",
    gross_profit: "",
    low_stock: false,
    low_sell_through: false,
  },
  lastPayload: null,
  rawData: { skuDetail: [], salesByMonth: new Map() },
  detailPromises: { skuDetail: null, skuSales: new Map() },
  dashboardCache: new Map(),
  selectedRegion: "",
  filterRequestSequence: 0,
  virtualTables: {},
  loadSequence: 0,
  restoreKeywordFocus: false,
};

const DETAIL_PAGE_SIZE = 200;
const VIRTUAL_ROW_HEIGHT = 41;
const VIRTUAL_OVERSCAN = 8;
let keywordDebounceTimer = 0;
const columnFilterTimers = {};

const meetingTypes = ["新品会", "运动式补品", "新品会与运动式补品"];
const salesMonths = [
  ["2026-01", "1月"],
  ["2026-02", "2月"],
  ["2026-03", "3月"],
  ["2026-04", "4月"],
  ["2026-05", "5月"],
  ["2026-06", "6月"],
  ["2026-07", "7月"],
  ["2026-08", "8月"],
];

function syncSalesMonths(trend) {
  const months = (trend?.records || []).map((row) => [String(row.month || ""), String(row.label || row.month || "")]).filter(([month]) => month);
  if (!months.length) return;
  salesMonths.splice(0, salesMonths.length, ...months);
  if (!salesMonths.some(([month]) => month === state.selectedSalesMonth)) state.selectedSalesMonth = salesMonths.at(-1)[0];
}

function salesMonthDisplay(month) {
  return salesMonths.find(([value]) => value === month)?.[1] || month || "暂无数据";
}

function trendMonthLabel(index, fallback) {
  return salesMonths[index]?.[1] || fallback;
}

const trendChannelLabels = { all: "\u5168\u6e20\u9053", o2o: "O2O", offline: "\u7ebf\u4e0b" };
function trendTitle(channel = state.selectedSalesChannel) {
  const prefix = channel === "o2o" ? "O2O" : channel === "offline" ? "\u7ebf\u4e0b" : "";
  return `1-8\u6708\u65b0\u54c1${prefix}\u9500\u552e\u989d\u4e0e\u6bdb\u5229\u989d\u8d8b\u52bf`;
}

function trendCacheKey(channel) {
  return `${JSON.stringify(state.filters)}|${channel}`;
}

function salesDetailParams(month = state.selectedSalesMonth) {
  return { selected_sales_month: month, sales_channel: state.selectedSalesChannel };
}

function esc(value) {
  return String(value ?? "").replace(/[&<>"']/g, (ch) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  }[ch]));
}

function clean(value) {
  if (value === null || value === undefined) return "-";
  const text = String(value).trim();
  if (["", "数据暂缺", "暂无数据", "None", "NaN", "nan", "null", "undefined", "--"].includes(text)) return "-";
  return text;
}

function num(value, digits = 2) {
  if (value === "-" || value === null || value === undefined || value === "") return "-";
  const n = Number(value);
  return Number.isFinite(n) ? n.toLocaleString("zh-CN", { maximumFractionDigits: digits }) : clean(value);
}

function intNum(value) {
  if (value === "-" || value === null || value === undefined || value === "") return "-";
  const n = Number(value);
  return Number.isFinite(n) ? Math.round(n).toLocaleString("zh-CN") : clean(value);
}

function money2(value) {
  if (value === "-" || value === null || value === undefined || value === "") return "-";
  const n = Number(value);
  return Number.isFinite(n) ? n.toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : "-";
}

function pct(value) {
  if (value === "-" || value === null || value === undefined || value === "") return "-";
  const n = Number(value);
  return Number.isFinite(n) ? `${(n * 100).toFixed(2)}%` : "-";
}

function apiUrl(path, params = {}) {
  const url = new URL(`${API}${path}`, location.origin);
  Object.entries(params).forEach(([key, value]) => {
    if (value !== undefined && value !== null && value !== "") url.searchParams.set(key, value);
  });
  return url;
}

async function getJson(path, params = {}, options = {}) {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 60000);
  const signal = options.signal || controller.signal;
  let res;
  try {
    res = await fetch(apiUrl(path, params), { ...options, signal });
  } catch (err) {
    if (err.name === "AbortError") throw new Error(`接口 ${path} 响应超时`);
    throw err;
  } finally {
    clearTimeout(timeout);
  }
  if (!res.ok) throw new Error(await res.text());
  return res.json();
}

async function getAllPages(path, params = {}, options = {}) {
  const first = await getJson(path, { ...params, page: 1, page_size: 500 }, options);
  const pageSize = Number(first.page_size || 500);
  const total = Number(first.total || 0);
  const pageCount = Math.ceil(total / pageSize);
  if (pageCount <= 1) return { ...first, items: first.items || [] };
  const remaining = await Promise.all(Array.from({ length: pageCount - 1 }, (_, index) =>
    getJson(path, { ...params, page: index + 2, page_size: pageSize }, options)
  ));
  return {
    ...first,
    page: 1,
    page_size: total || pageSize,
    items: [first, ...remaining].flatMap((page) => page.items || []),
  };
}

function multiSelect(id, label, options, selectedCsv = "") {
  const selected = new Set(String(selectedCsv || "").split(",").filter(Boolean));
  const selectedLabels = options.filter(([value]) => selected.has(String(value))).map(([, text]) => text);
  const triggerText = selectedLabels.length ? selectedLabels.join("、") : "全部";
  return `<div class="multi-filter" data-filter="${esc(id)}">
    <span class="filter-label">${esc(label)}</span>
    <button type="button" class="filter-trigger" data-filter-trigger="${esc(id)}">${esc(triggerText)}</button>
    <div class="filter-menu" data-filter-menu="${esc(id)}" hidden>
      <button type="button" class="filter-clear" data-filter-clear="${esc(id)}">清空</button>
      <div class="filter-options">
        ${options.map(([value, text], index) => `<button type="button" class="filter-option ${selected.has(String(value)) ? "selected" : ""}" data-filter-option="${esc(id)}" data-value="${esc(value)}" data-index="${index}">
          <span class="check-box">${selected.has(String(value)) ? "✓" : ""}</span><span>${esc(text)}</span>
        </button>`).join("")}
      </div>
    </div>
  </div>`;
}

function selectedValues(id) {
  return Array.from(document.querySelectorAll(`[data-filter-option="${id}"].selected`))
    .map((button) => button.dataset.value)
    .filter(Boolean)
    .join(",");
}

function collectFilters() {
  return {
    procurement_type: selectedValues("proc"),
    region: selectedValues("region"),
    purchaser: selectedValues("purchaser"),
    category_purchase_owner: selectedValues("category_purchase_owner"),
    meeting_type: selectedValues("meeting"),
    approval_month: selectedValues("approval_month"),
    keyword: document.getElementById("keyword").value.trim(),
  };
}

function logSellThroughVerification(citySummary, summary) {
  const cityValues = (citySummary || []).filter((row) => ["广州", "上海", "总计"].includes(String(row.region_standard)));
  console.info("[sell-through-verification] city numerator/denominator/rate", JSON.stringify(cityValues.map((row) => ({
    city: row.region_standard,
    numerator: row.sell_through_store_90d_with_yipan_sum,
    denominator: row.effective_calculation_store_90d_sum,
    rate: row.store_sell_through_rate_90d_with_yipan,
  }))));
  console.info("[sell-through-verification] no-sell issues", JSON.stringify({
    sku: summary?.issue_summary?.sku?.no_sell_through,
    city_sku: summary?.issue_summary?.city_sku?.no_sell_through,
  }));
}

async function load() {
  const loadSequence = ++state.loadSequence;
  root.innerHTML = `<div class="loading">加载中...</div>`;
  // Optional enhancement: a missing route or a temporary failure here must
  // never make the established sales dashboard fail as a whole.
  const categoryPurchaseOwnersRequest = getJson("/category-purchase-owners")
    .catch((error) => {
      console.error("[category-purchase-owner-options]", error);
      return [];
    });
  try {
    const [health, summary, regions, citySummary, reportCityIndicators, purchasers, trend, approvalMonths] = await Promise.all([
      getJson("/health"),
      getJson("/summary", state.filters),
      getJson("/regions"),
      getJson("/city-summary", state.filters),
      getJson("/report-city-indicators", state.filters),
      getJson("/purchasers"),
      getJson("/sales-trend", state.filters),
      getJson("/approval-months"),
    ]);
    if (loadSequence !== state.loadSequence) return;
    syncSalesMonths(trend);
    state.dashboardCache.set(JSON.stringify(state.filters), { summary, citySummary, reportCityIndicators, trend });
    state.trendCache.set(trendCacheKey("all"), trend);
    const issuePreview = state.issuePreview
      ? issuePreviewFromCache(state.issuePreview.issueType, state.issuePreview.dimension)
      : null;
    state.lastPayload = { health, summary, regions, citySummary, reportCityIndicators, purchasers, categoryPurchaseOwners: [], skuDetail: null, skuSales: null, trend, approvalMonths, issuePreview };
    logSellThroughVerification(citySummary, summary);
    render(state.lastPayload);
    categoryPurchaseOwnersRequest.then((categoryPurchaseOwners) => {
      if (loadSequence !== state.loadSequence || !state.lastPayload) return;
      state.lastPayload.categoryPurchaseOwners = categoryPurchaseOwners;
      const field = document.querySelector('[data-filter="category_purchase_owner"]');
      if (!field) return;
      field.outerHTML = multiSelect("category_purchase_owner", "品类采购负责人", (categoryPurchaseOwners || []).map((owner) => [owner, owner]), state.filters.category_purchase_owner || "");
      bind();
    });
  } catch (err) {
    if (loadSequence !== state.loadSequence) return;
    root.innerHTML = `<div class="error">后端未启动或数据加载失败：${esc(err.message)}</div>`;
  }
}

function render({ health, summary, regions, citySummary, reportCityIndicators, purchasers, categoryPurchaseOwners, skuDetail, skuSales, trend, approvalMonths, issuePreview }) {
  root.innerHTML = `
    <header class="topbar">
      <div>
        <h1>新品监控看板</h1>
      </div>
      <div class="actions">
        <button id="data-update">数据更新</button>
        <button id="export-city-summary">导出城市汇总表</button>
        <button id="export-sku-detail">导出SKU明细</button>
        <button id="export-sku-sales-detail">导出SKU销售明细</button>
        <button id="formula">查看数据口径</button>
      </div>
    </header>
    <section class="meta">
      <span>数据更新时间：${esc(health.data_updated_at || health.loaded_at)}</span>
      <span>最近完整销售月：${esc(health.recent_full_month)}</span>
      <span>销售数据截至：${esc(health.latest_sales_end_date)}</span>
      <span class="meta-version">版本：<strong>${esc(health.data_version_label || (health.data_version === "formal" ? "正式版" : "验证版"))}</strong></span>
    </section>
    ${filters(regions, purchasers, categoryPurchaseOwners, approvalMonths)}
    <section class="top-cards" id="top-cards-region">
      <div class="cards-row">
        ${card("新品SKU数", summary.sku_count)}
        ${formattedCard("GMV", num(summary.gmv))}
        ${formattedCard("毛利额", num(summary.gross_profit_amount))}
        ${formattedCard("毛利率", pct(summary.gross_margin_rate))}
      </div>
      <div class="cards-row expandable-row">
        ${salesShareCard("新品1-7月GMV占比", summary.gmv_share_detail, summary.gmv_share?.city_detail || summary.gmv_share_city_detail, "gmv")}
        ${salesShareCard("新品1-7月毛利额占比", summary.gross_profit_share_detail, summary.gross_profit_share?.city_detail || summary.gross_profit_share_city_detail, "gross_profit")}
        ${lowRateCard("现货率低于50%总数", summary.low_stock_rate_total_sku_count, summary.low_stock_rate_detail, "low_stock")}
        ${lowRateCard("动销率低于50%总数", summary.low_sell_through_rate_total_sku_count, summary.low_sell_through_rate_detail, "low_sell_through")}
      </div>
    </section>
    <div id="dashboard-deferred"><div class="loading">正在加载图表与明细区域…</div></div>
    <dialog id="formulaDialog">${formulaDialog()}</dialog>
    <div id="toast" class="toast" hidden></div>
  `;
  bind();
  requestAnimationFrame(() => {
    const deferred = document.getElementById("dashboard-deferred");
    if (!deferred) return;
    deferred.innerHTML = `
      <section class="panel" id="city-summary-panel">
        <div class="panel-title"><h2>全量新品城市汇总</h2></div>
        <div id="city-summary-region">${citySummaryTable(citySummary || [])}</div>
      </section>
      <section class="grid">
        <div class="panel" id="region-chart-panel"><h2>各经营区域门店现货率与含一盘货近90天门店动销率</h2><div id="region-chart-region">${regionBars(citySummary || [])}</div></div>
        <div class="panel trend-panel" id="trend-panel"><h2>${esc(trendTitle())}</h2><div id="trend-chart-region">${salesTrend(trend)}</div></div>
        <div class="panel wide issue-distribution-panel" id="issue-distribution-panel"><h2>问题商品分布</h2><div id="issue-distribution-region">${issueCards(summary)}</div></div>
      </section>
      ${issuePreviewPanel(issuePreview)}
      <section class="panel" id="sku-detail-panel">
        <div class="panel-title" id="sku-detail-title"><h2>SKU明细</h2></div>
        <div id="sku-detail-table-region">${detailPlaceholder("skuDetail", "SKU明细")}</div>
      </section>
      <section class="panel" id="sku-sales-panel">
        <div class="panel-title" id="sku-sales-title"><h2>SKU销售明细（当前月份：${esc(salesMonthDisplay(state.selectedSalesMonth))}）</h2></div>
        <div id="sku-sales-table-region">${detailPlaceholder("skuSales", "当前月份销售明细")}</div>
      </section>`;
    renderTrendRegion(trend);
    bindDynamicControls();
    initDetailLazyLoad();
    initTrendChartResize();
    initIssueVirtualTable();
  });
  if (state.restoreKeywordFocus) {
    state.restoreKeywordFocus = false;
    const keyword = document.getElementById("keyword");
    keyword?.focus();
    keyword?.setSelectionRange(keyword.value.length, keyword.value.length);
  }
}

function filters(regions, purchasers, categoryPurchaseOwners, approvalMonths) {
  const regionOptions = (regions || []).map((r) => [r.region_standard, r.region_standard]);
  const purchaserOptions = (purchasers || []).map((p) => [p.purchaser || "-", p.purchaser || "-"]);
  const categoryPurchaseOwnerOptions = (categoryPurchaseOwners || []).map((owner) => [owner, owner]);
  const monthOptions = (approvalMonths || []).map((m) => [m, m]);
  return `<section class="filters" aria-label="看板筛选条件">
      <div class="filter-heading"><span>筛选条件</span><small>可支持多选</small></div>
    <div class="filter-controls">
    ${multiSelect("proc", "采购类型", [["集采", "集采"], ["地采", "地采"]], state.filters.procurement_type || "")}
    ${multiSelect("region", "经营区域", regionOptions, state.filters.region || "")}
    ${multiSelect("purchaser", "提报采购", purchaserOptions, state.filters.purchaser || "")}
    ${multiSelect("category_purchase_owner", "品类采购负责人", categoryPurchaseOwnerOptions, state.filters.category_purchase_owner || "")}
    ${multiSelect("meeting", "过会类型", meetingTypes.map((m) => [m, m]), state.filters.meeting_type || "")}
    ${multiSelect("approval_month", "过会月份", monthOptions, state.filters.approval_month || "")}
    <label class="filter-field"><span>SKU/商品名称</span><input id="keyword" value="${esc(state.filters.keyword || "")}" /></label>
    <div class="filter-actions"><button id="apply">应用筛选</button><button id="reset" class="secondary">重置筛选</button></div>
    </div>
  </section>`;
}

function card(label, value) {
  return `<div class="card"><span>${esc(label)}</span><strong>${intNum(value)}</strong></div>`;
}

function formattedCard(label, value) {
  return `<div class="card"><span>${esc(label)}</span><strong>${esc(value)}</strong></div>`;
}

function salesShareCard(label, detail = {}, cityDetail = {}, metric) {
  const labels = [["all", "全渠道"], ["o2o", "O2O"], ["offline", "线下"]];
  const valueKey = metric === "gmv" ? "new_product_gmv" : "new_product_gross_profit";
  const totalKey = metric === "gmv" ? "total_gmv" : "total_gross_profit";
  const active = state.expandedCards[metric];
  return `<div class="card share-card expandable-card"><div class="card-heading" data-expand-share-card="${metric}"><span>${esc(label)}</span><div class="expand-affordance"><small>${active ? "点击收起城市明细" : "点击展开城市明细"}</small><i>${active ? "⌃" : "⌄"}</i></div></div><div class="channel-pills">${labels.map(([key, name]) => {
    const item = detail[key] || {};
    return `<button type="button" class="channel-pill ${active === key ? "active" : ""}" data-share-channel="${metric}" data-channel="${key}" title="点击查看各城市占比"><em>${name}</em><strong>${pct(item.rate)}</strong></button>`;
  }).join("")}</div>${active ? shareCityTable(cityDetail[active] || [], metric) : ""}</div>`;
}

function shareCityTable(rows, metric) {
  const isGmv = metric === "gmv";
  const headers = isGmv ? ["城市", "新品GMV", "1-7月全品GMV", "新品GMV占比"] : ["城市", "新品毛利额", "1-7月全品毛利额", "新品毛利额占比"];
  return `<div class="card-detail"><table><thead><tr>${headers.map((h) => `<th>${h}</th>`).join("")}</tr></thead><tbody>${rows.map((row) => `<tr><td>${esc(row.region ?? row.region_standard ?? row.city)}</td><td>${money2(row.new_value)}</td><td>${money2(row.total_value)}</td><td>${pct(row.rate)}</td></tr>`).join("")}</tbody></table></div>`;
}

function lowRateCard(label, value, rows = [], metric) {
  const active = state.expandedCards[metric];
  return `<div class="card expandable-card low-rate-card"><button type="button" class="expand-trigger" data-expand-card="${metric}" aria-expanded="${active}"><span>${esc(label)}</span><div class="expand-affordance"><small>${active ? "点击收起城市明细" : "点击展开城市明细"}</small><i>${active ? "⌃" : "⌄"}</i></div></button><strong>${intNum(value)}</strong>${active ? lowRateCityTable(rows) : ""}</div>`;
}

function lowRateCityTable(rows) {
  return `<div class="card-detail"><table><thead><tr><th>城市</th><th>SKU数</th><th>集采数量</th><th>地采数量</th></tr></thead><tbody>${rows.map((row) => `<tr><td>${esc(row.region ?? row.region_standard ?? row.city)}</td><td>${intNum(row.total_count)}</td><td>${intNum(row.central_procurement_count)}</td><td>${intNum(row.local_procurement_count)}</td></tr>`).join("")}</tbody></table></div>`;
}

function dualCard(label, stockSku, sellThroughSku) {
  return `<div class="card dual-card"><span>${esc(label)}</span><div class="dual-values"><div class="dual-item"><em>现货率</em><strong>${intNum(stockSku)}</strong></div><div class="dual-item"><em>动销率</em><strong>${intNum(sellThroughSku)}</strong></div></div></div>`;
}

function successCard(label, payload = {}) {
  return `<div class="card success-card"><span>${esc(label)}</span><strong>${pct(payload.rate)}</strong><small>${intNum(payload.success_sku_count)} / ${intNum(payload.total_sku_count)}</small></div>`;
}

function regionBars(rows) {
  const cityRows = (rows || []).filter((r) => !String(r.region_standard || "").includes("总"));
  return `<div class="chart-legend"><span class="legend-stock">现货率</span><span class="legend-sell">动销率</span></div><div class="bars">${cityRows.map((r) => {
    const stockRate = r.store_stock_rate;
    const sellRate = r.store_sell_through_rate_90d_with_yipan;
    const sw = Number.isFinite(Number(stockRate)) ? Math.max(0, Math.min(100, Number(stockRate) * 100)) : 0;
    const tw = Number.isFinite(Number(sellRate)) ? Math.max(0, Math.min(100, Number(sellRate) * 100)) : 0;
    const selected = csvSet(state.selectedRegion).has(String(r.region_standard)) ? " selected" : "";
    return `<button type="button" class="bar-row dual-bar-row${selected}" data-region="${esc(r.region_standard)}"><label>${esc(r.region_standard)}</label><div class="bar-group"><div class="bar bar-stock"><i style="width:${sw}%"></i></div><div class="bar bar-sell"><i style="width:${tw}%"></i></div></div><div class="bar-labels"><em class="lbl-stock">${pct(stockRate)}</em><em class="lbl-sell">${pct(sellRate)}</em></div></button>`;
  }).join("")}</div>`;
}

function salesTrend(trend) {
  const comboGmv = (trend.gmv_values || trend.values || []).map(Number);
  const comboProfit = (trend.gross_profit_values || []).map(Number);
  const comboLabels = (trend.labels || []).map((label, index) => trendMonthLabel(index, label));
  const comboRates = (trend.gross_margin_rate_values || comboLabels.map((_, index) => comboGmv[index] ? comboProfit[index] / comboGmv[index] : 0)).map(Number);
  const width = 1080, height = 400, left = 85, right = 75, top = 52, bottom = 50;
  const plotHeight = height - top - bottom, plotWidth = width - left - right, step = plotWidth / Math.max(comboLabels.length, 1);
  const moneyMax = Math.max(...comboGmv, ...comboProfit, 1);
  const rateMax = Math.max(.05, ...comboRates.map((rate) => Math.abs(rate))) * 1.18;
  const moneyGrid = [0, .25, .5, .75, 1].map((tick) => { const y = top + plotHeight * (1 - tick); return `<g><line x1="${left}" y1="${y}" x2="${width - right}" y2="${y}" class="trend-grid-line"/><text x="${left - 8}" y="${y + 4}" class="trend-axis-label" text-anchor="end">${num(moneyMax * tick, 0)}</text><text x="${width - right + 8}" y="${y + 4}" class="trend-rate-label">${pct(rateMax * tick)}</text></g>`; }).join("");
  const comboPoints = comboLabels.map((label, index) => {
    const month = salesMonths[index]?.[0] || state.selectedSalesMonth;
    const gmv = comboGmv[index] || 0, profit = comboProfit[index] || 0, rate = comboRates[index] || 0, x = left + step * (index + .5);
    return { month, label, gmv, profit, rate, x, gmvHeight: Math.max(2, gmv / moneyMax * plotHeight), profitHeight: Math.max(2, profit / moneyMax * plotHeight), rateY: top + plotHeight - rate / rateMax * plotHeight };
  });
  const rateLine = comboPoints.map((point) => `${point.x},${point.rateY}`).join(" ");
  return `<div class="trend-chart" data-trend-chart><div class="trend-chart-head"><div class="chart-legend trend-legend"><span class="legend-gmv">销售额</span><span class="legend-profit-bar">毛利额</span><span class="legend-margin">毛利率</span></div><div class="trend-chart-note">点击各月柱状图，跳转至对应月SKU明细</div></div><div class="trend-plot"><svg class="trend-svg" viewBox="0 0 ${width} ${height}" preserveAspectRatio="none" data-chart-width="${width}" data-chart-height="${height}" role="img" aria-label="新品销售额、毛利额与毛利率趋势">${moneyGrid}<line x1="${left}" y1="${top + plotHeight}" x2="${width - right}" y2="${top + plotHeight}" class="trend-axis-line"/>${comboPoints.map((point) => `<g class="trend-hit${point.month === state.selectedSalesMonth ? " active" : ""}" data-sales-month="${esc(point.month)}" tabindex="0"><title>${esc(`${point.label}：销售额 ${money2(point.gmv)}，毛利额 ${money2(point.profit)}，毛利率 ${pct(point.rate)}`)}</title><rect x="${point.x - 25}" y="${top + plotHeight - point.gmvHeight}" width="28" height="${point.gmvHeight}" rx="4" class="trend-gmv-bar"/><rect x="${point.x + 7}" y="${top + plotHeight - point.profitHeight}" width="18" height="${point.profitHeight}" rx="4" class="trend-profit-bar"/><rect x="${point.x - step / 2 + 2}" y="${top}" width="${Math.max(44, step - 4)}" height="${plotHeight + bottom}" class="trend-click-area"/><text x="${point.x}" y="${height - 16}" class="trend-x-label" text-anchor="middle">${esc(point.label)}</text></g>`).join("")}<polyline points="${rateLine}" class="trend-margin-line"/>${comboPoints.map((point) => `<circle cx="${point.x}" cy="${point.rateY}" r="4" class="trend-margin-point"/>`).join("")}</svg></div></div>`;

  {
  const chartGmv = (trend.gmv_values || trend.values || []).map(Number);
  const chartProfit = (trend.gross_profit_values || []).map(Number);
  const chartLabels = trend.labels || [];
  const chartMax = Math.max(...chartGmv, ...chartProfit, 1);
  const width = 960, height = 330, left = 58, right = 24, top = 22, bottom = 48;
  const plotHeight = height - top - bottom, plotWidth = width - left - right, step = plotWidth / Math.max(chartLabels.length, 1);
  const grid = [0, .25, .5, .75, 1].map((tick) => {
    const y = top + plotHeight * (1 - tick);
    return `<g><line x1="${left}" y1="${y}" x2="${width - right}" y2="${y}" class="trend-grid-line"/><text x="${left - 10}" y="${y + 4}" class="trend-axis-label" text-anchor="end">${num(chartMax * tick, 0)}</text></g>`;
  }).join("");
  const points = chartLabels.map((label, index) => {
    const month = salesMonths[index]?.[0] || state.selectedSalesMonth;
    const gmv = chartGmv[index] || 0, profit = chartProfit[index] || 0, x = left + step * (index + .5);
    return { month, label, gmv, profit, x, barHeight: Math.max(2, gmv / chartMax * plotHeight), profitY: top + plotHeight - profit / chartMax * plotHeight };
  });
  const profitLine = points.map((point) => `${point.x},${point.profitY}`).join(" ");
  return `<div class="trend-chart"><div class="trend-chart-head"><div class="chart-legend trend-legend"><span class="legend-gmv">销售额</span><span class="legend-profit">毛利额</span></div><span class="trend-unit">单位：元</span></div><svg class="trend-svg" viewBox="0 0 ${width} ${height}" role="img" aria-label="新品销售额与毛利额趋势">${grid}<line x1="${left}" y1="${top + plotHeight}" x2="${width - right}" y2="${top + plotHeight}" class="trend-axis-line"/>${points.map((point) => `<g class="trend-hit${point.month === state.selectedSalesMonth ? " active" : ""}" data-sales-month="${esc(point.month)}" tabindex="0"><title>${esc(`${point.label}：销售额 ${money2(point.gmv)}，毛利额 ${money2(point.profit)}`)}</title><rect x="${point.x - 19}" y="${top + plotHeight - point.barHeight}" width="38" height="${point.barHeight}" rx="5" class="trend-gmv-bar"/><rect x="${point.x - step / 2 + 4}" y="${top}" width="${Math.max(32, step - 8)}" height="${plotHeight + bottom}" class="trend-click-area"/><text x="${point.x}" y="${height - 16}" class="trend-x-label" text-anchor="middle">${esc(point.label)}</text></g>`).join("")}<polyline points="${profitLine}" class="trend-profit-line"/>${points.map((point) => `<circle cx="${point.x}" cy="${point.profitY}" r="5" class="trend-profit-point" data-sales-month="${esc(point.month)}"/>`).join("")}</svg></div>`;

  const gmvValues = (trend.gmv_values || trend.values || []).map(Number);
  const profitValues = (trend.gross_profit_values || []).map(Number);
  const max = Math.max(...gmvValues, ...profitValues, 1);
  return `<div class="chart-legend trend-legend"><span class="legend-gmv">销售额</span><span class="legend-profit">毛利额</span></div><div class="trend">${(trend.labels || []).map((label, index) => {
    const month = salesMonths[index]?.[0] || state.selectedSalesMonth;
    const gmv = gmvValues[index] || 0;
    const profit = profitValues[index] || 0;
    const active = month === state.selectedSalesMonth ? " active" : "";
    const latest = index === (trend.labels || []).length - 1 ? " latest" : "";
    return `<button class="trend-item${active}${latest}" data-sales-month="${esc(month)}" title="${esc(`${label} 销售额 ${money2(gmv)}，毛利额 ${money2(profit)}`)}"><div class="trend-bars"><b class="trend-gmv" style="height:${Math.max(2, gmv / max * 190)}px"></b><b class="trend-profit" style="height:${Math.max(2, profit / max * 190)}px"></b></div><span>${esc(label)}</span><em>销 ${num(gmv)}</em><small>利 ${num(profit)}</small></button>`;
  }).join("")}</div>`;
  }
}

function trendControlsMarkup() {
  return `<div class="trend-channel-row" role="group" aria-label="\u9500\u552e\u6e20\u9053">${Object.entries(trendChannelLabels).map(([channel, label]) => `<button type="button" class="trend-channel${channel === state.selectedSalesChannel ? " active" : ""}" data-trend-channel="${channel}" aria-pressed="${channel === state.selectedSalesChannel}">${label}</button>`).join("")}<span class="trend-local-loading" ${state.trendRequest ? "" : "hidden"}>\u6b63\u5728\u66f4\u65b0...</span></div>`;
}

function renderTrendRegion(trend) {
  const region = document.getElementById("trend-chart-region");
  if (!region) return;
  region.innerHTML = `${trendControlsMarkup()}${salesTrend(trend)}`;
  const title = document.querySelector("#trend-panel h2");
  if (title) title.textContent = trendTitle();
}

async function switchTrendChannel(channel) {
  if (!trendChannelLabels[channel] || channel === state.selectedSalesChannel || !state.lastPayload) return;
  const requestSequence = ++state.trendRequestSequence;
  state.trendRequest?.abort?.();
  state.selectedSalesChannel = channel;
  state.rawData.salesByMonth.clear();
  state.detailPromises.skuSales.clear();
  const cacheKey = trendCacheKey(channel);
  const cached = state.trendCache.get(cacheKey);
  if (cached) {
    state.lastPayload.trend = cached;
    renderTrendRegion(cached);
    initTrendChartResize();
    bindDynamicControls();
    return;
  }
  const controller = new AbortController();
  state.trendRequest = controller;
  renderTrendRegion(state.lastPayload.trend);
  bindDynamicControls();
  try {
    const trend = await getJson("/sales-trend", { ...state.filters, sales_channel: channel }, { signal: controller.signal });
    if (trend?.channel !== channel) throw new Error(`渠道响应不匹配：请求 ${channel}，返回 ${trend?.channel || "unknown"}`);
    if (requestSequence !== state.trendRequestSequence) return;
    state.trendCache.set(cacheKey, trend);
    state.lastPayload.trend = trend;
    renderTrendRegion(trend);
    initTrendChartResize();
    bindDynamicControls();
  } catch (err) {
    if (err.name !== "AbortError" && requestSequence === state.trendRequestSequence) showToast(`\u6e20\u9053\u6570\u636e\u52a0\u8f7d\u5931\u8d25\uff1a${err.message}`);
  } finally {
    if (requestSequence === state.trendRequestSequence) {
      state.trendRequest = null;
      document.querySelector(".trend-local-loading")?.setAttribute("hidden", "");
    }
  }
}

function issueCards(summary) {
  const dimension = state.issueDimension;
  const source = summary.issue_summary?.[dimension] || {
    unbuilt: summary.unbuilt_issue_count,
    not_enabled: summary.not_enabled_issue_count,
    no_stock: summary.no_stock_issue_count,
    no_sell_through: summary.no_sell_through_issue_count,
  };
  const data = [
    ["未建码", source.unbuilt, "unbuilt"],
    ["未启用", source.not_enabled, "not_enabled"],
    ["无现货", source.no_stock, "no_stock"],
    ["无动销", source.no_sell_through, "no_sell_through"],
  ];
  const dimensionLabel = dimension === "sku" ? "SKU维度" : "城市×SKU维度";
  return `<p class="hint">四类问题互斥统计，当前卡片数量为${dimensionLabel}。</p><div class="issue-cards">${data.map(([label, value, issue]) => {
    const selected = state.issuePreview?.issueType === issue;
    const skuActive = dimension === "sku";
    const cityActive = dimension === "city_sku";
    return `<article class="issue-card ${selected ? "selected" : ""}" data-issue-card="${issue}">
      <span class="issue-card-name">${esc(label)}</span>
      <strong>${intNum(value)}</strong>
      <div class="issue-dimensions">
        <button type="button" class="issue-dimension ${skuActive ? "active" : ""}" data-issue-preview="${issue}" data-dimension="sku">SKU维度</button>
        <button type="button" class="issue-dimension ${cityActive ? "active" : ""}" data-issue-preview="${issue}" data-dimension="city_sku">城市×SKU维度</button>
      </div>
    </article>`;
  }).join("")}</div>`;
}

function issuePreviewPanel(preview) {
  if (!preview) return "";
  const issueLabels = { unbuilt: "未建码", not_enabled: "未启用", no_stock: "无现货", no_sell_through: "无动销" };
  const dimensionLabel = preview.dimension === "sku" ? "SKU维度" : "城市×SKU维度";
  const title = `问题商品预览（${issueLabels[preview.issue_type] || "问题商品"} - ${dimensionLabel}）`;
  return `<section class="panel issue-preview-panel">
    <div class="panel-title"><div><h2>${esc(title)}</h2><span>共 ${intNum(preview.total)} 条，展示前 ${intNum(preview.items?.length || 0)} 条</span></div></div>
    <div id="issue-preview-region">${preview.loading ? '<div class="issue-loading">加载问题商品明细中...</div>' : ((preview.items || []).length ? issuePreviewTable(preview.items, preview.dimension) : '<div class="empty">当前筛选条件下暂无数据</div>')}</div>
  </section>`;
}

function issuePreviewTable(rows, dimension) {
  const common = [
    ["sku_code", "SKU编码", "text"],
    ["product_name", "商品名称", "text"],
    ["specification", "规格", "text"],
    ["manufacturer", "生产厂家", "text"],
    ["procurement_type_standard", "采购类型", "text"],
    ["purchaser", "提报采购", "text"],
    ["meeting_type", "过会类型", "text"],
    ["approval_month", "过会月份", "text"],
    ["report_city_raw", "原始提报城市", "text"],
  ];
  const headers = dimension === "sku"
    ? [...common, ["issue_type", "问题类型", "text"], ["issue_reason", "问题原因", "text"]]
    : [["region_standard", "城市", "text"], ...common,
      ["enabled_store_count", "已启用门店", "int"],
      ["in_stock_store_count", "有库存门店", "int"],
      ["store_in_stock_rate", "门店现货率", "pct"],
      ["sell_through_store_90d_with_yipan_count", "含一盘货近90天动销门店数", "int"],
      ["store_sell_through_rate_90d_with_yipan", "含一盘货近90天门店动销率", "pct"],
      ["issue_type", "问题类型", "text"], ["issue_reason", "问题原因", "text"]];
  return `<div class="table-wrap table-scroll-container issue-preview-table issue-virtual-table" data-issue-virtual-table>
    <table><thead><tr>${headers.map(([, label]) => `<th>${esc(label)}</th>`).join("")}</tr></thead>
    <tbody data-issue-virtual-body></tbody></table>
  </div>`;
}

function issuePreviewHeaders(dimension) {
  const common = [
    ["sku_code", "SKU编码", "text"],
    ["product_name", "商品名称", "text"],
    ["specification", "规格", "text"],
    ["manufacturer", "生产厂家", "text"],
    ["procurement_type_standard", "采购类型", "text"],
    ["purchaser", "提报采购", "text"],
    ["meeting_type", "过会类型", "text"],
    ["approval_month", "过会月份", "text"],
    ["report_city_raw", "原始提报城市", "text"],
  ];
  return dimension === "sku"
    ? [...common, ["issue_type", "问题类型", "text"], ["issue_reason", "问题原因", "text"]]
    : [["region_standard", "城市", "text"], ...common,
      ["enabled_store_count", "已启用门店", "int"],
      ["in_stock_store_count", "有库存门店", "int"],
      ["store_in_stock_rate", "门店现货率", "pct"],
      ["sell_through_store_90d_with_yipan_count", "含一盘货近90天动销门店数", "int"],
      ["store_sell_through_rate_90d_with_yipan", "含一盘货近90天门店动销率", "pct"],
      ["issue_type", "问题类型", "text"], ["issue_reason", "问题原因", "text"]];
}

function issueCacheKey(issueType, dimension) {
  return `${JSON.stringify(state.filters)}|${issueType}|${dimension}`;
}

function issuePreviewFromCache(issueType, dimension) {
  return state.issueCache.get(issueCacheKey(issueType, dimension))
    || { issue_type: issueType, dimension, total: 0, items: [], loading: true };
}

async function switchIssuePreview(issueType, dimension) {
  if (!issueType || !dimension) return;
  state.issueDimension = dimension;
  state.issuePreview = { issueType, dimension };
  updateIssueSelection();
  const key = issueCacheKey(issueType, dimension);
  const cached = state.issueCache.get(key);
  if (cached) {
    state.lastPayload.issuePreview = cached;
    renderIssuePreview(cached);
    return;
  }
  const requestSequence = ++state.issueRequestSequence;
  state.issueAbortController?.abort();
  const controller = new AbortController();
  state.issueAbortController = controller;
  renderIssuePreview({ issue_type: issueType, dimension, total: 0, items: [], loading: true });
  try {
    const payload = await getAllPages("/issue-preview", {
      ...state.filters,
      issue_type: issueType,
      dimension,
    }, { signal: controller.signal });
    if (requestSequence !== state.issueRequestSequence) return;
    const completePayload = { ...payload, loading: false };
    state.issueCache.set(key, completePayload);
    state.lastPayload.issuePreview = completePayload;
    renderIssuePreview(completePayload);
  } catch (err) {
    if (err.name === "AbortError" || requestSequence !== state.issueRequestSequence) return;
    const region = document.getElementById("issue-preview-region");
    if (region) region.innerHTML = `<div class="error">问题商品加载失败：${esc(err.message)}</div>`;
  }
}

function updateIssueSelection() {
  const summary = state.lastPayload?.summary;
  const counts = summary?.issue_summary?.[state.issueDimension];
  const hint = document.querySelector(".panel.wide .hint");
  if (hint) hint.textContent = `四类问题互斥统计，当前卡片数量为${state.issueDimension === "sku" ? "SKU维度" : "城市×SKU维度"}。`;
  document.querySelectorAll("[data-issue-card]").forEach((card) => {
    card.classList.toggle("selected", card.dataset.issueCard === state.issuePreview?.issueType);
    const value = counts?.[card.dataset.issueCard];
    const strong = card.querySelector("strong");
    if (strong && value !== undefined) strong.textContent = intNum(value);
  });
  document.querySelectorAll("[data-issue-preview]").forEach((button) => {
    button.classList.toggle("active", button.dataset.dimension === state.issueDimension);
  });
}

function renderIssuePreview(preview) {
  const panel = document.querySelector(".issue-preview-panel");
  if (panel) {
    panel.outerHTML = issuePreviewPanel(preview);
  } else {
    document.querySelector(".grid")?.insertAdjacentHTML("afterend", issuePreviewPanel(preview));
  }
  initIssueVirtualTable();
}

function initIssueVirtualTable() {
  state.issueVirtualTable?.destroy?.();
  state.issueVirtualTable = null;
  const container = document.querySelector("[data-issue-virtual-table]");
  if (!container || !state.issuePreview) return;
  const payload = issuePreviewFromCache(state.issuePreview.issueType, state.issuePreview.dimension);
  if (payload.loading) return;
  const rows = payload.items || [];
  const headers = issuePreviewHeaders(payload.dimension);
  const tbody = container.querySelector("[data-issue-virtual-body]");
  let raf = 0;
  const renderWindow = () => {
    raf = 0;
    const viewport = container.clientHeight || 420;
    const first = Math.max(0, Math.floor(container.scrollTop / VIRTUAL_ROW_HEIGHT) - VIRTUAL_OVERSCAN);
    const end = Math.min(rows.length, first + Math.ceil(viewport / VIRTUAL_ROW_HEIGHT) + VIRTUAL_OVERSCAN * 2);
    const visibleRows = rows.slice(first, end).map((row) =>
      `<tr>${headers.map(([field, , type]) => `<td>${formatCell(row[field], type)}</td>`).join("")}</tr>`
    ).join("");
    tbody.innerHTML = rows.length
      ? `<tr class="virtual-spacer"><td colspan="${headers.length}" style="height:${first * VIRTUAL_ROW_HEIGHT}px"></td></tr>${visibleRows}<tr class="virtual-spacer"><td colspan="${headers.length}" style="height:${Math.max(0, (rows.length - end) * VIRTUAL_ROW_HEIGHT)}px"></td></tr>`
      : `<tr class="virtual-empty-row"><td colspan="${headers.length}">当前筛选结果为空</td></tr>`;
  };
  const scheduleRender = () => { if (!raf) raf = requestAnimationFrame(renderWindow); };
  container.addEventListener("scroll", scheduleRender, { passive: true });
  renderWindow();
  state.issueVirtualTable = { destroy: () => cancelAnimationFrame(raf) };
}

function citySummaryTable(rows) {
  const headers = [
    ["region_standard", "城市", "text"],
    ["city_sku_count", "城市×SKU过会数", "int"],
    ["coded_sku_count", "已建码", "int"],
    ["in_stock_sku_count", "有现货", "int"],
    ["sku_stock_rate", "SKU现货率", "pct"],
    ["sell_through_sku_count", "已动销", "int"],
    ["sku_sell_through_rate", "SKU动销率", "pct"],
    ["enabled_store_sum", "已启用门店", "int"],
    ["in_stock_store_sum", "有库存门店", "int"],
    ["store_stock_rate", "门店现货率", "pct"],
    ["sell_through_store_90d_with_yipan_sum", "含一盘货近90天动销门店数", "int"],
    ["store_sell_through_rate_90d_with_yipan", "含一盘货近90天门店动销率", "pct"],
    ["not_enabled_sku_count", "未启用", "int"],
  ];
  return dataTable(rows, headers, "city-summary-table", "citySummary");
}

function skuDetailHeaders() {
  return [
    ["region_standard", "城市", "text", 100], ["sku_code", "SKU编码", "text", 140],
    ["product_name", "商品名称", "text", 300], ["specification", "规格", "text", 180],
    ["manufacturer", "生产厂家", "text", 220], ["first_category", "一级分类", "text", 150],
    ["second_category", "二级分类", "text", 150], ["category_owner", "品类负责人", "text", 130], ["category_purchase_owner", "品类采购负责人", "text", 140], ["purchaser", "提报采购", "text", 130], ["procurement_type_standard", "采购类型", "text", 120],
    ["meeting_type", "过会类型", "text", 150],
    ["approval_month", "过会月份", "text", 120], ["store_inventory", "门店库存", "int", 120],
    ["enabled_store_count", "已启用门店", "int", 120], ["in_stock_store_count", "有库存门店", "int", 120],
    ["store_in_stock_rate", "门店现货率", "pct", 120],
    ["sell_through_store_90d_with_yipan_count", "含一盘货近90天动销门店数", "int", 210],
    ["store_sell_through_rate_90d_with_yipan", "含一盘货近90天门店动销率", "pct", 210],
  ];
}

function skuSalesHeaders() {
  return [
    ["region_standard", "城市", "text", 100], ["sku_code", "SKU编码", "text", 140],
    ["product_name", "商品名称", "text", 300], ["specification", "规格", "text", 180],
    ["manufacturer", "生产厂家", "text", 220], ["first_category", "一级分类", "text", 150], ["second_category", "二级分类", "text", 150], ["category_owner", "品类负责人", "text", 130], ["category_purchase_owner", "品类采购负责人", "text", 140], ["procurement_type_standard", "采购类型", "text", 120],
    ["purchaser", "提报采购", "text", 130], ["meeting_type", "过会类型", "text", 150],
    ["approval_month", "过会月份", "text", 120], ["sales_qty", "销量", "num", 110],
    ["gmv", "销售额", "num", 130], ["gross_profit_amount", "毛利额", "num", 130],
    ["gross_margin_rate", "毛利率", "pct", 110], ["o2o_sales_qty", "O2O销量", "num", 120],
    ["o2o_gmv", "O2O销售额", "num", 140], ["o2o_gross_profit_amount", "O2O毛利额", "num", 140],
    ["o2o_gross_margin_rate", "O2O毛利率", "pct", 120], ["offline_sales_qty", "线下销量", "num", 120],
    ["offline_gmv", "线下销售额", "num", 140], ["offline_gross_profit_amount", "线下毛利额", "num", 140],
    ["offline_gross_margin_rate", "线下毛利率", "pct", 120],
  ];
}

function skuDetailTable(payload, tableKey = "skuDetail") {
  return virtualTableShell(tableKey, payload, skuDetailHeaders());
}

function skuSalesTable(payload) {
  return virtualTableShell("skuSales", payload, skuSalesHeaders());
}

function detailPlaceholder(tableKey, label) {
  return `<div class="detail-lazy-placeholder" data-lazy-detail="${esc(tableKey)}">
    <span>${esc(label)}将在需要时加载，首屏不下载大明细。</span>
    <button type="button" data-load-detail="${esc(tableKey)}">加载明细</button>
  </div>`;
}

async function ensureDetailLoaded(tableKey) {
  const isSales = tableKey === "skuSales";
  const month = state.selectedSalesMonth;
  const cachedRows = isSales ? state.rawData.salesByMonth.get(month) : state.rawData.skuDetail;
  if (cachedRows?.length) return cachedRows;
  let pending = isSales ? state.detailPromises.skuSales.get(month) : state.detailPromises.skuDetail;
  if (!pending) {
    pending = getAllPages(isSales ? "/sku-sales-detail" : "/sku-detail", isSales ? salesDetailParams(month) : {})
      .then((payload) => Object.freeze([...(payload.items || [])]));
    if (isSales) state.detailPromises.skuSales.set(month, pending);
    else state.detailPromises.skuDetail = pending;
  }
  try {
    const rows = await pending;
    if (isSales) state.rawData.salesByMonth.set(month, rows);
    else state.rawData.skuDetail = rows;
    return rows;
  } finally {
    if (isSales) state.detailPromises.skuSales.delete(month);
    else state.detailPromises.skuDetail = null;
  }
}

async function loadDetailTable(tableKey) {
  const isSales = tableKey === "skuSales";
  const region = document.getElementById(isSales ? "sku-sales-table-region" : "sku-detail-table-region");
  if (!region) return;
  region.innerHTML = `<div class="loading">正在加载${isSales ? "当前月份销售" : "SKU"}明细...</div>`;
  try {
    const rows = await ensureDetailLoaded(tableKey);
    const filtered = rows.filter((row) => rowMatchesFilters(row, state.filters));
    const payload = payloadFromRows(filtered, isSales ? salesDetailParams() : {});
    state.lastPayload[tableKey] = payload;
    const title = document.getElementById(isSales ? "sku-sales-title" : "sku-detail-title");
    if (title) title.innerHTML = `<h2>${isSales ? `SKU销售明细（当前月份：${esc(salesMonthDisplay(state.selectedSalesMonth))}）` : "SKU明细"}</h2><span>共 ${intNum(payload.total)} 条</span>`;
    region.innerHTML = isSales ? skuSalesTable(payload) : skuDetailTable(payload);
    state.virtualTables[tableKey]?.destroy?.();
    createVirtualTable(tableKey, "", payload, isSales ? skuSalesHeaders() : skuDetailHeaders());
  } catch (err) {
    region.innerHTML = `<div class="error">明细加载失败：${esc(err.message)} <button type="button" data-load-detail="${esc(tableKey)}">重试</button></div>`;
    region.querySelector("[data-load-detail]")?.addEventListener("click", () => loadDetailTable(tableKey));
  }
}

function initDetailLazyLoad() {
  document.querySelectorAll("[data-load-detail]").forEach((button) => {
    button.addEventListener("click", () => loadDetailTable(button.dataset.loadDetail));
  });
  const observer = new IntersectionObserver((entries) => {
    entries.filter((entry) => entry.isIntersecting).forEach((entry) => {
      observer.unobserve(entry.target);
      loadDetailTable(entry.target.dataset.lazyDetail);
    });
  }, { rootMargin: "200px" });
  document.querySelectorAll("[data-lazy-detail]").forEach((node) => observer.observe(node));
}

function virtualTableShell(tableKey, payload, headers) {
  const tableWidth = headers.reduce((sum, header) => sum + Number(header[3] || 120), 0);
  return `<div class="table-wrap table-scroll-container virtual-table" data-virtual-table="${esc(tableKey)}">
    <table style="width:${tableWidth}px;min-width:${tableWidth}px"><colgroup>${headers.map(([, , , width]) => `<col style="width:${width}px;min-width:${width}px">`).join("")}</colgroup><thead>
      <tr>${headers.map(([field, label]) => `<th>${virtualSortHeader(tableKey, field, label)}</th>`).join("")}</tr>
      <tr class="filter-row">${headers.map(([field]) => `<th><div class="column-filter-wrap"><input class="column-filter" data-column-filter="${esc(tableKey)}" data-field="${esc(field)}" value="${esc(state.columnFilters[tableKey]?.[field] || "")}" placeholder="筛选" /><span>⌕</span></div></th>`).join("")}</tr>
    </thead>
    <tbody><tr class="virtual-loading-row"><td colspan="${headers.length}">滚动区域加载中...</td></tr></tbody></table>
  </div>`;
}

function virtualSortHeader(tableKey, field, label) {
  const sort = state.tableSort[tableKey] || {};
  const icon = sort.field !== field ? "↕" : sort.order === "asc" ? "↑" : "↓";
  return `<button type="button" class="table-sort virtual-sort" data-virtual-sort="${esc(tableKey)}" data-field="${esc(field)}">${esc(label)} <span>${icon}</span></button>`;
}

function virtualQueryParams(tableKey) {
  const sort = state.tableSort[tableKey] || {};
  return {
    sort_field: sort.field || "",
    sort_order: sort.order || "",
    column_filters: JSON.stringify(state.columnFilters[tableKey] || {}),
  };
}

function initVirtualTables(skuDetail, skuSales) {
  Object.values(state.virtualTables).forEach((table) => table.destroy?.());
  state.virtualTables = {};
  createVirtualTable("skuDetail", "/sku-detail", skuDetail, skuDetailHeaders());
  createVirtualTable("skuSales", "/sku-sales-detail", skuSales, skuSalesHeaders(), () => salesDetailParams());
}

function createVirtualTable(tableKey, path, initialPayload, headers, extraParams = () => ({})) {
  const container = document.querySelector(`[data-virtual-table="${tableKey}"]`);
  if (!container) return;
  const tbody = container.querySelector("tbody");
  let pageSize = Number(initialPayload.page_size || DETAIL_PAGE_SIZE);
  let total = Number(initialPayload.total || 0);
  const pages = new Map([[1, initialPayload.items || []]]);
  const pending = new Set();
  let raf = 0;
  let active = false;
  let observer;

  const rowAt = (index) => pages.get(Math.floor(index / pageSize) + 1)?.[index % pageSize];
  const loadPage = async (page) => {
    if (page < 1 || pages.has(page) || pending.has(page) || (page - 1) * pageSize >= total) return;
    pending.add(page);
    try {
      const payload = await getJson(path, { ...state.filters, ...extraParams(), ...virtualQueryParams(tableKey), page, page_size: pageSize });
      pages.set(page, payload.items || []);
      scheduleRender();
    } catch (err) {
      console.error(`Failed to load ${tableKey} page ${page}`, err);
    } finally {
      pending.delete(page);
    }
  };
  const renderWindow = () => {
    raf = 0;
    if (!active || !tbody.isConnected) return;
    const viewport = container.clientHeight || 520;
    const first = Math.max(0, Math.floor(container.scrollTop / VIRTUAL_ROW_HEIGHT) - VIRTUAL_OVERSCAN);
    const end = Math.min(total, first + Math.ceil(viewport / VIRTUAL_ROW_HEIGHT) + VIRTUAL_OVERSCAN * 2);
    loadPage(Math.floor(first / pageSize) + 1);
    loadPage(Math.floor(Math.max(first, end - 1) / pageSize) + 1);
    const rows = [];
    for (let index = first; index < end; index += 1) {
      const row = rowAt(index);
      rows.push(row
        ? `<tr>${headers.map(([field, , type]) => virtualCell(field, row[field], type)).join("")}</tr>`
        : `<tr class="virtual-placeholder"><td colspan="${headers.length}">加载中...</td></tr>`);
    }
    tbody.innerHTML = total
      ? `<tr class="virtual-spacer"><td colspan="${headers.length}" style="height:${first * VIRTUAL_ROW_HEIGHT}px"></td></tr>${rows.join("")}<tr class="virtual-spacer"><td colspan="${headers.length}" style="height:${Math.max(0, (total - end) * VIRTUAL_ROW_HEIGHT)}px"></td></tr>`
      : `<tr class="virtual-empty-row"><td colspan="${headers.length}">当前列筛选结果为空，可清空筛选条件恢复数据</td></tr>`;
  };
  const scheduleRender = () => { if (!raf) raf = requestAnimationFrame(renderWindow); };
  container.addEventListener("scroll", scheduleRender, { passive: true });
  observer = new IntersectionObserver((entries) => {
    if (entries.some((entry) => entry.isIntersecting)) {
      active = true;
      scheduleRender();
      observer.disconnect();
    }
  }, { rootMargin: "300px" });
  observer.observe(container);
  container.querySelectorAll(`[data-virtual-sort="${tableKey}"]`).forEach((button) => {
    button.onclick = () => {
      const current = state.tableSort[tableKey] || {};
      const field = button.dataset.field;
      if (current.field !== field) state.tableSort[tableKey] = { field, order: "asc" };
      else if (current.order === "asc") state.tableSort[tableKey] = { field, order: "desc" };
      else state.tableSort[tableKey] = { field: "", order: "" };
      refreshVirtualTable(tableKey);
    };
  });
  container.querySelectorAll(`[data-column-filter="${tableKey}"]`).forEach((input) => {
    let isComposing = false;
    const applyColumnFilter = () => {
      clearTimeout(columnFilterTimers[tableKey]);
      columnFilterTimers[tableKey] = setTimeout(() => {
        const field = input.dataset.field;
        const value = input.value.trim();
        if (value) state.columnFilters[tableKey][field] = value;
        else delete state.columnFilters[tableKey][field];
        refreshVirtualTable(tableKey);
      }, 250);
    };
    input.addEventListener("compositionstart", () => { isComposing = true; });
    input.addEventListener("compositionend", () => { isComposing = false; applyColumnFilter(); });
    input.addEventListener("input", () => { if (!isComposing) applyColumnFilter(); });
  });
  state.virtualTables[tableKey] = {
    destroy: () => { observer?.disconnect(); cancelAnimationFrame(raf); },
    update: (payload) => {
      pageSize = Number(payload.page_size || Math.max(1, payload.items?.length || 1));
      total = Number(payload.total || 0);
      pages.clear();
      pages.set(1, payload.items || []);
      container.scrollTop = 0;
      active = true;
      scheduleRender();
    },
  };
}

async function refreshVirtualTable(tableKey) {
  const isSales = tableKey === "skuSales";
  const region = document.getElementById(isSales ? "sku-sales-table-region" : "sku-detail-table-region");
  const headers = isSales ? skuSalesHeaders() : skuDetailHeaders();
  const source = isSales
    ? (state.rawData.salesByMonth.get(state.selectedSalesMonth) || [])
    : state.rawData.skuDetail;
  const columnFilters = state.columnFilters[tableKey] || {};
  let rows = source.filter((row) => rowMatchesFilters(row, state.filters)).filter((row) =>
    Object.entries(columnFilters).every(([field, value]) =>
      String(row[field] ?? "").toLocaleLowerCase("zh-CN").includes(String(value).toLocaleLowerCase("zh-CN"))
    )
  );
  rows = sortedRows(rows, headers, tableKey);
  const payload = payloadFromRows(rows, isSales ? salesDetailParams() : {});
  state.lastPayload[isSales ? "skuSales" : "skuDetail"] = payload;
  const title = document.getElementById(isSales ? "sku-sales-title" : "sku-detail-title");
  if (title) title.innerHTML = `<h2>${isSales ? `SKU销售明细（当前月份：${esc(salesMonthDisplay(state.selectedSalesMonth))}）` : "SKU明细"}</h2><span>共 ${intNum(payload.total)} 条</span>`;
  state.virtualTables[tableKey]?.update?.(payload);
  region?.querySelectorAll(`[data-virtual-sort="${tableKey}"]`).forEach((button) => {
    const sort = state.tableSort[tableKey] || {};
    button.querySelector("span").textContent = sort.field !== button.dataset.field ? "↕" : sort.order === "asc" ? "↑" : "↓";
  });
}

function virtualCell(field, value, type) {
  const content = formatCell(value, type);
  return field === "product_name"
    ? `<td class="product-name-cell"><span title="${esc(clean(value))}">${content}</span></td>`
    : `<td>${content}</td>`;
}

async function switchSalesMonth(month) {
  if (!month || month === state.selectedSalesMonth) return;
  state.selectedSalesMonth = month;
  document.querySelectorAll("[data-sales-month]").forEach((button) => {
    button.classList.toggle("active", button.dataset.salesMonth === month);
  });
  const region = document.getElementById("sku-sales-table-region");
  if (region) region.innerHTML = `<div class="loading">正在加载 ${esc(month)} 销售明细...</div>`;
  try {
    let rawRows = state.rawData.salesByMonth.get(month);
    if (!rawRows) {
      const complete = await getAllPages("/sku-sales-detail", salesDetailParams(month));
      rawRows = Object.freeze([...(complete.items || [])]);
      state.rawData.salesByMonth.set(month, rawRows);
    }
    if (month !== state.selectedSalesMonth) return;
    const rows = rawRows.filter((row) => rowMatchesFilters(row, state.filters));
    const payload = payloadFromRows(rows, salesDetailParams(month));
    state.lastPayload.skuSales = payload;
    const title = document.getElementById("sku-sales-title");
    if (title) title.innerHTML = `<h2>SKU销售明细（当前月份：${esc(salesMonthDisplay(month))}）</h2><span>共 ${intNum(payload.total)} 条</span>`;
    if (region) region.innerHTML = skuSalesTable(payload);
    state.virtualTables.skuSales?.destroy?.();
    createVirtualTable("skuSales", "/sku-sales-detail", payload, skuSalesHeaders(), () => salesDetailParams());
  } catch (err) {
    if (region) region.innerHTML = `<div class="error">销售明细加载失败：${esc(err.message)}</div>`;
  }
}

function formatCell(value, type) {
  if (type === "pct") return pct(value);
  if (type === "int") return intNum(value);
  if (type === "num") return num(value);
  return esc(clean(value));
}

function sortPrimitive(value, type) {
  if (type === "text") return clean(value);
  const n = Number(value);
  return Number.isFinite(n) ? n : null;
}

function sortedRows(rows, headers, tableKey) {
  const config = tableKey ? state.tableSort[tableKey] : null;
  if (!config?.field) return rows;
  const header = headers.find(([field]) => field === config.field);
  if (!header) return rows;
  const [, , type] = header;
  const direction = config.order === "asc" ? 1 : -1;
  return [...rows].sort((a, b) => {
    const aTotal = String(a.region_standard || "").includes("总");
    const bTotal = String(b.region_standard || "").includes("总");
    if (aTotal !== bTotal) return aTotal ? 1 : -1;
    const av = sortPrimitive(a[config.field], type);
    const bv = sortPrimitive(b[config.field], type);
    if (av === null && bv === null) return 0;
    if (av === null) return 1;
    if (bv === null) return -1;
    if (type === "text") return String(av).localeCompare(String(bv), "zh-CN") * direction;
    return (av - bv) * direction;
  });
}

function sortHeader(field, label, tableKey) {
  if (!tableKey) return esc(label);
  const config = state.tableSort[tableKey] || {};
  const active = config.field === field;
  const mark = !active ? " ↕" : config.order === "asc" ? " ↑" : " ↓";
  return `<button type="button" class="table-sort" data-table-sort="${esc(tableKey)}" data-field="${esc(field)}">${esc(label)}${mark}</button>`;
}

function dataTable(rows, headers, extraClass = "", tableKey = "") {
  if (!rows.length) return `<div class="empty">筛选结果为空</div>`;
  const displayRows = sortedRows(rows, headers, tableKey);
  return `<div class="table-wrap ${extraClass}"><table><thead><tr>${headers.map(([field, label]) => `<th>${sortHeader(field, label, tableKey)}</th>`).join("")}</tr></thead><tbody>${displayRows.map((row) => `<tr class="${String(row.region_standard || "").includes("总") ? "total-row" : ""}">${headers.map(([field, , type]) => `<td>${formatCell(row[field], type)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}

function formulaDialog() {
  return `<div class="formula-dialog-head"><h3>数据口径</h3><button type="button" class="dialog-close" aria-label="关闭" onclick="document.getElementById('formulaDialog').close()">×</button></div>
    <div class="formula-dialog-body">
      <section><h4>1. 统计范围与维度</h4>
        <p>新品范围来自“sku底表.xlsx”。H列用于识别过会类型，统一为“新品会”“运动式补品”“新品会与运动式补品”；J列“城市（标准化）”用于解析铺货范围。</p>
        <p>唯一SKU指标按标准化SKU编码去重；城市汇总、城市问题分布和城市相关指标按城市×SKU维度去重。同一SKU在同一城市重复提报时只计1次。</p>
        <p>城市×SKU过会数指铺货范围包含该城市的全部去重记录，包括已建码和未建码记录。</p>
        <p>空SKU显示为“未建码”，进入SKU明细和问题商品展示，但不参与销售、启用、现货、动销等需要SKU匹配的指标。</p>
      </section>
      <section><h4>2. SKU状态口径</h4>
        <p>已建码SKU：SKU编码非空且为有效标准化编码。</p>
        <p>已启用SKU：该城市×SKU的启用门店数大于0。同一城市×SKU只计1次。</p>
        <p>有现货SKU：该城市×SKU至少一家门店有库存，即有库存门店数大于0。同一城市×SKU只计1次。</p>
        <p class="formula-line">SKU现货率 = 有现货SKU数 ÷ 已启用SKU数</p><p>分母为0时显示“-”。</p>
        <p>已动销SKU：该城市×SKU至少一家门店满足“新品动销率”文件 G列≥60、H列可用库存&gt;0 且 I列销量&gt;0。同一城市×SKU只计1次。</p>
        <p class="formula-line">SKU动销率 = 已动销SKU数 ÷ 有现货SKU数</p><p>分母为0时显示“-”。</p>
        <p class="formula-note">页面不展示启用率，已启用SKU数只作为SKU现货率的计算基础。</p>
      </section>
      <section><h4>3. 门店指标口径</h4>
        <p class="formula-line">门店现货率 = 有库存门店数 ÷ 启用门店数</p><p>分母为0时显示“-”。</p>
        <p>启用门店数、有库存门店数来自“静姐每周五销售明细数据”的F列和G列。</p>
        <p>现货率按“有库存门店数 ÷ 启用门店数”计算；原始值超过100%时，页面、筛选、排序和导出统一按100%展示和使用，原始门店数保持不变。</p>
        <p>有效计算门店为“新品动销率”文件中 G列≥60 且 H列可用库存&gt;0 的去重门店；含一盘货/剔除一盘货动销门店分别再要求 I/J列销量&gt;0。</p>
        <p class="formula-line">含一盘货近90天门店动销率 = 含一盘货动销门店数 ÷ 有效计算门店数</p><p>分母为0时显示“-”。周五库存表不参与动销计算。</p>
      </section>
      <section><h4>4. 销售指标口径</h4>
        <p>新品销售数据必须按标准化SKU编码×标准化城市匹配新品底表及铺货范围后计入。全品销售数据只作为新品GMV占比和新品毛利额占比的分母，不得直接汇总为新品销售。</p>
        <p class="formula-line">总销量 = O2O销量 + 线下销量</p>
        <p class="formula-line">总销售额 = O2O销售额 + 线下销售额</p>
        <p class="formula-line">总毛利额 = O2O毛利额 + 线下毛利额</p>
        <p class="formula-line">总毛利率 = 总毛利额 ÷ 总销售额</p>
        <p class="formula-line">O2O毛利率 = O2O毛利额 ÷ O2O销售额</p>
        <p class="formula-line">线下毛利率 = 线下毛利额 ÷ 线下销售额</p>
        <p>销售额为0时，对应毛利率显示“-”。SKU销售明细按选中的月份、SKU编码和城市铺货范围过滤，只保留当前正式数据范围内的数据。</p>
        <p class="formula-note">7月销售数据口径为“7月”。</p>
      </section>
      <section><h4>5. 问题商品口径</h4>
        <p>问题商品按城市×SKU维度互斥判断，每条城市×SKU最多进入一类。</p>
        <p class="formula-flow">未建码 → 未启用 → 无现货 → 无动销 → 正常/其他</p>
        <p>未建码：SKU编码为空。未启用：已建码，但启用门店数为0。无现货：已启用，但有库存门店数为0。无动销：已有现货，但没有任何门店满足近90天动销条件。</p>
        <p>页面问题商品分布默认展示唯一SKU数量，并可切换为城市×SKU数量。两种统计维度不得混用或重复计数。</p>
      </section>
      <section><h4>6. 特殊数据处理</h4>
        <p>“武汉”统一映射为“湖北”；南京与长丰战区分别统计。</p>
        <p>铺货范围根据sku底表J列解析，继续沿用现有全国、广深及泛排除城市规则，不得根据启用、库存、销量或GMV反推铺货城市。</p>
        <p>同一SKU多城市、多次提报时，按城市×SKU去重；铺货范围存在包含关系时，保留更大的有效铺货范围。</p>
        <p>页面中的“-”表示当前指标分母为0或无法计算，不等同于0%。</p>
      </section>
    </div>
    <div class="formula-dialog-actions"><button type="button" onclick="document.getElementById('formulaDialog').close()">关闭</button></div>`;
}

function showToast(text) {
  const toast = document.getElementById("toast");
  toast.textContent = text;
  toast.hidden = false;
  setTimeout(() => { toast.hidden = true; }, 2200);
}

let trendResizeObserver;
function initTrendChartResize() {
  trendResizeObserver?.disconnect();
  const chart = document.querySelector("[data-trend-chart]");
  const plot = chart?.querySelector(".trend-plot");
  const svg = chart?.querySelector(".trend-svg");
  if (!plot || !svg) return;
  const resize = () => {
    const width = plot.clientWidth;
    if (!width) return;
    plot.style.height = `${Math.max(360, Math.min(400, Math.round(window.innerHeight * 0.43)))}px`;
    svg.style.width = `${width}px`;
    svg.style.height = "100%";
  };
  requestAnimationFrame(() => requestAnimationFrame(resize));
  trendResizeObserver = new ResizeObserver(resize);
  trendResizeObserver.observe(plot);
}

function csvSet(value) {
  return new Set(String(value || "").split(",").map((item) => item.trim()).filter(Boolean));
}

function rowMatchesFilters(row, filters) {
  const mappings = [
    ["procurement_type", "procurement_type_standard"],
    ["region", "region_standard"],
    ["purchaser", "purchaser"],
    ["meeting_type", "meeting_type"],
    ["approval_month", "approval_month"],
  ];
  if (mappings.some(([filterKey, rowKey]) => {
    const selected = csvSet(filters[filterKey]);
    return selected.size && !selected.has(String(row[rowKey] ?? "-"));
  })) return false;
  const keyword = String(filters.keyword || "").trim().toLocaleLowerCase("zh-CN");
  return !keyword || [row.sku_code, row.product_name].some((value) =>
    String(value || "").toLocaleLowerCase("zh-CN").includes(keyword)
  );
}

function payloadFromRows(rows, extra = {}) {
  return { ...extra, page: 1, page_size: Math.max(1, rows.length), total: rows.length, items: rows };
}

function topCardsMarkup(summary) {
  return `<div class="cards-row">
    ${card("新品SKU数", summary.sku_count)}
    ${formattedCard("GMV", num(summary.gmv))}
    ${formattedCard("毛利额", num(summary.gross_profit_amount))}
    ${formattedCard("毛利率", pct(summary.gross_margin_rate))}
  </div>
  <div class="cards-row expandable-row">
    ${salesShareCard("新品1-7月GMV占比", summary.gmv_share_detail, summary.gmv_share?.city_detail || summary.gmv_share_city_detail, "gmv")}
    ${salesShareCard("新品1-7月毛利额占比", summary.gross_profit_share_detail, summary.gross_profit_share?.city_detail || summary.gross_profit_share_city_detail, "gross_profit")}
    ${lowRateCard("现货率低于50%总数", summary.low_stock_rate_total_sku_count, summary.low_stock_rate_detail, "low_stock")}
    ${lowRateCard("动销率低于50%总数", summary.low_sell_through_rate_total_sku_count, summary.low_sell_through_rate_detail, "low_sell_through")}
  </div>`;
}

function setDashboardBusy(busy) {
  document.querySelectorAll("#top-cards-region, #city-summary-panel, #region-chart-panel, #trend-panel, #issue-distribution-panel, #sku-detail-panel, #sku-sales-panel")
    .forEach((node) => node.classList.toggle("is-updating", busy));
}

async function applyFilters(nextFilters = collectFilters()) {
  const filters = { ...nextFilters, keyword: String(nextFilters.keyword || "").trim() };
  state.selectedSalesChannel = "all";
  state.trendCache.clear();
  state.trendRequest?.abort?.();
  state.trendRequest = null;
  state.filters = filters;
  state.selectedRegion = filters.region || "";
  state.issueCache.clear();
  const requestSequence = ++state.filterRequestSequence;
  const cacheKey = JSON.stringify(filters);
  setDashboardBusy(true);
  try {
    let aggregate = state.dashboardCache.get(cacheKey);
    if (!aggregate) {
      const [summary, citySummary, reportCityIndicators, trend] = await Promise.all([
        getJson("/summary", filters),
        getJson("/city-summary", filters),
        getJson("/report-city-indicators", filters),
        getJson("/sales-trend", filters),
      ]);
      aggregate = { summary, citySummary, reportCityIndicators, trend };
      state.dashboardCache.set(cacheKey, aggregate);
      state.trendCache.set(trendCacheKey("all"), trend);
    }
    if (requestSequence !== state.filterRequestSequence) return;
    const skuDetail = state.rawData.skuDetail.length
      ? payloadFromRows(state.rawData.skuDetail.filter((row) => rowMatchesFilters(row, filters))) : null;
    const rawSales = state.rawData.salesByMonth.get(state.selectedSalesMonth);
    const skuSales = rawSales
      ? payloadFromRows(rawSales.filter((row) => rowMatchesFilters(row, filters)), salesDetailParams()) : null;
    Object.assign(state.lastPayload, aggregate, { skuDetail, skuSales, issuePreview: null });
    state.issuePreview = null;
    updateDashboardRegions();
  } catch (err) {
    if (requestSequence === state.filterRequestSequence) showToast(`筛选更新失败：${err.message}`);
  } finally {
    if (requestSequence === state.filterRequestSequence) setDashboardBusy(false);
  }
}

function updateDashboardRegions() {
  const payload = state.lastPayload;
  document.getElementById("top-cards-region").innerHTML = topCardsMarkup(payload.summary);
  document.getElementById("city-summary-region").innerHTML = citySummaryTable(payload.citySummary || []);
  document.getElementById("region-chart-region").innerHTML = regionBars(payload.citySummary || []);
  renderTrendRegion(payload.trend);
  document.getElementById("issue-distribution-region").innerHTML = issueCards(payload.summary);
  document.querySelector(".issue-preview-panel")?.remove();
  if (payload.skuDetail) {
    document.getElementById("sku-detail-title").innerHTML = `<h2>SKU明细</h2><span>共 ${intNum(payload.skuDetail.total)} 条</span>`;
    document.getElementById("sku-detail-table-region").innerHTML = skuDetailTable(payload.skuDetail);
    state.virtualTables.skuDetail?.destroy?.();
    createVirtualTable("skuDetail", "", payload.skuDetail, skuDetailHeaders());
  }
  if (payload.skuSales) {
    document.getElementById("sku-sales-title").innerHTML = `<h2>SKU销售明细（当前月份：${esc(salesMonthDisplay(state.selectedSalesMonth))}）</h2><span>共 ${intNum(payload.skuSales.total)} 条</span>`;
    document.getElementById("sku-sales-table-region").innerHTML = skuSalesTable(payload.skuSales);
    state.virtualTables.skuSales?.destroy?.();
    createVirtualTable("skuSales", "", payload.skuSales, skuSalesHeaders());
  }
  initTrendChartResize();
  bindDynamicControls();
}

function bindDynamicControls() {
  document.querySelectorAll("[data-expand-share-card]").forEach((heading) => {
    heading.onclick = () => {
      const metric = heading.dataset.expandShareCard;
      state.expandedCards[metric] = state.expandedCards[metric] ? "" : "all";
      document.getElementById("top-cards-region").innerHTML = topCardsMarkup(state.lastPayload.summary);
      bindDynamicControls();
    };
  });
  document.querySelectorAll("[data-share-channel]").forEach((button) => {
    button.onclick = () => {
      const metric = button.dataset.shareChannel;
      const channel = button.dataset.channel;
      state.expandedCards[metric] = state.expandedCards[metric] === channel ? "" : channel;
      document.getElementById("top-cards-region").innerHTML = topCardsMarkup(state.lastPayload.summary);
      bindDynamicControls();
    };
  });
  document.querySelectorAll("[data-expand-card]").forEach((button) => {
    button.onclick = () => {
      const metric = button.dataset.expandCard;
      state.expandedCards[metric] = !state.expandedCards[metric];
      document.getElementById("top-cards-region").innerHTML = topCardsMarkup(state.lastPayload.summary);
      bindDynamicControls();
    };
  });
  document.querySelectorAll("[data-region]").forEach((btn) => {
    btn.onclick = () => {
      const region = btn.dataset.region;
      const nextRegion = state.selectedRegion === region ? "" : region;
      state.selectedRegion = nextRegion;
      document.querySelectorAll('[data-filter-option="region"]').forEach((option) => {
        option.classList.toggle("selected", option.dataset.value === nextRegion);
        option.querySelector(".check-box").textContent = option.classList.contains("selected") ? "✓" : "";
      });
      refreshFilterTrigger("region");
      applyFilters({ ...state.filters, region: nextRegion });
      document.getElementById("sku-detail-panel")?.scrollIntoView({ behavior: "smooth", block: "start" });
    };
  });
  document.querySelectorAll("[data-issue-preview]").forEach((btn) => {
    btn.onclick = (event) => {
      event.preventDefault();
      event.stopPropagation();
      switchIssuePreview(btn.dataset.issuePreview, btn.dataset.dimension);
    };
  });
  document.querySelectorAll("[data-issue-card]").forEach((card) => {
    card.onclick = (event) => {
      if (!event.target.closest("[data-issue-preview]")) switchIssuePreview(card.dataset.issueCard, state.issueDimension);
    };
  });
  document.querySelectorAll("[data-trend-channel]").forEach((button) => {
    button.onclick = () => switchTrendChannel(button.dataset.trendChannel);
  });
  document.querySelectorAll("[data-sales-month]").forEach((btn) => {
    btn.onclick = () => drillDownTrend(btn.dataset.salesMonth);
  });
  document.querySelectorAll("[data-table-sort]").forEach((btn) => {
    btn.onclick = () => {
      const current = state.tableSort.citySummary || { field: "", order: "desc" };
      const field = btn.dataset.field;
      state.tableSort.citySummary = current.field !== field ? { field, order: "asc" }
        : current.order === "asc" ? { field, order: "desc" } : { field: "", order: "" };
      document.getElementById("city-summary-region").innerHTML = citySummaryTable(state.lastPayload.citySummary || []);
      bindDynamicControls();
    };
  });
}

async function drillDownTrend(month) {
  if (!month) return;
  if (month !== state.selectedSalesMonth) await switchSalesMonth(month);
  else await loadDetailTable("skuSales");
  document.getElementById("sku-sales-panel")?.scrollIntoView({ behavior: "smooth", block: "start" });
}

function exportFile(exportType) {
  const params = { ...state.filters, export_type: exportType };
  if (exportType === "sku_sales_detail") {
    Object.assign(params, salesDetailParams());
    Object.assign(params, virtualQueryParams("skuSales"));
  }
  if (exportType === "sku_detail") Object.assign(params, virtualQueryParams("skuDetail"));
  window.location.href = apiUrl("/export", params).toString();
  showToast("导出请求已发起，文件将由浏览器下载。");
}

function bind() {
  document.querySelectorAll("[data-expand-share-card]").forEach((heading) => {
    heading.onclick = () => {
      const metric = heading.dataset.expandShareCard;
      state.expandedCards[metric] = state.expandedCards[metric] ? "" : "all";
      document.getElementById("top-cards-region").innerHTML = topCardsMarkup(state.lastPayload.summary);
      bindDynamicControls();
    };
  });
  document.querySelectorAll("[data-share-channel]").forEach((button) => {
    button.onclick = () => {
      const metric = button.dataset.shareChannel;
      const channel = button.dataset.channel;
      state.expandedCards[metric] = state.expandedCards[metric] === channel ? "" : channel;
      document.getElementById("top-cards-region").innerHTML = topCardsMarkup(state.lastPayload.summary);
      bindDynamicControls();
    };
  });
  document.querySelectorAll("[data-expand-card]").forEach((button) => {
    button.onclick = () => {
      const metric = button.dataset.expandCard;
      state.expandedCards[metric] = !state.expandedCards[metric];
      document.getElementById("top-cards-region").innerHTML = topCardsMarkup(state.lastPayload.summary);
      bindDynamicControls();
    };
  });
  document.querySelectorAll("[data-filter-trigger]").forEach((button) => {
    button.onclick = (event) => {
      event.stopPropagation();
      const id = button.dataset.filterTrigger;
      document.querySelectorAll(".filter-menu").forEach((menu) => {
        if (menu.dataset.filterMenu !== id) menu.hidden = true;
      });
      const menu = document.querySelector(`[data-filter-menu="${id}"]`);
      if (menu) menu.hidden = !menu.hidden;
    };
  });
  document.querySelectorAll("[data-filter-option]").forEach((button) => {
    button.onclick = (event) => {
      event.stopPropagation();
      const id = button.dataset.filterOption;
      const group = document.querySelector(`[data-filter="${id}"]`);
      const options = Array.from(document.querySelectorAll(`[data-filter-option="${id}"]`));
      const index = Number(button.dataset.index);
      const shouldSelect = !button.classList.contains("selected");
      if (event.shiftKey && group?.dataset.lastIndex !== undefined) {
        const last = Number(group.dataset.lastIndex);
        const [start, end] = [Math.min(last, index), Math.max(last, index)];
        options.slice(start, end + 1).forEach((item) => {
          item.classList.toggle("selected", shouldSelect);
          item.querySelector(".check-box").textContent = shouldSelect ? "✓" : "";
        });
      } else {
        button.classList.toggle("selected", shouldSelect);
        button.querySelector(".check-box").textContent = shouldSelect ? "✓" : "";
      }
      if (group) group.dataset.lastIndex = String(index);
      refreshFilterTrigger(id);
    };
  });
  document.querySelectorAll("[data-filter-clear]").forEach((button) => {
    button.onclick = (event) => {
      event.stopPropagation();
      const id = button.dataset.filterClear;
      document.querySelectorAll(`[data-filter-option="${id}"]`).forEach((item) => {
        item.classList.remove("selected");
        item.querySelector(".check-box").textContent = "";
      });
      refreshFilterTrigger(id);
    };
  });
  document.onclick = () => {
    document.querySelectorAll(".filter-menu").forEach((menu) => { menu.hidden = true; });
  };
  document.getElementById("apply").onclick = () => {
    clearTimeout(keywordDebounceTimer);
    applyFilters();
  };
  document.getElementById("keyword").addEventListener("input", () => {
    clearTimeout(keywordDebounceTimer);
    keywordDebounceTimer = setTimeout(() => {
      applyFilters();
    }, 250);
  });
  document.getElementById("keyword").addEventListener("keydown", (event) => {
    if (event.key !== "Enter") return;
    event.preventDefault();
    clearTimeout(keywordDebounceTimer);
    applyFilters();
  });
  document.getElementById("reset").onclick = () => {
    state.filters = {};
    state.selectedRegion = "";
    document.querySelectorAll("[data-filter-option].selected").forEach((option) => {
      option.classList.remove("selected");
      option.querySelector(".check-box").textContent = "";
    });
    document.querySelectorAll("[data-filter-trigger]").forEach((trigger) => { trigger.textContent = "全部"; });
    document.getElementById("keyword").value = "";
    applyFilters({});
  };
  document.getElementById("data-update").onclick = () => { location.href = "/update-center.html"; };
  document.getElementById("formula").onclick = () => document.getElementById("formulaDialog").showModal();
  document.getElementById("export-city-summary").onclick = () => exportFile("city_summary");
  document.getElementById("export-sku-detail").onclick = () => exportFile("sku_detail");
  document.getElementById("export-sku-sales-detail").onclick = () => exportFile("sku_sales_detail");
  bindDynamicControls();
  document.querySelectorAll("[data-issue-preview]").forEach((btn) => {
    btn.onclick = (event) => {
      event.preventDefault();
      event.stopPropagation();
      switchIssuePreview(btn.dataset.issuePreview, btn.dataset.dimension);
    };
  });
  document.querySelectorAll("[data-issue-card]").forEach((card) => {
    card.onclick = (event) => {
      if (event.target.closest("[data-issue-preview]")) return;
      switchIssuePreview(card.dataset.issueCard, state.issueDimension);
    };
  });
  document.querySelectorAll("[data-sales-month]").forEach((btn) => {
    btn.onclick = () => {
      switchSalesMonth(btn.dataset.salesMonth);
    };
  });
  document.querySelectorAll("[data-table-sort]").forEach((btn) => {
    btn.onclick = () => {
      const tableKey = btn.dataset.tableSort;
      const field = btn.dataset.field;
      const current = state.tableSort[tableKey] || { field: "", order: "desc" };
      if (current.field !== field) state.tableSort[tableKey] = { field, order: "asc" };
      else if (current.order === "asc") state.tableSort[tableKey] = { field, order: "desc" };
      else state.tableSort[tableKey] = { field: "", order: "" };
      if (tableKey === "citySummary") {
        document.getElementById("city-summary-region").innerHTML = citySummaryTable(state.lastPayload.citySummary || []);
        bindDynamicControls();
      }
    };
  });
}

function refreshFilterTrigger(id) {
  const selected = Array.from(document.querySelectorAll(`[data-filter-option="${id}"].selected span:last-child`))
    .map((span) => span.textContent)
    .filter(Boolean);
  const trigger = document.querySelector(`[data-filter-trigger="${id}"]`);
  if (trigger) trigger.textContent = selected.length ? selected.join("、") : "全部";
}

window.showSalesDashboard = () => {
  window.destroyInventory?.();
  history.pushState({ page: "sales" }, "", "/");
  document.querySelectorAll(".dashboard-sidebar a").forEach((a) => a.classList.toggle("active", a.getAttribute("href") === "/"));
  if (state.lastPayload) render(state.lastPayload); else load();
};
document.querySelector('.dashboard-sidebar a[href="/inventory.html"]')?.addEventListener("click", async (event) => {
  event.preventDefault();
  history.pushState({ page: "inventory" }, "", "/inventory.html");
  document.querySelectorAll(".dashboard-sidebar a").forEach((a) => a.classList.toggle("active", a.getAttribute("href") === "/inventory.html"));
  root.innerHTML = `<main id="inventory-root" class="inventory-main"><section class="panel inventory-shell"><div class="inventory-title"><h1>连锁仓/门店库存</h1><span id="inventory-status">正在加载库存明细…</span></div><div id="inventory-controls"></div><div id="inventory-table"><div class="loading">正在加载库存数据…</div></div></section></main>`;
  const { bootInventory } = await import("./inventory.js?v=20260720-inventory-v4");
  bootInventory();
});
window.addEventListener("popstate", () => { if (location.pathname === "/") window.showSalesDashboard(); });
load();
