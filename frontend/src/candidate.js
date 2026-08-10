const API = "/api";
const root = document.getElementById("candidate-root");

const state = {
  candidateId: new URLSearchParams(location.search).get("candidate_id") || "",
  candidates: [],
  filters: {},
  page: 1,
  pageSize: 20,
  regionPage: 1,
  options: null
};

const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
const num = (v) => {
  const n = Number(v);
  return Number.isFinite(n) ? n.toLocaleString("zh-CN", { maximumFractionDigits: 2 }) : "-";
};
const pct = (v) => {
  const n = Number(v);
  return Number.isFinite(n) ? `${(n * 100).toFixed(2)}%` : "-";
};
const selectedValues = (id) => Array.from(document.getElementById(id).selectedOptions).map((o) => o.value).filter(Boolean);

function url(path, params = {}) {
  const out = new URL(`${API}${path}`, location.origin);
  Object.entries(params).forEach(([key, value]) => {
    if (value !== undefined && value !== null && value !== "") out.searchParams.set(key, value);
  });
  return out;
}

async function getJson(path, params = {}) {
  const target = url(path, params);
  const res = await fetch(target);
  if (!res.ok) {
    const body = await res.text();
    throw new Error(JSON.stringify({ api: `${target.pathname}${target.search}`, status: res.status, body }));
  }
  return res.json();
}

function option(value, label, selected = []) {
  return `<option value="${esc(value)}" ${selected.includes(value) ? "selected" : ""}>${esc(label)}</option>`;
}

function multi(id, label, values) {
  const selected = String(state.filters[id] || "").split(",").filter(Boolean);
  return `<label>${label}<select id="${id}" multiple>${values.map((v) => option(v, v, selected)).join("")}</select></label>`;
}

function renderCards(summary) {
  const cards = [
    ["新品SKU数", summary.sku_count],
    ["有效计算现货率SKU数", summary.valid_stock_rate_sku_count],
    ["加权现货率", pct(summary.weighted_stock_rate)],
    ["现货率为0SKU数", summary.zero_stock_rate_sku_count],
    ["0＜现货率＜50%SKU数", summary.positive_low_stock_rate_sku_count],
    ["低现货率SKU总数", summary.low_stock_rate_total_sku_count],
    ["GMV", num(summary.gmv)],
    ["GMV贡献占比", pct(summary.gmv_contribution_rate)],
    ["毛利额", num(summary.gross_profit_amount)],
    ["毛利率", pct(summary.gross_margin_rate)],
    ["毛利贡献占比", pct(summary.gross_profit_contribution_rate)]
  ];
  return `<section class="cards">${cards.map(([k, v]) => `<div class="card"><span>${k}</span><strong>${v}</strong></div>`).join("")}</section>`;
}

function renderSkuTable(products) {
  const headers = [
    ["sku_code", "SKU编码"],
    ["product_name", "商品名称"],
    ["specification", "规格"],
    ["manufacturer", "生产厂家"],
    ["brand", "品牌"],
    ["purchaser_display", "提报采购"],
    ["procurement_type_raw", "原始采购类型"],
    ["procurement_type_standard", "标准采购类型"],
    ["raw_scope", "原始铺货范围"],
    ["business_confirmed_scope", "业务确认铺货范围"],
    ["target_regions_new", "标准化铺货范围"],
    ["approval_date", "过会时间"],
    ["approval_month", "过会月份"],
    ["target_region_count_new", "目标经营区域数"],
    ["sales_qty_including_yipan", "累计销量（含一盘货）"],
    ["sales_qty_excluding_yipan", "累计销量（剔除一盘货）"],
    ["gmv", "GMV"],
    ["gross_profit_amount", "毛利额"],
    ["gross_margin_rate", "毛利率"],
    ["store_in_stock_rate", "现货率"],
    ["scope_quality_tag", "问题标签"]
  ];
  return `<div class="panel candidate-table"><div class="panel-title"><h2>SKU明细</h2><span>共 ${products.total} 条</span></div><div class="table-wrap"><table><thead><tr>${headers.map(([, h]) => `<th>${h}</th>`).join("")}</tr></thead><tbody>${products.items.map((r) => `<tr>${headers.map(([f]) => `<td>${f.includes("rate") ? pct(r[f]) : f.includes("gmv") || f.includes("amount") ? num(r[f]) : esc(r[f] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody></table></div><div class="pager"><button id="sku-prev" ${products.page <= 1 ? "disabled" : ""}>上一页</button><span>第 ${products.page} 页</span><button id="sku-next" ${products.page * products.page_size >= products.total ? "disabled" : ""}>下一页</button></div></div>`;
}

function renderRegionTable(regions) {
  const headers = [
    ["sku_code", "SKU编码"],
    ["product_name", "商品名称"],
    ["region_standard", "经营区域"],
    ["region_business_status", "区域业务状态"],
    ["inventory_data_status", "库存状态"],
    ["enabled_store_count", "启用门店数"],
    ["store_in_stock_rate", "现货率"],
    ["gmv", "GMV"],
    ["gross_profit_amount", "毛利额"]
  ];
  return `<div class="panel candidate-table"><div class="panel-title"><h2>区域明细</h2><span>共 ${regions.total} 条</span></div><div class="table-wrap"><table><thead><tr>${headers.map(([, h]) => `<th>${h}</th>`).join("")}</tr></thead><tbody>${regions.items.map((r) => `<tr>${headers.map(([f]) => `<td>${f.includes("rate") ? pct(r[f]) : f.includes("gmv") || f.includes("amount") ? num(r[f]) : esc(r[f] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody></table></div><div class="pager"><button id="region-prev" ${regions.page <= 1 ? "disabled" : ""}>上一页</button><span>第 ${regions.page} 页</span><button id="region-next" ${regions.page * regions.page_size >= regions.total ? "disabled" : ""}>下一页</button></div></div>`;
}

function render({ health, options, summary, products, regions }) {
  state.options = options;
  root.innerHTML = `
    <main class="candidate-page">
      <header class="topbar">
        <div><h1>候选版本预览</h1><p>候选版本：${esc(health.candidate_id)}</p></div>
        <div class="actions"><button id="back-import">返回数据更新</button><button id="back-home">返回正式看板</button><button id="export-candidate">导出当前筛选</button></div>
      </header>
      <div class="candidate-banner">${esc(health.notice)}，候选状态：<span class="candidate-status">${esc(health.candidate_status)}</span></div>
      <section class="candidate-filters">
        <label>采购类型<select id="procurement_type">${option("", "全部", [state.filters.procurement_type || ""])}${options.procurement_types.map((v) => option(v, v, [state.filters.procurement_type || ""])).join("")}</select></label>
        ${multi("region", "经营区域", options.regions)}
        ${multi("purchaser", "提报采购多选", options.purchasers)}
        ${multi("approval_month", "过会月份多选", options.approval_months)}
        <label>过会开始日期<input id="approval_start" type="date" value="${esc(state.filters.approval_start || "")}" /></label>
        <label>品牌<select id="brand">${option("", "全部", [state.filters.brand || ""])}${options.brands.map((v) => option(v, v, [state.filters.brand || ""])).join("")}</select></label>
        <label>区域业务状态<select id="region_business_status">${option("", "全部", [state.filters.region_business_status || ""])}${options.region_business_statuses.map((v) => option(v, v, [state.filters.region_business_status || ""])).join("")}</select></label>
        <label>库存状态<select id="inventory_data_status">${option("", "全部", [state.filters.inventory_data_status || ""])}${options.inventory_data_statuses.map((v) => option(v, v, [state.filters.inventory_data_status || ""])).join("")}</select></label>
        <label>问题类型<input id="issue_type" placeholder="问题标签关键词" value="${esc(state.filters.issue_type || "")}" /></label>
        <label>SKU或商品名称<input id="keyword" placeholder="SKU/商品名称" value="${esc(state.filters.keyword || "")}" /></label>
      </section>
      <div class="actions"><button id="apply">应用筛选</button><button id="reset">重置筛选</button></div>
      ${renderCards(summary)}
      ${renderSkuTable(products)}
      ${renderRegionTable(regions)}
    </main>`;
  bind();
}

function collect() {
  return {
    candidate_id: state.candidateId,
    procurement_type: document.getElementById("procurement_type").value,
    region: selectedValues("region").join(","),
    purchaser: selectedValues("purchaser").join(","),
    approval_month: selectedValues("approval_month").join(","),
    approval_start: document.getElementById("approval_start").value,
    brand: document.getElementById("brand").value,
    region_business_status: document.getElementById("region_business_status").value,
    inventory_data_status: document.getElementById("inventory_data_status").value,
    issue_type: document.getElementById("issue_type").value.trim(),
    keyword: document.getElementById("keyword").value.trim()
  };
}

function bind() {
  document.getElementById("back-import").onclick = () => { location.href = "/update-center.html"; };
  document.getElementById("back-home").onclick = () => { location.href = "/"; };
  document.getElementById("apply").onclick = () => { state.filters = collect(); state.page = 1; state.regionPage = 1; load(); };
  document.getElementById("reset").onclick = () => { state.filters = {}; state.page = 1; state.regionPage = 1; load(); };
  document.getElementById("export-candidate").onclick = () => { location.href = url("/candidate/export", state.filters); };
  document.getElementById("sku-prev").onclick = () => { state.page = Math.max(1, state.page - 1); load(); };
  document.getElementById("sku-next").onclick = () => { state.page += 1; load(); };
  document.getElementById("region-prev").onclick = () => { state.regionPage = Math.max(1, state.regionPage - 1); load(); };
  document.getElementById("region-next").onclick = () => { state.regionPage += 1; load(); };
}

async function load() {
  root.innerHTML = `<div class="loading">候选版本加载中...</div>`;
  try {
    if (!state.candidateId) {
      const latest = await getJson("/candidates/latest");
      state.candidateId = latest.candidate_id;
    }
    const filters = { ...state.filters, candidate_id: state.candidateId };
    const [health, options, summary, products, regions] = await Promise.all([
      getJson("/candidate/health", filters),
      getJson("/candidate/options", filters),
      getJson("/candidate/summary", filters),
      getJson("/candidate/products", { ...filters, page: state.page, page_size: state.pageSize }),
      getJson("/candidate/regions", { ...filters, page: state.regionPage, page_size: 50 })
    ]);
    render({ health, options, summary, products, regions });
  } catch (err) {
    let detail = {};
    try { detail = JSON.parse(err.message); } catch { detail = { body: err.message }; }
    let candidates = [];
    try { candidates = await getJson("/candidates"); } catch {}
    root.innerHTML = `<main class="candidate-page">
      <div class="error">
        <strong>候选版本预览加载失败</strong><br>
        请求候选版本ID：${esc(state.candidateId || new URLSearchParams(location.search).get("candidate_id") || "自动选择最新候选")}<br>
        失败接口：${esc(detail.api || "-")}<br>
        HTTP状态：${esc(detail.status || "-")}<br>
        错误详情：${esc(detail.body || err.message)}
      </div>
      <section class="panel"><h2>当前可用候选版本</h2><pre>${esc(JSON.stringify(candidates.map((c) => ({ candidate_id: c.candidate_id, status: c.status, release_readiness: c.release_readiness, test_status: c.test_status, superseded_by: c.superseded_by })), null, 2))}</pre></section>
      <button onclick="location.reload()">重新加载</button>
      <button onclick="location.href='/update-center.html'">返回数据更新</button>
    </main>`;
  }
}

load();
