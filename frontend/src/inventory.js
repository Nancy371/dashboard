const ROW_HEIGHT = 41;
const OVERSCAN = 15;
const UNMATCHED_APPROVAL_MONTH = "__unmatched_approval_month__";
const collator = new Intl.Collator("zh-CN", { numeric: true, sensitivity: "base" });

const columns = [
  ["城市", "城市", "text", 86],
  ["SKU编码", "SKU编码", "sku", 151],
  ["商品名", "商品名", "text", 296],
  ["一级分类", "一级分类", "text", 150],
  ["二级分类", "二级分类", "text", 150],
  ["品类负责人", "品类负责人", "text", 130],
  ["品类采购负责人", "品类采购负责人", "text", 140],
  ["过会时间", "过会时间", "date", 136],
  ["线下商品池经营状态", "线下商品池经营状态", "text", 176],
  ["即时零售采购员", "即时零售采购员", "text", 146],
  ["连锁仓可用库存", "连锁仓可用库存", "number", 151],
  ["门店可用库存", "门店可用库存", "number", 151],
  ["启用门店数（不含仓前店）", "启用门店数（不含仓前店）", "number", 151],
  ["28日日均销量", "28日日均销量", "number2", 151],
  ["连锁仓周转天数", "连锁仓周转天数", "number2", 151],
  ["末次内配出时间", "末次内配出时间", "datetime", 186],
  ["门店已到货", "门店已到货", "arrived", 136],
  ["关注门店到货", "关注门店到货", "attention", 136],
  ["关注仓到货", "关注仓到货", "attention", 136],
];

const state = {
  keyword: "", sku: "", product: "", city: [], approvalMonth: [], purchaser: [], reminder: [], firstCategory: [], secondCategory: [], categoryOwner: [],
  sortField: "", sortOrder: "", attentionFirst: false,
  options: null, rows: [], filteredRows: [], controller: null, requestSequence: 0,
  virtualTable: null, searchTimer: 0, lastFilterMs: 0, lastSortMs: 0,
};

const esc = (value) => String(value ?? "").replace(/[&<>"']/g, (char) => ({
  "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
}[char]));

const normalize = (value) => String(value ?? "").trim().toLocaleLowerCase("zh-CN");
const displayNumber = (value, decimals = 0) => value === "" || value == null
  ? ""
  : Number(value).toLocaleString("zh-CN", { maximumFractionDigits: decimals });

function selectedLabel(label, selected) {
  if (!selected.length) return label;
  if (selected.length === 1) return selected[0];
  return `已选${selected.length}项`;
}

function approvalMonthLabel(value) {
  if (value === UNMATCHED_APPROVAL_MONTH) return "未匹配过会时间";
  const match = /^(\d{4})-(\d{2})$/.exec(value);
  return match ? `${match[1]}年${Number(match[2])}月` : value;
}

function approvalMonthKey(value) {
  const match = /^(\d{4})-(0[1-9]|1[0-2])-\d{2}$/.exec(String(value || "").trim());
  return match ? `${match[1]}-${match[2]}` : UNMATCHED_APPROVAL_MONTH;
}

function checkboxDropdown(id, label, items, selected, searchable = false, formatItem = (item) => item) {
  const selectedDisplay = selected.map(formatItem);
  return `<div class="check-filter" data-check-filter="${id}">
    <button type="button" class="check-filter-trigger" data-check-trigger="${id}" aria-haspopup="listbox" aria-expanded="false">
      <span>${esc(selectedLabel(label, selectedDisplay))}</span><span class="chevron">⌄</span>
    </button>
    <div class="check-filter-menu" data-check-menu="${id}" hidden>
      <div class="check-filter-actions"><button type="button" data-check-all="${id}">全选</button><button type="button" data-check-clear="${id}">清空</button></div>
      ${searchable ? `<input class="check-filter-search" data-check-search="${id}" placeholder="搜索${esc(label)}" aria-label="搜索${esc(label)}">` : ""}
      <div class="check-filter-options" role="listbox" aria-label="${esc(label)}" aria-multiselectable="true">
        ${items.map((item) => `<label class="check-filter-option" data-option-text="${esc(normalize(formatItem(item)))}">
          <input type="checkbox" data-check-option="${id}" value="${esc(item)}" ${selected.includes(item) ? "checked" : ""}><span>${esc(formatItem(item))}</span>
        </label>`).join("")}
      </div>
    </div>
  </div>`;
}

function controls(options) {
  const secondCategoryOptions = state.firstCategory.length
    ? [...new Set(state.rows.filter((row) => state.firstCategory.includes(row["一级分类"]) || (state.firstCategory.includes("未匹配") && !row["一级分类"])).map((row) => row["二级分类"] || "未匹配"))].sort(collator.compare)
    : options.second_categories;
  return `<div class="inventory-controls">
    <input id="inv-keyword" placeholder="全局搜索：城市 / SKU / 商品名 / 采购员" value="${esc(state.keyword)}">
    <button id="inv-clear">清空当前筛选</button>
    <button id="inv-attention" class="${state.attentionFirst ? "active" : ""}" aria-pressed="${state.attentionFirst}">${state.attentionFirst ? "取消关注优先" : "关注到货优先"}</button>
    <button id="inv-export">导出当前筛选CSV</button>
  </div>
  <div class="inventory-filters">
    ${checkboxDropdown("city", "城市", options.cities, state.city)}
    ${checkboxDropdown("approvalMonth", "过会月份", options.approval_months, state.approvalMonth, false, approvalMonthLabel)}
    <input id="inv-sku" placeholder="SKU编码" value="${esc(state.sku)}">
    <input id="inv-product" placeholder="商品名" value="${esc(state.product)}">
    ${checkboxDropdown("purchaser", "提报采购", options.purchasers, state.purchaser, true)}
    ${checkboxDropdown("reminder", "提醒状态", options.reminders, state.reminder)}
    ${checkboxDropdown("firstCategory", "一级分类", options.first_categories, state.firstCategory, true)}
    ${checkboxDropdown("secondCategory", "二级分类", secondCategoryOptions, state.secondCategory, true)}
    ${checkboxDropdown("categoryOwner", "品类负责人", options.category_owners, state.categoryOwner, true)}
  </div>`;
}

function requestParams({ includeAll = false } = {}) {
  const query = new URLSearchParams();
  if (includeAll) query.set("all", "1");
  ["keyword", "sku", "product"].forEach((key) => state[key] && query.set(key, state[key]));
  ["city", "purchaser", "reminder"].forEach((key) => state[key].forEach((value) => query.append(key, value)));
  [["firstCategory", "first_category"], ["secondCategory", "second_category"], ["categoryOwner", "category_owner"]].forEach(([stateKey, queryKey]) => state[stateKey].forEach((value) => query.append(queryKey, value)));
  state.approvalMonth.forEach((value) => query.append("approval_month", value));
  if (state.sortField && state.sortOrder) {
    query.set("sort_field", state.sortField);
    query.set("sort_order", state.sortOrder);
  }
  if (state.attentionFirst) query.set("attention_first", "1");
  return query;
}

function sortHeader(field, label) {
  const active = state.sortField === field;
  const arrow = active ? (state.sortOrder === "asc" ? "↑" : "↓") : "↕";
  return `<button type="button" class="table-sort-button ${active ? "active" : ""}" data-inventory-sort="${esc(field)}" aria-label="按${esc(label)}排序">${esc(label)} <span>${arrow}</span></button>`;
}

function tableShell() {
  const width = columns.reduce((sum, column) => sum + column[3], 0);
  return `<div class="inventory-table-wrap" data-inventory-virtual tabindex="0" aria-label="库存明细虚拟滚动表格">
    <table class="inventory-table" style="width:${width}px;min-width:${width}px">
      <colgroup>${columns.map((column) => `<col style="width:${column[3]}px;min-width:${column[3]}px">`).join("")}</colgroup>
      <thead><tr>${columns.map(([field, label]) => `<th>${sortHeader(field, label)}</th>`).join("")}</tr></thead>
      <tbody><tr class="virtual-loading-row"><td colspan="18">滚动区域加载中…</td></tr></tbody>
    </table>
  </div>`;
}

function cell(field, value, type) {
  let content = esc(value);
  let className = "";
  if (type === "number" || type === "number2") {
    content = displayNumber(value, type === "number2" ? 2 : 0);
    className = "num";
  }
  if (field === "商品名") className = `${className} product-name-cell`.trim();
  if (type === "attention" && value === "关注到货") className = `${className} reminder`.trim();
  if (type === "arrived" && value === "门店已到货") className = `${className} arrived`.trim();
  const title = field === "商品名" ? ` title="${esc(value)}"` : "";
  return `<td class="${className}"${title}>${content}</td>`;
}

function createVirtualTable(initialRows) {
  state.virtualTable?.destroy?.();
  const container = document.querySelector("[data-inventory-virtual]");
  const tbody = container?.querySelector("tbody");
  if (!container || !tbody) return null;
  let rows = initialRows;
  let raf = 0;
  let maxDomRows = 0;

  const renderWindow = () => {
    raf = 0;
    if (!tbody.isConnected) return;
    const viewport = container.clientHeight || 560;
    const first = Math.max(0, Math.floor(container.scrollTop / ROW_HEIGHT) - OVERSCAN);
    const end = Math.min(rows.length, first + Math.ceil(viewport / ROW_HEIGHT) + OVERSCAN * 2);
    const visible = rows.slice(first, end).map((row, offset) => `<tr data-virtual-index="${first + offset}">
      ${columns.map(([field, , type]) => cell(field, row[field], type)).join("")}</tr>`).join("");
    tbody.innerHTML = rows.length
      ? `<tr class="virtual-spacer"><td colspan="18" style="height:${first * ROW_HEIGHT}px"></td></tr>${visible}<tr class="virtual-spacer"><td colspan="18" style="height:${Math.max(0, (rows.length - end) * ROW_HEIGHT)}px"></td></tr>`
      : `<tr class="virtual-empty-row"><td colspan="18">当前筛选结果为空</td></tr>`;
    maxDomRows = Math.max(maxDomRows, tbody.querySelectorAll("tr").length);
    container.classList.remove("is-updating");
  };
  const schedule = () => { if (!raf) raf = requestAnimationFrame(renderWindow); };
  container.addEventListener("scroll", schedule, { passive: true });
  renderWindow();
  return {
    update(nextRows) {
      rows = nextRows;
      container.classList.add("is-updating");
      container.scrollTop = 0;
      schedule();
    },
    destroy() { cancelAnimationFrame(raf); container.removeEventListener("scroll", schedule); },
    metrics() { return { maxDomRows, renderedRows: tbody.querySelectorAll("tr[data-virtual-index]").length, totalRows: rows.length }; },
  };
}

function attentionPriority(row) {
  if (row["门店已到货"] === "门店已到货") return 0;
  if (row["关注门店到货"] === "关注到货") return 1;
  if (row["关注仓到货"] === "关注到货") return 2;
  return 3;
}

function typedValue(row, field, type) {
  const raw = String(row[field] ?? "").trim();
  if (!raw) return null;
  if (type === "number" || type === "number2") {
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? parsed : null;
  }
  if (type === "date" || type === "datetime") {
    const parsed = Date.parse(raw.replace(" ", "T"));
    return Number.isFinite(parsed) ? parsed : null;
  }
  return raw;
}

function compareRows(left, right) {
  if (state.attentionFirst) {
    const priority = attentionPriority(left) - attentionPriority(right);
    if (priority) return priority;
  }
  if (!state.sortField || !state.sortOrder) return left.__sourceIndex - right.__sourceIndex;
  const column = columns.find(([field]) => field === state.sortField);
  if (!column) return 0;
  const type = column[2];
  const leftValue = typedValue(left, state.sortField, type);
  const rightValue = typedValue(right, state.sortField, type);
  if (leftValue == null && rightValue == null) return left.__sourceIndex - right.__sourceIndex;
  if (leftValue == null) return 1;
  if (rightValue == null) return -1;
  const direction = state.sortOrder === "desc" ? -1 : 1;
  const result = typeof leftValue === "number" ? leftValue - rightValue : collator.compare(leftValue, rightValue);
  return result ? result * direction : left.__sourceIndex - right.__sourceIndex;
}

function filterRows() {
  const started = performance.now();
  const keyword = normalize(state.keyword);
  const sku = normalize(state.sku);
  const product = normalize(state.product);
  const cities = new Set(state.city);
  const purchasers = new Set(state.purchaser);
  const firstCategories = new Set(state.firstCategory);
  const secondCategories = new Set(state.secondCategory);
  const categoryOwners = new Set(state.categoryOwner);
  const reminders = new Set(state.reminder);
  const approvalMonths = new Set(state.approvalMonth);
  let rows = state.rows.filter((row) => {
    if (cities.size && !cities.has(row["城市"])) return false;
    if (approvalMonths.size && !approvalMonths.has(row.__approvalMonth)) return false;
    if (purchasers.size && !purchasers.has(row["即时零售采购员"])) return false;
    if (firstCategories.size && !(firstCategories.has(row["一级分类"]) || (firstCategories.has("未匹配") && !row["一级分类"]))) return false;
    if (secondCategories.size && !(secondCategories.has(row["二级分类"]) || (secondCategories.has("未匹配") && !row["二级分类"]))) return false;
    if (categoryOwners.size && !(categoryOwners.has(row["品类负责人"]) || (categoryOwners.has("未匹配") && !row["品类负责人"]))) return false;
    if (reminders.size) {
      const matched = (reminders.has("门店已到货") && row["门店已到货"] === "门店已到货")
        || (reminders.has("关注门店到货") && row["关注门店到货"] === "关注到货")
        || (reminders.has("关注仓到货") && row["关注仓到货"] === "关注到货")
        || (reminders.has("无需关注") && !row["门店已到货"] && !row["关注门店到货"] && !row["关注仓到货"]);
      if (!matched) return false;
    }
    if (keyword && !row.__searchText.includes(keyword)) return false;
    if (sku && !normalize(row["SKU编码"]).includes(sku)) return false;
    if (product && !normalize(row["商品名"]).includes(product)) return false;
    return true;
  });
  const filteredAt = performance.now();
  rows = [...rows].sort(compareRows);
  state.lastFilterMs = filteredAt - started;
  state.lastSortMs = performance.now() - filteredAt;
  return rows;
}

function updateSortHeaders() {
  document.querySelectorAll("[data-inventory-sort]").forEach((button) => {
    const active = button.dataset.inventorySort === state.sortField;
    button.classList.toggle("active", active);
    button.querySelector("span").textContent = active ? (state.sortOrder === "asc" ? "↑" : "↓") : "↕";
  });
}

function applyFilters() {
  state.filteredRows = filterRows();
  const container = document.querySelector("[data-inventory-virtual]");
  if (container) {
    container.dataset.filterMs = state.lastFilterMs.toFixed(3);
    container.dataset.sortMs = state.lastSortMs.toFixed(3);
  }
  state.virtualTable?.update(state.filteredRows);
  updateSortHeaders();
  document.getElementById("inventory-status").textContent = `已加载 / 当前结果 ${state.filteredRows.length.toLocaleString()} 条`;
}

function closeDropdowns(exceptId = "") {
  document.querySelectorAll("[data-check-menu]").forEach((menu) => {
    const id = menu.dataset.checkMenu;
    if (id === exceptId) return;
    menu.hidden = true;
    document.querySelector(`[data-check-trigger="${id}"]`)?.setAttribute("aria-expanded", "false");
  });
}

function refreshDropdown(id) {
  const label = id === "city" ? "城市" : id === "approvalMonth" ? "过会月份" : id === "purchaser" ? "提报采购" : id === "firstCategory" ? "一级分类" : id === "secondCategory" ? "二级分类" : id === "categoryOwner" ? "品类负责人" : "提醒状态";
  const selected = id === "approvalMonth" ? state[id].map(approvalMonthLabel) : state[id];
  document.querySelector(`[data-check-trigger="${id}"] span:first-child`).textContent = selectedLabel(label, selected);
  document.querySelectorAll(`[data-check-option="${id}"]`).forEach((input) => { input.checked = state[id].includes(input.value); });
}

function readTextFilters() {
  state.keyword = document.getElementById("inv-keyword").value.trim();
  state.sku = document.getElementById("inv-sku").value.trim();
  state.product = document.getElementById("inv-product").value.trim();
  applyFilters();
}

function bindControls() {
  ["inv-keyword", "inv-sku", "inv-product"].forEach((id) => {
    const input = document.getElementById(id);
    let composing = false;
    const queue = () => {
      clearTimeout(state.searchTimer);
      state.searchTimer = setTimeout(readTextFilters, 250);
    };
    input.addEventListener("compositionstart", () => { composing = true; });
    input.addEventListener("compositionend", () => { composing = false; queue(); });
    input.addEventListener("input", () => { if (!composing) queue(); });
  });
  document.getElementById("inv-clear").onclick = () => {
    Object.assign(state, { keyword: "", sku: "", product: "", city: [], approvalMonth: [], purchaser: [], reminder: [], firstCategory: [], secondCategory: [], categoryOwner: [] });
    ["inv-keyword", "inv-sku", "inv-product"].forEach((id) => { document.getElementById(id).value = ""; });
    ["city", "approvalMonth", "purchaser", "reminder", "firstCategory", "secondCategory", "categoryOwner"].forEach(refreshDropdown);
    applyFilters();
  };
  document.getElementById("inv-attention").onclick = (event) => {
    state.attentionFirst = !state.attentionFirst;
    event.currentTarget.classList.toggle("active", state.attentionFirst);
    event.currentTarget.setAttribute("aria-pressed", String(state.attentionFirst));
    event.currentTarget.textContent = state.attentionFirst ? "取消关注优先" : "关注到货优先";
    applyFilters();
  };
  document.getElementById("inv-export").onclick = () => { location.href = `/api/inventory-export.csv?${requestParams()}`; };
  document.querySelectorAll("[data-check-trigger]").forEach((trigger) => {
    trigger.onclick = (event) => {
      event.stopPropagation();
      const id = trigger.dataset.checkTrigger;
      const menu = document.querySelector(`[data-check-menu="${id}"]`);
      const opening = menu.hidden;
      closeDropdowns(opening ? id : "");
      menu.hidden = !opening;
      trigger.setAttribute("aria-expanded", String(opening));
    };
  });
  document.querySelectorAll("[data-check-option]").forEach((input) => {
    input.onchange = () => {
      const id = input.dataset.checkOption;
      state[id] = Array.from(document.querySelectorAll(`[data-check-option="${id}"]:checked`)).map((item) => item.value);
      if (id === "firstCategory") {
        state.secondCategory = state.secondCategory.filter((value) => state.rows.some((row) => (row["一级分类"] === state.firstCategory[0] || state.firstCategory.includes(row["一级分类"])) && (row["二级分类"] || "未匹配") === value));
        document.getElementById("inventory-controls").innerHTML = controls(state.options);
        bindControls();
      }
      refreshDropdown(id);
      applyFilters();
    };
  });
  document.querySelectorAll("[data-check-all]").forEach((button) => {
    button.onclick = () => {
      const id = button.dataset.checkAll;
      state[id] = Array.from(document.querySelectorAll(`[data-check-option="${id}"]`)).map((item) => item.value);
      refreshDropdown(id);
      applyFilters();
    };
  });
  document.querySelectorAll("[data-check-clear]").forEach((button) => {
    button.onclick = () => {
      const id = button.dataset.checkClear;
      state[id] = [];
      refreshDropdown(id);
      applyFilters();
    };
  });
  document.querySelectorAll("[data-check-search]").forEach((input) => {
    input.oninput = () => {
      const query = normalize(input.value);
      input.closest("[data-check-menu]").querySelectorAll("[data-option-text]").forEach((option) => {
        option.hidden = Boolean(query) && !option.dataset.optionText.includes(query);
      });
    };
    input.onclick = (event) => event.stopPropagation();
  });
}

function bindTableSorting() {
  document.querySelectorAll("[data-inventory-sort]").forEach((button) => {
    button.onclick = () => {
      const field = button.dataset.inventorySort;
      if (state.sortField !== field) Object.assign(state, { sortField: field, sortOrder: "asc" });
      else if (state.sortOrder === "asc") state.sortOrder = "desc";
      else Object.assign(state, { sortField: "", sortOrder: "" });
      applyFilters();
    };
  });
}

async function loadInventory() {
  const sequence = ++state.requestSequence;
  state.controller?.abort();
  state.controller = new AbortController();
  const region = document.getElementById("inventory-table");
  if (!region) return;
  region.classList.add("is-loading");
  document.getElementById("inventory-status").textContent = "正在加载库存明细…";
  try {
    const response = await fetch(`/api/inventory-detail?${requestParams({ includeAll: true })}`, { signal: state.controller.signal });
    if (!response.ok) throw new Error(await response.text());
    const data = await response.json();
    if (sequence !== state.requestSequence || !document.getElementById("inventory-root")) return;
    state.options = data.options;
    state.rows = data.items.map((row, index) => ({ ...row, __sourceIndex: index, __approvalMonth: approvalMonthKey(row["过会时间"]), __searchText: normalize([row["城市"], row["SKU编码"], row["商品名"], row["即时零售采购员"]].join(" ")) }));
    document.getElementById("inventory-controls").innerHTML = controls(state.options);
    region.innerHTML = tableShell();
    bindControls();
    bindTableSorting();
    state.filteredRows = filterRows();
    state.virtualTable = createVirtualTable(state.filteredRows);
    document.getElementById("inventory-status").textContent = `已加载 / 当前结果 ${state.filteredRows.length.toLocaleString()} 条`;
    const virtualContainer = document.querySelector("[data-inventory-virtual]");
    virtualContainer.dataset.filterMs = state.lastFilterMs.toFixed(3);
    virtualContainer.dataset.sortMs = state.lastSortMs.toFixed(3);
  } catch (error) {
    if (error.name === "AbortError" || sequence !== state.requestSequence) return;
    region.innerHTML = `<div class="inventory-error">库存明细加载失败：${esc(error.message)} <button id="inv-retry">重试</button></div>`;
    document.getElementById("inventory-status").textContent = "加载失败";
    document.getElementById("inv-retry").onclick = loadInventory;
  } finally {
    if (sequence === state.requestSequence) region.classList.remove("is-loading");
  }
}

function onDocumentClick(event) {
  if (!event.target.closest("[data-check-filter]")) closeDropdowns();
}

export function destroyInventory() {
  state.controller?.abort();
  state.virtualTable?.destroy?.();
  clearTimeout(state.searchTimer);
  document.removeEventListener("click", onDocumentClick);
}

export function bootInventory() {
  const root = document.getElementById("inventory-root");
  if (!root || root.dataset.booted === "true") return;
  root.dataset.booted = "true";
  document.addEventListener("click", onDocumentClick);
  window.destroyInventory = destroyInventory;
  document.querySelector('.dashboard-sidebar a[href="/"]')?.addEventListener("click", (event) => {
    event.preventDefault(); destroyInventory(); window.showSalesDashboard?.();
  }, { once: true });
  document.querySelector('.app-sidebar a[href="/"]')?.addEventListener("click", (event) => {
    if (window.showSalesDashboard) { event.preventDefault(); destroyInventory(); window.showSalesDashboard(); }
  }, { once: true });
  loadInventory();
}

if (document.getElementById("inventory-root")) bootInventory();
