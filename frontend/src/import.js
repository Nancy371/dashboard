const API = "/api";
const root = document.getElementById("import-root");

const slots = [
  ["new_product", "\u65b0\u54c1\u57fa\u7840\u6570\u636e"],
  ["inventory", "\u5b9e\u65f6\u5e93\u5b58\u6570\u636e"],
  ["sales_01", "1\u6708\u9500\u552e\u6570\u636e"],
  ["sales_02", "2\u6708\u9500\u552e\u6570\u636e"],
  ["sales_03", "3\u6708\u9500\u552e\u6570\u636e"],
  ["sales_04", "4\u6708\u9500\u552e\u6570\u636e"],
  ["sales_05", "5\u6708\u9500\u552e\u6570\u636e"],
  ["sales_latest", "\u6700\u65b0\u975e\u5b8c\u6574\u6708\u9500\u552e\u6570\u636e"]
];

const state = { batch: null, files: {}, validation: null, preview: null, poller: null, startedAt: null };
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
const fmtSize = (n) => n ? `${(Number(n) / 1024 / 1024).toFixed(2)} MB` : "-";

async function api(path, options = {}) {
  const res = await fetch(`${API}${path}`, options);
  if (!res.ok) throw new Error(await res.text());
  const type = res.headers.get("Content-Type") || "";
  return type.includes("json") ? res.json() : res.blob();
}

async function ensureBatch() {
  if (!state.batch) {
    state.batch = await api("/import/create-batch", { method: "POST" });
  }
  return state.batch.batch_id;
}

function showFatal(message) {
  root.innerHTML = `
    <main class="import-page">
      <header class="topbar">
        <div><h1>\u6570\u636e\u66f4\u65b0</h1><p>\u9875\u9762\u5df2\u52a0\u8f7d\uff0c\u4f46\u521d\u59cb\u5316\u6570\u636e\u5931\u8d25\u3002</p></div>
        <div class="actions"><button onclick="location.href='/'">\u8fd4\u56de\u770b\u677f</button><button onclick="location.reload()">\u91cd\u65b0\u52a0\u8f7d</button></div>
      </header>
      <section class="panel"><h2>\u9519\u8bef\u8be6\u60c5</h2><div class="error">${esc(message)}</div></section>
    </main>`;
}

function render() {
  const meta = state.batch || {};
  const status = meta.validation_status || state.validation?.summary?.overall_status || "\u5f85\u6821\u9a8c";
  const isValidating = status === "validating";
  const elapsed = state.startedAt ? Math.floor((Date.now() - state.startedAt) / 1000) : 0;
  root.innerHTML = `
    <main class="import-page">
      <header class="topbar">
        <div><h1>\u6570\u636e\u66f4\u65b0</h1><p>\u4ec5\u7528\u4e8eExcel\u6587\u4ef6\u8bc6\u522b\u548c\u6821\u9a8c\uff0c\u4e0d\u8986\u76d6\u5f53\u524d\u770b\u677f\u6570\u636e\u3002</p></div>
        <div class="actions"><button id="back">\u8fd4\u56de\u770b\u677f</button><button id="candidate-preview">\u67e5\u770b\u5019\u9009\u7248\u672c</button><button id="validate" ${isValidating ? "disabled" : ""}>${isValidating ? "\u6b63\u5728\u6821\u9a8c" : "\u5f00\u59cb\u6821\u9a8c"}</button><button id="cancel" ${isValidating ? "" : "disabled"}>\u53d6\u6d88\u6821\u9a8c</button><button id="export-report">\u5bfc\u51fa\u6821\u9a8c\u62a5\u544a</button><button id="delete-batch">\u5220\u9664\u6682\u5b58\u6279\u6b21</button></div>
      </header>
      <section class="summary-strip">
        <span>\u6279\u6b21\uff1a${esc(state.batch?.batch_id || "\u672a\u521b\u5efa")}</span>
        <span>\u72b6\u6001\uff1a${esc(status)}</span>
        <span>\u5f53\u524d\u6587\u4ef6\uff1a${esc(meta.current_file || "-")}</span>
        <span>\u5f53\u524d\u6b65\u9aa4\uff1a${esc(meta.current_step || "-")}</span>
        <span>\u8fdb\u5ea6\uff1a${esc(meta.completed_file_count ?? 0)}/${esc(meta.total_file_count ?? 0)} (${esc(meta.progress_percent ?? 0)}%)</span>
        <span>\u5df2\u7528\u65f6\uff1a${elapsed}s</span>
        <span>\u9519\u8bef\u6587\u4ef6\uff1a${esc(meta.error_file || "-")}</span>
        <span>\u9519\u8bef\uff1a${esc(state.validation?.summary?.error_count ?? "-")}</span>
        <span>\u8b66\u544a\uff1a${esc(state.validation?.summary?.warning_count ?? "-")}</span>
      </section>
      <section class="slot-grid">${slots.map(slotCard).join("")}</section>
      <section class="panel"><h2>\u6821\u9a8c\u7ed3\u679c</h2>${validationHtml()}</section>
      <section class="panel"><h2>\u6570\u636e\u9884\u89c8</h2>${previewHtml()}</section>
    </main>`;
  bind();
}

function slotCard([slot, label]) {
  const file = state.files[slot];
  return `<div class="slot" data-slot="${slot}">
    <h3>${label}</h3>
    <small>.xlsx / .xls\uff0c\u53ef\u70b9\u51fb\u6216\u62d6\u62fd\u66ff\u6362</small>
    <input type="file" accept=".xlsx,.xls" data-input="${slot}" hidden />
    <button data-pick="${slot}">\u9009\u62e9\u6587\u4ef6</button>
    <button data-remove="${slot}">\u79fb\u9664</button>
    <div class="file-meta">${file ? `${esc(file.original_filename)}<br>${fmtSize(file.size)}<br>${esc(file.modified_time)}<br>SHA256: ${esc(file.sha256).slice(0, 16)}...` : "\u5c1a\u672a\u9009\u62e9"}</div>
  </div>`;
}

function validationHtml() {
  const files = state.validation?.files || [];
  if (!files.length) return `<div class="empty">\u6682\u65e0\u6821\u9a8c\u7ed3\u679c</div>`;
  return `<div class="table-wrap"><table class="validation-table"><thead><tr>${["\u69fd\u4f4d","\u6587\u4ef6","\u8bc6\u522b\u7c7b\u578b","\u5de5\u4f5c\u8868","\u884c\u6570","\u5b57\u6bb5\u6570","\u9519\u8bef","\u8b66\u544a","\u72b6\u6001"].map(h=>`<th>${h}</th>`).join("")}</tr></thead><tbody>${files.map(f=>`<tr><td>${esc(f.slot_label)}</td><td>${esc(f.original_filename)}</td><td>${esc(f.detected_type)}</td><td>${esc(f.sheet_name)}</td><td>${esc(f.row_count)}</td><td>${esc(f.field_count)}</td><td>${esc(f.error_count)}</td><td>${esc(f.warning_count)}</td><td>${esc(f.status)}</td></tr><tr><td colspan="9">${issuesHtml(f.errors, "error")}${issuesHtml(f.warnings, "warning")}<details><summary>\u5b57\u6bb5\u6620\u5c04</summary><pre>${esc(JSON.stringify(f.field_mapping, null, 2))}</pre></details><details><summary>\u6821\u9a8c\u660e\u7ec6</summary><pre>${esc(JSON.stringify(f.validation_detail, null, 2))}</pre></details></td></tr>`).join("")}</tbody></table></div>`;
}

function issuesHtml(items = [], level) {
  if (!items.length) return "";
  return `<div class="issue-list">${items.map(i=>`<div class="issue ${level === "error" ? "error" : ""}"><strong>${esc(i.item)}</strong> ${esc(i.message)}</div>`).join("")}</div>`;
}

function previewHtml() {
  if (!state.preview) return `<div class="empty">\u6682\u65e0\u9884\u89c8</div>`;
  return Object.entries(state.preview).map(([slot, rows]) => {
    const label = slots.find(s => s[0] === slot)?.[1] || slot;
    if (!rows.length) return "";
    const cols = Object.keys(rows[0]).slice(0, 12);
    return `<details open><summary>${label}</summary><div class="preview-box"><table><thead><tr>${cols.map(c=>`<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${rows.slice(0, 10).map(r=>`<tr>${cols.map(c=>`<td>${esc(r[c])}</td>`).join("")}</tr>`).join("")}</tbody></table></div></details>`;
  }).join("");
}

async function upload(slot, file) {
  if (!file.name.match(/\.(xlsx|xls)$/i)) {
    alert("\u53ea\u5141\u8bb8\u4e0a\u4f20 .xlsx \u6216 .xls \u6587\u4ef6");
    return;
  }
  const batchId = await ensureBatch();
  const data = new FormData();
  data.append("batch_id", batchId);
  data.append("slot", slot);
  data.append("file", file);
  state.files[slot] = await api("/import/upload", { method: "POST", body: data });
  render();
}

function stopPolling() {
  if (state.poller) clearInterval(state.poller);
  state.poller = null;
}

async function refreshBatch(batchId) {
  const detail = await api(`/import/batches/${batchId}`);
  state.batch = detail.metadata;
  state.validation = detail.validation;
  const status = state.batch.validation_status;
  if (["completed", "failed", "cancelled"].includes(status)) {
    stopPolling();
    state.preview = await api(`/import/batches/${batchId}/preview`);
  }
  render();
}

function startPolling(batchId) {
  stopPolling();
  state.poller = setInterval(() => refreshBatch(batchId).catch((err) => {
    stopPolling();
    alert(err.message);
  }), 2000);
}

function bind() {
  document.getElementById("back").onclick = () => location.href = "/";
  document.getElementById("candidate-preview").onclick = () => location.href = "/candidate.html";
  document.getElementById("validate").onclick = async () => {
    const batchId = await ensureBatch();
    state.startedAt = Date.now();
    state.batch = { ...state.batch, validation_status: "validating", current_step: "submitted", completed_file_count: 0, total_file_count: 8, progress_percent: 0 };
    render();
    await api("/import/validate", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ batch_id: batchId }) });
    await refreshBatch(batchId);
    startPolling(batchId);
  };
  document.getElementById("cancel").onclick = async () => {
    if (!state.batch) return;
    await api(`/import/batches/${state.batch.batch_id}/cancel`, { method: "POST" });
    await refreshBatch(state.batch.batch_id);
  };
  document.getElementById("export-report").onclick = async () => {
    if (!state.batch) return alert("\u8bf7\u5148\u521b\u5efa\u6279\u6b21\u5e76\u6821\u9a8c");
    location.href = `${API}/import/batches/${state.batch.batch_id}/export-report`;
  };
  document.getElementById("delete-batch").onclick = async () => {
    if (!state.batch) return;
    await api(`/import/batches/${state.batch.batch_id}`, { method: "DELETE" });
    state.batch = null; state.files = {}; state.validation = null; state.preview = null; render();
  };
  document.querySelectorAll("[data-pick]").forEach(btn => btn.onclick = () => document.querySelector(`[data-input="${btn.dataset.pick}"]`).click());
  document.querySelectorAll("[data-input]").forEach(input => input.onchange = () => input.files[0] && upload(input.dataset.input, input.files[0]));
  document.querySelectorAll("[data-remove]").forEach(btn => btn.onclick = () => { delete state.files[btn.dataset.remove]; render(); });
  document.querySelectorAll(".slot").forEach(card => {
    card.ondragover = (e) => { e.preventDefault(); card.classList.add("drag"); };
    card.ondragleave = () => card.classList.remove("drag");
    card.ondrop = (e) => { e.preventDefault(); card.classList.remove("drag"); const file = e.dataTransfer.files[0]; if (file) upload(card.dataset.slot, file); };
  });
}

async function init() {
  render();
  try {
    const batches = await api("/import/batches");
    const active = batches.find((b) => b.batch_id === "batch_20260622_194831") || batches[0];
    if (active?.batch_id) {
      const detail = await api(`/import/batches/${active.batch_id}`);
      state.batch = detail.metadata;
      state.files = {};
      (detail.files || []).forEach((file) => { state.files[file.slot] = file; });
      state.validation = detail.validation;
      if (detail.validation) {
        state.preview = await api(`/import/batches/${active.batch_id}/preview`);
      }
      render();
    }
  } catch (err) {
    showFatal(err.message || String(err));
  }
}

init();
