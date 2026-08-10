/* 正式数据更新中心 - U4功能模式（含快照/正式更新/回滚） */
(function () {
  "use strict";

  var API = "/api";
  var root = document.getElementById("update-center-root");
  if (!root) { console.error("update-center-root not found"); return; }

  /* ---- state ---- */
  var state = {
    status: null, loading: true, error: null,
    scanResult: null, validationReport: null, previewResult: null, diffDetail: null,
    activeBatch: null, taskStatus: null, polling: null,
    snapshots: [], formalCurrentInitialized: false, operationError: null
  };

  /* ---- helpers ---- */
  function esc(v) {
    return String(v == null ? "" : v).replace(/&/g, "&" + "amp;").replace(/</g, "&" + "lt;").replace(/>/g, "&" + "gt;").replace(/"/g, "&" + "quot;").replace(/'/g, "&" + "#" + "39;");
  }
  function fmtRate(v) { if (v == null || v === "") return "-"; var n = Number(v); if (isNaN(n)) return "-"; return (n * 100).toFixed(2) + "%"; }
  function fmtNum(v) { if (v == null || v === "") return "-"; var n = Number(v); if (isNaN(n)) return "-"; return n.toLocaleString(); }
  function fmtMoney(v) { if (v == null || v === "") return "-"; var n = Number(v); if (isNaN(n)) return "-"; return n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function fmtPct(v) { if (v == null || v === "") return "-"; var n = Number(v); if (isNaN(n)) return "-"; return (n >= 0 ? "+" : "") + (n * 100).toFixed(2) + "%"; }

  /* ---- API helpers ---- */
  function apiGet(path, cb) {
    var xhr = new XMLHttpRequest();
    xhr.open("GET", API + path, true);
    xhr.setRequestHeader("Accept", "application/json");
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      if (xhr.status === 200) { try { cb(null, JSON.parse(xhr.responseText)); } catch (e) { cb("JSON解析错误"); } }
      else { cb("HTTP " + xhr.status); }
    };
    xhr.onerror = function () { cb("网络请求失败"); };
    xhr.send();
  }
  function apiPost(path, body, cb) {
    var xhr = new XMLHttpRequest();
    xhr.open("POST", API + path, true);
    xhr.setRequestHeader("Content-Type", "application/json");
    xhr.setRequestHeader("Accept", "application/json");
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      if (xhr.status === 200 || xhr.status === 202) { try { cb(null, JSON.parse(xhr.responseText)); } catch (e) { cb(null, {}); } }
      else { cb("HTTP " + xhr.status); }
    };
    xhr.onerror = function () { cb("网络请求失败"); };
    xhr.send(body ? JSON.stringify(body) : null);
  }
  function apiDelete(path, cb) {
    var xhr = new XMLHttpRequest();
    xhr.open("DELETE", API + path, true);
    xhr.setRequestHeader("Accept", "application/json");
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      if (xhr.status === 200) { try { cb(null, JSON.parse(xhr.responseText)); } catch (e) { cb(null, {}); } }
      else { cb("HTTP " + xhr.status); }
    };
    xhr.onerror = function () { cb("网络请求失败"); };
    xhr.send();
  }

  /* ---- task polling ---- */
  function startPolling(taskId) {
    stopPolling();
    state.polling = setInterval(function () {
      apiGet("/formal-update/task/" + taskId, function (err, data) {
        if (err) return;
        state.taskStatus = data;
        if (["completed", "success", "completed_with_errors", "failed"].indexOf(data.status) >= 0) {
          stopPolling();
          if (data.batch_id && data.task_type !== "formal_update" && data.task_type !== "rollback") {
            loadBatch(data.batch_id);
            loadStatus();
          }
        }
        render();
      });
    }, 2000);
  }
  function stopPolling() { if (state.polling) { clearInterval(state.polling); state.polling = null; } }

  /* ---- actions ---- */
  function doScan() {
    apiPost("/formal-update/scan", null, function (err, data) {
      if (err) { alert("扫描启动失败: " + err); return; }
      state.taskStatus = data;
      if (data.task_id) startPolling(data.task_id);
      render();
    });
  }
  function doValidate(batchId) {
    apiPost("/formal-update/batch/" + batchId + "/validate", null, function (err, data) {
      if (err) { alert("校验启动失败: " + err); return; }
      state.taskStatus = data;
      if (data.task_id) startPolling(data.task_id);
      render();
    });
  }
  function doPreview(batchId) {
    apiPost("/formal-update/batch/" + batchId + "/preview", null, function (err, data) {
      if (err) { alert("预览启动失败: " + err); return; }
      state.taskStatus = data;
      if (data.task_id) startPolling(data.task_id);
      render();
    });
  }
  function doDeleteBatch(batchId) {
    if (!confirm("确认删除暂存批次 " + batchId + "？")) return;
    apiDelete("/formal-update/batch/" + batchId, function (err) {
      if (err) { alert("删除失败: " + err); return; }
      loadStatus();
    });
  }
  function doApplyFormalUpdate(batchId) {
    // 二次确认：明确告知操作影响
    var msg = "即将执行正式数据更新！\n\n" +
      "此操作将：\n" +
      "1. 自动创建当前正式数据的快照（用于回滚）\n" +
      "2. 将预览数据写入正式数据目录（formal-current）\n" +
      "3. 正式看板将立即使用新数据\n\n" +
      "批次: " + batchId + "\n\n" +
      "确认执行？";
    if (!confirm(msg)) return;
    apiPost("/formal-update/batch/" + batchId + "/apply", null, function (err, data) {
      if (err) { alert("正式更新启动失败: " + err); return; }
      state.taskStatus = data;
      if (data.task_id) startPolling(data.task_id);
      render();
    });
  }
  function doRollback(snapshotId) {
    // 二次确认：明确告知操作影响
    var msg = "即将执行数据回滚！\n\n" +
      "此操作将：\n" +
      "1. 自动创建当前数据快照（保护快照）\n" +
      "2. 将正式数据恢复到快照: " + snapshotId + "\n" +
      "3. 正式看板将立即使用恢复后的数据\n\n" +
      "确认回滚？";
    if (!confirm(msg)) return;
    apiPost("/formal-update/snapshot/" + snapshotId + "/rollback", null, function (err, data) {
      if (err) { alert("回滚启动失败: " + err); return; }
      state.taskStatus = data;
      if (data.task_id) startPolling(data.task_id);
      render();
    });
  }
  function loadScanResult(batchId) {
    apiGet("/formal-update/batch/" + batchId + "/scan", function (err, data) {
      state.operationError = err ? "源文件扫描结果加载失败：" + err : null;
      state.scanResult = err ? null : data;
      render();
    });
  }
  function loadValidation(batchId) {
    apiGet("/formal-update/batch/" + batchId + "/validation", function (err, data) {
      state.operationError = err ? "校验结果加载失败：" + err : null;
      state.validationReport = (!err && data && data.overall_status) ? data : null;
      render();
    });
  }
  function loadPreview(batchId) {
    apiGet("/formal-update/batch/" + batchId + "/preview", function (err, data) {
      state.previewResult = (!err && data && data.batch_id) ? data : null;
      render();
    });
  }
  function loadDiffDetail(batchId) {
    if (state.validationReport && !validationPassed(state.validationReport)) {
      state.diffDetail = null;
      state.operationError = "校验失败，暂不能生成指标差异。请先查看下方校验错误并修正源文件。";
      render();
      return;
    }
    if (!state.previewResult) {
      state.operationError = "尚未生成可比较的新旧指标，请先完成指标重算与预览。";
      render();
      return;
    }
    apiGet("/formal-update/batch/" + batchId + "/diff-detail", function (err, data) {
      state.operationError = err ? "明细差异加载失败：" + err : null;
      state.diffDetail = err ? null : data;
      render();
    });
  }
  function loadBatch(batchId) {
    state.activeBatch = batchId;
    state.scanResult = null;
    state.validationReport = null;
    state.previewResult = null;
    state.diffDetail = null;
    state.operationError = null;
    apiGet("/formal-update/batch/" + batchId, function (err, data) {
      if (err) { state.operationError = "批次详情加载失败：" + err; render(); return; }
      state.scanResult = data.scan_result || null;
      state.validationReport = data.validation_report && data.validation_report.overall_status ? data.validation_report : null;
      state.previewResult = data.preview_result && data.preview_result.batch_id ? data.preview_result : null;
      render();
    });
  }

  function validationPassed(validation) {
    return !!(validation && (validation.passed === true ||
      (Number(validation.blocking_count || 0) === 0 && ["pass", "warning"].indexOf(validation.overall_status) >= 0)));
  }
  function loadSnapshots() {
    apiGet("/formal-update/snapshots", function (err, data) {
      state.snapshots = err ? [] : (data || []);
      render();
    });
  }
  function loadStatus() {
    apiGet("/formal-update/status", function (err, data) {
      if (err) { state.error = err; state.loading = false; render(); return; }
      state.status = data; state.loading = false; render();
      // 同步快照和formal-current状态
      if (data) {
        state.snapshots = data.snapshots || state.snapshots;
        state.formalCurrentInitialized = !!data.formal_current_initialized;
        if (!state.activeBatch && data.staging_batches && data.staging_batches.length) {
          loadBatch(data.staging_batches[0].batch_id);
        }
      }
    });
  }

  /* ---- render: A. 当前正式版本 ---- */
  function renderVersionSection(fv) {
    if (!fv || !fv.formal_version_id) {
      return '<div class="version-grid"><div class="version-item"><div class="label">状态</div><div class="value">使用 phase2-validation 基线数据</div></div></div>';
    }
    return '<div class="version-grid">' +
      '<div class="version-item"><div class="label">正式版本ID</div><div class="value">' + esc(fv.formal_version_id) + '</div></div>' +
      '<div class="version-item"><div class="label">发布时间</div><div class="value">' + esc(fv.promoted_at) + '</div></div>' +
      '<div class="version-item"><div class="label">来源候选</div><div class="value">' + esc(fv.source_candidate_id) + '</div></div>' +
      '<div class="version-item"><div class="label">前一版本</div><div class="value">' + esc(fv.previous_formal_data_version) + '</div></div>' +
      '</div>';
  }

  /* ---- render: B. 数据源扫描结果 ---- */
  function renderDatasource(scan) {
    if (!scan || !scan.files || !scan.files.length) {
      return '<div class="datasource-skeleton"><div class="datasource-card"><div class="card-title">尚未扫描</div><div class="card-desc">点击"扫描源文件"按钮开始</div></div></div>';
    }
    var html = '<div class="datasource-skeleton">';
    for (var i = 0; i < scan.files.length; i++) {
      var f = scan.files[i];
      var statusCls = f.status === "found" ? "status-ok" : (f.status === "missing" ? "status-err" : "status-warn");
      var statusLabel = f.status === "found" ? "已找到" : (f.status === "missing" ? "缺失" : f.status);
      html += '<div class="datasource-card">' +
        '<div class="card-title">' + esc(f.file_type) + '</div>' +
        '<div class="card-desc">' + esc(f.filename || "-") + '</div>' +
        '<div class="card-status ' + statusCls + '">' + esc(statusLabel) + '</div>' +
        (f.sha256 ? '<div class="card-hash" title="' + esc(f.sha256) + '">' + esc(f.sha256.substring(0, 12)) + '...</div>' : '') +
        '</div>';
    }
    if (scan.missing_types && scan.missing_types.length) {
      html += '<div class="scan-warning">缺失类型: ' + esc(scan.missing_types.join(", ")) + '</div>';
    }
    if (scan.duplicates && scan.duplicates.length) {
      html += '<div class="scan-warning">重复文件: ' + esc(scan.duplicates.join(", ")) + '</div>';
    }
    html += '</div>';
    return html;
  }

  /* ---- render: C. 校验流程（含正式更新步骤） ---- */
  function renderPipeline(scan, validation, preview, detail, formalUpdated) {
    var passed = validationPassed(validation);
    var steps = [
      { name: "源文件扫描", key: "scan" },
      { name: validation && validation.warning_count > 0 ? "数据校验（带" + validation.warning_count + "条警告通过）" : "数据校验", key: "validate" },
      { name: "指标重算", key: "preview" },
      { name: "新旧对比", key: "diff" },
      { name: "正式更新", key: "apply" }
    ];
    var html = '<div class="pipeline-steps">';
    for (var i = 0; i < steps.length; i++) {
      var s = steps[i];
      var cls = "pipeline-step";
      var icon = "";
      if (scan) {
        if (s.key === "scan") { cls += " step-done"; icon = " \u2713"; }
        else if (s.key === "validate") {
          if (!validation) { cls += " step-pending"; }
          else if (passed) { cls += " step-done"; icon = " \u2713"; }
          else { cls += " step-fail"; icon = " \u2717"; }
        }
        else if (s.key === "preview") {
          if (passed && preview) { cls += " step-done"; icon = " \u2713"; }
          else { cls += " step-pending"; }
        }
        else if (s.key === "diff") {
          if (passed && preview && detail) { cls += " step-done"; icon = " \u2713"; }
          else { cls += " step-pending"; }
        }
        else if (s.key === "apply") {
          if (passed && preview && formalUpdated) { cls += " step-done"; icon = " \u2713"; }
          else { cls += " step-pending"; }
        }
      }
      html += '<div class="' + cls + '"><span class="step-num">' + (i + 1) + '</span>' + esc(s.name) + icon + '</div>';
      if (i < steps.length - 1) html += '<span class="pipeline-arrow">\u2192</span>';
    }
    html += '</div>';
    if (validation && validation.checks) {
      html += renderValidationChecks(validation.checks);
    }
    return html;
  }

  function renderValidationChecks(checks) {
    var html = '<div class="validation-checks"><h3>校验结果明细</h3>';
    var passCount = 0, failCount = 0, warnCount = 0;
    for (var i = 0; i < checks.length; i++) {
      var c = checks[i];
      if (c.status === "pass") passCount++;
      else if (c.status === "fail") failCount++;
      else if (c.status === "warn") warnCount++;
    }
    html += '<div class="check-summary">通过: ' + passCount + ' / 失败: ' + failCount + ' / 警告: ' + warnCount + '</div>';
    html += '<table class="check-table"><thead><tr><th>校验项</th><th>状态</th><th>说明</th></tr></thead><tbody>';
    for (var j = 0; j < checks.length; j++) {
      var ck = checks[j];
      var statusCls = ck.status === "pass" ? "check-pass" : (ck.status === "fail" ? "check-fail" : "check-warn");
      var statusLabel = ck.status === "pass" ? "\u2713 通过" : (ck.status === "fail" ? "\u2717 失败" : "\u26a0 警告");
      html += '<tr class="' + statusCls + '"><td>' + esc(ck.name) + '</td><td>' + esc(statusLabel) + '</td><td>' + esc(ck.message || "") + '</td></tr>';
    }
    html += '</tbody></table></div>';
    return html;
  }

  /* ---- render: D. 指标对比 ---- */
  function renderMetricsDiff(diff) {
    if (!diff) {
      return '<div class="metrics-compare"><div class="metric-card"><div class="metric-name">尚未生成对比</div><div class="metric-values"><span class="metric-old">-</span><span class="metric-new">-</span><span class="metric-diff same">待对比</span></div></div></div>';
    }
    var items = diff.metrics || [];
    if (!items.length) return '<div style="color:#94a3b8;font-size:13px">无指标差异</div>';
    var html = '<div class="metrics-compare">';
    for (var i = 0; i < items.length; i++) {
      var m = items[i];
      var diffCls = "same";
      var diffLabel = "持平";
      if (m.change_status === "up") { diffCls = "up"; diffLabel = "\u2191 " + fmtPct(m.change_pct); }
      else if (m.change_status === "down") { diffCls = "down"; diffLabel = "\u2193 " + fmtPct(m.change_pct); }
      var fmt = m.format === "rate" ? fmtRate : (m.format === "money" ? fmtMoney : fmtNum);
      html += '<div class="metric-card">' +
        '<div class="metric-name">' + esc(m.name) + '</div>' +
        '<div class="metric-values">' +
        '<span class="metric-old" title="旧值">' + fmt(m.old_value) + '</span>' +
        '<span class="metric-arrow">\u2192</span>' +
        '<span class="metric-new" title="新值">' + fmt(m.new_value) + '</span>' +
        '<span class="metric-diff ' + diffCls + '">' + diffLabel + '</span>' +
        '</div></div>';
    }
    html += '</div>';
    return html;
  }

  function renderValidationErrors(validation) {
    if (!validation || validationPassed(validation)) return "";
    var blocking = (validation.issues || []).filter(function (item) { return item.level === "blocking"; });
    var files = validation.file_results || [];
    var html = '<section class="section validation-errors"><h2>校验失败原因</h2>' +
      '<div class="validation-error-summary">发现 ' + blocking.length + ' 项阻断错误。校验失败，暂不能生成指标差异。</div>';
    for (var i = 0; i < blocking.length; i++) {
      var issue = blocking[i];
      html += '<div class="validation-error-item"><strong>' + esc(issue.item || "数据校验失败") + '</strong>' +
        '<div>' + esc(issue.message || "未提供错误说明") + '</div>';
      if (issue.sample && issue.sample.length) html += '<pre>' + esc(JSON.stringify(issue.sample, null, 2)) + '</pre>';
      html += '</div>';
    }
    for (var j = 0; j < files.length; j++) {
      var file = files[j];
      if (file.status !== "blocking" && !(file.missing_required_fields || []).length) continue;
      html += '<div class="validation-error-file"><strong>错误文件：</strong>' + esc(file.name || file.filename || file.path || "未知文件") +
        '<br><strong>缺失或变化字段：</strong>' + esc((file.missing_required_fields || []).join("、") || "详见失败规则") + '</div>';
    }
    html += '<p class="validation-suggestion"><strong>建议处理方式：</strong>按上述字段与示例修正源文件后重新扫描并执行校验；不要跳过或放宽校验规则。</p></section>';
    return html;
  }

  function renderValidationWarnings(validation) {
    if (!validation || !validationPassed(validation) || Number(validation.warning_count || 0) === 0) return "";
    var warnings = (validation.issues || []).filter(function (item) { return item.level === "warning"; });
    var html = '<section class="section validation-warnings"><h2>校验警告（不阻断后续流程）</h2>' +
      '<div class="validation-warning-summary">校验已通过，共 ' + warnings.length + ' 条非阻断警告，可以继续重算指标并预览。</div>';
    for (var i = 0; i < warnings.length; i++) {
      html += '<div class="validation-warning-item"><strong>' + esc(warnings[i].item || "校验警告") + '</strong><div>' + esc(warnings[i].message || "") + '</div></div>';
    }
    return html + '</section>';
  }

  function normalizePreviewDiff(preview) {
    if (!preview) return null;
    if (preview.diff) return preview.diff;
    if (!Array.isArray(preview.diff_items)) return null;
    return { metrics: preview.diff_items.map(function (item) {
      return {
        name: item.field_name || item.field_key,
        old_value: item.old_value,
        new_value: item.new_value,
        format: item.field_type === "rate" ? "rate" : (item.field_type === "money" ? "money" : "num"),
        change_status: item.status,
        change_pct: item.percent_change
      };
    }) };
  }

  function renderPreviewIssues(preview) {
    var m = preview && preview.preview_metrics;
    if (!m) return "";
    var unbuilt = Number(m.unbuilt_issue_count || 0);
    var notEnabled = Number(m.not_enabled_issue_count || 0);
    var noStock = Number(m.no_stock_issue_count || 0);
    var noSell = Number(m.no_sell_through_issue_count || 0);
    var total = Number(m.sku_region_count || 0);
    var normal = Math.max(total - unbuilt - notEnabled - noStock - noSell, 0);
    return '<section class="section"><h2>D1. 预览问题商品分布（城市×SKU维度）</h2>' +
      '<div class="metrics-compare">' + [
        ["未建码", unbuilt], ["未启用", notEnabled], ["无现货", noStock],
        ["无动销", noSell], ["正常/其他", normal]
      ].map(function (item) {
        return '<div class="metric-card"><div class="metric-name">' + esc(item[0]) +
          '</div><div class="metric-values"><span class="metric-new">' + fmtNum(item[1]) + '</span></div></div>';
      }).join("") + '</div></section>';
  }

  /* ---- render: 暂存批次列表 ---- */
  function renderStagingBatches(batches) {
    if (!batches || !batches.length) {
      return '<div class="staging-empty">暂无暂存批次</div>';
    }
    var html = '<div class="staging-list">';
    for (var i = 0; i < batches.length; i++) {
      var b = batches[i];
      var statusCls = (b.status === "completed" || b.status === "previewed" || b.status === "validated") ? "ready" :
        (b.status === "validated_with_warnings" ? "warning" :
          (b.status === "validation_failed" || b.status === "failed" ? "check-fail" : "unpublished"));
      var statusLabel = b.status === "validated_with_warnings" ? "校验通过（有警告）" :
        (b.status === "validation_failed" ? "校验失败" : b.status);
      html += '<div class="candidate-row">' +
        '<span class="candidate-id">' + esc(b.batch_id) + '</span>' +
        '<span class="candidate-status ' + statusCls + '">' + esc(statusLabel) + '</span>' +
        '<span style="color:#94a3b8;font-size:12px">' + esc(b.created_at) + '</span>' +
        '<button class="btn-sm" onclick="UC.viewBatch(\'' + esc(b.batch_id) + '\')">查看</button>' +
        '<button class="btn-sm btn-danger" onclick="UC.deleteBatch(\'' + esc(b.batch_id) + '\')">删除</button>' +
        '</div>';
    }
    html += '</div>';
    return html;
  }

  /* ---- render: F. 快照历史 ---- */
  function renderSnapshots(snapshots) {
    if (!snapshots || !snapshots.length) {
      return '<div class="snapshot-empty">暂无快照记录。执行正式更新时将自动创建快照。</div>';
    }
    var html = '<div class="snapshot-list">';
    for (var i = 0; i < snapshots.length; i++) {
      var sn = snapshots[i];
      var isCurrent = sn.is_current ? ' snapshot-current' : '';
      var badge = sn.is_current ? '<span class="snapshot-badge">当前版本</span>' : '';
      html += '<div class="snapshot-row' + isCurrent + '">' +
        '<span class="snapshot-id">' + esc(sn.snapshot_id || sn.id || "-") + '</span>' +
        '<span class="snapshot-time">' + esc(sn.created_at || "-") + '</span>' +
        '<span class="snapshot-files">' + esc((sn.file_count != null ? sn.file_count : "-") + " 文件") + '</span>' +
        badge +
        (!sn.is_current && sn.snapshot_id ? '<button class="btn-sm btn-danger" onclick="UC.rollback(\'' + esc(sn.snapshot_id || sn.id) + '\')">回滚至此</button>' : '') +
        '</div>';
    }
    html += '</div>';
    return html;
  }

  /* ---- render: 任务状态条 ---- */
  function renderTaskBar(task) {
    if (!task) return "";
    var statusLabel = task.status === "running" ? "执行中..." : (task.status === "completed" ? "已完成" : (task.status === "failed" ? "失败" : task.status));
    var statusCls = task.status === "running" ? "task-running" : (task.status === "completed" ? "task-done" : "task-fail");
    return '<div class="task-bar ' + statusCls + '">' +
      '<span class="task-label">任务: ' + esc(task.task_type || "") + ' | ' + esc(task.batch_id || "") + '</span>' +
      '<span class="task-status">' + esc(statusLabel) + '</span>' +
      (task.message ? '<span class="task-msg">' + esc(task.message) + '</span>' : '') +
      '</div>';
  }

  /* ---- main render ---- */
  function render() {
    if (state.loading) {
      root.innerHTML = '<main class="update-center">' +
        '<header class="topbar"><div><h1>正式数据更新中心</h1><p>页面正在加载...</p></div>' +
        '<div class="actions"><button onclick="location.href=\'/\'">返回看板</button></div></header>' +
        '<div class="notice-banner">用于识别、校验和更新正式看板数据。完成校验并经人工确认前，不会覆盖当前正式数据。</div></main>';
      return;
    }
    if (state.error) {
      root.innerHTML = '<main class="update-center">' +
        '<header class="topbar"><div><h1>正式数据更新中心加载失败</h1><p>正式看板数据未受影响。</p></div>' +
        '<div class="actions"><button onclick="location.href=\'/\'">返回看板</button><button onclick="location.reload()">重新加载</button></div></header>' +
        '<div class="notice-banner" style="background:#fef2f2;border-color:#fecaca;color:#991b1b">错误原因：' + esc(state.error) + '<br>请重启服务后重试。</div></main>';
      return;
    }

    var s = state.status || {};
    var fv = s.current_formal_version || {};
    var metrics = s.formal_metrics || {};
    var candidates = s.available_candidates || [];
    var batches = s.staging_batches || [];
    var snapshots = state.snapshots || [];
    var scan = state.scanResult;
    var validation = state.validationReport;
    var preview = state.previewResult;
    var diff = normalizePreviewDiff(preview);
    var detail = state.diffDetail;
    var task = state.taskStatus;

    var isTaskRunning = task && task.status === "running";
    var hasBatch = scan && scan.batch_id;
    var batchId = hasBatch ? scan.batch_id : null;
    var canValidate = hasBatch && !isTaskRunning;
    var passed = validationPassed(validation);
    var canPreview = passed && !isTaskRunning;
    var canScan = !isTaskRunning;
    // U4: 正式更新条件——预览已完成、无任务运行、有batchId
    var canApply = passed && preview && diff && !isTaskRunning;
    // U4: 回滚条件——有快照、无任务运行
    var canRollback = snapshots && snapshots.length > 0 && !isTaskRunning;
    var formalUpdated = !!(s.formal_pointer && batchId && s.formal_pointer.batch_id === batchId);
    var canInspect = !!validation || !!preview;

    // 任务完成后自动刷新状态和快照
    if (task && (task.status === "completed" || task.status === "failed")) {
      if (task.task_type === "formal_update" || task.task_type === "rollback") {
        // 延迟刷新，避免竞态
        setTimeout(function () { loadStatus(); loadSnapshots(); }, 500);
      }
    }

    root.innerHTML = '<main class="update-center">' +
      '<header class="topbar"><div><h1>正式数据更新中心</h1><p>管理正式数据版本的更新、校验与回滚</p></div>' +
      '<div class="actions"><button onclick="location.href=\'/\'">返回看板</button>' +
      '<button onclick="location.href=\'/candidate.html\'">查看候选版本</button>' +
      '<button onclick="location.reload()">刷新状态</button></div></header>' +

      '<div class="notice-banner">U4模式：支持源文件扫描、数据校验、指标预览、正式更新与回滚。正式更新前将自动创建快照。</div>' +

      renderTaskBar(task) +

      (state.operationError ? '<div class="operation-error" role="alert">' + esc(state.operationError) + '</div>' : '') +

      '<section class="section"><h2>A. 当前正式版本</h2>' + renderVersionSection(fv) + '</section>' +

      '<section class="section"><h2>B. 数据源</h2>' + renderDatasource(scan) + '</section>' +

      '<section class="section"><h2>C. 校验流程</h2>' + renderPipeline(scan, validation, preview, detail, formalUpdated) + '</section>' +

      renderValidationErrors(validation) +

      renderValidationWarnings(validation) +

      '<section class="section"><h2>D. 指标对比（新旧差异）</h2>' + renderMetricsDiff(diff) + '</section>' +

      renderPreviewIssues(preview) +

      (detail ? '<section class="section"><h2>D2. 明细差异</h2>' + renderDetailDiff(detail) + '</section>' : '') +

      '<section class="section"><h2>可用候选版本</h2>' + renderCandidates(candidates) + '</section>' +

      '<section class="section"><h2>暂存批次</h2>' + renderStagingBatches(batches) + '</section>' +

      '<section class="section"><h2>E. 操作</h2>' +
      '<div class="actions-grid">' +
      '<button class="primary" onclick="UC.scan()" ' + (canScan ? '' : 'disabled') + '>扫描源文件</button>' +
      '<button class="primary" onclick="UC.validate(\'' + esc(batchId || "") + '\')" ' + (canValidate ? '' : 'disabled') + '>' + (validation ? '重新校验' : '执行校验') + '</button>' +
      '<button class="primary" onclick="UC.preview(\'' + esc(batchId || "") + '\')" ' + (canPreview ? '' : 'disabled') + '>重算指标并预览</button>' +
      '<button onclick="UC.loadDiff(\'' + esc(batchId || "") + '\')" ' + (canInspect ? '' : 'disabled') + '>' + (validation && !passed ? '查看校验错误' : '查看明细差异') + '</button>' +
      '<button class="primary" onclick="UC.apply(\'' + esc(batchId || "") + '\')" ' + (canApply ? '' : 'disabled') + ' title="将预览数据写入正式目录，自动创建快照">执行正式更新</button>' +
      '</div>' +
      '<p style="margin-top:10px;color:#94a3b8;font-size:12px">正式更新将自动创建当前数据快照，更新后可通过回滚恢复。</p>' +
      '</section>' +

      '<section class="section"><h2>F. 快照历史与回滚</h2>' +
      renderSnapshots(snapshots) +
      '</section>' +

      '</main>';
  }

  /* ---- render: 候选版本列表（复用U1逻辑）---- */
  function renderCandidates(candidates) {
    if (!candidates || !candidates.length) {
      return '<div class="candidate-list"><div style="color:#94a3b8;font-size:13px;padding:8px 0">暂无可用候选版本</div></div>';
    }
    var html = '<div class="candidate-list">';
    for (var i = 0; i < candidates.length; i++) {
      var c = candidates[i];
      var readiness = c.release_readiness || "";
      var statusClass = readiness === "ready_for_b2b" ? "ready" : "unpublished";
      var statusLabel = readiness === "ready_for_b2b" ? "就绪" : (c.status || "未知");
      html += '<div class="candidate-row">' +
        '<span class="candidate-id">' + esc(c.candidate_id) + '</span>' +
        '<span class="candidate-status ' + statusClass + '">' + esc(statusLabel) + '</span>' +
        '<span style="color:#64748b;font-size:12px">测试: ' + esc(c.test_status || "未知") + '</span>' +
        '<span style="color:#94a3b8;font-size:12px">' + esc(c.created_at) + '</span>' +
        '</div>';
    }
    html += '</div>';
    return html;
  }

  /* ---- render: 明细差异 ---- */
  function renderDetailDiff(detail) {
    if (!detail) return "";
    var html = '<div class="detail-diff">';
    if (detail.new_skus && detail.new_skus.length) {
      html += '<h3>新增SKU (' + detail.new_skus.length + ')</h3><div class="sku-chips">';
      for (var i = 0; i < Math.min(detail.new_skus.length, 20); i++) {
        html += '<span class="sku-chip chip-new">' + esc(detail.new_skus[i]) + '</span>';
      }
      if (detail.new_skus.length > 20) html += '<span class="chip-more">+' + (detail.new_skus.length - 20) + '</span>';
      html += '</div>';
    }
    if (detail.removed_skus && detail.removed_skus.length) {
      html += '<h3>减少SKU (' + detail.removed_skus.length + ')</h3><div class="sku-chips">';
      for (var j = 0; j < Math.min(detail.removed_skus.length, 20); j++) {
        html += '<span class="sku-chip chip-removed">' + esc(detail.removed_skus[j]) + '</span>';
      }
      if (detail.removed_skus.length > 20) html += '<span class="chip-more">+' + (detail.removed_skus.length - 20) + '</span>';
      html += '</div>';
    }
    if (detail.procurement_type_changes && detail.procurement_type_changes.length) {
      html += '<h3>采购类型变化 (' + detail.procurement_type_changes.length + ')</h3>';
      html += '<table class="detail-table"><thead><tr><th>SKU</th><th>旧类型</th><th>新类型</th></tr></thead><tbody>';
      for (var k = 0; k < Math.min(detail.procurement_type_changes.length, 20); k++) {
        var pt = detail.procurement_type_changes[k];
        html += '<tr><td>' + esc(pt.sku) + '</td><td>' + esc(pt.old_type) + '</td><td>' + esc(pt.new_type) + '</td></tr>';
      }
      html += '</tbody></table>';
    }
    if (detail.purchaser_changes && detail.purchaser_changes.length) {
      html += '<h3>提报采购变化 (' + detail.purchaser_changes.length + ')</h3>';
      html += '<table class="detail-table"><thead><tr><th>SKU</th><th>旧负责人</th><th>新负责人</th></tr></thead><tbody>';
      for (var l = 0; l < Math.min(detail.purchaser_changes.length, 20); l++) {
        var pc = detail.purchaser_changes[l];
        html += '<tr><td>' + esc(pc.sku) + '</td><td>' + esc(pc.old_purchaser) + '</td><td>' + esc(pc.new_purchaser) + '</td></tr>';
      }
      html += '</tbody></table>';
    }
    html += '</div>';
    return html;
  }

  /* ---- global actions exposed ---- */
  window.UC = {
    scan: doScan,
    validate: doValidate,
    preview: doPreview,
    apply: doApplyFormalUpdate,
    rollback: doRollback,
    deleteBatch: doDeleteBatch,
    loadDiff: loadDiffDetail,
    loadSnapshots: loadSnapshots,
    viewBatch: loadBatch
  };

  /* ---- init ---- */
  function init() {
    render();
    loadStatus();
    loadSnapshots();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
