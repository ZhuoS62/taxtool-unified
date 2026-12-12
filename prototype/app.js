"use strict";

const state = {
  demo: false,
  step: 1,
  jobId: "",
  fileName: "",
  fileSize: 0,
  businessDate: "",
  dateOverride: "",
  uploading: false,
  checking: false,
  generating: false,
  result: null,
  forcePartial: false,
  forceBatch: false,
  outputName: "",
  downloadUrl: "",
};

const $ = (id) => document.getElementById(id);
const screens = { 1: "screen-file", 2: "screen-check", 3: "screen-result", 4: "screen-confirm", 5: "screen-success" };
const CHECK_STAGE_ADVANCES = [
  { step: 2, at: 1100 },
  { step: 3, at: 2500 },
  { step: 4, at: 3900 },
];
const PROGRESS_TOTAL_MS = 4800;
let checkTimers = [];
let generationRecoveryTimer = null;

const CRITICAL_ANOMALY_KINDS = new Set([
  "target_account_not_found", "source_duplicate_account", "target_duplicate_account",
  "g_already_populated", "invalid_source_amount", "invalid_source_rate",
  "f_h_conflict", "old_balance_formula_value_unavailable", "old_balance_not_finite",
  "old_balance_not_numeric", "old_rate_missing", "old_rate_not_finite",
  "old_rate_formula_value_unavailable", "new_h_zero_skip_i", "source_date_mismatch",
  "source_account_empty", "source_batch_date_mismatch", "target_header_invalid",
]);

const ANOMALY_LABELS = {
  target_account_not_found: "账号未在表格中找到",
  target_duplicate_account: "账号在表格中重复",
  target_header_invalid: "表头识别失败",
  f_h_conflict: "余额不一致",
  g_already_populated: "昨日加卡量已有数据",
  new_h_zero_skip_i: "实时余额为 0，平均汇率保留原值",
  old_balance_formula_value_unavailable: "「实时余额」公式无可信计算值",
  old_balance_not_numeric: "「实时余额」非数字",
  old_balance_not_finite: "旧余额数值无效",
  old_rate_formula_value_unavailable: "「平均汇率」公式无可信计算值",
  old_rate_missing_reset: "旧平均汇率为空，按规则重置",
  old_rate_missing: "旧平均汇率缺失",
  old_rate_not_finite: "旧平均汇率数值无效",
  source_account_empty: "网站记录账号为空",
  source_date_mismatch: "网站记录日期与业务日不符",
  source_duplicate_account: "网站内账号重复",
  invalid_source_amount: "网站总面额无效",
  invalid_source_rate: "网站平均汇率无效",
  no_previous_inventory: "无昨日库存记录",
  same_rate_keep_old_i: "新旧汇率相同，保留原值",
  source_rate_zero_keep_old_i: "网站汇率为 0，保留原值",
  source_rate_zero_recalculate_i: "表格汇率与网页汇率冲突",
  source_batch_date_mismatch: "网站批次与业务日不匹配",
};

const ANOMALY_DISPLAY_PRIORITY = [
  "source_rate_zero_recalculate_i",
  "target_account_not_found",
  "f_h_conflict",
  "source_duplicate_account",
  "target_duplicate_account",
];

function announce(message) {
  $("live-status").textContent = message;
}

function escapeHtml(value) {
  return String(value).replace(/[&<>'"]/g, (char) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", "'": "&#39;", '"': "&quot;",
  }[char]));
}

function fmtDate(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${Number(y)} 年 ${Number(m)} 月 ${Number(d)} 日`;
}

function fmtBytes(size) {
  if (!size) return "";
  if (size < 1024 * 1024) return `${Math.ceil(size / 1024)} KB`;
  return `${(size / 1024 / 1024).toFixed(1)} MB`;
}

async function api(path, payload) {
  const opts = payload === undefined
    ? {}
    : { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) };
  const resp = await fetch(path, opts);
  const data = await resp.json().catch(() => ({}));
  if (!resp.ok && !data.kind) throw new Error(data.message || `服务器错误（HTTP ${resp.status}）`);
  return data;
}

/* ---------------- 步骤切换 ---------------- */

function showStep(step) {
  state.step = step;
  Object.entries(screens).forEach(([number, id]) => {
    const screen = $(id);
    const visible = Number(number) === step;
    screen.hidden = !visible;
    screen.classList.toggle("is-visible", visible);
  });
  document.querySelectorAll(".step").forEach((item) => {
    const number = Number(item.dataset.step);
    item.classList.toggle("is-active", number === Math.min(step, 4));
    item.classList.toggle("is-done", number < step);
  });
}

/* ---------------- 第 1 步：附件上传 ---------------- */

function renderFileCard() {
  const card = $("file-card");
  const next = $("to-check");
  const hint = document.querySelector(".footer-hint");
  if (!state.jobId) {
    card.classList.add("is-hidden");
    next.disabled = true;
    hint.textContent = "还没有上传附件";
    return;
  }
  card.classList.remove("is-hidden");
  card.innerHTML = `
    <div class="file-card__icon" aria-hidden="true">✓</div>
    <div class="file-card__content">
      <p class="file-card__name" title="${escapeHtml(state.fileName)}">${escapeHtml(state.fileName)}</p>
      <p class="file-card__meta">Excel 附件 · ${escapeHtml(fmtBytes(state.fileSize))}${state.businessDate ? ` · 处理日期 <span class="file-card__date">${escapeHtml(fmtDate(state.businessDate))}</span>` : " · 请在高级设置中指定日期"}</p>
    </div>
    <span class="file-card__ready">已上传</span>`;
  next.disabled = false;
  hint.textContent = "附件已上传，可以继续";
}

async function uploadFile(file, demo = false) {
  if (state.uploading) return;
  if (!demo && (!file || !file.name.toLowerCase().endsWith(".xlsx"))) {
    $("upload-status").textContent = "请选择 .xlsx 格式的 Excel 文件。";
    return;
  }
  state.uploading = true;
  state.jobId = "";
  state.fileName = demo ? "示例收卡记录表.xlsx" : file.name;
  state.fileSize = demo ? 0 : file.size;
  if (demo || state.demo) {
    state.dateOverride = "";
    $("date-override").value = "";
  }
  state.demo = demo;
  $("date-override").disabled = demo;
  $("use-sample").disabled = true;
  state.businessDate = "";
  renderFileCard();
  $("choose-file").disabled = true;
  $("upload-status").innerHTML = '<span class="spinner" aria-hidden="true"></span>正在上传附件，请稍候……';
  announce(`正在载入 ${state.fileName}`);
  try {
    const form = new FormData();
    if (!demo) form.append("file", file, file.name);
    const response = await fetch(demo ? "/api/sample" : "/api/upload", { method: "POST", body: demo ? null : form });
    const data = await response.json().catch(() => ({}));
    if (!response.ok || !data.ok) throw new Error(data.message || `上传失败（HTTP ${response.status}）`);
    state.jobId = data.jobId;
    state.fileName = data.fileName || state.fileName;
    state.fileSize = data.size || state.fileSize;
    state.businessDate = data.businessDate || "";
    $("upload-status").textContent = data.message || "附件已上传，可以开始检查。";
    renderFileCard();
    announce("附件上传完成");
  } catch (e) {
    state.jobId = "";
    renderFileCard();
    $("upload-status").textContent = `上传失败：${e.message}`;
    announce("附件上传失败");
  } finally {
    state.uploading = false;
    $("use-sample").disabled = false;
    $("choose-file").disabled = false;
    $("file-input").value = "";
  }
}

/* ---------------- 第 2 步：检查 ---------------- */

function renderCheckScreen() {
  const dateText = state.dateOverride || state.businessDate;
  $("selected-file-mini").textContent = state.fileName
    ? `${state.fileName}${dateText ? ` · 本次处理日期：${fmtDate(dateText)}` : " · 未确定处理日期"}`
    : "等待上传附件";
}

function clearCheckTimers() {
  checkTimers.forEach((timer) => clearTimeout(timer));
  checkTimers = [];
}

function resetProgress() {
  clearCheckTimers();
  document.querySelectorAll(".progress-list li").forEach((item, index) => {
    item.classList.remove("is-active", "is-done");
    item.querySelector("b").textContent = "待开始";
    const spinner = item.querySelector(".spinner");
    if (spinner) spinner.remove();
    if (index === 0) item.querySelector("span:nth-child(2)").textContent = "连接finance网站";
  });
  $("check-intro").textContent = "准备开始检查";
}

function markProgress(step) {
  document.querySelectorAll(".progress-list li").forEach((item) => {
    const number = Number(item.dataset.progress);
    const active = number === step;
    const done = number < step;
    item.classList.toggle("is-active", active);
    item.classList.toggle("is-done", done);
    item.querySelector("b").textContent = active ? "进行中" : (done ? "已完成" : "待开始");
  });
}

function setCheckRunning(running) {
  const items = document.querySelectorAll(".progress-list li");
  clearCheckTimers();
  if (running) {
    $("check-intro").innerHTML = '正在检查，通常需要 10-40 秒，请稍候……';
    markProgress(1);
    CHECK_STAGE_ADVANCES.forEach((stage) => checkTimers.push(setTimeout(() => markProgress(stage.step), stage.at)));
  } else {
    items.forEach((item) => {
      item.classList.add("is-done");
      item.classList.remove("is-active");
      item.querySelector("b").textContent = "已完成";
    });
  }
}

async function runCheck() {
  if (state.checking || !state.jobId) return;
  state.checking = true;
  state.forcePartial = false;
  state.forceBatch = false;
  $("start-check").disabled = true;
  const startedAt = Date.now();
  setCheckRunning(true);
  if (state.demo) {
    $("check-intro").textContent = "正在核对模拟审计数据";
  }
  document.querySelector(".progress-list li span:nth-child(2)").textContent = state.demo ? "读取模拟审计来源" : "连接finance网站";
  announce("开始检查");
  try {
    const data = await api("/api/check", { jobId: state.jobId, date: state.dateOverride || state.businessDate || null });
    const remain = PROGRESS_TOTAL_MS - (Date.now() - startedAt);
    if (remain > 0) await new Promise((resolve) => setTimeout(resolve, remain));
    state.result = data;
    setCheckRunning(false);
    showStep(3);
    showResult();
    announce("检查完成");
  } catch (e) {
    clearCheckTimers();
    resetProgress();
    $("check-intro").textContent = `检查失败：${e.message}`;
    announce("检查失败");
  } finally {
    state.checking = false;
    $("start-check").disabled = false;
  }
}

/* ---------------- 第 3 步：结果 ---------------- */

function metricGrid(s) {
  const wrong = s.criticalAnomalies || 0;
  const right = Math.max(0, (s.sourceRecords || 0) - wrong);
  return `
    <div class="metric-grid">
      <div class="metric"><strong>${s.sourceRecords}</strong><span>${state.demo ? "总 · 示例记录" : "总 · 网站记录"}</span></div>
      <div class="metric"><strong>${right}</strong><span>对 · 正常处理</span></div>
      <div class="metric${wrong ? " metric--danger" : ""}"><strong>${wrong}</strong><span>错 · 关键异常</span></div>
    </div>`;
}

function anomalyLines(counts, details) {
  const entries = Object.entries(counts || {}).sort(([kindA], [kindB]) => {
    const indexA = ANOMALY_DISPLAY_PRIORITY.indexOf(kindA);
    const indexB = ANOMALY_DISPLAY_PRIORITY.indexOf(kindB);
    const rankA = indexA < 0 ? ANOMALY_DISPLAY_PRIORITY.length : indexA;
    const rankB = indexB < 0 ? ANOMALY_DISPLAY_PRIORITY.length : indexB;
    return rankA - rankB || kindA.localeCompare(kindB);
  });
  return entries.map(([kind, n]) => {
    const items = (details && details[kind]) || [];
    const rows = items.map((a) => {
      const note = a.detail ? `<span class="anomaly-detail__note">${escapeHtml(a.detail)}</span>` : "";
      return `<li><button class="anomaly-copy" type="button" aria-label="复制账号">复制</button><code>${escapeHtml(a.account)}</code>${note}</li>`;
    }).join("");
    return `<li class="${CRITICAL_ANOMALY_KINDS.has(kind) ? "" : "is-info"}">
      <span class="anomaly-list__text">${escapeHtml(ANOMALY_LABELS[kind] || kind)}：${n} 条</span>
      <button class="anomaly-toggle" type="button" aria-expanded="false">查看详情 ▾</button>
      <ul class="anomaly-detail__panel" hidden>${rows || '<li><span>无明细</span></li>'}</ul>
    </li>`;
  }).join("");
}

function batchLine(s) {
  if (!s.batchCheck) return "";
  const ok = s.batchCheck.startsWith("OK");
  return `<div class="result-detail${ok ? "" : " result-detail--warning"}">
    <span class="result-detail__mark">${ok ? "✓" : "!"}</span>
    <span>${escapeHtml(s.batchCheck.replace(/^(OK|MISMATCH): /, ""))}</span></div>`;
}

function showResult() {
  const data = state.result;
  const content = $("result-content");
  const badge = $("result-state-badge");
  const confirm = $("confirm-generate");
  const ignore = $("ignore-error");

  if (!data || data.kind === "internal-error" || data.kind === "input-error") {
    badge.textContent = "处理失败";
    badge.className = "heading-badge heading-badge--danger";
    confirm.hidden = true;
    ignore.hidden = true;
    content.innerHTML = `<div class="status-card error"><h3 class="status-card__title"><span class="status-card__mark">!</span>处理没有完成</h3><p>${escapeHtml((data && data.message) || "未知错误")}</p></div>`;
    return;
  }

  if (data.kind === "site-unavailable") {
    badge.textContent = "连接失败";
    badge.className = "heading-badge heading-badge--danger";
    confirm.hidden = true;
    ignore.hidden = true;
    content.innerHTML = `
      <div class="status-card error">
        <h3 class="status-card__title"><span class="status-card__mark">!</span>网站连接失败</h3>
        <p>${escapeHtml(data.message || "可能是网络暂时异常，或者登录信息需要更新。")}</p>
        <div class="action-row">
          <button id="retry-login" class="secondary-button" type="button">重新尝试</button>
          <button id="open-login" class="primary-button" type="button">修改登录信息</button>
        </div>
      </div>`;
    $("open-login").addEventListener("click", () => $("login-dialog").showModal());
    $("retry-login").addEventListener("click", () => { showStep(2); runCheck(); });
    return;
  }

  const s = data.summary || {};
  const batchMismatch = s.batchCheck && s.batchCheck.startsWith("MISMATCH");
  const list = `<ul class="anomaly-list">${anomalyLines(s.anomalyCounts, s.anomalyDetails)}</ul>`;

  if (s.criticalAnomalies > 0) {
    badge.textContent = "需要处理异常";
    badge.className = "heading-badge heading-badge--danger";
    confirm.hidden = true;
    ignore.hidden = false;
    ignore.textContent = "继续生成";
    content.innerHTML = `
      <div class="status-card error">
        <h3 class="status-card__title"><span class="status-card__mark">!</span>暂时不能生成完整文件</h3>
        <p>有些数据还没有找到对应位置，请先检查下面的异常。</p>
        ${metricGrid(s)}
        ${list}
      </div>
      ${rateDeviationHtml(s)}
      ${batchLine(s)}
      <div class="result-detail result-detail--warning"><span class="result-detail__mark">!</span><span>默认禁止生成，避免得到不完整的业务文件。</span></div>`;
    return;
  }

  if (batchMismatch) {
    badge.textContent = "批次不匹配";
    badge.className = "heading-badge heading-badge--danger";
    confirm.hidden = true;
    ignore.hidden = false;
    ignore.textContent = "仍要强制生成";
    content.innerHTML = `
      <div class="status-card error">
        <h3 class="status-card__title"><span class="status-card__mark">!</span>网站数据可能不是这一天的</h3>
        <p>网站显示的最新导入批次与文件处理日期不一致，继续生成可能把别的日期的数据写进表格。</p>
        ${metricGrid(s)}
      </div>
      ${rateDeviationHtml(s)}
      ${batchLine(s)}
      <div class="result-detail result-detail--warning"><span class="result-detail__mark">!</span><span>默认禁止生成。确认批次无误后才能强制继续。</span></div>`;
    return;
  }

  badge.textContent = "可以继续";
  badge.className = "heading-badge heading-badge--success";
  confirm.hidden = false;
  ignore.hidden = true;
  content.innerHTML = `
    <div class="status-card success">
      <h3 class="status-card__title"><span class="status-card__mark">✓</span>检查完成，可以生成文件</h3>
      <p>所有网站记录都已经找到对应账号，当前没有阻止生成的异常。</p>
      ${metricGrid(s)}
    </div>
    ${rateDeviationHtml(s)}
    ${batchLine(s)}
    <div class="result-details">
      <div class="result-detail"><span class="result-detail__mark">✓</span><span>原始 Excel 文件不会被修改。</span></div>
      <div class="result-detail"><span class="result-detail__mark">✓</span><span>I 列会保留必要的计算公式，汇率为 0 的记录保留原值。</span></div>
    </div>`;
}

/* ---------------- 危险确认与第 4 步 ---------------- */

function showDangerConfirm(mode) {
  $("danger-title").textContent = mode === "batch" ? "网站批次与文件日期不一致" : "当前文件可能不完整";
  $("danger-text").textContent = mode === "batch"
    ? "强制生成会把当前网站最新批次的数据写入表格。确认这个批次就是你要处理的数据后再继续。"
    : "忽略异常后，未匹配的记录不会被写入。生成后请人工核对文件。";
  $("risk-check").checked = false;
  $("danger-continue").disabled = true;
  $("danger-dialog").dataset.mode = mode;
  $("danger-dialog").showModal();
}

function outputName() {
  return state.fileName.replace(/\.xlsx$/i, "") + "-已同步.xlsx";
}

function rateDeviationHtml(s) {
  const deviation = s.rateDeviation || { threshold: 0.5, baselines: {}, items: [], count: 0 };
  const threshold = Number(deviation.threshold ?? 0.5);
  const baselines = Object.entries(deviation.baselines || {});
  const baselineTable = baselines.length
    ? `<div class="rate-baseline-table-wrap"><table class="rate-baseline-table"><thead><tr><th>国家</th><th>网页基准汇率</th><th>出现次数</th><th>样本数</th></tr></thead><tbody>${baselines.map(([country, info]) => `<tr><td>${escapeHtml(country)}</td><td>${Number(info.rate).toFixed(4)}</td><td>${info.count}</td><td>${info.sampleCount}</td></tr>`).join("")}</tbody></table></div>`
    : `<p class="rate-deviation-empty">暂时没有足够的国家样本建立基准。</p>`;
  const sortedItems = [...(deviation.items || [])].sort((a, b) => {
    const delta = Math.abs(Number(b.delta)) - Math.abs(Number(a.delta));
    return delta || String(a.account_full || a.account).localeCompare(String(b.account_full || b.account));
  });
  const items = sortedItems.map((item) => `<li>
    <div class="rate-deviation-account"><button class="anomaly-copy" type="button" aria-label="复制账号">复制</button><strong>${escapeHtml(item.account_full || item.account)}</strong></div>
    <span>${escapeHtml(item.country)}：当前 ${Number(item.rate).toFixed(4)}，网页基准 ${Number(item.baseline).toFixed(4)}，偏差 ${Number(item.delta) > 0 ? "+" : ""}${Number(item.delta).toFixed(4)}</span>
  </li>`).join("");
  if (!deviation.count) {
    return `<div class="rate-deviation-panel rate-deviation-panel--ok">
      <div class="rate-deviation-panel__title"><span>✓</span>平均汇率偏差</div>
      <p>按 C 列国家统计后，未发现与网页国家基准汇率相差超过 ${threshold.toFixed(2)} 的账号。</p>
      ${baselineTable}
    </div>`;
  }
  return `<div class="rate-deviation-panel rate-deviation-panel--warning">
    <div class="rate-deviation-panel__title"><span>!</span>平均汇率偏差：${deviation.count} 条</div>
    <p>按 C 列国家与网页国家基准汇率比较，偏差超过 ${threshold.toFixed(2)} 的账号需要人工复核；基准只使用网页本批有效平均汇率，这项提示不会自动阻断生成。</p>
    ${baselineTable}
    <ul>${items}</ul>
  </div>`;
}

function showConfirmScreen() {
  const s = state.result.summary;
  const partial = state.forcePartial;
  const batch = state.forceBatch;
  const badge = $("confirm-state-badge");
  badge.textContent = partial ? "部分结果" : (batch ? "强制放行" : "准备生成");
  badge.className = "heading-badge" + ((partial || batch) ? " heading-badge--danger" : "");
  const rows = [["将生成文件", outputName()], ["处理日期", fmtDate(s.businessDate) || s.businessDate]];
  if (partial) rows.push(["未处理记录", "存在关键异常，生成后请人工复核"]);
  if (batch) rows.push(["批次核对", "已强制放行，生成后请人工核对"]);
  $("confirm-content").innerHTML = `
    <div class="confirm-panel${partial || batch ? " confirm-panel--partial" : ""}">
      ${rows.map(([k, v]) => `<div class="confirm-panel__row"><span>${k}</span><strong>${escapeHtml(v)}</strong></div>`).join("")}
      <div class="confirm-panel__safe">${partial || batch ? "已选择强制继续，请生成后人工复核" : "检查结果完整，可以生成"}</div>
    </div>`;
  showStep(4);
  announce("请确认生成文件");
}

async function runGenerate() {
  if (state.generating || !state.jobId) return;
  state.generating = true;
  state.generationRecovered = false;
  const btn = $("final-generate");
  btn.disabled = true;
  btn.innerHTML = '<span class="spinner spinner--light" aria-hidden="true"></span>正在生成……';
  announce("正在生成文件");
  startGenerateRecovery();
  try {
    const data = await api("/api/generate", {
      jobId: state.jobId,
      date: state.dateOverride || state.businessDate || null,
      allowPartial: state.forcePartial,
      allowBatchMismatch: state.forceBatch,
    });
    if (state.generationRecovered) return;
    if (data.kind === "ok" && data.summary && data.summary.outputName && data.summary.downloadUrl) {
      state.outputName = data.summary.outputName;
      state.downloadUrl = data.summary.downloadUrl;
      showSuccess(data.summary);
    } else if (data.kind === "site-unavailable") {
      state.result = data;
      showStep(3);
      showResult();
    } else {
      showStep(3);
      showGenerateFailure(data);
    }
  } catch (e) {
    if (!state.generationRecovered) alert(`生成失败：${e.message}`);
  } finally {
    if (!state.generationRecovered) {
      state.generating = false;
      stopGenerateRecovery();
      btn.disabled = false;
      btn.textContent = "确认生成";
    }
  }
}

function stopGenerateRecovery() {
  if (generationRecoveryTimer) clearInterval(generationRecoveryTimer);
  generationRecoveryTimer = null;
}

function startGenerateRecovery() {
  stopGenerateRecovery();
  generationRecoveryTimer = setInterval(async () => {
    if (!state.generating || !state.jobId) { stopGenerateRecovery(); return; }
    try {
      const meta = await api(`/api/job/${encodeURIComponent(state.jobId)}`);
      if (meta.state !== "generated" || !meta.outputName || !meta.downloadUrl) return;
      state.generationRecovered = true;
      state.generating = false;
      state.outputName = meta.outputName;
      state.downloadUrl = meta.downloadUrl;
      stopGenerateRecovery();
      const btn = $("final-generate");
      btn.disabled = false;
      btn.textContent = "确认生成";
      showSuccess((state.result && state.result.summary) || {});
      announce("已检测到生成文件");
    } catch (_) {
      // 原始生成请求仍在运行时，状态接口短暂失败不打断生成。
    }
  }, 3000);
}

function showGenerateFailure(data) {
  const content = $("result-content");
  const badge = $("result-state-badge");
  badge.textContent = "生成被阻断";
  badge.className = "heading-badge heading-badge--danger";
  $("confirm-generate").hidden = true;
  $("ignore-error").hidden = true;
  const s = data.summary || {};
  const anomalyHtml = s.anomalyCounts && Object.keys(s.anomalyCounts).length
    ? `<ul class="anomaly-list">${anomalyLines(s.anomalyCounts, s.anomalyDetails)}</ul>` : "";
  content.innerHTML = `
    <div class="status-card error">
      <h3 class="status-card__title"><span class="status-card__mark">!</span>未能生成文件</h3>
      <p>${escapeHtml(data.message || s.applyError || "安全规则阻止了本次生成，原始文件未被修改。")}</p>
      ${anomalyHtml}
    </div>
    ${batchLine(s)}`;
  announce("生成被阻断");
}

function showSuccess(s) {
  const partial = state.forcePartial || state.forceBatch || s.forcedRelease;
  const anomalyHtml = s.anomalyCounts && Object.keys(s.anomalyCounts).length
    ? `<div class="status-card error"><p class="section-kicker section-kicker--danger">异常明细（请人工复核）</p><ul class="anomaly-list">${anomalyLines(s.anomalyCounts, s.anomalyDetails)}</ul></div>` : "";
  $("success-content").innerHTML = `
    <div class="success-file">
      <div class="success-file__icon" aria-hidden="true">✓</div>
      <div><strong>${escapeHtml(state.outputName)}</strong><span>${partial ? "这是部分/强制放行的结果，请人工复核后再使用。" : "原始文件未被修改，可以继续使用。"}</span></div>
    </div>${anomalyHtml}${rateDeviationHtml(s)}`;
  showStep(5);
  announce("文件生成成功");
}

/* ---------------- 事件绑定 ---------------- */

$("use-sample").addEventListener("click", () => uploadFile(null, true));
$("choose-file").addEventListener("click", () => $("file-input").click());
$("drop-zone").addEventListener("click", (event) => {
  if (!event.target.closest("button")) $("file-input").click();
});
$("drop-zone").addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    $("file-input").click();
  }
});
$("file-input").addEventListener("change", (event) => uploadFile(event.target.files && event.target.files[0]));
["dragenter", "dragover"].forEach((type) => $("drop-zone").addEventListener(type, (event) => {
  event.preventDefault();
  $("drop-zone").classList.add("is-dragging");
}));
["dragleave", "drop"].forEach((type) => $("drop-zone").addEventListener(type, (event) => {
  event.preventDefault();
  $("drop-zone").classList.remove("is-dragging");
}));
$("drop-zone").addEventListener("drop", (event) => {
  const file = event.dataTransfer.files && event.dataTransfer.files[0];
  if (file) uploadFile(file);
});
$("date-override").addEventListener("change", (event) => {
  state.dateOverride = event.target.value || "";
  renderCheckScreen();
});
$("to-check").addEventListener("click", () => {
  renderCheckScreen();
  showStep(2);
  announce("进入自动检查");
});
$("back-to-file").addEventListener("click", () => { showStep(1); announce("返回上传附件"); });
$("start-check").addEventListener("click", runCheck);
$("back-to-check").addEventListener("click", () => { showStep(2); announce("返回自动检查"); });

async function copyToClipboard(text, btn) {
  try { await navigator.clipboard.writeText(text); }
  catch {
    const ta = document.createElement("textarea");
    ta.value = text; ta.style.position = "fixed"; ta.style.opacity = "0";
    document.body.appendChild(ta); ta.select(); document.execCommand("copy"); ta.remove();
  }
  btn.textContent = "已复制";
  setTimeout(() => { btn.textContent = "复制"; }, 1500);
}

document.addEventListener("click", (event) => {
  const toggle = event.target.closest(".anomaly-toggle");
  if (toggle) {
    const panel = toggle.closest("li").querySelector(".anomaly-detail__panel");
    const open = panel.hidden;
    panel.hidden = !open;
    toggle.setAttribute("aria-expanded", String(open));
    toggle.textContent = open ? "查看详情 ▴" : "查看详情 ▾";
    return;
  }
  const copy = event.target.closest(".anomaly-copy");
  if (copy) {
    const code = copy.closest("li").querySelector("code");
    copyToClipboard(code ? code.textContent.trim() : "", copy);
  }
});

$("confirm-generate").addEventListener("click", () => {
  state.forcePartial = false;
  state.forceBatch = false;
  showConfirmScreen();
});
$("ignore-error").addEventListener("click", () => {
  const s = state.result && state.result.summary;
  if (s && s.criticalAnomalies > 0) {
    const batchMismatch = Boolean(s.batchCheck && s.batchCheck.startsWith("MISMATCH"));
    state.forcePartial = true;
    state.forceBatch = batchMismatch;
    showConfirmScreen();
  } else {
    showDangerConfirm("batch");
  }
});
$("risk-check").addEventListener("change", (event) => {
  $("danger-continue").disabled = !event.target.checked;
});
$("danger-continue").addEventListener("click", (event) => {
  event.preventDefault();
  const mode = $("danger-dialog").dataset.mode;
  state.forcePartial = mode === "partial";
  state.forceBatch = mode === "batch";
  $("danger-dialog").close();
  showConfirmScreen();
});
$("cancel-confirm").addEventListener("click", () => {
  state.forcePartial = false;
  state.forceBatch = false;
  showStep(3);
  showResult();
  announce("返回检查结果");
});
$("final-generate").addEventListener("click", runGenerate);
$("download-output").addEventListener("click", () => {
  if (state.downloadUrl) window.location.href = state.downloadUrl;
});
$("restart").addEventListener("click", () => {
  state.demo = false;
  $("date-override").disabled = false;
  state.jobId = "";
  state.fileName = "";
  state.fileSize = 0;
  state.businessDate = "";
  state.dateOverride = "";
  state.result = null;
  state.forcePartial = false;
  state.forceBatch = false;
  state.outputName = "";
  state.downloadUrl = "";
  $("date-override").value = "";
  $("upload-status").textContent = "";
  renderFileCard();
  showStep(1);
  announce("已重新开始");
});
$("save-login").addEventListener("click", async (event) => {
  event.preventDefault();
  const username = $("login-user").value.trim();
  const password = $("login-password").value;
  if (!username || !password) { alert("用户名和密码都需要填写"); return; }
  try {
    await api("/api/credentials", { username, password });
    $("login-dialog").close();
    $("login-password").value = "";
    showStep(2);
    runCheck();
  } catch (e) { alert(`保存失败：${e.message}`); }
});

resetProgress();
renderFileCard();
showStep(1);
