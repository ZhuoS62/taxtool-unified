"use strict";
const $ = (id) => document.getElementById(id);
const escapeHtml = (value) => String(value).replace(/[&<>'"]/g, (c) => ({"&":"&amp;","<":"&lt;",">":"&gt;","'":"&#39;",'"':"&quot;"}[c]));
const fmtBytes = (n) => n < 1024 * 1024 ? `${Math.max(1, Math.ceil(n / 1024))} KB` : `${(n / 1024 / 1024).toFixed(1)} MB`;
const state = { files: [], batch: "", polling: false, downloadUrl: "", progressDisplay: 0, progressTarget: 0, progressFrame: null, progressTicker: null, progressStartedAt: 0 };
function setDownloadState(ready) {
  const button = $("tax-download");
  button.disabled = !ready;
  button.classList.toggle("primary-button", ready);
  button.classList.toggle("secondary-button", !ready);
}
function renderFiles() {
  const list = $("tax-file-list");
  list.innerHTML = state.files.length ? state.files.map((file) => `<div class="module-file"><span class="module-file__name" title="${escapeHtml(file.name)}">${escapeHtml(file.name)}</span><span class="module-file__size">${fmtBytes(file.size)}</span></div>`).join("") : '<span class="empty-file">尚未选择附件</span>';
  $("tax-submit").disabled = state.files.length === 0 || state.polling;
  $("tax-status").textContent = state.files.length ? `已选择 ${state.files.length} 个附件，可以开始识别。` : "还没有选择附件";
}
function stopProgressTicker() {
  if (state.progressTicker) clearInterval(state.progressTicker);
  state.progressTicker = null;
}
function startProgressTicker() {
  if (state.progressTicker) return;
  state.progressTicker = setInterval(() => {
    if (!state.polling) return;
    // 后端按图片回报的是离散节点；前端在运行期间平滑推进到 92%，
    // 完成响应到达后再落到 100%，避免 10% 直接跳到 100%。
    state.progressTarget = Math.min(92, Math.max(state.progressTarget, state.progressDisplay + 0.8));
  }, 350);
}
function renderProgress(job) {
  const box = $("tax-progress");
  if (!box) return;
  box.hidden = false;
  const running = job.status === "queued" || job.status === "running";
  setDownloadState(!running && Boolean(state.downloadUrl));
  if (running) {
    if (!state.progressStartedAt) state.progressStartedAt = Date.now();
    startProgressTicker();
  } else stopProgressTicker();
  const progress = Math.max(0, Math.min(100, Number(job.progress || 0)));
  state.progressTarget = Math.max(state.progressTarget, progress);
  if (!state.progressFrame) {
    const animate = () => {
      const delta = state.progressTarget - state.progressDisplay;
      if (Math.abs(delta) < 0.4) {
        state.progressDisplay = state.progressTarget;
        state.progressFrame = null;
      } else {
        state.progressDisplay += delta * 0.06;
        state.progressFrame = requestAnimationFrame(animate);
      }
      $("tax-progress-bar").style.width = `${state.progressDisplay}%`;
      $("tax-progress-percent").textContent = `${Math.round(state.progressDisplay)}%`;
    };
    state.progressFrame = requestAnimationFrame(animate);
  }
  $("tax-progress-stage").textContent = job.log || "处理中……";
  const total = Number(job.total || 0);
  const current = Number(job.current || 0);
  const serverElapsed = Number(job.elapsedSeconds || 0);
  const localElapsed = state.progressStartedAt ? Math.floor((Date.now() - state.progressStartedAt) / 1000) : 0;
  const elapsed = Math.max(serverElapsed, localElapsed);
  $("tax-progress-meta").textContent = total
    ? `已处理 ${Math.min(current, total)} / ${total} 张图片 · 已用 ${elapsed} 秒`
    : `已用 ${elapsed} 秒`;
}
function mergeFiles(existing, incoming) {
  const seen = new Set();
  return [...existing, ...incoming].filter((file) => {
    const key = `${file.name}|${file.size}|${file.lastModified}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
let sampleSelection = null;
function setFiles(files) {
  const incoming = files.filter((file) => /\.(jpg|jpeg|png|zip)$/i.test(file.name));
  if (sampleSelection && incoming.length && !incoming.includes(sampleSelection)) {
    state.files = state.files.filter(file => file !== sampleSelection);
    sampleSelection = null;
  }
  state.files = mergeFiles(state.files, incoming);
  $("use-sample").disabled = Boolean(state.files.length);
  renderFiles();
}
function bindPicker() {
  const input = $("tax-files"), button = $("tax-choose"), zone = $("tax-drop-zone");
  button.addEventListener("click", (event) => { event.stopPropagation(); input.click(); });
  input.addEventListener("change", (event) => { setFiles(Array.from(event.target.files || [])); input.value = ""; });
  zone.addEventListener("click", (event) => { if (!event.target.closest("button")) input.click(); });
  zone.addEventListener("keydown", (event) => { if (event.key === "Enter" || event.key === " ") { event.preventDefault(); input.click(); } });
  ["dragenter", "dragover"].forEach((type) => zone.addEventListener(type, (event) => { event.preventDefault(); zone.classList.add("is-dragging"); }));
  ["dragleave", "drop"].forEach((type) => zone.addEventListener(type, (event) => { event.preventDefault(); zone.classList.remove("is-dragging"); }));
  zone.addEventListener("drop", (event) => setFiles(Array.from(event.dataTransfer.files || [])));
}
async function readJson(response) { const data = await response.json().catch(() => ({})); if (!response.ok) throw new Error(data.error || `请求失败（HTTP ${response.status}）`); return data; }
function renderResult(job) {
  const box = $("tax-result");
  if (job.status === "done") {
    state.downloadUrl = job.links && job.links[0] ? job.links[0] : "";
    setDownloadState(Boolean(state.downloadUrl));
    const warnings = job.warningDetails || [];
    const warningHtml = warnings.length ? `<details class="warning-details"><summary>查看详情（${warnings.length} 条需人工核对）</summary><ul class="warning-details__list">${warnings.map((item) => `<li class="warning-details__item"><strong>${escapeHtml(item.date || "未知日期")} ${escapeHtml(item.time || "未知时间")} · 金额 ${item.amount == null ? "-" : Number(item.amount).toLocaleString("zh-CN")}</strong><small>${escapeHtml(item.source || "")} ${escapeHtml(item.message || "")}</small></li>`).join("")}</ul></details>` : "";
    box.innerHTML = `<div>${escapeHtml(job.summary || "已生成结果文件")}</div>${warningHtml}`;
    box.hidden = false;
  } else if (job.status === "failed") {
    state.downloadUrl = "";
    setDownloadState(false);
    box.innerHTML = `<p class="module-result__title" style="color:var(--danger)">处理失败</p><div>${escapeHtml(job.summary || "请检查附件后重试")}</div>`;
    box.hidden = false;
  }
}
function poll(batch) {
  state.polling = true; $("tax-submit").disabled = true;
  const timer = setInterval(async () => {
    try {
      const job = await readJson(await fetch(`/api/job/${encodeURIComponent(batch)}`, { credentials: "same-origin" }));
      $("tax-status").textContent = job.log || (job.status === "queued" ? "排队中……" : "处理中……");
      renderProgress(job);
      if (job.status !== "queued" && job.status !== "running") { clearInterval(timer); state.polling = false; renderProgress(job); renderResult(job); $("tax-submit").disabled = false; }
    } catch (error) { clearInterval(timer); state.polling = false; $("tax-status").textContent = `查询失败：${error.message}`; $("tax-submit").disabled = false; }
  }, 700);
}
$("tax-submit").addEventListener("click", async () => {
  if (!state.files.length || state.polling) return;
  const form = new FormData(); state.files.forEach((file) => form.append("files", file, file.name));
  $("tax-status").textContent = "正在上传附件，请稍候……"; $("tax-result").hidden = true;
  state.downloadUrl = "";
  setDownloadState(false);
  state.progressDisplay = 0; state.progressTarget = 0; state.progressStartedAt = Date.now(); stopProgressTicker();
  renderProgress({ status: "queued", progress: 0, log: "附件已选择，准备上传", elapsedSeconds: 0 });
  try { const data = await readJson(await fetch("/upload", { method: "POST", body: form, credentials: "same-origin" })); state.batch = data.batch; $("tax-status").textContent = "附件已上传，正在识别……"; poll(data.batch); }
  catch (error) { $("tax-status").textContent = `上传失败：${error.message}`; }
});
$("tax-download").addEventListener("click", () => {
  if (state.downloadUrl) window.location.href = state.downloadUrl;
});
bindPicker(); renderFiles(); setDownloadState(false);

async function sampleFile(url, name) {
  const response = await fetch(url);
  if (!response.ok) throw new Error("示例附件加载失败，请重试");
  return new File([await response.blob()], name);
}

$("use-sample").addEventListener("click", async () => {
  const button = $("use-sample");
  button.disabled = true;
  try {
    const file = await sampleFile("sample.png", "示例-银行截图.png");
    if (state.files.length || state.polling) return;
    sampleSelection = file;
    setFiles([file]);
  } catch (error) {
    $("tax-status").textContent = error.message;
  } finally {
    button.disabled = Boolean(state.files.length);
  }
});
