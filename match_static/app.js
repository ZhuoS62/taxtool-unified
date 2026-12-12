"use strict";
const $ = (id) => document.getElementById(id);
const escapeHtml = (value) => String(value).replace(/[&<>'"]/g, (c) => ({"&":"&amp;","<":"&lt;",">":"&gt;","'":"&#39;",'"':"&quot;"}[c]));
const fmtBytes = (n) => n < 1024 * 1024 ? `${Math.max(1, Math.ceil(n / 1024))} KB` : `${(n / 1024 / 1024).toFixed(1)} MB`;
const state = { xbox: null, bill: null, polling: false };
function render(kind) { const file = state[kind]; $(`match-${kind}-info`).innerHTML = file ? `<div class="module-file"><span class="module-file__name" title="${escapeHtml(file.name)}">${escapeHtml(file.name)}</span><span class="module-file__size">${fmtBytes(file.size)}</span></div>` : '<span class="empty-file">尚未选择</span>'; const ready = state.xbox && state.bill; $("match-submit").disabled = !ready || state.polling; $("match-status").textContent = ready ? "两个文件已选择，可以开始匹配。" : "请先选择两个 Excel 文件"; }
let sampleSelection = false;
function setFile(kind, file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    $("match-status").textContent = "只支持 .xlsx 格式的 Excel 文件";
    return;
  }
  if (sampleSelection) {
    state.xbox = null;
    state.bill = null;
    sampleSelection = false;
    render(kind === "xbox" ? "bill" : "xbox");
  }
  $("use-sample").disabled = true;
  state[kind] = file;
  render(kind);
}
function bind(kind) {
  const input = $(`match-${kind}`);
  const button = $(`match-${kind}-choose`);
  const drop = $(`match-${kind}-drop`);
  button.addEventListener("click", () => input.click());
  input.addEventListener("change", (event) => {
    setFile(kind, Array.from(event.target.files || [])[0]);
  });
  ["dragenter", "dragover"].forEach((type) => drop.addEventListener(type, (event) => {
    event.preventDefault();
    drop.classList.add("is-dragging");
  }));
  ["dragleave", "drop"].forEach((type) => drop.addEventListener(type, (event) => {
    event.preventDefault();
    drop.classList.remove("is-dragging");
  }));
  drop.addEventListener("drop", (event) => {
    setFile(kind, Array.from(event.dataTransfer.files || [])[0]);
  });
}
async function readJson(response) { const data = await response.json().catch(() => ({})); if (!response.ok) throw new Error(data.error || `请求失败（HTTP ${response.status}）`); return data; }
function renderResult(job) { const box = $("match-result"); if (job.status === "done") { const links = (job.links || []).map((url) => `<a href="${escapeHtml(url)}">下载 ${escapeHtml(decodeURIComponent(url.split("/").pop() || "结果文件"))}</a>`).join(""); box.innerHTML = `<p class="module-result__title">匹配完成</p><div>${escapeHtml(job.summary || "已生成结果文件")}</div>${links ? `<div>${links}</div>` : ""}`; box.hidden = false; } else if (job.status === "failed") { box.innerHTML = `<p class="module-result__title" style="color:var(--danger)">匹配失败</p><div>${escapeHtml(job.summary || "请检查文件后重试")}</div>`; box.hidden = false; } }
function poll(batch) { state.polling = true; $("match-submit").disabled = true; const timer = setInterval(async () => { try { const job = await readJson(await fetch(`/api/job/${encodeURIComponent(batch)}`, { credentials: "same-origin" })); $("match-status").textContent = job.log || (job.status === "queued" ? "排队中……" : "匹配处理中……"); if (job.status !== "queued" && job.status !== "running") { clearInterval(timer); state.polling = false; renderResult(job); $("match-submit").disabled = false; } } catch (error) { clearInterval(timer); state.polling = false; $("match-status").textContent = `查询失败：${error.message}`; $("match-submit").disabled = false; } }, 2000); }
$("match-submit").addEventListener("click", async () => { if (!state.xbox || !state.bill || state.polling) return; const form = new FormData(); form.append("xbox", state.xbox, state.xbox.name); form.append("bill", state.bill, state.bill.name); $("match-status").textContent = "正在上传两个文件，请稍候……"; $("match-result").hidden = true; try { const data = await readJson(await fetch("/upload_match", { method: "POST", body: form, credentials: "same-origin" })); $("match-status").textContent = "文件已上传，正在匹配……"; poll(data.batch); } catch (error) { $("match-status").textContent = `上传失败：${error.message}`; } });
bind("xbox"); bind("bill"); render("xbox"); render("bill");

async function sampleFile(url, name) {
  const response = await fetch(url);
  if (!response.ok) throw new Error("示例附件加载失败，请重试");
  return new File([await response.blob()], name);
}

$("use-sample").addEventListener("click", async () => {
  const button = $("use-sample");
  button.disabled = true;
  try {
    const [xbox, bill] = await Promise.all([
      sampleFile("sample-account.xlsx", "示例-XboxAccount.xlsx"),
      sampleFile("sample-bill.xlsx", "示例-账单.xlsx"),
    ]);
    if (state.xbox || state.bill || state.polling) return;
    setFile("xbox", xbox);
    setFile("bill", bill);
    sampleSelection = true;
  } catch (error) {
    $("match-status").textContent = error.message;
  } finally {
    button.disabled = Boolean(state.xbox || state.bill);
  }
});
