"use strict";
const state = { file: null, jobId: "", downloadUrl: "" };
const $ = (id) => document.getElementById(id);
const escapeHtml = (value) => String(value).replace(/[&<>'"]/g, (c) => ({"&":"&amp;","<":"&lt;",">":"&gt;","'":"&#39;",'"':"&quot;"}[c]));
function fmtBytes(n){return n<1024*1024?`${Math.ceil(n/1024)} KB`:`${(n/1024/1024).toFixed(1)} MB`;}
function setFile(file){
  $("use-sample").disabled = Boolean(file);
  state.file=file; $("process").disabled=!file; $("file-info").hidden=!file;
  if(file) $("file-info").innerHTML=`<div class="file-icon" aria-hidden="true">X</div><div><strong>${escapeHtml(file.name)}</strong><small>${fmtBytes(file.size)} · 等待处理</small></div>`;
}
async function processFile(){
  if(!state.file) return; const btn=$("process"); btn.disabled=true; $("status").textContent="正在处理，请稍候……";
  const form=new FormData(); form.append("file",state.file,state.file.name);
  try{
    const r=await fetch("/api/process",{method:"POST",body:form}); const d=await r.json();
    if(!r.ok) throw new Error(d.detail||"处理失败");
    state.jobId=d.jobId; state.downloadUrl=d.downloadUrl; renderSummary(d.summary); $("upload-card").hidden=true; $("result").hidden=false; $("status").textContent="";
  }catch(e){$("status").textContent=`处理失败：${e.message}`;btn.disabled=false;}
}
function renderSummary(s){
  const totals=s.totals||{};
  $("summary").innerHTML=`<div class="summary-grid"><div class="summary-item"><strong>${totals.deletedFailedRows||0}</strong><span>删除失败行</span></div><div class="summary-item"><strong>${totals.sortedSheets||0}</strong><span>按时间排序的工作表</span></div><div class="summary-item"><strong>${totals.prefixFilled||0}</strong><span>填充充值码前五位</span></div><div class="summary-item"><strong>${totals.agentFilled||0}</strong><span>填充代理</span></div></div><ul class="sheet-list">${(s.sheets||[]).map(x=>`<li><span>${escapeHtml(x.name)}</span><b>${x.skipped_reason?`跳过：${escapeHtml(x.skipped_reason)}`:`已处理 · ${x.prefix_filled} 个前缀 · ${x.agent_filled} 个代理`}</b></li>`).join("")}</ul>`;
}
$("choose-file").addEventListener("click",()=>$("file-input").click()); $("file-input").addEventListener("change",e=>setFile(e.target.files[0])); $("process").addEventListener("click",processFile);
$("drop-zone").addEventListener("click",e=>{if(!e.target.closest("button"))$("file-input").click();}); $("drop-zone").addEventListener("keydown",e=>{if(e.key==="Enter"||e.key===" "){e.preventDefault();$("file-input").click();}});
["dragenter","dragover"].forEach(t=>$("drop-zone").addEventListener(t,e=>{e.preventDefault();$("drop-zone").classList.add("is-dragging");})); ["dragleave","drop"].forEach(t=>$("drop-zone").addEventListener(t,e=>{e.preventDefault();$("drop-zone").classList.remove("is-dragging");})); $("drop-zone").addEventListener("drop",e=>setFile(e.dataTransfer.files[0]));
$("download").addEventListener("click",()=>{if(state.downloadUrl)window.location.href=state.downloadUrl;}); $("again").addEventListener("click",()=>{$("use-sample").disabled=false;state.file=null;state.jobId="";state.downloadUrl="";$("file-input").value="";$("file-info").hidden=true;$("process").disabled=true;$("result").hidden=true;$("upload-card").hidden=false;$("status").textContent="";});

async function sampleFile(url, name) {
  const response = await fetch(url);
  if (!response.ok) throw new Error("示例附件加载失败，请重试");
  return new File([await response.blob()], name);
}

$("use-sample").addEventListener("click", async () => {
  const button = $("use-sample");
  button.disabled = true;
  try {
    const file = await sampleFile("sample.xlsx", "示例-充值记录.xlsx");
    if (!state.file) setFile(file);
  } catch (error) {
    $("status").textContent = error.message;
  } finally {
    button.disabled = Boolean(state.file);
  }
});
