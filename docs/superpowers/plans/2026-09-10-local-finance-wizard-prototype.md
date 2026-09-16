# 本机财务同步向导静态原型 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 制作一个面向低电脑经验财务人员的本机静态网页原型，完整展示“选择文件 → 自动检查 → 查看结果 → 安全确认 → 生成成功”的向导流程，但不连接真实网站、Python、Excel 或 WPS。

**Architecture:** 使用原生 HTML、CSS、JavaScript，不引入构建工具或第三方依赖。页面采用单页状态机：`idle → file-selected → checking → result-ok/result-error/login-failed → confirm → success`；所有数据都是明确标注的演示数据，界面只模拟状态转换。

**Tech Stack:** HTML5、CSS3、原生 JavaScript、Python `http.server`（本地预览）、pytest + Python 标准库 HTML 检查。

## Global Constraints

- 只创建或修改 `/Users/sw/Desktop/整理金额及汇率/prototype/` 和 `tests/test_prototype_static.py`，不修改 `card_audit_sync/`、任何 `.xlsx`、`reports/` 或 `backups/`。
- 原型不发起网络请求，不读取真实文件内容，不登录网站，不保存账号密码，不调用 WPS 云文档。
- 页面必须显示“演示数据，不会修改真实文件”提示。
- 正常状态不显示用户名和密码输入框，只显示“网站连接：已配置”。
- 登录失败演示状态才显示修改登录信息弹窗；弹窗中的账号密码必须是空的演示输入框，不得预填真实凭据。
- 关键异常默认禁止生成；“忽略异常，继续生成”必须经过二次确认。
- 日期默认从演示文件名 `收卡记录表-9.10.xlsx` 显示为 `2026 年 9 月 9 日`，高级设置可展示手动日期字段，但不执行真实日期计算。
- 当前目录不是 Git 仓库，完成后不执行 commit；用测试输出、文件清单和浏览器验收结果作为交付证据。

## File Map

- Create: `/Users/sw/Desktop/整理金额及汇率/prototype/index.html` — 页面语义结构、步骤容器、演示状态选择器、对话框。
- Create: `/Users/sw/Desktop/整理金额及汇率/prototype/styles.css` — 视觉变量、布局、按钮、状态卡、响应式规则。
- Create: `/Users/sw/Desktop/整理金额及汇率/prototype/app.js` — 前端演示状态机、文件名显示、状态切换、弹窗和渲染。
- Create: `/Users/sw/Desktop/整理金额及汇率/tests/test_prototype_static.py` — 不启动网络的静态结构和安全文案测试。

---

### Task 1: 创建静态原型页面骨架与视觉基础

**Files:**
- Create: `prototype/index.html`
- Create: `prototype/styles.css`
- Test: `tests/test_prototype_static.py`

**Interfaces:**
- `index.html` 提供固定 ID：`app`、`stepper`、`screen-file`、`screen-check`、`screen-result`、`screen-confirm`、`screen-success`、`demo-scenario`、`live-status`、`login-dialog`、`danger-dialog`。
- `styles.css` 提供类：`.app-shell`、`.wizard-card`、`.stepper`、`.primary-button`、`.secondary-button`、`.danger-button`、`.status-card`、`.metric-grid`、`.dialog-backdrop`。
- 后续 JavaScript 只通过这些稳定 ID 和类名操作 DOM。

- [ ] **Step 1: 写静态结构测试**

```python
from pathlib import Path

ROOT = Path(__file__).parents[1]
HTML = ROOT / "prototype" / "index.html"


def test_prototype_has_required_screens_and_safety_copy():
    text = HTML.read_text(encoding="utf-8")
    for marker in (
        'id="app"', 'id="screen-file"', 'id="screen-check"',
        'id="screen-result"', 'id="screen-confirm"', 'id="screen-success"',
        'id="login-dialog"', 'id="danger-dialog"',
        "演示数据，不会修改真实文件", "原始文件不会被修改",
    ):
        assert marker in text


def test_prototype_does_not_contain_real_credentials_or_network_code():
    text = HTML.read_text(encoding="utf-8").lower()
    assert "123456" not in text
    assert "finance.airushan.pro" not in text
    assert "fetch(" not in text
    assert "xmlhttprequest" not in text
```

- [ ] **Step 2: 运行测试确认失败**

Run:

```bash
python3 -m pytest -q tests/test_prototype_static.py
```

Expected: FAIL because `prototype/index.html` does not exist yet.

- [ ] **Step 3: 创建最小 HTML 骨架**

```html
<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>收卡记录同步助手（演示）</title>
  <link rel="stylesheet" href="./styles.css">
</head>
<body>
  <main id="app" class="app-shell">
    <div class="demo-banner">演示数据，不会修改真实文件</div>
    <header class="hero">
      <p class="eyebrow">本机财务工具</p>
      <h1>收卡记录同步助手</h1>
      <p class="subtitle">跟着 4 个步骤完成今天的本地检查。</p>
    </header>

    <nav id="stepper" class="stepper" aria-label="操作步骤">
      <div data-step="1" class="step is-active"><span>1</span><strong>选择表格</strong></div>
      <div data-step="2" class="step"><span>2</span><strong>自动检查</strong></div>
      <div data-step="3" class="step"><span>3</span><strong>查看结果</strong></div>
      <div data-step="4" class="step"><span>4</span><strong>生成文件</strong></div>
    </nav>

    <section id="screen-file" class="wizard-card screen is-visible" aria-labelledby="file-title">
      <p class="section-kicker">第 1 步 / 共 4 步</p>
      <h2 id="file-title">选择今天从 WPS 导出的表格</h2>
      <p class="helper">请选择原始导出文件，不要选择已经生成过的“已同步”文件。</p>
      <button id="choose-file" class="primary-button" type="button">选择 Excel 文件</button>
      <input id="file-input" type="file" accept=".xlsx" hidden>
      <div id="file-card" class="file-card is-hidden" aria-live="polite"></div>
      <details class="advanced-settings">
        <summary>高级设置</summary>
        <label for="manual-date">手动处理日期（演示）</label>
        <input id="manual-date" type="date" value="2026-09-09">
      </details>
    </section>

    <section id="screen-check" class="wizard-card screen" aria-labelledby="check-title" hidden>
      <p class="section-kicker">第 2 步 / 共 4 步</p>
      <h2 id="check-title">自动检查数据</h2>
      <p class="helper">系统会读取网站数据并和表格账号进行匹配。</p>
      <div class="configured-connection"><span class="dot"></span>网站连接：已配置</div>
      <div id="check-progress" class="progress-panel" aria-live="polite"></div>
      <button id="start-check" class="primary-button" type="button">开始检查</button>
      <button id="back-to-file" class="text-button" type="button">返回选择文件</button>
    </section>

    <section id="screen-result" class="wizard-card screen" aria-labelledby="result-title" hidden>
      <p class="section-kicker">第 3 步 / 共 4 步</p>
      <h2 id="result-title">查看检查结果</h2>
      <div id="result-content"></div>
      <div class="action-row">
        <button id="back-to-check" class="secondary-button" type="button">返回检查</button>
        <button id="confirm-generate" class="primary-button" type="button">确认并生成文件</button>
        <button id="ignore-error" class="danger-button" type="button" hidden>忽略异常，继续生成</button>
      </div>
    </section>

    <section id="screen-confirm" class="wizard-card screen" aria-labelledby="confirm-title" hidden>
      <p class="section-kicker">第 4 步 / 共 4 步</p>
      <h2 id="confirm-title">生成前确认</h2>
      <div id="confirm-content"></div>
      <div class="action-row">
        <button id="cancel-confirm" class="secondary-button" type="button">返回</button>
        <button id="final-generate" class="primary-button" type="button">确认生成</button>
      </div>
    </section>

    <section id="screen-success" class="wizard-card screen" aria-labelledby="success-title" hidden>
      <p class="section-kicker">已完成</p>
      <h2 id="success-title">文件生成成功</h2>
      <div id="success-content"></div>
      <button id="restart" class="primary-button" type="button">重新开始</button>
    </section>

    <section class="demo-controls" aria-label="演示状态">
      <label for="demo-scenario">演示状态</label>
      <select id="demo-scenario">
        <option value="normal">正常检查</option>
        <option value="error">有关键异常</option>
        <option value="login-failed">登录失败</option>
      </select>
      <span id="live-status" class="sr-only" aria-live="polite"></span>
    </section>

    <dialog id="login-dialog" class="dialog">
      <form method="dialog" id="login-form">
        <h2>修改网站登录信息</h2>
        <p>本原型只展示界面，不会保存或发送真实账号。</p>
        <label>用户名<input id="login-user" type="text" autocomplete="off"></label>
        <label>密码<input id="login-password" type="password" autocomplete="off"></label>
        <div class="action-row"><button value="cancel" class="secondary-button">取消</button><button id="save-login" value="default" class="primary-button">保存并重新尝试</button></div>
      </form>
    </dialog>

    <dialog id="danger-dialog" class="dialog">
      <form method="dialog" id="danger-form">
        <h2>请再次确认</h2>
        <p>当前文件可能不完整。继续后请人工检查生成的文件。</p>
        <label class="confirm-check"><input id="risk-check" type="checkbox"> 我已了解风险，仍要生成</label>
        <div class="action-row"><button value="cancel" class="secondary-button">返回</button><button id="danger-continue" value="default" class="danger-button" disabled>继续生成</button></div>
      </form>
    </dialog>
  </main>
  <script src="./app.js" defer></script>
</body>
</html>
```

- [ ] **Step 4: 创建基础 CSS**

```css
:root { color-scheme: light; --ink:#17324d; --muted:#6c8094; --surface:#fff; --canvas:#edf4f8; --line:#d7e3eb; --brand:#147d78; --brand-dark:#0e5d5a; --danger:#bd4d46; --success:#16805b; --shadow:0 18px 50px rgba(27,58,85,.12); }
* { box-sizing:border-box; }
body { margin:0; min-width:320px; background:linear-gradient(135deg,#eaf3f7,#f7fafb); color:var(--ink); font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif; }
button,input,select { font:inherit; }
.app-shell { width:min(960px,calc(100% - 32px)); margin:0 auto; padding:28px 0 48px; }
.demo-banner { padding:10px 14px; border:1px solid #f0d6a4; border-radius:12px; background:#fff8e9; color:#875d1d; font-size:14px; }
.hero { padding:28px 4px 22px; } .eyebrow,.section-kicker { margin:0 0 8px; color:var(--brand); font-size:13px; font-weight:700; letter-spacing:.08em; } h1,h2,h3,p { margin-top:0; } h1 { margin-bottom:8px; font-size:clamp(30px,5vw,46px); } h2 { margin-bottom:10px; font-size:28px; } .subtitle,.helper { color:var(--muted); line-height:1.65; }
.stepper { display:grid; grid-template-columns:repeat(4,1fr); gap:10px; margin-bottom:18px; } .step { display:flex; align-items:center; gap:8px; color:#91a2b2; font-size:14px; } .step span { display:grid; place-items:center; width:30px; height:30px; border-radius:50%; background:#dce7ed; font-weight:700; } .step.is-active,.step.is-done { color:var(--brand-dark); } .step.is-active span,.step.is-done span { background:var(--brand); color:white; }
.wizard-card { padding:30px; border:1px solid rgba(215,227,235,.9); border-radius:22px; background:rgba(255,255,255,.94); box-shadow:var(--shadow); } .screen[hidden] { display:none; }
.primary-button,.secondary-button,.danger-button,.text-button { border:0; border-radius:12px; padding:13px 18px; cursor:pointer; font-weight:700; } .primary-button { background:var(--brand); color:#fff; } .primary-button:hover { background:var(--brand-dark); } .secondary-button { background:#edf3f6; color:var(--ink); } .danger-button { background:var(--danger); color:#fff; } .danger-button:disabled { opacity:.45; cursor:not-allowed; } .text-button { padding-left:0; background:transparent; color:var(--brand-dark); }
.action-row { display:flex; flex-wrap:wrap; gap:10px; margin-top:24px; } .file-card,.progress-panel,.status-card,.configured-connection { margin-top:20px; padding:18px; border:1px solid var(--line); border-radius:15px; background:#f8fbfc; } .status-card.success { border-color:#bfe5d1; background:#effaf4; } .status-card.error { border-color:#efc3c0; background:#fff3f2; } .metric-grid { display:grid; grid-template-columns:repeat(3,1fr); gap:12px; margin-top:16px; } .metric { padding:16px; border-radius:14px; background:#f5f9fb; } .metric strong { display:block; font-size:28px; } .metric span { color:var(--muted); font-size:13px; }
.advanced-settings { margin-top:22px; color:var(--muted); } .advanced-settings label,.dialog label { display:grid; gap:6px; margin-top:14px; color:var(--ink); font-weight:600; } input,select { width:100%; padding:11px 12px; border:1px solid var(--line); border-radius:10px; background:#fff; color:var(--ink); } .configured-connection { color:var(--success); font-weight:700; } .dot { display:inline-block; width:9px; height:9px; margin-right:7px; border-radius:50%; background:var(--success); }
.demo-controls { display:flex; align-items:center; gap:10px; margin-top:16px; color:var(--muted); font-size:13px; } .demo-controls select { width:auto; min-width:150px; padding:7px 10px; } .dialog { width:min(440px,calc(100% - 32px)); border:0; border-radius:18px; padding:26px; color:var(--ink); box-shadow:var(--shadow); } .dialog::backdrop { background:rgba(17,42,63,.35); } .confirm-check { display:flex !important; grid-template-columns:none !important; align-items:center; gap:8px; } .confirm-check input { width:auto; }
.sr-only { position:absolute; width:1px; height:1px; padding:0; margin:-1px; overflow:hidden; clip:rect(0,0,0,0); white-space:nowrap; border:0; }
@media (max-width:680px) { .app-shell { width:min(100% - 20px,960px); padding-top:12px; } .wizard-card { padding:22px; border-radius:16px; } .stepper { gap:5px; } .step strong { display:none; } .metric-grid { grid-template-columns:1fr; } .action-row > button { width:100%; } }
```

- [ ] **Step 5: 运行静态测试确认通过**

Run:

```bash
python3 -m pytest -q tests/test_prototype_static.py
```

Expected: PASS。

---

### Task 2: 实现向导状态机与正常流程

**Files:**
- Modify: `prototype/app.js`
- Test: `tests/test_prototype_static.py`

**Interfaces:**
- State object：

```js
const state = {
  step: 1,
  scenario: "normal",
  fileName: "",
  businessDate: "2026年9月9日",
  checked: false,
  criticalCount: 0,
  partial: false
};
```

- Functions：`setState(patch)`、`render()`、`showStep(step)`、`inferDemoDate(fileName)`、`runDemoCheck()`、`showResult()`。

- [ ] **Step 1: 写状态机测试要求**

测试文件中检查 `app.js` 包含：

```python
js = (ROOT / "prototype" / "app.js").read_text(encoding="utf-8")
for marker in ("const state", "setState", "render", "runDemoCheck", "inferDemoDate"):
    assert marker in js
assert "fetch(" not in js
assert "XMLHttpRequest" not in js
```

- [ ] **Step 2: 实现文件选择与日期展示**

```js
const state = { step: 1, scenario: "normal", fileName: "", businessDate: "2026年9月9日", checked: false, criticalCount: 0, partial: false };
const $ = (id) => document.getElementById(id);

function setState(patch) { Object.assign(state, patch); render(); }
function inferDemoDate(fileName) {
  const match = fileName.match(/收卡记录表[-_](\d{1,2})\.(\d{1,2})/);
  return match ? `文件日期 ${match[1]}月${match[2]}日 → 处理前一天的数据` : "请在高级设置中确认日期";
}
function showStep(step) {
  state.step = step;
  document.querySelectorAll(".screen").forEach((el) => { el.hidden = true; el.classList.remove("is-visible"); });
  const target = $(step === 1 ? "screen-file" : step === 2 ? "screen-check" : step === 3 ? "screen-result" : step === 4 ? "screen-confirm" : "screen-success");
  target.hidden = false; target.classList.add("is-visible");
  document.querySelectorAll(".step").forEach((el) => { const n = Number(el.dataset.step); el.classList.toggle("is-active", n === step); el.classList.toggle("is-done", n < step); });
}
```

- [ ] **Step 3: 实现正常检查模拟数据**

```js
function runDemoCheck() {
  setState({ checked: false });
  const progress = $("check-progress");
  progress.innerHTML = ["正在连接财务网站……", "正在读取加卡审计……", "正在匹配 Excel 中的账号……", "正在计算平均汇率……"]
    .map((text) => `<p>✓ ${text}</p>`).join("");
  setState({ checked: true });
  showStep(3);
  showResult();
}

function normalMetrics() {
  return `<div class="status-card success"><h3>检查完成，可以生成文件</h3><div class="metric-grid">
    <div class="metric"><strong>68</strong><span>网站记录</span></div>
    <div class="metric"><strong>68</strong><span>成功匹配</span></div>
    <div class="metric"><strong>68</strong><span>将更新 G 列</span></div>
    <div class="metric"><strong>7</strong><span>更新 I 公式</span></div>
    <div class="metric"><strong>61</strong><span>保留原汇率</span></div>
    <div class="metric"><strong>0</strong><span>关键异常</span></div>
  </div></div>`;
}
```

- [ ] **Step 4: 运行浏览器前的静态测试**

Run:

```bash
python3 -m pytest -q tests/test_prototype_static.py
```

Expected: PASS。

---

### Task 3: 实现异常、登录失败与二次确认状态

**Files:**
- Modify: `prototype/app.js`
- Modify: `prototype/index.html` only if a missing label is needed
- Test: `tests/test_prototype_static.py`

**Interfaces:**
- `showResult()` 根据 `state.scenario` 渲染 `normal`、`error`、`login-failed`。
- `showDangerConfirm()` 打开 `danger-dialog`，只有 `risk-check` 勾选后启用 `danger-continue`。
- `showLoginDialog()` 打开 `login-dialog`；不写入真实凭据。

- [ ] **Step 1: 写状态覆盖测试**

```python
html = (ROOT / "prototype" / "index.html").read_text(encoding="utf-8")
js = (ROOT / "prototype" / "app.js").read_text(encoding="utf-8")
assert "忽略异常，继续生成" in html
assert "我已了解风险，继续生成" in html
assert "login-dialog" in html and "login-password" in html
for marker in ("login-failed", "danger-dialog", "risk-check", "allow-partial"):
    assert marker in html + js
```

- [ ] **Step 2: 实现异常结果**

```js
function errorMetrics() {
  return `<div class="status-card error"><h3>暂时不能生成文件</h3>
    <p>发现 <strong>5 个账号</strong>没有在 Excel 的“专加”或“代加”A列中找到。</p>
    <p>请先检查账号是否已经添加到表格。</p></div>`;
}
function showResult() {
  const result = $("result-content");
  const ignore = $("ignore-error");
  if (state.scenario === "error") { result.innerHTML = errorMetrics(); ignore.hidden = false; $("confirm-generate").hidden = true; }
  else if (state.scenario === "login-failed") { result.innerHTML = `<div class="status-card error"><h3>网站连接失败</h3><p>请检查网络或修改登录信息。</p><button id="open-login" class="secondary-button" type="button">修改登录信息</button></div>`; ignore.hidden = true; $("confirm-generate").hidden = true; $("open-login").onclick = () => $("login-dialog").showModal(); }
  else { result.innerHTML = normalMetrics(); ignore.hidden = true; $("confirm-generate").hidden = false; }
}
```

- [ ] **Step 3: 实现二次确认**

```js
function showDangerConfirm() { $("danger-dialog").showModal(); }
$("risk-check").addEventListener("change", (event) => { $("danger-continue").disabled = !event.target.checked; });
$("danger-continue").addEventListener("click", () => { state.partial = true; $("danger-dialog").close(); showStep(4); });
```

- [ ] **Step 4: 实现成功状态**

```js
function showSuccess() {
  $("success-content").innerHTML = `<div class="status-card success"><h3>文件生成成功</h3><p>收卡记录表-9.10-已同步.xlsx</p><p>原始文件未被修改。</p></div>`;
  showStep(5);
}
```

- [ ] **Step 5: 运行测试确认状态文案和安全限制存在**

Run:

```bash
python3 -m pytest -q tests/test_prototype_static.py
```

Expected: PASS。

---

### Task 4: 本地浏览器验收与交付说明

**Files:**
- Modify: `prototype/README.md` (create if needed)
- Test: `tests/test_prototype_static.py`

**Interfaces:**
- Static preview command：

```bash
python3 -m http.server 4173 --directory prototype
```

- Browser URL：`http://127.0.0.1:4173/`

- [ ] **Step 1: 创建原型使用说明**

`prototype/README.md` 必须明确：

```markdown
# 静态原型

这是界面演示，不连接真实网站、Excel、Python 或 WPS。
页面中的 68、5、7 等数字是演示数据。

启动：
python3 -m http.server 4173 --directory prototype

打开：
http://127.0.0.1:4173/
```

- [ ] **Step 2: 运行静态测试**

Run:

```bash
python3 -m pytest -q tests/test_prototype_static.py
```

Expected: PASS。

- [ ] **Step 3: 启动本地预览并进行浏览器检查**

Run:

```bash
python3 -m http.server 4173 --directory prototype
```

检查以下状态：

1. 初始页面只显示第 1 步；
2. 选择演示文件后显示文件名和处理日期；
3. 正常状态可走到“确认并生成文件”；
4. 异常状态不能直接生成；
5. 勾选风险确认前“继续生成”按钮禁用；
6. 登录失败状态能打开修改登录信息弹窗；
7. 页面显示“演示数据，不会修改真实文件”；
8. 1280px 桌面窗口和窄窗口不出现横向溢出。

- [ ] **Step 4: 完成前检查**

Run:

```bash
grep -RIn -E '123456|finance\.airushan\.pro|fetch\(|XMLHttpRequest|card_audit_sync' prototype || true
find prototype -type f -maxdepth 2 -print | sort
```

Expected：不出现真实密码、真实网站地址、网络请求或 Python 入口引用。

## Self-review

- Spec coverage：Task 1 覆盖页面骨架和视觉方向；Task 2 覆盖文件/日期/正常检查；Task 3 覆盖异常、登录失败、二次确认和成功状态；Task 4 覆盖说明和浏览器验收。
- Placeholder scan：计划不使用 TODO、TBD 或未定义接口；演示数字均明确标注为演示数据。
- Type/ID consistency：所有状态函数使用 `state` 对象；HTML ID 与 JavaScript 选择器在任务中保持一致。
- Scope：不修改现有同步脚本和业务工作簿，不接入云端。
