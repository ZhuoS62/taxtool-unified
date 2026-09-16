"""正式版本机网页：结构、安全边界与 API 接线静态检查。"""
from pathlib import Path

ROOT = Path(__file__).parents[1]
HTML = ROOT / "prototype" / "index.html"
CSS = ROOT / "prototype" / "styles.css"
JS = ROOT / "prototype" / "app.js"


def test_has_required_screens_and_safety_copy():
    text = HTML.read_text(encoding="utf-8")
    for marker in (
        'id="app"', 'id="screen-file"', 'id="screen-check"',
        'id="screen-result"', 'id="screen-confirm"', 'id="screen-success"',
        'id="login-dialog"', 'id="danger-dialog"',
        "服务器运行 · 附件临时处理 · 原始文件不会被修改", "原始文件不会被修改",
        "收卡记录同步助手-V1.0.1", "app-version" ,
    ):
        assert marker in text


def test_has_top_left_home_link():
    text = HTML.read_text(encoding="utf-8")
    assert '<a class="back-home-button" href="https://taxtool.top">← 返回主页</a>' in text
    css = CSS.read_text(encoding="utf-8")
    assert ".back-home-button" in css


def test_no_demo_controls_left():
    text = (HTML.read_text(encoding="utf-8") + JS.read_text(encoding="utf-8")).lower()
    for removed in ("demo-scenario", "use-demo-file", "演示状态", "演示数据", "runDemoCheck"):
        assert removed not in text


def test_no_real_credentials_or_external_network():
    text = "\n".join(p.read_text(encoding="utf-8") for p in (HTML, CSS, JS)).lower()
    assert "123456" not in text
    assert "finance.airushan.pro" not in text  # 真实地址只能出现在 Python 端
    assert "xmlhttprequest" not in text


def test_api_wiring_matches_server_routes():
    js = JS.read_text(encoding="utf-8")
    for route in ("/api/upload", "/api/check", "/api/generate", "/api/credentials"):
        assert route in js
    assert "FormData" in js
    assert "downloadUrl" in js
    assert "startGenerateRecovery" in js


def test_accessible_controls_and_responsive_css():
    html = HTML.read_text(encoding="utf-8")
    css = CSS.read_text(encoding="utf-8")
    for marker in (
        'aria-label="操作步骤"', 'aria-live="polite"',
        'id="risk-check"', 'id="danger-continue"', 'id="file-input"',
        'accept=".xlsx', 'role="button"',
    ):
        assert marker in html
    assert "@media (max-width:680px)" in css
    assert ".sr-only" in css
    assert ".drop-zone" in css
    assert ".upload-status" in css
    assert ".rate-baseline-table" in css


def test_business_labels_and_anomaly_detail_ui():
    html = HTML.read_text(encoding="utf-8")
    js = JS.read_text(encoding="utf-8")
    assert "总 · 网站记录" in js
    assert "对 · 正常处理" in js
    assert "错 · 关键异常" in js
    assert "查看详情" in js
    assert "anomalyDetails" in js
    assert "平均汇率偏差" in js
    assert "rateDeviation" in js
    assert "rate-baseline-table" in js
    assert "anomaly-copy" in js
    assert "ANOMALY_DISPLAY_PRIORITY" in js
    assert "source_rate_zero_recalculate_i" in js
    assert "下载检查报告" not in js
    assert "查看检查报告" not in js
    assert "下载文件" in html
    assert "再次处理" in html
    confirm_start = js.index("function showConfirmScreen")
    generate_start = js.index("async function runGenerate", confirm_start)
    assert "rateDeviationHtml(s)" not in js[confirm_start:generate_start]
    success_start = js.index("function showSuccess")
    assert "rateDeviationHtml(s)" in js[success_start:]


def test_arbitrary_filename_and_combined_force_are_wired_in_frontend():
    html = HTML.read_text(encoding="utf-8")
    js = JS.read_text(encoding="utf-8")
    assert "文件名没有日期时，默认使用上传当天的前一天" in html
    assert js.count("state.dateOverride || state.businessDate || null") >= 2
    assert "state.forceBatch = batchMismatch" in js
    assert "data.summary" in js and "anomalyLines" in js and "batchLine" in js
    assert "网页国家基准汇率" in js


def test_forced_paths_have_double_confirmation():
    js = JS.read_text(encoding="utf-8")
    # 忽略异常 / 批次强制 都必须先经过勾选确认的危险弹窗
    assert "showDangerConfirm" in js
    assert "danger-continue" in js
    assert "forcePartial" in js and "forceBatch" in js
