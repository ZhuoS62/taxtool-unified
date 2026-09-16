from pathlib import Path

ROOT = Path(__file__).parents[1]
HTML = ROOT / "portal" / "index.html"
CSS = ROOT / "portal" / "styles.css"
JS = ROOT / "portal" / "app.js"
SERVER = ROOT / "portal_server.py"
SERVICE = ROOT / "deploy" / "taxtool-portal.service"


def test_portal_has_four_tool_cards():
    html = HTML.read_text(encoding="utf-8")
    for label in ("收卡记录表", "袋鼠报税", "对账处理", "匹配代理汇率"):
        assert label in html
    assert html.count('class="tool-card ') == 4
    assert "财务工具中心" in html
    assert "V1.0.1" in html


def test_portal_has_safe_status_for_unavailable_tool():
    html = HTML.read_text(encoding="utf-8")
    assert "已部署" in html
    assert "充值码前五位" in html
    assert "recon.taxtool.top" in html


def test_portal_local_and_production_targets():
    js = JS.read_text(encoding="utf-8")
    assert "127.0.0.1:4173" in js
    assert "127.0.0.1:8090" in js
    assert "127.0.0.1:8091" in js
    assert "127.0.0.1:8092" in js
    assert "card.taxtool.top" in HTML.read_text(encoding="utf-8")
    assert "tax.taxtool.top" in HTML.read_text(encoding="utf-8")
    assert "match.taxtool.top" in HTML.read_text(encoding="utf-8")


def test_portal_keeps_existing_script_slots_after_name_swap():
    html = HTML.read_text(encoding="utf-8")
    cards = html.split('<article class="tool-card ')[1:]
    tool3 = cards[2].split("</article>", 1)[0]
    tool4 = cards[3].split("</article>", 1)[0]
    assert 'href="https://match.taxtool.top"' in tool3
    assert 'data-tool="recon"' in tool3
    assert 'href="https://recon.taxtool.top"' in tool4
    assert 'data-tool="match"' in tool4

    js = JS.read_text(encoding="utf-8")
    assert 'match: "http://127.0.0.1:8092/"' in js
    assert 'recon: "http://127.0.0.1:8091/"' in js


def test_portal_only_swaps_names_and_keeps_scripts_in_place():
    html = HTML.read_text(encoding="utf-8")
    cards = html.split('<article class="tool-card ')[1:]
    assert len(cards) == 4

    tool3 = cards[2].split("</article>", 1)[0]
    assert "tool-card--blue" in tool3
    assert "TOOL 03" in tool3
    assert "<h2>匹配代理汇率</h2>" in tool3
    assert "充值码前五位" in tool3
    assert 'href="https://match.taxtool.top"' in tool3
    assert 'data-tool="recon"' in tool3

    tool4 = cards[3].split("</article>", 1)[0]
    assert "tool-card--purple" in tool4
    assert "TOOL 04" in tool4
    assert "<h2>对账处理</h2>" in tool4
    assert "XboxAccount" in tool4
    assert 'href="https://recon.taxtool.top"' in tool4
    assert 'data-tool="match"' in tool4


def test_portal_does_not_execute_windows_binaries_or_contain_secrets():
    text = "\n".join(path.read_text(encoding="utf-8") for path in (HTML, CSS, JS, SERVER))
    assert ".exe" not in text.lower()
    assert "123456" not in text
    assert "REAL_SERVER_PASSWORD_MUST_NOT_APPEAR" not in text


def test_portal_server_is_local_by_default():
    text = SERVER.read_text(encoding="utf-8")
    assert 'os.environ.get("PORTAL_HOST", "127.0.0.1")' in text
    assert 'os.environ.get("PORTAL_PORT", "8088")' in text
    assert "Cache-Control" in text


def test_portal_service_is_local_only():
    text = SERVICE.read_text(encoding="utf-8")
    assert "PORTAL_HOST=127.0.0.1" in text
    assert "PORTAL_PORT=8088" in text
    assert "portal_server.py" in text
