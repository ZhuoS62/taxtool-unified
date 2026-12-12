"""site_adapter 网络重连：默认 20 次，只对连接层失败重试。"""
import pytest
import requests

from card_audit_sync import site_adapter
from card_audit_sync.site_adapter import SourceUnavailable, collect_from_site

LOGIN_HTML = '<html><head><meta name="csrf-token" content="abc123"></head></html>'
AUDIT_HTML = ('<table id="card-audit-xbox-summary-table">'
              '<tr data-summary-kind="xbox" data-account="a@b.com" data-country="US" '
              'data-face="100" data-rate="0.5" data-value="50" data-count="1"></tr>'
              '</table>最近充值导入 2026-09-10 09:00:00')


class FakeResponse:
    def __init__(self, status_code=200, text="", headers=None):
        self.status_code = status_code
        self.text = text
        self.headers = headers or {}


class FakeSession:
    def __init__(self, script):
        self.script = list(script)
        self.calls = []
        self.headers = {}
        self.max_redirects = 5

    def request(self, method, url, **kw):
        self.calls.append((method, url))
        item = self.script.pop(0)
        if isinstance(item, Exception):
            raise item
        return item


@pytest.fixture(autouse=True)
def fast_retry(monkeypatch):
    monkeypatch.setattr(site_adapter, "RETRY_INTERVAL_SECONDS", 0)
    monkeypatch.setenv("FINANCE_USERNAME", "u")
    monkeypatch.setenv("FINANCE_PASSWORD", "p")
    monkeypatch.delenv("FINANCE_SITE_MAX_RETRIES", raising=False)


def run_with(monkeypatch, script):
    fake = FakeSession(script)
    monkeypatch.setattr(site_adapter, "_session", lambda: fake)
    return fake


def ok_sequence():
    return [FakeResponse(200, LOGIN_HTML), FakeResponse(302, "", {"location": "/card-audits"}),
            FakeResponse(200, AUDIT_HTML)]


def test_retry_then_success(monkeypatch):
    fake = run_with(monkeypatch, [requests.ConnectionError("down")] * 3 + ok_sequence())
    records, meta = collect_from_site()
    assert len(records) == 1 and records[0].account == "a@b.com"
    login_gets = [u for m, u in fake.calls if m == "GET" and u.endswith("/login")]
    assert len(login_gets) == 4  # 3 次失败 + 第 4 次成功


def test_gives_up_after_default_20(monkeypatch):
    fake = run_with(monkeypatch, [requests.ConnectionError("down")] * 20)
    with pytest.raises(SourceUnavailable, match="连续失败 20 次"):
        collect_from_site()
    assert len(fake.calls) == 20  # 一次不多：默认重连上限 20


def test_env_override_retry_count(monkeypatch):
    monkeypatch.setenv("FINANCE_SITE_MAX_RETRIES", "3")
    fake = run_with(monkeypatch, [requests.Timeout("slow")] * 3)
    with pytest.raises(SourceUnavailable, match="连续失败 3 次"):
        collect_from_site()
    assert len(fake.calls) == 3


def test_http_response_not_retried(monkeypatch):
    # 拿到 HTTP 响应（哪怕 500）说明服务器可达，不属于“重连”，不重试
    fake = run_with(monkeypatch, [FakeResponse(500, "server error")])
    with pytest.raises(SourceUnavailable, match="csrf-token"):
        collect_from_site()
    assert len(fake.calls) == 1


def test_tunnel_failure_stops_before_submitting_credentials(monkeypatch):
    fake = run_with(monkeypatch, [FakeResponse(530, "error code: 1033")])
    with pytest.raises(SourceUnavailable, match="Cloudflare 1033"):
        collect_from_site()
    assert fake.calls == [("GET", site_adapter.BASE_URL + "/login")]


def test_login_failure_not_retried(monkeypatch):
    # 密码错误 → POST /login 仍回登录页：立即报错，不刷 20 次
    fake = run_with(monkeypatch, [FakeResponse(200, LOGIN_HTML),
                                  FakeResponse(302, "", {"location": "/login"})])
    with pytest.raises(SourceUnavailable, match="登录未成功"):
        collect_from_site()
    assert len(fake.calls) == 2


def test_audit_page_fetch_also_retries(monkeypatch):
    script = ok_sequence()[:2] + [requests.ConnectionError("down"), FakeResponse(200, AUDIT_HTML)]
    fake = run_with(monkeypatch, script)
    records, _ = collect_from_site()
    assert len(records) == 1
    audit_gets = [u for m, u in fake.calls if u.endswith("/card-audits")]
    assert len(audit_gets) == 2
