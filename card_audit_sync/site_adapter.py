"""网站“加卡审计”只读采集。

站点结构（2026-09-09 只读观察确认，仅 GET/登录 POST，不写任何网站数据）：
  - 页面：GET /card-audits（服务端渲染 HTML，无 JSON 接口）
  - 登录：GET /login 取 <meta name="csrf-token">，POST /login 带
    username / password / csrf_token；成功后 session cookie 维持会话。
  - 目标表：<table id="card-audit-xbox-summary-table"> “Xbox 账号汇总”，
    表头 6 列 = # / Xbox账号 / 国家 / 总面额 / 平均汇率 / 总价值 / 笔数，
    与需求字段完全一致。
  - 每行为 <tr data-summary-kind="xbox" data-account data-country
              data-face data-rate data-value data-count>，明文可直接解析。
  - 分页：无（汇总整表一次返回）；页面上的 page_size/date_from/date_to
    作用于另一台账明细列表，对汇总表不生效。
  - 重要：汇总表固定按“最近导入批次”统计，忽略 date_from/date_to。
    页面另有“最近充值导入 <时间戳>”文本。因此 --date 不能用于筛选，
    只能用于与批次导入时间做一致性核对，不一致时告警并写进报告。
凭据只从环境变量 FINANCE_USERNAME / FINANCE_PASSWORD 读取，绝不写入
源码、日志、测试输出或报告。
"""
from __future__ import annotations

import datetime as dt
import getpass
import os
import re
import time
from html import unescape
from typing import List, Optional
from urllib.parse import urlencode

import requests

from .models import SourceRecord
from .source_adapter import SourceUnavailable

BASE_URL = "https://finance.airushan.pro"
AUDIT_PATH = "/card-audits"
XBOX_TABLE_ID = "card-audit-xbox-summary-table"
UA = "card-audit-sync/1.0 (read-only collector)"
DEFAULT_MAX_RETRIES = 20
RETRY_INTERVAL_SECONDS = 2.0
_RETRYABLE = (requests.ConnectionError, requests.Timeout)


def _max_retries() -> int:
    """重连次数：默认 20，可用环境变量 FINANCE_SITE_MAX_RETRIES 覆盖。"""
    raw = os.environ.get("FINANCE_SITE_MAX_RETRIES")
    if not raw:
        return DEFAULT_MAX_RETRIES
    try:
        return max(1, int(raw))
    except ValueError:
        return DEFAULT_MAX_RETRIES


def _request_with_retry(s: requests.Session, method: str, url: str, **kw):
    """只对网络层失败（连接错误/超时）重连，最多 _max_retries() 次。

    拿到 HTTP 响应（含 4xx/5xx、登录失败）立即返回不重试——
    服务器能应答就不属于“重连”范畴，也避免把错误密码刷 20 次。
    """
    attempts = _max_retries()
    for i in range(1, attempts + 1):
        try:
            return s.request(method, url, **kw)
        except _RETRYABLE as exc:
            if i == attempts:
                raise SourceUnavailable(
                    f"连接 {url} 连续失败 {attempts} 次（{type(exc).__name__}），"
                    "已停止重连；请检查网络后手工重试") from exc
            time.sleep(RETRY_INTERVAL_SECONDS)


def _session() -> requests.Session:
    s = requests.Session()
    s.headers["User-Agent"] = UA
    s.max_redirects = 5
    return s


def _login(s: requests.Session) -> None:
    user = os.environ.get("FINANCE_USERNAME")
    pwd = os.environ.get("FINANCE_PASSWORD")
    if not user or not pwd:
        missing = ", ".join(n for n, v in (("FINANCE_USERNAME", user), ("FINANCE_PASSWORD", pwd)) if not v)
        raise SourceUnavailable(f"环境变量未设置：{missing}（凭据只能通过环境变量提供）")
    r = _request_with_retry(s, "GET", BASE_URL + "/login", timeout=30, allow_redirects=False)
    if r.status_code == 530 and "1033" in r.text:
        raise SourceUnavailable(
            "上游财务网站暂时不可用（Cloudflare 1033）。请联系网站管理员恢复隧道后重试，无需修改登录信息。"
        )
    token = re.search(r'csrf-token"\s+content="([0-9a-f]+)"', r.text)
    if not token:
        raise SourceUnavailable("登录页未返回 csrf-token，无法继续（未尝试任何绕过）")
    resp = _request_with_retry(s, "POST", BASE_URL + "/login",
                               data={"username": user, "password": pwd, "csrf_token": token.group(1)},
                               timeout=30, allow_redirects=False)
    if resp.status_code not in (200, 201, 202, 204, 302, 303) or \
            resp.headers.get("location", "/login").startswith("/login"):
        raise SourceUnavailable(
            f"登录未成功（HTTP {resp.status_code}），请确认账号密码与登录安全策略；未做任何绕过")


def _parse_batch_time(html: str) -> Optional[str]:
    m = re.search(r"最近充值导入\s*([0-9]{4}-[0-9]{2}-[0-9]{2}[ T][0-9:.]+)", html)
    return m.group(1) if m else None


def _rows(html: str) -> List[SourceRecord]:
    m = re.search(r'<table[^>]*id="%s".*?</table>' % XBOX_TABLE_ID, html, re.S)
    if not m:
        raise SourceUnavailable(
            f"页面上找不到 id={XBOX_TABLE_ID} 的汇总表，页面结构可能已变更，"
            "停止采集且不伪造数据")
    out: List[SourceRecord] = []
    for tr in re.finditer(r'<tr[^>]*data-summary-kind="xbox"([^>]*)>', m.group(0)):
        attr = dict(re.findall(r'data-([a-z-]+)="([^"]*)"', tr.group(1)))
        if "account" not in attr:
            continue

        def num(key):
            raw = attr.get(key)
            if raw is None or raw == "":
                return None
            try:
                v = float(raw)
            except ValueError:
                return raw  # 保留原文，交给规则层判为无效，不猜测
            return int(v) if v.is_integer() else v

        out.append(SourceRecord(
            account=unescape(attr["account"]),
            country=unescape(attr.get("country") or "") or None,
            total_face=num("face"),
            avg_rate=num("rate"),
            total_value=num("value"),
            txn_count=num("count"),
            raw={k: unescape(v) for k, v in attr.items()},
        ))
    return out


def collect_from_site(date: Optional[str] = None, timeout: int = 30):
    """只读采集“Xbox 账号汇总”。返回 (records, meta)。

    date 为业务日（YYYY-MM-DD，= 文件名日期 - 1）。按财务要求，访问网页时
    把日期范围设为【文件日, 文件日+1】，即 date_from = 业务日+1、
    date_to = 业务日+2（如文件 9.10 → 2026-09-10 ~ 2026-09-11）。
    实测：xbox 明细汇总表仍按最近导入批次渲染、不受该日期参数影响；
    日期参数只影响“每日代理加卡汇总”区块。批次核对逻辑不变。

    meta 含 batch_import_time；调用方必须把批次时间写进报告，并自行判断
    与 --date 是否一致（只告警不猜测）。记录的 date 字段置 None，
    不参与本地日期过滤（过滤在这里以批次形式完成）。
    """
    params = {}
    date_from = date_to = None
    if date:
        d = dt.date.fromisoformat(date)
        date_from = (d + dt.timedelta(days=1)).isoformat()
        date_to = (d + dt.timedelta(days=2)).isoformat()
        params = {"date_from": date_from, "date_to": date_to}
    s = _session()
    _login(s)
    r = _request_with_retry(s, "GET", BASE_URL + AUDIT_PATH, params=params,
                            timeout=timeout, allow_redirects=False)
    if r.status_code in (302, 303) or "/login" in r.headers.get("location", ""):
        raise SourceUnavailable("登录后访问 /card-audits 仍被重定向到登录页，采集中止（不伪造数据）")
    if r.status_code != 200:
        raise SourceUnavailable(f"GET {AUDIT_PATH} 返回 HTTP {r.status_code}，采集中止")
    records = _rows(r.text)
    if not records:
        raise SourceUnavailable("汇总表解析到 0 条记录，疑似页面结构变更，停止采集且不伪造数据")
    batch = _parse_batch_time(r.text)
    for rec in records:
        rec.date = None
        rec.raw["batch_import_time"] = batch or "未知"
    meta = {"batch_import_time": batch, "url": BASE_URL + AUDIT_PATH,
            "requested_date": date,
            "requested_date_from": date_from, "requested_date_to": date_to,
            "note": "汇总表按最近导入批次统计，不受页面日期筛选影响；已按文件日设置页面日期范围，请核对批次时间与 --date 是否同一业务日"}
    return records, meta
