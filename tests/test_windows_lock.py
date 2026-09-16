"""Windows 部署适配：文件锁跨平台分支测试。

sync.py 的写入临界区锁：POSIX 用 fcntl.flock；Windows 用 msvcrt 字节锁；
两者都拿不到时必须 fail-closed（拒绝写入、不改文件）。
本机是 macOS，用 monkeypatch 屏蔽/伪造模块来走 Windows 分支。
"""
import sys
import types

import pytest

from card_audit_sync import sync
from card_audit_sync.models import SourceRecord
from conftest import build_workbook, read_cells

DATE = "2026-09-08"
COPY_NAME = "收卡记录表_本地测试副本.xlsx"


@pytest.fixture
def ws_dir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("FINANCE_USERNAME", "u")
    monkeypatch.setenv("FINANCE_PASSWORD", "p")
    return tmp_path


@pytest.fixture
def no_fcntl(monkeypatch):
    """屏蔽 fcntl，模拟 Windows 上 import fcntl 抛 ImportError。"""
    monkeypatch.setitem(sys.modules, "fcntl", None)


def make_input(tmp_path):
    p = tmp_path / COPY_NAME
    build_workbook(str(p), {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    return p


RECORDS = [SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]


def test_no_lock_backend_failsclosed(ws_dir, no_fcntl, monkeypatch):
    """fcntl 与 msvcrt 都不可用：拒绝写入、文件保持原样（fail-closed）。"""
    monkeypatch.delitem(sys.modules, "msvcrt", raising=False)
    # macOS 本无 msvcrt；若环境异常存在则再屏蔽
    sys.modules.pop("msvcrt", None)
    p = make_input(ws_dir)
    before = p.read_bytes()
    s = sync.run_sync(str(p), RECORDS, DATE, apply_local=True, report_dir="reports")
    assert s["modified"] is False
    assert "无可用文件锁" in s["apply_error"]
    assert p.read_bytes() == before          # 一个字节都没动


def test_msvcrt_lock_path(ws_dir, no_fcntl, monkeypatch):
    """伪造 msvcrt：Windows 分支应加/解字节锁并成功写入。"""
    calls = []
    fake = types.ModuleType("msvcrt")
    fake.LK_NBLCK, fake.LK_UNLCK = 1, 2

    def locking(fd, mode, nbytes):
        calls.append(mode)
    fake.locking = locking
    monkeypatch.setitem(sys.modules, "msvcrt", fake)

    p = make_input(ws_dir)
    s = sync.run_sync(str(p), RECORDS, DATE, apply_local=True, report_dir="reports")
    assert s["modified"] is True, s.get("apply_error")
    assert calls and calls[0] == fake.LK_NBLCK and calls[-1] == fake.LK_UNLCK
    cells = read_cells(str(p), "专加", ["G7"])
    assert float(cells["G7"]["value"]) == 400     # 真实写入完成


def test_msvcrt_lock_held_rejects(ws_dir, no_fcntl, monkeypatch):
    """伪造 msvcrt 锁被占用（locking 抛 OSError）：与 flock 分支同文案拒绝写入。"""
    fake = types.ModuleType("msvcrt")
    fake.LK_NBLCK, fake.LK_UNLCK = 1, 2

    def locking(fd, mode, nbytes):
        raise OSError("locked by another process")
    fake.locking = locking
    monkeypatch.setitem(sys.modules, "msvcrt", fake)

    p = make_input(ws_dir)
    before = p.read_bytes()
    s = sync.run_sync(str(p), RECORDS, DATE, apply_local=True, report_dir="reports")
    assert s["modified"] is False
    assert "独占锁" in s["apply_error"]
    assert p.read_bytes() == before


def test_replace_denied_failsclosed(ws_dir, monkeypatch):
    """os.replace 被拒（Windows 目标文件被 WPS 打开的典型场景）：
    fail-closed，清理 pending，不碰目标，提示可操作。"""
    import os as _os
    p = make_input(ws_dir)
    out = ws_dir / "收卡记录表-9.11-已同步.xlsx"
    real_remove = _os.remove
    removed = []
    monkeypatch.setattr(_os, "remove", lambda x: (removed.append(x), real_remove(x)))
    real_replace = _os.replace
    def deny(src, dst):
        if str(dst) == str(out):
            raise PermissionError(13, "Permission denied")
        return real_replace(src, dst)
    monkeypatch.setattr(_os, "replace", deny)
    s = sync.run_sync(str(p), RECORDS, DATE, apply_local=True, report_dir="reports",
                      output_path=str(out))
    assert s["modified"] is False
    assert "占用" in s["apply_error"]
    assert s["anomaly_counts"].get("replace_denied") == 1
    assert not out.exists()
    assert not _os.path.exists(str(out) + ".pending")   # pending 已清理
