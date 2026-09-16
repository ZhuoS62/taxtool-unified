"""daily.py 离线测试（网络采集用 monkeypatch 替身，不发真实请求）。"""
import datetime as dt
import os

import pytest

from card_audit_sync import daily
from card_audit_sync.models import SourceRecord
from card_audit_sync.source_adapter import SourceUnavailable
from conftest import build_workbook, rec

TODAY = dt.date(2026, 9, 10)


# ---------- 文件名推断业务日 ----------
def test_infer_from_filename():
    assert daily.infer_business_date("收卡记录表-9.10.xlsx", today=TODAY) == dt.date(2026, 9, 9)
    assert daily.infer_business_date("/tmp/收卡记录表-9.9.xlsx", today=TODAY) == dt.date(2026, 9, 8)


def test_infer_year_boundary():
    # 1 月 2 日看到的 "12.31" 文件属于上一年 -> 业务日 12.30（去年）
    assert daily.infer_business_date("收卡记录表-12.31.xlsx",
                                     today=dt.date(2027, 1, 2)) == dt.date(2026, 12, 30)
    # 3 月看到 2.28 文件 -> 今年 2.27
    assert daily.infer_business_date("收卡记录表-2.28.xlsx",
                                     today=dt.date(2027, 3, 1)) == dt.date(2027, 2, 27)


def test_infer_failure_returns_none():
    assert daily.infer_business_date("随便起的名字.xlsx", today=TODAY) is None
    assert daily.infer_business_date("收卡记录表.xlsx", today=TODAY) is None


# ---------- 批次核对 ----------
def test_check_batch():
    d = dt.date(2026, 9, 8)
    ok, _ = daily.check_batch("2026-09-08 23:54:59.123456", d)
    assert ok
    ok, _ = daily.check_batch("2026-09-09 03:04:11.387324", d)   # 次日凌晨导入 = 当日业务
    assert ok
    ok, msg = daily.check_batch("2026-09-06 10:00:00", d)        # 差太远
    assert not ok and "核对失败" in msg
    ok, msg = daily.check_batch(None, d)
    assert not ok and "无法核对" in msg


def test_output_path_for():
    assert daily.output_path_for("收卡记录表-9.10.xlsx") == "收卡记录表-9.10-已同步.xlsx"


# ---------- 端到端（monkeypatch 采集） ----------
def _fake_collect(records, batch="2026-09-09 03:04:11.387324"):
    def f(date=None):
        return list(records), {"batch_import_time": batch, "url": "fake", "note": "test"}
    return f


@pytest.fixture
def env_ok(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("FINANCE_USERNAME", "u")
    monkeypatch.setenv("FINANCE_PASSWORD", "p")
    src = tmp_path / "收卡记录表-9.9.xlsx"
    build_workbook(str(src), {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    return src


def test_dry_run_writes_nothing(env_ok, monkeypatch):
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]))
    rc = daily.main(["收卡记录表-9.9.xlsx"])
    assert rc == 0
    assert not os.path.exists("收卡记录表-9.9-已同步.xlsx")


def test_write_produces_derived_and_input_readonly(env_ok, monkeypatch):
    from card_audit_sync.sync import sha256_file
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]))
    sha_before = sha256_file(str(env_ok))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc == 0
    out = env_ok.parent / "收卡记录表-9.9-已同步.xlsx"
    assert out.exists()
    assert sha256_file(str(env_ok)) == sha_before          # 输入一字未动
    assert not os.path.exists("backups")                   # 派生模式不需要备份
    from conftest import read_cells
    cells = read_cells(str(out), "专加", ["F7", "G7", "H7", "I7"])
    assert (float(cells["F7"]["value"]), float(cells["G7"]["value"]),
            float(cells["H7"]["value"])) == (65, 400, 465)
    assert abs(float(cells["I7"]["value"]) - (65 * 4.6 + 400 * 0.5) / 465) < 1e-9


def test_rerun_overwrites_idempotent(env_ok, monkeypatch):
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]))
    assert daily.main(["收卡记录表-9.9.xlsx", "--write"]) == 0
    from card_audit_sync.sync import sha256_file
    h1 = sha256_file("收卡记录表-9.9-已同步.xlsx")
    # 重跑：永远从只读输入推导，直接覆盖且结果不含重复累加
    assert daily.main(["收卡记录表-9.9.xlsx", "--write"]) == 0
    assert sha256_file("收卡记录表-9.9-已同步.xlsx") == h1


def test_not_found_anomaly_blocks_write(env_ok, monkeypatch, capsys):
    """审核问题五：存在 target_account_not_found 关键异常时，默认
    不得生成任何可上传文件；审核问题二：即使 --allow-partial，只要
    无任何可写单元格，也绝不复制输入副本。"""
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="ghost@x.com", total_face=1, avg_rate=1)]))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc != 0
    assert not (env_ok.parent / "收卡记录表-9.9-已同步.xlsx").exists()
    # --allow-partial 也不得在零可写内容时产出副本（全部账号找不到）
    rc2 = daily.main(["收卡记录表-9.9.xlsx", "--write", "--allow-partial"])
    assert rc2 != 0
    assert not (env_ok.parent / "收卡记录表-9.9-已同步.xlsx").exists()


def test_truly_nothing_to_write_outputs_copy(env_ok, monkeypatch):
    """零记录零异常：无差异时产出输入副本（无关键异常、无错误）。"""
    monkeypatch.setattr(daily.site_adapter, "collect_from_site", _fake_collect([]))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc == 0
    assert (env_ok.parent / "收卡记录表-9.9-已同步.xlsx").read_bytes() == env_ok.read_bytes()


def test_batch_mismatch_blocks_write(env_ok, monkeypatch, capsys):
    """问题4：mismatch + --write → 返回非0，不生成已同步文件。"""
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)],
                                      batch="2026-08-01 09:00:00"))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc != 0
    cap = capsys.readouterr()
    out = cap.out + cap.err
    assert "核对失败" in out and "阻断" in out
    assert not (env_ok.parent / "收卡记录表-9.9-已同步.xlsx").exists()


def test_batch_mismatch_dry_run_no_output(env_ok, monkeypatch):
    """mismatch + dry-run：仍可运行出报告，但不产生工作簿文件。"""
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)],
                                      batch="2026-08-01 09:00:00"))
    rc = daily.main(["收卡记录表-9.9.xlsx"])
    assert rc == 0
    assert not (env_ok.parent / "收卡记录表-9.9-已同步.xlsx").exists()


def test_batch_mismatch_force_allowed(env_ok, monkeypatch):
    """mismatch + --write --allow-batch-mismatch：允许输出，报告标注强制放行。"""
    import glob
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)],
                                      batch="2026-08-01 09:00:00"))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write", "--allow-batch-mismatch"])
    assert rc == 0
    out = env_ok.parent / "收卡记录表-9.9-已同步.xlsx"
    assert out.exists()
    import json
    latest = max(glob.glob("reports/report_daily-*.json"), key=os.path.getmtime)
    data = json.load(open(latest, encoding="utf-8"))
    assert data["source_meta"]["force_allowed"] is True
    assert data["source_meta"]["batch_check"].startswith("MISMATCH")


def test_batch_missing_blocks_write(env_ok, monkeypatch):
    """批次时间缺失：默认阻断 --write。"""
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake_collect([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)],
                                      batch=None))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc != 0
    assert not (env_ok.parent / "收卡记录表-9.9-已同步.xlsx").exists()


def test_source_unavailable_exits(env_ok, monkeypatch):
    def boom(date=None):
        raise SourceUnavailable("凭据缺失")
    monkeypatch.setattr(daily.site_adapter, "collect_from_site", boom)
    assert daily.main(["收卡记录表-9.9.xlsx"]) == 3


def test_bad_filename_requires_date(env_ok):
    assert daily.main(["收卡记录表-9.9.xlsx", "--date", "坏日期"]) == 2
