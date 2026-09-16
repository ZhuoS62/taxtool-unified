"""第三轮审核修复回归测试（问题 1/2/3）。"""
import glob
import json
import os

import pytest

from card_audit_sync import cli, daily, site_adapter, source_adapter, sync
from card_audit_sync.models import SourceRecord
from conftest import build_workbook, read_cells

DATE = "2026-09-08"
COPY_NAME = "收卡记录表_本地测试副本.xlsx"
SRC_NAME = "收卡记录表-9.9.xlsx"


@pytest.fixture
def ws_dir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("FINANCE_USERNAME", "u")
    monkeypatch.setenv("FINANCE_PASSWORD", "p")
    return tmp_path


def _fake(records, batch):
    def f(date=None):
        return list(records), {"batch_import_time": batch, "url": "fake", "note": "t"}
    return f


def spec_ok(acct="d@x.com"):
    return {"专加": {7: {"A": acct, "H": 65, "I": 4.6}}, "代加": {}}


GOOD_REC = [SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]


# ===== 问题一：cli --source-site --apply-local 写入前批次阻断 =====
def test_cli_site_mismatch_blocks_before_write(ws_dir, monkeypatch):
    src = ws_dir / COPY_NAME
    build_workbook(str(src), spec_ok())
    before = src.read_bytes()
    monkeypatch.setattr(site_adapter, "collect_from_site",
                        _fake(GOOD_REC, "2026-08-01 09:00:00"))   # 与业务日差 38 天
    rc = cli.main(["--source-site", "--input", COPY_NAME, "--date", DATE, "--apply-local"])
    assert rc == 5
    assert src.read_bytes() == before                              # G/H/I 一个字节都没写
    cells = read_cells(str(src), "专加", ["F7", "G7", "H7", "I7"])
    assert cells["F7"] is None and cells["G7"] is None             # 未新增/未覆盖
    assert float(cells["I7"]["value"]) == 4.6                      # 旧 I 原样
    assert glob.glob("reports/report_cli-blocked-batch-mismatch_*.json")


def test_cli_site_mismatch_force_flag_allows(ws_dir, monkeypatch):
    src = ws_dir / COPY_NAME
    build_workbook(str(src), spec_ok())
    monkeypatch.setattr(site_adapter, "collect_from_site",
                        _fake(GOOD_REC, "2026-08-01 09:00:00"))
    rc = cli.main(["--source-site", "--input", COPY_NAME, "--date", DATE,
                   "--apply-local", "--allow-batch-mismatch"])
    assert rc == 0
    cells = read_cells(str(src), "专加", ["F7", "G7", "H7"])
    assert (float(cells["F7"]["value"]), float(cells["G7"]["value"]),
            float(cells["H7"]["value"])) == (65, 400, 465)
    data = json.load(open(max(glob.glob("reports/*.json"), key=os.path.getmtime),
                          encoding="utf-8"))
    assert data["source_meta"]["force_allowed"] is True
    assert data["forced_release"] is True
    assert data["usable_as_final"] is False          # 强制放行后必须人工复核


def test_cli_site_batch_ok_still_writes(ws_dir, monkeypatch):
    src = ws_dir / COPY_NAME
    build_workbook(str(src), spec_ok())
    monkeypatch.setattr(site_adapter, "collect_from_site",
                        _fake(GOOD_REC, "2026-09-09 03:04:11"))   # 业务日次日凌晨 = 合法
    assert cli.main(["--source-site", "--input", COPY_NAME, "--date", DATE,
                     "--apply-local"]) == 0


# ===== 问题二：daily --allow-partial 且零可写内容时不得复制副本 =====
def test_daily_all_invalid_with_allow_partial_no_output(ws_dir, monkeypatch):
    """全部金额无效（账号能匹配）：--allow-partial 也不得产出/复制。"""
    src = ws_dir / SRC_NAME
    build_workbook(str(src), spec_ok())
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        _fake([SourceRecord(account="d@x.com", total_face=None, avg_rate=5)],
                              "2026-09-09 03:00:00"))
    rc = daily.main([SRC_NAME, "--write", "--allow-partial"])
    assert rc != 0
    assert not (ws_dir / "收卡记录表-9.9-已同步.xlsx").exists()
    rc2 = daily.main([SRC_NAME, "--write"])                       # 不给 allow-partial 同样拒
    assert rc2 != 0
    assert not (ws_dir / "收卡记录表-9.9-已同步.xlsx").exists()


def test_daily_zero_records_copies_clean(ws_dir, monkeypatch):
    """零记录、零异常、零写入：允许输出输入副本（唯一合法副本场景）。"""
    src = ws_dir / SRC_NAME
    build_workbook(str(src), spec_ok())
    monkeypatch.setattr(daily.site_adapter, "collect_from_site", _fake([], "2026-09-09 03:00:00"))
    rc = daily.main([SRC_NAME, "--write"])
    assert rc == 0
    out = ws_dir / "收卡记录表-9.9-已同步.xlsx"
    assert out.read_bytes() == src.read_bytes()
    data = json.load(open(max(glob.glob("reports/*.json"), key=os.path.getmtime),
                          encoding="utf-8"))
    assert data["final_result"] == "input-copy" and data["usable_as_final"] is True


# ===== 问题三：报告显式字段 =====
def test_report_fields_normal_and_forced(ws_dir, monkeypatch):
    src = ws_dir / COPY_NAME
    build_workbook(str(src), {"专加": {
        7: {"A": "d@x.com", "H": 65, "I": 4.6},          # 可写
        8: {"A": "g@x.com", "G": 7, "H": 10, "I": 5}},   # g_already_populated → 关键异常
        "代加": {}})
    recs = [SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5),
            SourceRecord(account="g@x.com", total_face=10, avg_rate=2)]
    # 默认：关键异常阻断
    s = sync.run_sync(str(src), recs, DATE, apply_local=True, report_dir="reports",
                      output_path=str(ws_dir / "o1.xlsx"))
    assert s["modified"] is False
    assert s["allow_partial"] is False and s["critical_anomaly_count"] == 1
    assert s["final_result"] == "blocked"
    # allow_partial：部分写入成功，但标记为不可直接作为最终结果
    s2 = sync.run_sync(str(src), recs, DATE, apply_local=True, report_dir="reports",
                       output_path=str(ws_dir / "o2.xlsx"), allow_partial=True)
    assert s2["modified"] is True and s2["allow_partial"] is True
    report_paths = __import__("card_audit_sync.report", fromlist=["save_all"]) \
        .save_all(s2, "reports")
    data = json.load(open(report_paths["json"], encoding="utf-8"))
    assert data["allow_partial"] is True
    assert data["critical_anomaly_count"] == 1
    assert data["forced_release"] is True
    assert data["usable_as_final"] is False
    assert data["final_result"] == "written"
    md = open(report_paths["markdown"], encoding="utf-8").read()
    assert "放行与终态" in md and "critical_anomaly_count" in md
