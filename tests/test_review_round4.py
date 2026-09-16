"""第四轮小范围回归：入口日期错误与输出哈希可审计性。"""
from __future__ import annotations

import pytest

from card_audit_sync import cli, daily, report
from conftest import build_workbook, make_fixture, rec


DATE = "2026-09-08"


@pytest.fixture
def ws_dir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    return tmp_path


def test_infer_invalid_calendar_date_returns_none():
    assert daily.infer_business_date("收卡记录表-2.30.xlsx", today=None) is None
    assert daily.infer_business_date("收卡记录表-13.1.xlsx", today=None) is None


def test_cli_invalid_date_returns_usage_error(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    workbook = tmp_path / "收卡记录表_本地测试副本.xlsx"
    build_workbook(str(workbook), {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    fixture = tmp_path / "source.json"
    make_fixture(str(fixture), [rec("d@x.com", 400, 0.5)])

    rc = cli.main([
        "--source-fixture", str(fixture),
        "--input", str(workbook),
        "--date", "2026-02-30",
        "--dry-run",
    ])
    assert rc == 2


def test_report_includes_output_sha256():
    summary = {
        "mode": "daily-write",
        "date": DATE,
        "input": "/tmp/input.xlsx",
        "input_sha256_before": "input-hash",
        "input_sha256_after": "input-hash",
        "output_sha256": "output-hash",
        "source_records_raw": 0,
        "source_records_unique": 0,
        "matched_rows": 0,
        "rows_written": 0,
        "cells_written_by_column": {},
        "anomalies": [],
        "changes": [],
        "final_result": "input-copy",
        "allow_partial": False,
        "critical_anomaly_count": 0,
    }
    text = report.render_markdown(summary)
    assert "输出文件 SHA-256" in text
    assert "output-hash" in text


def test_report_shows_generated_formula():
    summary = {
        "mode": "apply-local",
        "date": DATE,
        "input": "/tmp/input.xlsx",
        "input_sha256_before": "input-hash",
        "source_records_raw": 1,
        "source_records_unique": 1,
        "matched_rows": 1,
        "rows_written": 1,
        "cells_written_by_column": {"I": 1},
        "anomalies": [],
        "changes": [{
            "sheet": "专加", "ref": "I7", "old": "4.6", "new": "1.0731",
            "formula": "(65*4.6+400*0.5)/H7", "note": "公式",
        }],
        "final_result": "written",
        "allow_partial": False,
        "critical_anomaly_count": 0,
    }
    text = report.render_markdown(summary)
    assert "(65*4.6+400*0.5)/H7" in text


def test_weighted_formula_uses_detected_columns(tmp_path):
    """表头移动后，新公式必须引用识别到的实际列，而不是硬编码 F/G/H。"""
    import openpyxl
    from card_audit_sync import source_adapter, sync
    from card_audit_sync.workbook_adapter import WorkbookOOXML

    path = tmp_path / "收卡记录表_本地测试副本.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet in ("专加", "代加"):
        ws = wb.create_sheet(sheet)
        for col, label in {
            "A": "微软账号", "J": "昨日余额", "K": "昨日加卡量",
            "L": "实时余额", "M": "平均汇率",
        }.items():
            ws[f"{col}6"] = label
        if sheet == "专加":
            ws["A7"] = "moved@x.com"
            ws["L7"] = 65
            ws["M7"] = 4.6
    wb.save(path)

    source = tmp_path / "source.json"
    make_fixture(str(source), [rec("moved@x.com", 400, 0.5)])
    summary = sync.run_sync(
        str(path), source_adapter.load_fixture(str(source)), DATE,
        apply_local=True, output_path=str(tmp_path / "out.xlsx"),
        report_dir=str(tmp_path / "reports"),
    )
    assert summary["modified"] is True
    out = WorkbookOOXML(str(tmp_path / "out.xlsx"))
    assert out.get_cell("专加", "J7").value == "65"
    assert out.get_cell("专加", "K7").value == "400"
    assert out.get_cell("专加", "L7").value == "465"
    assert out.get_cell("专加", "M7").formula == "(65*4.6+400*0.5)/L7"


def test_missing_old_rate_resets_like_finance_workbook(ws_dir):
    """旧 H>0、旧 I 为空时，按财务成品表重置为本批数据。"""
    from card_audit_sync import source_adapter, sync
    from card_audit_sync.workbook_adapter import WorkbookOOXML

    p = ws_dir / "收卡记录表_本地测试副本.xlsx"
    build_workbook(str(p), {
        "专加": {7: {"A": "reset@x.com", "F": 860,
                      "H": ("f", "F7+G7", 860)}},
        "代加": {},
    })
    source = ws_dir / "source.json"
    make_fixture(str(source), [rec("reset@x.com", 860, 6.4)])
    summary = sync.run_sync(
        str(p), source_adapter.load_fixture(str(source)), DATE,
        apply_local=True, report_dir=str(ws_dir / "reports"),
    )
    assert summary["modified"] is True
    assert summary["critical_anomaly_count"] == 0
    assert summary["anomaly_counts"].get("old_rate_missing_reset") == 1
    wb = WorkbookOOXML(str(p))
    f = wb.get_cell("专加", "F7")
    g = wb.get_cell("专加", "G7")
    h = wb.get_cell("专加", "H7")
    i = wb.get_cell("专加", "I7")
    assert f is not None and not f.present
    assert g is not None and g.value == "860"
    assert h is not None and h.formula == "F7+G7" and h.value == "860"
    assert i is not None and i.value == "6.4"


def test_missing_old_rate_with_zero_source_keeps_f(ws_dir):
    """汇率为 0 时仍只跳过 I，不触发非零汇率的 F 重置。"""
    from card_audit_sync import source_adapter, sync
    from card_audit_sync.workbook_adapter import WorkbookOOXML

    p = ws_dir / "收卡记录表_本地测试副本.xlsx"
    build_workbook(str(p), {
        "专加": {7: {"A": "reset0@x.com", "F": 860,
                      "H": ("f", "F7+G7", 860)}},
        "代加": {},
    })
    source = ws_dir / "source.json"
    make_fixture(str(source), [rec("reset0@x.com", 100, 0)])
    summary = sync.run_sync(
        str(p), source_adapter.load_fixture(str(source)), DATE,
        apply_local=True, report_dir=str(ws_dir / "reports"),
    )
    assert summary["modified"] is True
    wb = WorkbookOOXML(str(p))
    assert wb.get_cell("专加", "F7").value == "860"
    assert wb.get_cell("专加", "G7").value == "100"
    assert wb.get_cell("专加", "H7").value == "960"
    assert wb.get_cell("专加", "I7") is None
