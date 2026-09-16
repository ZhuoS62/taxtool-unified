"""2026-09-15 网页易用性与阻断提示回归测试。"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from app_server import UploadJob, _job_meta, build_result
from card_audit_sync import sync
from card_audit_sync.models import SourceRecord, mask_account
from conftest import build_workbook

DATE = "2026-09-14"


def _res(code, summary, stderr=""):
    return {"exit_code": code, "stdout": "", "stderr": stderr,
            "summary": summary, "report_md": None}


def test_arbitrary_upload_filename_defaults_to_upload_previous_day(tmp_path):
    source = tmp_path / "财务今天导出的表格.xlsx"
    source.write_bytes(b"xlsx-placeholder")
    created = dt.datetime(2026, 9, 15, 10, 0, 0).timestamp()
    job = UploadJob(
        job_id="ArbitraryNameJob123",
        directory=tmp_path,
        original_name=source.name,
        input_name=source.name,
        created_at=created,
    )

    meta = _job_meta(job)

    assert meta["fileName"] == source.name
    assert meta["businessDate"] == "2026-09-14"


def test_account_mask_and_duplicate_detail_preserve_original_case(tmp_path):
    mixed = "MiXeD.User@Outlook.COM"
    assert mask_account(mixed).startswith("MiX***@***.COM")

    workbook = tmp_path / "任意名称.xlsx"
    build_workbook(str(workbook), {
        "专加": {7: {"A": mixed, "H": 10, "I": 5}},
        "代加": {9: {"A": mixed, "H": 20, "I": 5}},
    })
    summary = sync.run_sync(
        str(workbook),
        [SourceRecord(account="mixed.user@outlook.com", date=DATE,
                      country="US", total_face=100, avg_rate=5.35)],
        DATE,
        apply_local=False,
        report_dir=str(tmp_path / "reports"),
    )
    anomaly = next(a for a in summary["anomalies"]
                   if a["kind"] == "target_duplicate_account")
    assert anomaly["account_full"] == mixed


def test_rate_deviation_uses_website_rates_for_country_baseline(tmp_path):
    workbook = tmp_path / "任意名称.xlsx"
    build_workbook(str(workbook), {
        "专加": {
            7: {"A": "One@x.com", "C": "US", "H": 100, "I": 4.0},
            8: {"A": "Two@x.com", "C": "US", "H": 100, "I": 4.0},
            9: {"A": "Three@x.com", "C": "US", "H": 100, "I": 4.0},
            10: {"A": "Zero@x.com", "C": "US", "H": 100, "I": 4.0},
        },
        "代加": {},
    })
    records = [
        SourceRecord(account="One@x.com", date=DATE, country="US", total_face=0, avg_rate=5.35),
        SourceRecord(account="Two@x.com", date=DATE, country="US", total_face=0, avg_rate=5.35),
        SourceRecord(account="Three@x.com", date=DATE, country="US", total_face=0, avg_rate=6.1),
        SourceRecord(account="Zero@x.com", date=DATE, country="US", total_face=0, avg_rate=0),
    ]

    summary = sync.run_sync(
        str(workbook), records, DATE, apply_local=False,
        report_dir=str(tmp_path / "reports"),
    )
    deviation = summary["rate_deviation"]

    assert deviation["basis"] == "website_avg_rate"
    assert deviation["baselines"]["US"] == {
        "rate": 5.35,
        "count": 2,
        "sampleCount": 3,
    }
    # 比较对象仍是同步后预计的 I；四行预计均为 4.0，均偏离网页基准 5.35。
    assert deviation["count"] == 4
    assert {item["account_full"] for item in deviation["items"]} == {
        "One@x.com", "Two@x.com", "Three@x.com", "Zero@x.com"
    }


def test_batch_mismatch_generation_response_contains_real_reason():
    batch_message = (
        "MISMATCH: 批次核对失败：站点批次导入于 2026-09-14，"
        "不属于业务日 2026-09-12 或其次日"
    )
    summary = {
        "date": "2026-09-12",
        "source_records_raw": 11,
        "matched_rows": 11,
        "cells_written_by_column": {},
        "critical_anomaly_count": 1,
        "anomaly_counts": {"target_duplicate_account": 1},
        "anomalies": [],
        "source_meta": {"batch_check": batch_message},
        "final_result": "dry-run",
    }

    result = build_result(_res(5, summary), write=True)

    assert result["kind"] == "batch-mismatch"
    assert "2026-09-14" in result["message"]
    assert "2026-09-12" in result["message"]
