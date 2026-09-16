"""规则与端到端测试：覆盖需求第八节列出的 18 个场景。"""
from __future__ import annotations

import copy
import json
import os
import shutil
import zipfile

import pytest

from card_audit_sync import cli, source_adapter, sync
from card_audit_sync.workbook_adapter import WorkbookOOXML
from conftest import build_workbook, make_fixture, rec, read_cells

DATE = "2026-09-08"
COPY_NAME = "收卡记录表_本地测试副本.xlsx"


@pytest.fixture
def ws_dir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    return tmp_path


def make_copy(tmp_path, spec, records):
    p = tmp_path / COPY_NAME
    build_workbook(str(p), spec)
    fx = tmp_path / "fx.json"
    make_fixture(str(fx), records)
    return p, fx


def run(p, fx, apply_local, date=DATE, allow_partial=False):
    records = source_adapter.load_fixture(str(fx))
    return sync.run_sync(str(p), records, date, apply_local=apply_local,
                         report_dir="reports", allow_partial=allow_partial)


# ---------- 1. 规则 6 完整示例：H=65 I=4.6 + 400@0.5 ----------
def test_rule6_blend_example(ws_dir):
    spec = {"专加": {7: {"A": "t1@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t1@x.com", 400, 0.5)])
    s = run(p, fx, apply_local=True)
    expect_i = (65 * 4.6 + 400 * 0.5) / 465
    cells = read_cells(str(p), "专加", ["F7", "G7", "H7", "I7"])
    assert float(cells["F7"]["value"]) == 65
    assert float(cells["G7"]["value"]) == 400
    assert float(cells["H7"]["value"]) == 465
    assert cells["I7"]["formula"] == "(65*4.6+400*0.5)/H7"
    assert abs(float(cells["I7"]["value"]) - expect_i) < 1e-9
    assert abs(expect_i - 1.0731182796) < 1e-9


# ---------- 2. 网站平均汇率为 0 ----------
def test_source_rate_zero_blends_as_zero_rate(ws_dir):
    spec = {"专加": {7: {"A": "t2@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t2@x.com", 400, 0)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["F7", "G7", "H7", "I7"])
    assert (float(cells["F7"]["value"]), float(cells["G7"]["value"]),
            float(cells["H7"]["value"])) == (65, 400, 465)
    assert cells["I7"]["formula"] == "(65*4.6+400*0)/H7"
    assert abs(float(cells["I7"]["value"]) - (65 * 4.6) / 465) < 1e-9
    assert "source_rate_zero_recalculate_i" in s["anomaly_counts"]


# ---------- 3. 没有旧库存 ----------
def test_no_previous_inventory(ws_dir):
    spec = {"专加": {7: {"A": "t3@x.com", "H": ("f", "F7+G7", 0)}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t3@x.com", 100, 4)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["G7", "H7", "I7"])
    assert float(cells["G7"]["value"]) == 100
    assert cells["H7"]["formula"] == "F7+G7"          # 公式保留
    assert float(cells["H7"]["value"]) == 100          # 缓存更新
    assert float(cells["I7"]["value"]) == 4            # 无旧库存 -> 网站汇率
    assert "no_previous_inventory" in s["anomaly_counts"]


# ---------- 4. G 已有数据：整行跳过 ----------
def test_g_already_populated(ws_dir):
    spec = {"专加": {7: {"A": "t4@x.com", "G": 7, "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t4@x.com", 400, 0.5)])
    data_before = p.read_bytes()
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("g_already_populated") == 1
    assert s["rows_written"] == 0
    assert p.read_bytes() == data_before  # 数字 7 也算“有数据”，且旧 G 不被累加


def test_g_zero_counts_as_populated(ws_dir):
    spec = {"专加": {7: {"A": "tz@x.com", "G": 0, "H": 65}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("tz@x.com", 5, 5)])
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("g_already_populated") == 1


# ---------- 5. 旧 I 是普通数字 ----------
def test_old_i_plain_number(ws_dir):
    spec = {"专加": {7: {"A": "t5@x.com", "H": 100, "I": 5}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t5@x.com", 100, 6)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["I7"])
    assert cells["I7"]["formula"] == "(100*5+100*6)/H7"
    assert abs(float(cells["I7"]["value"]) - 5.5) < 1e-12


# ---------- 6. 旧 I 是公式且能取得缓存值 ----------
def test_old_i_formula_with_cache(ws_dir):
    spec = {"专加": {7: {"A": "t6@x.com", "H": 65, "I": ("f", "(10*4.45+15*4.15)/25", 4.27)}},
            "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t6@x.com", 35, 6)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["I7"])
    expect = (65 * 4.27 + 35 * 6) / 100
    assert cells["I7"]["formula"] == "(10*4.45+15*4.15+35*6)/H7"
    assert abs(float(cells["I7"]["value"]) - expect) < 1e-9
    ch = [c for c in s["changes"] if c["ref"] == "I7"][0]
    assert "(10*4.45+15*4.15)/25" in ch["old"]  # 报告保留原公式


def test_same_old_and_source_rate_keeps_numeric_i(ws_dir):
    """旧 I 为数字且新旧汇率相同：不必重写 I。"""
    spec = {"专加": {7: {"A": "same@x.com", "H": 100, "I": 5.0}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("same@x.com", 100, 5.0)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["F7", "G7", "H7", "I7"])
    assert cells["I7"]["formula"] is None
    assert float(cells["I7"]["value"]) == 5.0
    assert not any(c["ref"] == "I7" for c in s["changes"])


# ---------- 7. 旧 I 是公式但无缓存值 ----------
def test_old_i_formula_without_cache(ws_dir):
    spec = {"专加": {7: {"A": "t7@x.com", "H": 65, "I": ("f", "(65*4.6+400*0.5)/465")}},
            "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t7@x.com", 400, 0.5)])
    # 审核问题五：old_rate_formula_value_unavailable 属关键异常，默认阻断产出；
    # 这里的已确认行为（F/G/H 更新、I 保留原公式）属部分输出，需 allow_partial。
    s_blocked = run(p, fx, apply_local=True)
    assert s_blocked["modified"] is False and "关键异常" in s_blocked["apply_error"]
    s = run(p, fx, apply_local=True, allow_partial=True)
    cells = read_cells(str(p), "专加", ["F7", "G7", "H7", "I7"])
    assert (float(cells["F7"]["value"]), float(cells["G7"]["value"]),
            float(cells["H7"]["value"])) == (65, 400, 465)
    assert cells["I7"]["formula"] == "(65*4.6+400*0.5)/465"  # I 原公式不动，不猜测
    assert s["anomaly_counts"].get("old_rate_formula_value_unavailable") == 1


# ---------- 8. H 原本是公式：保留公式，只更新缓存 ----------
def test_h_formula_preserved(ws_dir):
    spec = {"专加": {7: {"A": "t8@x.com", "H": ("f", "F7+G7", 65), "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t8@x.com", 400, 0.5)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["H7"])
    assert cells["H7"]["formula"] == "F7+G7"
    assert float(cells["H7"]["value"]) == 465
    with zipfile.ZipFile(str(p)) as z:
        wbx = z.read("xl/workbook.xml").decode()
    assert 'fullCalcOnLoad="1"' in wbx  # 打开文件时强制全量重算


# ---------- 9. H 原本是固定数字 ----------
def test_h_number_overwritten(ws_dir):
    spec = {"专加": {7: {"A": "t9@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("t9@x.com", 400, 0.5)])
    s = run(p, fx, apply_local=True)
    cells = read_cells(str(p), "专加", ["H7"])
    assert cells["H7"]["formula"] is None
    assert float(cells["H7"]["value"]) == 465


# ---------- 10. F 与 H 冲突 ----------
def test_f_h_conflict(ws_dir):
    spec = {"专加": {7: {"A": "ta@x.com", "F": 30, "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("ta@x.com", 400, 0.5)])
    before = p.read_bytes()
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("f_h_conflict") == 1
    assert s["rows_written"] == 0
    assert p.read_bytes() == before  # 不强行覆盖


# ---------- 11. 网站账号找不到 ----------
def test_account_not_found(ws_dir):
    spec = {"专加": {7: {"A": "known@x.com", "H": 1}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("ghost@x.com", 10, 2)])
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("target_account_not_found") == 1


# ---------- 12. 网站账号在两个工作表重复 ----------
def test_target_duplicate_account(ws_dir):
    spec = {"专加": {7: {"A": "dup@x.com", "H": 10, "I": 5}},
            "代加": {9: {"A": "dup@x.com", "H": 20, "I": 5}}}
    p, fx = make_copy(ws_dir, spec, [rec("dup@x.com", 100, 6)])
    before = p.read_bytes()
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("target_duplicate_account") == 1
    assert s["write_plan"] == []  # 两行均不自动选择，全部跳过
    assert s["rows_written"] == 0
    assert p.read_bytes() == before


# ---------- 平均汇率偏差检查 ----------
def test_country_rate_deviation_uses_projected_i_values(ws_dir):
    spec = {"专加": {
        7: {"A": "us1@x.com", "C": "US", "H": 100, "I": 5.35},
        8: {"A": "us2@x.com", "C": "US", "H": 100, "I": 5.35},
        9: {"A": "us3@x.com", "C": "US", "H": 100, "I": 6.1},
        10: {"A": "uk1@x.com", "C": "UK", "H": 100, "I": 6.0},
        11: {"A": "uk2@x.com", "C": "UK", "H": 100, "I": 6.1},
    }, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [
        rec("us1@x.com", 10, 5.35), rec("us2@x.com", 10, 5.35),
        rec("us3@x.com", 10, 6.1), rec("uk1@x.com", 10, 6.0),
        rec("uk2@x.com", 10, 6.1),
    ])
    s = run(p, fx, apply_local=False)
    d = s["rate_deviation"]
    assert d["baselines"]["US"]["rate"] == 5.35
    assert d["count"] == 1
    assert d["items"][0]["account_full"] == "us3@x.com"
    assert abs(d["items"][0]["delta"] - 0.75) < 1e-9
    assert d["items"] == sorted(d["items"], key=lambda item: -abs(item["delta"]))


# ---------- 13. 网站同一账号多条记录 ----------
def test_source_duplicate_account(ws_dir):
    spec = {"专加": {7: {"A": "multi@x.com", "H": 10, "I": 5}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("multi@x.com", 100, 6), rec("multi@x.com", 50, 7)])
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("source_duplicate_account") == 1
    a = [x for x in s["anomalies"] if x["kind"] == "source_duplicate_account"][0]
    assert "100" in a["detail"] and "50" in a["detail"]  # 报告列出每条来源记录
    assert a["account"].startswith("mul***")  # account 仍脱敏（供外发报告）
    assert a["account_full"] == "multi@x.com"  # account_full 原始值（供本机网页明细）
    assert s["rows_written"] == 0


# ---------- 14. 总面额为空、文本、负数或 0 ----------
def test_invalid_total_face(ws_dir):
    spec = {"专加": {
        7: {"A": "a@x.com", "H": 10, "I": 5},
        8: {"A": "b@x.com", "H": 10, "I": 5},
        9: {"A": "c@x.com", "H": 10, "I": 5},
        10: {"A": "d@x.com", "H": 10, "I": 5},
    }, "代加": {}}
    recs = [rec("a@x.com", None, 5), rec("b@x.com", "abc", 5),
            rec("c@x.com", -5, 5), rec("d@x.com", 0, 5)]
    p, fx = make_copy(ws_dir, spec, recs)
    # 存在 invalid_source_amount 关键异常 → 默认阻断；--allow-partial 后部分输出
    s = run(p, fx, apply_local=True, allow_partial=True)
    assert s["anomaly_counts"].get("invalid_source_amount") == 3  # 空/文本/负数
    cells = read_cells(str(p), "专加", ["G10", "H10", "I10"])
    assert float(cells["G10"]["value"]) == 0        # 0 是有效非负数字
    assert float(cells["H10"]["value"]) == 10        # 10 + 0
    assert float(cells["I10"]["value"]) == 5         # (10*5+0*5)/10


# ---------- 15. 账号标准化 ----------
def test_account_normalization(ws_dir):
    spec = {"专加": {7: {"A": "norm.user@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    weird = rec("  NORM.USER@X.COM\u200b\r\n", 400, 0.5)
    p, fx = make_copy(ws_dir, spec, [weird])
    s = run(p, fx, apply_local=True)
    assert s["matched_rows"] == 1
    assert s["anomaly_counts"].get("target_account_not_found") is None
    # 报告脱敏：不出现完整账号
    text = json.dumps(s, ensure_ascii=False)
    assert "norm.user@x.com" not in text


# ---------- 16. dry-run 不修改任何文件 ----------
def test_dry_run_no_modification(ws_dir):
    spec = {"专加": {7: {"A": "dr@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("dr@x.com", 400, 0.5)])
    before = p.read_bytes()
    s = run(p, fx, apply_local=False)
    assert s["rows_written"] == 1  # 计划里有 1 行待写
    assert s["modified"] is False
    assert p.read_bytes() == before
    assert not os.path.exists("backups")  # 未触发备份


# ---------- 17. apply-local 只改副本，不改原始文件；CLI 拒绝写原件 ----------
def test_apply_only_touches_copy_and_cli_guards(ws_dir):
    spec = {"专加": {7: {"A": "g@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    original = ws_dir / "收卡记录表-9.9.xlsx"
    build_workbook(str(original), spec)
    shutil.copy2(str(original), str(ws_dir / COPY_NAME))
    make_fixture(str(ws_dir / "fx.json"), [rec("g@x.com", 400, 0.5)])
    orig_hash_before = sync.sha256_file(str(original))

    rc = cli.main(["--source-fixture", "fx.json", "--input", COPY_NAME,
                   "--date", DATE, "--apply-local"])
    assert rc == 0
    assert sync.sha256_file(str(original)) == orig_hash_before  # 原件未动

    # CLI 拒绝把原始文件名作为 --input 写入
    rc2 = cli.main(["--source-fixture", "fx.json", "--input", str(original),
                    "--date", DATE, "--apply-local"])
    assert rc2 == 2
    # 也拒绝普通文件名
    other = ws_dir / "随便.xlsx"
    shutil.copy2(str(original), str(other))
    rc3 = cli.main(["--source-fixture", "fx.json", "--input", str(other),
                    "--date", DATE, "--apply-local"])
    assert rc3 == 2


# ---------- 18. 写入后重读与预期一致（apply 内置校验 + 二次独立重读） ----------
def test_reread_matches_expected(ws_dir):
    spec = {"专加": {7: {"A": "rr@x.com", "H": 65, "I": 4.6}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("rr@x.com", 400, 0.5)])
    s = run(p, fx, apply_local=True)
    assert s["verify"]["failures"] == []
    for sheet, ref, kind, value in s["write_plan"]:
        c = read_cells(str(p), sheet, [ref])[ref]
        got = float(c["value"])
        assert abs(got - value) < 1e-9, f"{sheet}!{ref}: {got} != {value}"


# ---------- 附加：日期过滤、非目标表不受影响 ----------
def test_date_filter_and_other_sheets_untouched(ws_dir):
    spec = {"专加": {7: {"A": "df@x.com", "H": 10, "I": 5}}, "代加": {}}
    p, fx = make_copy(ws_dir, spec, [rec("df@x.com", 5, 5, date="2026-09-07")])
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("source_date_mismatch") == 1
    assert s["rows_written"] == 0

    spec2 = {"专加": {7: {"A": "df@x.com", "H": 10, "I": 5}},
             "代加": {}, "其他表": {}}
    p2 = ws_dir / COPY_NAME
    build_workbook(str(p2), {"专加": spec2["专加"], "代加": {}})
    # 手动补一个无关工作表验证不被改动
    import openpyxl
    wb = openpyxl.load_workbook(str(p2))
    wb.create_sheet("其他表")["A1"] = "无关数据"
    wb.save(str(p2))
    fx2 = ws_dir / "fx2.json"
    make_fixture(str(fx2), [rec("df@x.com", 10, 5)])
    entries_before = {}
    with zipfile.ZipFile(str(p2)) as z:
        for i in z.infolist():
            entries_before[i.filename] = z.read(i.filename)
    run(p2, fx2, apply_local=True)
    with zipfile.ZipFile(str(p2)) as z:
        names_now = [i.filename for i in z.infolist()]
        assert names_now == list(entries_before.keys())  # 条目集合与顺序不变
        changed = [n for n, d in entries_before.items() if z.read(n) != d]
    assert all(("/worksheets/" in n and n.endswith(".xml")) or n == "xl/workbook.xml"
               for n in changed), changed
    assert not any("其他" in n or "sharedStrings" in n for n in changed)
