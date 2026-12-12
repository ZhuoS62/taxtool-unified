"""在真实 WPS 工作簿（9.9 快照）的临时副本上验证：
最小化 OOXML 写入不破坏 cellimages/自定义部件/媒体/无关工作表。
若原始文件不存在则跳过（不应伪造通过）。"""
from __future__ import annotations

import os
import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

from card_audit_sync import source_adapter, sync
from card_audit_sync.workbook_adapter import WorkbookOOXML

REAL = Path(os.environ.get(
    "TAXTOOL_WORKBOOK_0909", Path.home() / "Desktop/整理金额及汇率/收卡记录表-9.9.xlsx"
))
pytestmark = pytest.mark.skipif(not REAL.exists(), reason="真实工作簿不存在")

COPY_NAME = "收卡记录表_本地测试副本.xlsx"


def assert_formula_styles_only(original, updated, workbook):
    """允许为两个新汇率公式追加绿色样式，原有样式定义必须完整保留。"""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    before = ET.fromstring(original)
    after = ET.fromstring(updated)
    fills = after.find(ns + "fills")
    formats = after.find(ns + "cellXfs")
    formula_styles = {
        workbook._style_id_from_attrs(workbook.get_cell("专加", ref).attrs)
        for ref in ("I10", "I11")
    }
    green_ids = {int(formats[sid].get("fillId")) for sid in formula_styles}
    for fid in green_ids:
        pattern = fills[fid].find(ns + "patternFill")
        assert pattern.get("patternType") == "solid"
        assert pattern.find(ns + "fgColor").get("rgb") == "FF92D050"

    for name, allowed in (("fills", green_ids), ("cellXfs", formula_styles)):
        old, new = before.find(ns + name), after.find(ns + name)
        assert int(new.get("count")) == len(new)
        assert set(range(len(old), len(new))) <= allowed
        del new[len(old):]
        new.set("count", old.get("count"))
    assert ET.tostring(after) == ET.tostring(before)


@pytest.fixture
def real_copy(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    dst = tmp_path / COPY_NAME
    shutil.copy2(REAL, dst)
    return dst


def test_real_workbook_apply_preserves_structure(real_copy, tmp_path, monkeypatch):
    spec_records = [
        # 专加!11 行: bzvdvoxl11 H=65 I=4.6 —— 规则6 官方示例数字
        {"date": "2026-09-08", "xbox_account": "  BZVDVOXL11@OUTLOOK.COM\u200b ",
         "country": "US", "total_face": 400, "avg_rate": 0.5,
         "total_value": 200, "txn_count": 2},
        # 专加!10 行: axpqajti30507 H=265 I=4.4 —— 网站汇率 0
        {"date": "2026-09-08", "xbox_account": "axpqajti30507@outlook.com",
         "country": "US", "total_face": 100, "avg_rate": 0,
         "total_value": 0, "txn_count": 1},
        # 代加!8 行: H 为共享公式 =F8+G8 缓存0，无旧库存
        {"date": "2026-09-08", "xbox_account": "beibblbt1227@outlook.com",
         "country": "CZ", "total_face": 20, "avg_rate": 5,
         "total_value": 100, "txn_count": 1},
    ]
    fx = tmp_path / "fx.json"
    fx.write_text('{"records": %s}' % __import__("json").dumps(spec_records),
                  encoding="utf-8")
    records = source_adapter.load_fixture(str(fx))
    real_sha_before = sync.sha256_file(str(REAL))

    with zipfile.ZipFile(REAL) as z:
        names_before = [i.filename for i in z.infolist()]
        data_before = {n: z.read(n) for n in names_before}

    summary = sync.run_sync(str(real_copy), records, "2026-09-08",
                            apply_local=True, report_dir=str(tmp_path / "reports"))
    assert summary["modified"] is True, summary.get("apply_error")
    assert summary["anomaly_counts"].get("g_already_populated") is None

    with zipfile.ZipFile(real_copy) as z:
        assert z.testzip() is None
        names_after = [i.filename for i in z.infolist()]
        assert names_after == names_before            # 条目与顺序完全一致
        changed = [n for n in names_after if z.read(n) != data_before[n]]
    sheet1 = WorkbookOOXML(str(REAL)).sheet_paths["专加"]
    sheet2 = WorkbookOOXML(str(REAL)).sheet_paths["代加"]
    assert set(changed) <= {sheet1, sheet2, "xl/workbook.xml", "xl/styles.xml"}
    wb = WorkbookOOXML(str(real_copy))
    assert_formula_styles_only(data_before["xl/styles.xml"], wb.entries["xl/styles.xml"], wb)
    # WPS 关键部件逐字节未动
    for keep in ["xl/cellimages.xml", "xl/_rels/cellimages.xml.rels",
                 "xl/metadata.xml", "customXml/item2.xml", "xl/sharedStrings.xml",
                 "xl/worksheets/sheet3.xml"]:
        assert keep not in changed
    with zipfile.ZipFile(real_copy) as z:
        for keep in ["xl/cellimages.xml", "xl/metadata.xml", "xl/sharedStrings.xml"]:
            assert z.read(keep) == data_before[keep]
    # 媒体文件数量不变
    assert (sum(n.startswith("xl/media/") for n in names_after)
            == sum(n.startswith("xl/media/") for n in names_before))

    # 目标单元格重读校验
    expect = {
        ("专加", "F11"): 65, ("专加", "G11"): 400, ("专加", "H11"): 465,
        ("专加", "I11"): (65 * 4.6 + 400 * 0.5) / 465,
        ("专加", "F10"): 265, ("专加", "G10"): 100, ("专加", "H10"): 365,
        ("代加", "G8"): 20,
    }
    for (sheet, ref), val in expect.items():
        got = float(wb.get_cell(sheet, ref).value)
        assert abs(got - val) < 1e-8, f"{sheet}!{ref}: {got} != {val}"
    assert wb.get_cell("专加", "I11").formula == "(65*4.6+400*0.5)/H11"
    # I10 按零汇率批次重算，公式使用新批次汇率 0
    assert wb.get_cell("专加", "I10").formula == "(265*4.4+100*0)/H10"
    assert abs(float(wb.get_cell("专加", "I10").value) - (265 * 4.4) / 365) < 1e-9
    # H8 共享公式保留，缓存更新为 20
    h8 = wb.get_cell("代加", "H8")
    assert h8.is_formula and h8.formula == "F8+G8"
    assert float(h8.value) == 20
    # 原始文件完全未动
    assert sync.sha256_file(str(REAL)) == real_sha_before
    # openpyxl 仍能打开（结构有效的旁证）
    import openpyxl
    wb2 = openpyxl.load_workbook(str(real_copy))
    assert "专加" in wb2.sheetnames and "代加" in wb2.sheetnames
