"""平均汇率新公式的绿色标记回归测试。"""
from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile

from card_audit_sync import sync
from card_audit_sync.models import SourceRecord
from card_audit_sync.workbook_adapter import WorkbookOOXML
from conftest import build_workbook

DATE = "2026-09-08"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _fill_rgb(path, sheet, ref):
    wb = WorkbookOOXML(str(path))
    cell = wb.get_cell(sheet, ref)
    assert cell is not None
    sid = wb._style_id_from_attrs(cell.attrs)
    if sid is None:
        return None
    with zipfile.ZipFile(path) as archive:
        styles = ET.fromstring(archive.read("xl/styles.xml"))
    xfs = list(styles.find(NS + "cellXfs"))
    fills = list(styles.find(NS + "fills"))
    fill_id = int(xfs[sid].get("fillId", "0"))
    fg = fills[fill_id].find(NS + "patternFill/" + NS + "fgColor")
    return None if fg is None else fg.get("rgb")


def test_only_new_formula_rate_cells_get_green_fill(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    build_workbook(str(source), {
        "专加": {
            7: {"A": "new@x.com", "H": 65, "I": 4.6},
            8: {"A": "old@x.com", "H": ("f", "F8+G8", 65),
                "I": ("f", "(65*4.6)/H8", 4.6)},
        },
        "代加": {},
    })
    summary = sync.run_sync(
        str(source),
        [
            SourceRecord(account="new@x.com", date=DATE, country="US",
                         total_face=400, avg_rate=0.5),
            SourceRecord(account="old@x.com", date=DATE, country="US",
                         total_face=100, avg_rate=None),
        ],
        DATE,
        apply_local=True,
        output_path=str(output),
        report_dir=str(tmp_path / "reports"),
        allow_partial=True,
    )

    assert summary["modified"] is True, summary.get("apply_error")
    out = WorkbookOOXML(str(output))
    assert out.get_cell("专加", "I7").is_formula
    assert out.get_cell("专加", "I8").is_formula
    assert _fill_rgb(output, "专加", "I7") == "FF92D050"
    assert _fill_rgb(output, "专加", "I8") != "FF92D050"
