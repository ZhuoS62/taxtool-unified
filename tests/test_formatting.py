"""业务写入后的对齐与平均汇率显示格式。"""
from pathlib import Path
import os
import shutil

import pytest

from card_audit_sync import sync
from card_audit_sync.models import SourceRecord
from card_audit_sync.workbook_adapter import WorkbookOOXML


REAL = Path(os.environ.get(
    "TAXTOOL_WORKBOOK_0912", Path(__file__).parents[1] / "收卡记录表-9.12.xlsx"
))
pytestmark = pytest.mark.skipif(not REAL.exists(), reason="当前业务工作簿不存在")


def _style_info(wb, sheet, ref):
    cell = wb.get_cell(sheet, ref)
    assert cell is not None
    sid = wb._style_id_from_attrs(cell.attrs)
    assert sid is not None, f"{sheet}!{ref} 没有样式编号"
    return cell, wb._style_specs[sid]


def test_newly_inserted_cells_are_centered_and_rate_has_four_decimals(tmp_path):
    """目标 XML 原本缺少 F/G/I 时，新增单元格仍继承居中和 I 四位小数样式。"""
    source = tmp_path / REAL.name
    output = tmp_path / "收卡记录表-9.12-样式测试.xlsx"
    shutil.copy2(REAL, source)

    before = WorkbookOOXML(str(source))
    rows = dict(before.iter_rows("专加"))
    account = rows[378]["A"].text
    records = [SourceRecord(
        account=account, date="2026-09-11", country="US",
        total_face=100, avg_rate=5.123456, total_value=512.3456, txn_count=1,
    )]
    summary = sync.run_sync(
        str(source), records, "2026-09-11", apply_local=True,
        output_path=str(output), report_dir=str(tmp_path / "reports"),
    )
    assert summary["modified"] is True, summary.get("apply_error")

    wb = WorkbookOOXML(str(output))
    for ref in ("F378", "G378", "H378"):
        cell, spec = _style_info(wb, "专加", ref)
        assert spec["alignment"].get("horizontal") == "center"
        assert spec["alignment"].get("vertical") == "center"
    rate_cell, rate_spec = _style_info(wb, "专加", "I378")
    assert rate_spec["alignment"].get("horizontal") == "center"
    assert rate_spec["alignment"].get("vertical") == "center"
    assert rate_spec["numFmtId"] == 179 or "0.0000" in rate_spec["formatCode"]
    assert rate_cell.formula is None
    assert float(rate_cell.value) == 5.123456
