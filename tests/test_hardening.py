"""问题一~三加固测试：表头 fail-closed、NaN/Inf 拒绝、并发/越界写入保护。"""
import math
import os
import zipfile

import pytest

from card_audit_sync import source_adapter, sync
from card_audit_sync.models import SourceRecord
from card_audit_sync.workbook_adapter import HeaderError, WorkbookOOXML
from conftest import build_workbook, rec

DATE = "2026-09-08"
COPY_NAME = "收卡记录表_本地测试副本.xlsx"


@pytest.fixture
def ws_dir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    return tmp_path


def make_copy(tmp_path, spec, records, headers=None):
    p = tmp_path / COPY_NAME
    build_workbook(str(p), spec, headers=headers)
    fx = tmp_path / "fx.json"
    import json
    with open(str(fx), "w", encoding="utf-8") as f:
        json.dump({"records": records}, f, ensure_ascii=False)
    return p, fx


def run(p, fx, apply_local):
    records = source_adapter.load_fixture(str(fx))
    return sync.run_sync(str(p), records, DATE, apply_local=apply_local,
                         report_dir="reports")


# ============ 问题一：表头 fail-closed ============
SPEC_OK = {"专加": {7: {"A": "h@x.com", "H": 65, "I": 4.6}}, "代加": {}}


def _records(acct="h@x.com"):
    return [rec(acct, 400, 0.5)]


def test_header_wrong_account_label_blocks(ws_dir):
    p, fx = make_copy(ws_dir, SPEC_OK, _records(), headers={1: "微软帐号"})  # 错字
    before = p.read_bytes()
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("target_header_invalid") == 2   # 两张表都缺
    assert s["write_plan"] == []
    assert s["modified"] is False
    assert "表头校验失败" in s["apply_error"]
    assert p.read_bytes() == before                                 # 字节完全不变


def test_header_missing_G_label_blocks(ws_dir):
    p, fx = make_copy(ws_dir, SPEC_OK, _records(), headers={7: None})   # 删掉“昨日加卡量”
    before = p.read_bytes()
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("target_header_invalid") == 2  # 两张表都受影响
    a = [x for x in s["anomalies"] if x["kind"] == "target_header_invalid"][0]
    assert "昨日加卡量" in a["detail"] and "拒绝" in a["detail"]
    assert p.read_bytes() == before


def test_header_missing_I_label_blocks(ws_dir):
    p, fx = make_copy(ws_dir, SPEC_OK, _records(), headers={9: "汇率?"})
    before = p.read_bytes()
    s = run(p, fx, apply_local=True)
    assert s["anomaly_counts"].get("target_header_invalid") == 2  # 两张表都受影响
    assert "平均汇率" in s["anomalies"][0]["detail"]
    assert p.read_bytes() == before


def test_find_header_raises_directly(ws_dir):
    p = ws_dir / "hdr.xlsx"
    build_workbook(str(p), SPEC_OK, headers={8: "实时余额X"})
    wb = WorkbookOOXML(str(p))
    with pytest.raises(HeaderError):
        wb.find_header("专加")


# ============ 问题二：NaN / Infinity ============
def test_nan_face_and_rate_blocked(ws_dir):
    cases = [
        ("total_face NaN", SourceRecord(account="n@x.com", total_face=float("nan"), avg_rate=5)),
        ("total_face inf", SourceRecord(account="n@x.com", total_face=float("inf"), avg_rate=5)),
        ("total_face -inf", SourceRecord(account="n@x.com", total_face=float("-inf"), avg_rate=5)),
        ("avg_rate NaN", SourceRecord(account="n@x.com", total_face=100, avg_rate=float("nan"))),
        ("avg_rate inf", SourceRecord(account="n@x.com", total_face=100, avg_rate=float("inf"))),
    ]
    for i, (label, record) in enumerate(cases):
        spec = {"专加": {7: {"A": "n@x.com", "H": 65, "I": 4.6}}, "代加": {}}
        p = ws_dir / f"copy_nonfinite_{i}.xlsx"
        build_workbook(str(p), spec)
        before = p.read_bytes()
        s = sync.run_sync(str(p), [record], DATE, apply_local=True, report_dir="reports")
        assert s["write_plan"] == [], f"{label} 不应产生写入计划"
        assert p.read_bytes() == before, f"{label} 不得修改工作簿"
        kinds = set(s["anomaly_counts"])
        assert kinds & {"invalid_source_amount", "invalid_source_rate"}, label


def test_nan_legacy_cache_blocked(ws_dir):
    """旧 H 缓存 NaN：整行跳过，不改工作簿。"""
    spec = {"专加": {7: {"A": "c@x.com", "H": ("f", "F7+G7", "NaN"), "I": 4.6}}, "代加": {}}
    p = ws_dir / "copy_nan_cache.xlsx"
    build_workbook(str(p), spec)
    before = p.read_bytes()
    s = sync.run_sync(str(p), [SourceRecord(account="c@x.com", total_face=100, avg_rate=5)],
                      DATE, apply_local=True, report_dir="reports")
    assert s["write_plan"] == []
    assert p.read_bytes() == before
    assert "old_balance_not_finite" in s["anomaly_counts"]


def test_fmt_num_rejects_nonfinite():
    from card_audit_sync.workbook_adapter import fmt_num
    for bad in (float("nan"), float("inf"), float("-inf")):
        with pytest.raises(ValueError):
            fmt_num(bad)


def test_as_number_rejects_nan_text():
    from card_audit_sync.models import CellInfo
    c = CellInfo(ref="H7", col="H", row=7, attrs="", value="NaN")
    assert c.as_number() is None
    c2 = CellInfo(ref="H7", col="H", row=7, attrs="", value="inf")
    assert c2.as_number() is None


# ============ 问题三：并发与越界保护 ============
def _patch_save_tamper(monkeypatch, mode):
    """在 wb.save 产出临时文件后篡改它，验证 _verify 能拦住。

    mode: target_cell -> 篡改目标表非计划单元格 A1；
          other_sheet -> 篡改非目标工作表；
          extra_sheet -> 新增一个额外工作表条目。
    """
    orig = WorkbookOOXML.save

    def patched(self, out_path, replacements):
        orig(self, out_path, replacements)
        with zipfile.ZipFile(out_path) as z:
            items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
            names = [i.filename for i in z.infolist()]
        items = list(items)
        if mode == "target_cell":
            entry = self.sheet_paths["专加"]
            xml = dict(items)[entry].decode("utf-8")
            xml, _ = WorkbookOOXML.set_number(xml, "A6", 999)   # 越界改表头行 A6
            items = [(n, xml.encode("utf-8") if n == entry else d) for n, d in items]
        elif mode == "other_sheet":
            entry = self.sheet_paths["代加"]
            items = [(n, d + b"<!--tamper-->" if n == entry else d) for n, d in items]
        elif mode == "extra_entry":
            items.append(("xl/TAMPERED.txt", b"x"))
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, d in items:
                z.writestr(n, d)

    monkeypatch.setattr(WorkbookOOXML, "save", patched)


def test_verify_rejects_out_of_plan_target_cell_change(ws_dir, monkeypatch):
    _patch_save_tamper(monkeypatch, "target_cell")
    p, fx = make_copy(ws_dir, {"专加": {7: {"A": "v@x.com", "H": 65, "I": 4.6}}, "代加": {}},
                      _records("v@x.com"))
    s = run(p, fx, apply_local=True)
    assert s["modified"] is False
    assert "校验失败" in s.get("apply_error", "")
    assert "计划之外" in s["apply_error"] or "workbook" in s["apply_error"]


def test_verify_rejects_other_sheet_change(ws_dir, monkeypatch):
    _patch_save_tamper(monkeypatch, "other_sheet")
    p, fx = make_copy(ws_dir, {"专加": {7: {"A": "v@x.com", "H": 65, "I": 4.6}}, "代加": {7: {"A": "z@x.com", "H": 65}}},
                      _records("v@x.com"))
    s = run(p, fx, apply_local=True)
    assert s["modified"] is False
    assert "校验失败" in s.get("apply_error", "")


def test_verify_rejects_added_entry(ws_dir, monkeypatch):
    _patch_save_tamper(monkeypatch, "extra_entry")
    p, fx = make_copy(ws_dir, {"专加": {7: {"A": "v@x.com", "H": 65, "I": 4.6}}, "代加": {}},
                      _records("v@x.com"))
    s = run(p, fx, apply_local=True)
    assert s["modified"] is False
    assert "校验失败" in s.get("apply_error", "")


def test_input_changed_before_apply_blocks_write(ws_dir, monkeypatch):
    """快照后（run_sync 读完输入 SHA/表后）输入被并发改动：
    必须在真正写入前复查出 SHA 不一致，放弃写入。"""
    p, fx = make_copy(ws_dir, {"专加": {7: {"A": "v@x.com", "H": 65, "I": 4.6}}, "代加": {}},
                      _records("v@x.com"))
    records = source_adapter.load_fixture(str(fx))
    orig_read_rows = WorkbookOOXML.read_rows
    flag = {"done": False}

    def read_then_tamper(self, sheet):
        out = orig_read_rows(self, sheet)
        if not flag["done"]:
            flag["done"] = True
            d = bytearray(p.read_bytes())
            d[-1] ^= 0x01          # 另一个进程改了输入文件
            p.write_bytes(bytes(d))
        return out

    monkeypatch.setattr(WorkbookOOXML, "read_rows", read_then_tamper)
    s = sync.run_sync(str(p), records, DATE, apply_local=True, report_dir="reports")
    assert s["modified"] is False
    assert s["anomaly_counts"].get("input_changed_before_apply") == 1
    assert "输入文件在快照后已被修改" in s["apply_error"]
    assert not os.path.exists("backups")          # 未触发备份/写入
