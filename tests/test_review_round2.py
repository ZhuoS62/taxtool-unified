"""第二轮审核修复的回归测试（问题 1/2/3/4/5）。"""
import json
import os
import zipfile

import pytest

from card_audit_sync import daily, source_adapter, sync
from card_audit_sync.models import SourceRecord
from card_audit_sync.workbook_adapter import WorkbookOOXML
from conftest import build_workbook, read_cells, rec

DATE = "2026-09-08"
COPY_NAME = "收卡记录表_本地测试副本.xlsx"


@pytest.fixture
def ws_dir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("FINANCE_USERNAME", "u")
    monkeypatch.setenv("FINANCE_PASSWORD", "p")
    return tmp_path


def make_wb(tmp_path, name, spec, headers=None):
    p = tmp_path / name
    build_workbook(str(p), spec, headers=headers)
    return p


def fake(records, batch="2026-09-09 03:04:11.387324"):
    def f(date=None):
        return list(records), {"batch_import_time": batch, "url": "fake", "note": "t"}
    return f


def set_cell_raw(path, sheet, ref, fragment):
    """测试辅助：把 sheet 里 ref 单元格整体替换成给定 XML 片段。"""
    wb = WorkbookOOXML(str(path))
    entry = wb.sheet_paths[sheet]
    import re
    xml = wb.entries[entry].decode("utf-8")
    pat = WorkbookOOXML._cell_pattern(ref)
    m = pat.search(xml)
    assert m
    xml = xml[: m.start()] + fragment + xml[m.end():]
    tmp = str(path) + ".t"
    wb.save(tmp, {entry: xml})
    os.replace(tmp, path)


# ============ 问题一：daily 错误闭锁 ============
def test_daily_header_error_blocks_write(ws_dir, monkeypatch):
    src = make_wb(ws_dir, "收卡记录表-9.9.xlsx",
                  {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}},
                  headers={1: "微软帐号"})
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        fake([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]))
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc != 0
    assert not (ws_dir / "收卡记录表-9.9-已同步.xlsx").exists()
    assert src.read_bytes()  # 输入完好可查


def test_daily_verify_failure_blocks_write(ws_dir, monkeypatch):
    make_wb(ws_dir, "收卡记录表-9.9.xlsx",
            {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        fake([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]))
    orig_save = WorkbookOOXML.save

    def tampering_save(self, out_path, replacements):
        orig_save(self, out_path, replacements)
        with zipfile.ZipFile(out_path) as z:
            items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
        entry = self.sheet_paths["专加"]
        xml = dict(items)[entry].decode("utf-8")
        xml, _ = WorkbookOOXML.set_number(xml, "A6", 999)      # 越界篡改表头行
        items = [(n, xml.encode("utf-8") if n == entry else d) for n, d in items]
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, d in items:
                z.writestr(n, d)

    monkeypatch.setattr(WorkbookOOXML, "save", tampering_save)
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc != 0
    assert not (ws_dir / "收卡记录表-9.9-已同步.xlsx").exists()


def test_daily_input_race_blocks_write(ws_dir, monkeypatch):
    src = make_wb(ws_dir, "收卡记录表-9.9.xlsx",
                  {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    monkeypatch.setattr(daily.site_adapter, "collect_from_site",
                        fake([SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)]))
    orig = WorkbookOOXML.read_rows
    flag = {"done": False}

    def race(self, sheet):
        out = orig(self, sheet)
        if not flag["done"]:
            flag["done"] = True
            d = bytearray(src.read_bytes()); d[-1] ^= 1
            src.write_bytes(bytes(d))
        return out

    monkeypatch.setattr(WorkbookOOXML, "read_rows", race)
    rc = daily.main(["收卡记录表-9.9.xlsx", "--write"])
    assert rc != 0
    assert not (ws_dir / "收卡记录表-9.9-已同步.xlsx").exists()


# ============ 问题二：拒绝 bool ============
@pytest.mark.parametrize("bad", [True, False])
def test_bool_total_face_rejected(ws_dir, bad):
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "b@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    before = p.read_bytes()
    rec_obj = SourceRecord(account="b@x.com", total_face=bad, avg_rate=5)
    s = sync.run_sync(str(p), [rec_obj], DATE, apply_local=True,
                      report_dir="reports", allow_partial=True)
    assert s["write_plan"] == []           # bool 不得被当成 1/0 写入
    assert "invalid_source_amount" in s["anomaly_counts"]
    assert p.read_bytes() == before


@pytest.mark.parametrize("bad", [True, False])
def test_bool_avg_rate_no_partial_fgh(ws_dir, bad):
    """avg_rate 为 bool：整行拒绝，不得产生任何部分 F/G/H 写入。"""
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "b@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    before = p.read_bytes()
    s = sync.run_sync(str(p), [SourceRecord(account="b@x.com", total_face=400, avg_rate=bad)],
                      DATE, apply_local=True, report_dir="reports", allow_partial=True)
    assert s["write_plan"] == []
    assert "invalid_source_rate" in s["anomaly_counts"]
    assert p.read_bytes() == before


def test_bool_via_json_roundtrip(ws_dir):
    """JSON true/false 经 load_fixture 同样被拒绝。"""
    fx = ws_dir / "fx.json"
    fx.write_text(json.dumps({"records": [
        {"date": DATE, "xbox_account": "j@x.com", "total_face": True, "avg_rate": 5},
        {"date": DATE, "xbox_account": "j2@x.com", "total_face": 10, "avg_rate": False},
    ]}), encoding="utf-8")
    records = source_adapter.load_fixture(str(fx))
    assert records[0].total_face is True and records[1].avg_rate is False
    p = make_wb(ws_dir, COPY_NAME, {"专加": {
        7: {"A": "j@x.com", "H": 65, "I": 4.6},
        8: {"A": "j2@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    before = p.read_bytes()
    s = sync.run_sync(str(p), records, DATE, apply_local=True,
                      report_dir="reports", allow_partial=True)
    assert s["write_plan"] == []
    assert p.read_bytes() == before


# ============ 问题三：verify → os.replace 窗口 ============
def test_input_change_after_verify_blocks_replace(ws_dir, monkeypatch):
    """_verify 已通过后输入才发生变化：替换前二次 SHA 核对必须拦下。"""
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    out = ws_dir / "out.xlsx"
    orig_verify = sync._verify

    def verify_then_race(orig_path, tmp_path, res, replacements):
        ok, fail = orig_verify(orig_path, tmp_path, res, replacements)
        d = bytearray(p.read_bytes()); d[-1] ^= 1     # verify 之后改输入
        p.write_bytes(bytes(d))
        return ok, fail

    monkeypatch.setattr(sync, "_verify", verify_then_race)
    s = sync.run_sync(str(p), [SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)],
                      DATE, apply_local=True, report_dir="reports", output_path=str(out))
    assert s["modified"] is False
    assert s["anomaly_counts"].get("input_changed_before_replace") == 1
    assert "替换前" in s["apply_error"]
    assert not out.exists()                            # 派生文件未产出
    assert not os.path.exists(str(out) + ".pending")   # 临时文件已清理


def test_flock_serializes_concurrent_apply(ws_dir):
    """另一个协作进程持有输入锁时，本次写入必须直接放弃。"""
    import fcntl
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    holder = open(str(p), "rb")
    fcntl.flock(holder.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    try:
        s = sync.run_sync(str(p), [SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5)],
                          DATE, apply_local=True, report_dir="reports")
        assert s["modified"] is False
        assert "独占锁" in s["apply_error"]
    finally:
        fcntl.flock(holder.fileno(), fcntl.LOCK_UN)
        holder.close()


# ============ 问题四：网站汇率 0 与旧 I 无效的组合 ============
@pytest.mark.parametrize("kind", ["nan", "inf", "text", "formula_no_cache"])
def test_rate_zero_keeps_any_invalid_old_i(ws_dir, kind):
    """旧 H 有效 + 网站汇率=0：F/G/H 照常更新，旧 I 即便 NaN/Inf/文本/公式
    一律原样保留（XML 片段级不变），不整行拒绝、不阻断产出。"""
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "z@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    frags = {
        "nan": '<c r="I7"><v>NaN</v></c>',
        "inf": '<c r="I7"><v>INF</v></c>',
        "text": '<c r="I7" t="inlineStr"><is><t>待确认</t></is></c>',
        "formula_no_cache": '<c r="I7"><f>(1*2)/3</f></c>',
    }
    set_cell_raw(p, "专加", "I7", frags[kind])

    def i_fragment(path):
        xml = WorkbookOOXML(str(path)).sheet_xml("专加")
        m = WorkbookOOXML._cell_pattern("I7").search(xml)
        return m.group(0)

    i_xml_before = i_fragment(p)
    s = sync.run_sync(str(p), [SourceRecord(account="z@x.com", total_face=400, avg_rate=0)],
                      DATE, apply_local=True, report_dir="reports")
    assert s["critical_anomaly_count"] == 0        # 不属关键异常，不阻断
    assert s["modified"] is True
    cells = read_cells(str(p), "专加", ["F7", "G7", "H7"])
    assert (float(cells["F7"]["value"]), float(cells["G7"]["value"]),
            float(cells["H7"]["value"])) == (65, 400, 465)
    assert i_fragment(p) == i_xml_before            # 旧 I 逐字节不变


def test_rate_zero_but_old_h_invalid_still_rejects_row(ws_dir):
    """旧 H 无法计算新 H（文本）：即便汇率=0 也整行拒绝。"""
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "z@x.com", "H": "非数字", "I": 4.6}},
                                    "代加": {}})
    before = p.read_bytes()
    s = sync.run_sync(str(p), [SourceRecord(account="z@x.com", total_face=400, avg_rate=0)],
                      DATE, apply_local=True, report_dir="reports")
    assert s["write_plan"] == []
    assert "old_balance_not_numeric" in s["anomaly_counts"]
    assert p.read_bytes() == before


# ============ 问题五：关键异常默认阻断 ============
def test_not_found_blocks_by_default(ws_dir):
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "d@x.com", "H": 65, "I": 4.6}}, "代加": {}})
    before = p.read_bytes()
    out = ws_dir / "out.xlsx"
    recs = [SourceRecord(account="d@x.com", total_face=400, avg_rate=0.5),
            SourceRecord(account="ghost@x.com", total_face=10, avg_rate=2)]
    s = sync.run_sync(str(p), recs, DATE, apply_local=True, report_dir="reports",
                      output_path=str(out))
    assert s["critical_anomaly_count"] == 1
    assert s["modified"] is False and "关键异常" in s["apply_error"]
    assert not out.exists() and p.read_bytes() == before
    # 显式 allow_partial 后：有效行写入，残缺行保持原样
    s2 = sync.run_sync(str(p), recs, DATE, apply_local=True, report_dir="reports",
                       output_path=str(out), allow_partial=True)
    assert s2["modified"] is True
    cells = read_cells(str(out), "专加", ["F7", "G7", "H7"])
    assert (float(cells["F7"]["value"]), float(cells["G7"]["value"]),
            float(cells["H7"]["value"])) == (65, 400, 465)


def test_old_rate_missing_resets_by_default(ws_dir):
    p = make_wb(ws_dir, COPY_NAME, {"专加": {7: {"A": "m@x.com", "H": 65}}, "代加": {}})
    out = ws_dir / "out.xlsx"
    s = sync.run_sync(str(p), [SourceRecord(account="m@x.com", total_face=100, avg_rate=5)],
                      DATE, apply_local=True, report_dir="reports", output_path=str(out))
    assert s["modified"] is True
    assert s["anomaly_counts"].get("old_rate_missing_reset") == 1
    assert s["critical_anomaly_count"] == 0
    cells = read_cells(str(out), "专加", ["F7", "G7", "H7", "I7"])
    assert cells["F7"] is None
    assert float(cells["G7"]["value"]) == 100
    assert float(cells["H7"]["value"]) == 100
    assert float(cells["I7"]["value"]) == 5


def test_benign_infos_do_not_block(ws_dir):
    """source_rate_zero / no_previous_inventory 是正常业务分支，不阻断。"""
    p = make_wb(ws_dir, COPY_NAME, {"专加": {
        7: {"A": "q1@x.com", "H": 65, "I": 4.6},
        8: {"A": "q2@x.com"},
    }, "代加": {}})
    out = ws_dir / "out.xlsx"
    recs = [SourceRecord(account="q1@x.com", total_face=400, avg_rate=0),
            SourceRecord(account="q2@x.com", total_face=50, avg_rate=6)]
    s = sync.run_sync(str(p), recs, DATE, apply_local=True, report_dir="reports",
                      output_path=str(out))
    assert s["modified"] is True and s["critical_anomaly_count"] == 0
    cells = read_cells(str(out), "专加", ["I7", "G8", "H8", "I8"])
    assert cells["I7"]["formula"] == "(65*4.6+400*0)/H7"  # 有旧库存：按零汇率重算
    assert float(cells["I8"]["value"]) == 6            # 无库存：I=网站汇率
