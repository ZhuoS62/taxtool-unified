"""测试公共工具：用 openpyxl 构造最小测试工作簿（仅用于生成 fixture 文件），
并独立注入公式缓存值（不走生产写代码，避免自证）。"""
from __future__ import annotations

import json
import os
import re
import zipfile
from typing import Optional

import openpyxl

HEADER_ROW = 6
HEADERS = {1: "微软账号", 6: "昨日余额", 7: "昨日加卡量", 8: "实时余额", 9: "平均汇率"}


def build_workbook(path: str, spec: dict, headers: Optional[dict] = None):
    """spec: {sheet_name: {row: {col_letter: value}}}
    value 可为 数字 / 字符串 / ("f", 公式文本) / ("f", 公式文本, 缓存值)。
    headers: 列号->表头文字覆盖（测试表头缺失/错误场景）。
    """
    hdr = dict(HEADERS)
    if headers:
        for k, v in headers.items():
            if v is None:
                hdr.pop(int(k), None)
            else:
                hdr[int(k)] = v
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    caches = {}
    for sheet, rows in spec.items():
        ws = wb.create_sheet(sheet)
        for col, text in hdr.items():
            ws.cell(row=HEADER_ROW, column=col, value=text)
        for r, cells in rows.items():
            for col, v in cells.items():
                ref = f"{col}{r}"
                if isinstance(v, tuple) and v[0] == "f":
                    ws[ref] = "=" + v[1]
                    if len(v) > 2 and v[2] is not None:
                        caches.setdefault(sheet, {})[ref] = v[2]
                elif v is not None:
                    ws[ref] = v
    wb.save(path)
    if caches:
        _inject_cached(path, spec_keys=list(spec), caches=caches)


def _inject_cached(path: str, spec_keys, caches: dict):
    from card_audit_sync.workbook_adapter import WorkbookOOXML
    wb = WorkbookOOXML(path)
    replacements = {}
    for sheet, refs in caches.items():
        xml = wb.sheet_xml(sheet)
        for ref, cv in refs.items():
            pat = re.compile(r'(<c r="%s"(?:\s[^>]*?)?>)(<f(?:\s[^>]*)?>[^<]*</f>)(<v>\s*</v>)?' % ref)
            new_xml, n = pat.subn(lambda m: m.group(1) + m.group(2) + f"<v>{cv}</v>", xml, count=1)
            assert n == 1, f"注入缓存失败 {sheet}!{ref}"
            xml = new_xml
        replacements[wb.sheet_paths[sheet]] = xml
    tmp = path + ".tmp"
    wb.save(tmp, replacements)
    os.replace(tmp, path)


def make_fixture(path: str, records: list, page_date: str = "2026-09-08"):
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"source": "pytest", "page_date": page_date, "records": records},
                  f, ensure_ascii=False, indent=2)


def rec(account, face, rate, date="2026-09-08", **kw):
    d = {"date": date, "xbox_account": account, "country": kw.get("country", "US"),
         "total_face": face, "avg_rate": rate,
         "total_value": kw.get("total_value", 1), "txn_count": kw.get("txn_count", 1)}
    return d


def read_cells(path: str, sheet: str, refs: list) -> dict:
    """独立读取：直接解析 XML，返回 {ref: {'formula':..,'value':..,'t':..}}。"""
    from card_audit_sync.workbook_adapter import WorkbookOOXML
    wb = WorkbookOOXML(path)
    out = {}
    for ref in refs:
        c = wb.get_cell(sheet, ref)
        out[ref] = None if c is None else {
            "formula": c.formula, "value": c.value, "t": c.cell_type}
    return out
