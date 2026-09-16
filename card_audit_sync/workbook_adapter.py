"""XLSX 最小侵入读写：ZIP + 原始 sheet XML 定点修改，绝不整包重写。

设计原因：工作簿含 WPS cellimages.xml（DISPIMG 图片公式）、customXml、
metadata.xml、vmlDrawing、100+ media 图片等扩展部件，openpyxl 保存会丢失
这些部件。本模块只在 ZIP 条目级别替换被修改的 sheet XML / workbook.xml，
其余条目逐字节原样复制。
"""
from __future__ import annotations

import copy
from html import escape
import posixpath
import re
import unicodedata
import zipfile
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

from .models import CellInfo, RowSnapshot

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

HEADER_LABELS = {
    "account": "微软账号",
    "F": "昨日余额",
    "G": "昨日加卡量",
    "H": "实时余额",
    "I": "平均汇率",
}


class HeaderError(Exception):
    """表头不完整/不可识别：fail-closed，绝不回退固定列。"""


def _unescape(s: str) -> str:
    s = (s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
         .replace("&apos;", "'"))
    s = re.sub(r"&#x([0-9a-fA-F]+);", lambda m: chr(int(m.group(1), 16)), s)
    s = re.sub(r"&#(\d+);", lambda m: chr(int(m.group(1))), s)
    return s.replace("&amp;", "&")


def col_to_index(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def fmt_num(v: float) -> str:
    import math
    v = float(v)
    if not math.isfinite(v):
        raise ValueError(f"禁止写入非有限数值: {v!r}")
    if v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    return repr(v)


class WorkbookOOXML:
    """内存中持有整个 xlsx 包，提供定点读写。"""

    FORMULA_RATE_GREEN_RGB = "FF92D050"

    def __init__(self, path: str):
        self.path = path
        with zipfile.ZipFile(path) as zf:
            self.infos: List[zipfile.ZipInfo] = zf.infolist()
            self.entries: Dict[str, bytes] = {i.filename: zf.read(i.filename) for i in self.infos}
        self.shared: List[str] = self._load_shared()
        self.sheet_paths: Dict[str, str] = self._map_sheets()
        self._style_specs = self._load_style_specs()
        self._formula_rate_style_cache: Dict[Optional[int], str] = {}
        self._styles_xml_override: Optional[str] = None

    # ---------- 包结构 ----------
    def _load_shared(self) -> List[str]:
        name = "xl/sharedStrings.xml"
        if name not in self.entries:
            return []
        xml = self.entries[name].decode("utf-8")
        out = []
        for si in re.findall(r"<si>(.*?)</si>", xml, re.S):
            out.append(_unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))))
        return out

    def _map_sheets(self) -> Dict[str, str]:
        wb = ET.fromstring(self.entries["xl/workbook.xml"])
        rels = ET.fromstring(self.entries["xl/_rels/workbook.xml.rels"])
        rid2target = {r.get("Id"): r.get("Target") for r in rels}
        out: Dict[str, str] = {}
        for s in wb.find(f"{{{NS_MAIN}}}sheets"):
            rid = s.get(f"{{{NS_R}}}id")
            target = rid2target[rid]
            p = target[1:] if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            out[s.get("name")] = p
        return out

    def _load_style_specs(self) -> Dict[int, dict]:
        """读取工作簿已有 cellXfs，供新增单元格复用原有样式。"""
        data = self.entries.get("xl/styles.xml")
        if not data:
            return {}
        try:
            root = ET.fromstring(data)
        except ET.ParseError:
            return {}
        ns = {"x": NS_MAIN}
        num_fmts = {}
        for item in root.findall("x:numFmts/x:numFmt", ns):
            try:
                num_fmts[int(item.get("numFmtId", "0"))] = item.get("formatCode", "")
            except ValueError:
                continue
        xfs = root.find("x:cellXfs", ns)
        if xfs is None:
            return {}
        specs = {}
        for sid, xf in enumerate(list(xfs)):
            attrs = dict(xf.attrib)
            try:
                num_id = int(attrs.get("numFmtId", "0"))
            except ValueError:
                num_id = 0
            alignment = xf.find("x:alignment", ns)
            align = dict(alignment.attrib) if alignment is not None else {}
            specs[sid] = {
                "attrs": attrs,
                "alignment": align,
                "numFmtId": num_id,
                "formatCode": num_fmts.get(num_id, ""),
            }
        return specs

    @staticmethod
    def _style_id_from_attrs(attrs: str) -> Optional[int]:
        m = re.search(r'\bs="(\d+)"', attrs or "")
        return int(m.group(1)) if m else None

    def _style_is_center(self, sid: Optional[int]) -> bool:
        if sid is None or sid not in self._style_specs:
            return False
        align = self._style_specs[sid]["alignment"]
        return align.get("horizontal") == "center" and align.get("vertical") == "center"

    def _style_is_four_decimal(self, sid: Optional[int]) -> bool:
        if sid is None or sid not in self._style_specs:
            return False
        spec = self._style_specs[sid]
        return spec["numFmtId"] == 179 or "0.0000" in spec["formatCode"]

    def _style_variant(self, base_sid: Optional[int], rate: bool) -> Optional[int]:
        """找到与 base 相同外观、但居中/四位小数的已有样式。"""
        if base_sid is not None:
            if self._style_is_center(base_sid) and (not rate or self._style_is_four_decimal(base_sid)):
                return base_sid
            base = self._style_specs.get(base_sid, {}).get("attrs", {})
        else:
            base = {}
        candidates = []
        for sid, spec in self._style_specs.items():
            if not self._style_is_center(sid):
                continue
            if rate and not self._style_is_four_decimal(sid):
                continue
            attrs = spec["attrs"]
            # 外观相关属性尽量一致；apply* 不影响主要显示外观，忽略它们。
            score = 0
            for key in ("fontId", "fillId", "borderId", "xfId"):
                if base.get(key) == attrs.get(key):
                    score += 1
            if rate and spec["numFmtId"] == 179:
                score += 2
            candidates.append((score, sid))
        if not candidates:
            return None
        candidates.sort(reverse=True)
        return candidates[0][1]

    @staticmethod
    def _replace_count(open_tag: str, count: int) -> str:
        if re.search(r"\bcount=\"\d+\"", open_tag):
            return re.sub(r"\bcount=\"\d+\"", f'count=\"{count}\"', open_tag, count=1)
        return open_tag[:-1] + f' count=\"{count}\"' + open_tag[-1:]

    @classmethod
    def _ensure_formula_rate_style(cls, styles_xml: str, base_sid: Optional[int]):
        """追加一个保留原字体/边框/对齐/数字格式的绿色填充样式。"""
        fills_match = re.search(r"(<fills\b[^>]*>)(.*?)(</fills>)", styles_xml, re.S)
        xfs_match = re.search(r"(<cellXfs\b[^>]*>)(.*?)(</cellXfs>)", styles_xml, re.S)
        if not fills_match or not xfs_match:
            raise ValueError("styles.xml 缺少 fills 或 cellXfs，无法标记公式单元格")

        fill_open, fill_body, fill_close = fills_match.groups()
        fill_fragments = re.findall(r"<fill\b[^>]*>.*?</fill>", fill_body, re.S)
        green_fill_id = None
        for idx, fragment in enumerate(fill_fragments):
            if f'rgb=\"{cls.FORMULA_RATE_GREEN_RGB}\"' in fragment:
                green_fill_id = idx
                break
        if green_fill_id is None:
            green_fragment = (
                '<fill><patternFill patternType=\"solid\"><fgColor rgb=\"'
                + cls.FORMULA_RATE_GREEN_RGB
                + '\"/><bgColor indexed=\"64\"/></patternFill></fill>'
            )
            green_fill_id = len(fill_fragments)
            new_fill_body = fill_body + green_fragment
            fill_open = cls._replace_count(fill_open, green_fill_id + 1)
            styles_xml = (styles_xml[:fills_match.start()] + fill_open + new_fill_body + fill_close
                          + styles_xml[fills_match.end():])
            xfs_match = re.search(r"(<cellXfs\b[^>]*>)(.*?)(</cellXfs>)", styles_xml, re.S)
        else:
            new_fill_body = fill_body

        xf_open, xf_body, xf_close = xfs_match.groups()
        xf_fragments = re.findall(r"<xf\b[^>]*(?:/>|>.*?</xf>)", xf_body, re.S)
        if base_sid is None or base_sid >= len(xf_fragments):
            base_sid = 0
        base_fragment = xf_fragments[base_sid]

        def green_variant(fragment: str) -> str:
            start = re.match(r"(<xf\b)([^>]*?)(/?>)", fragment, re.S)
            if not start:
                raise ValueError("无法解析 cellXf 样式")
            prefix, attr_text, closing = start.groups()
            attrs = attr_text.strip()
            if re.search(r"\bfillId=\"[^\"]*\"", attrs):
                attrs = re.sub(r"\bfillId=\"[^\"]*\"",
                               f'fillId=\"{green_fill_id}\"', attrs, count=1)
            else:
                attrs += f' fillId=\"{green_fill_id}\"'
            if not re.search(r"\bapplyFill=\"[^\"]*\"", attrs):
                attrs += ' applyFill=\"1\"'
            opening = f"{prefix} {attrs}{closing}"
            return opening + fragment[start.end():]

        candidate = green_variant(base_fragment)
        for idx, fragment in enumerate(xf_fragments):
            if fragment == candidate:
                return styles_xml, str(idx)
        xf_open = cls._replace_count(xf_open, len(xf_fragments) + 1)
        new_xf_body = xf_body + candidate
        styles_xml = (styles_xml[:xfs_match.start()] + xf_open + new_xf_body + xf_close
                      + styles_xml[xfs_match.end():])
        return styles_xml, str(len(xf_fragments))

    @property
    def styles_xml_replacement(self) -> Optional[str]:
        return self._styles_xml_override

    def formula_rate_style_for_write(self, sheet: str, ref: str) -> str:
        """取得“本次新生成 I 公式”专用的绿色样式。"""
        base = self.style_for_write(sheet, ref)
        base_sid = int(base) if base is not None else 0
        if base_sid in self._formula_rate_style_cache:
            return self._formula_rate_style_cache[base_sid]
        styles_xml = self._styles_xml_override
        if styles_xml is None:
            styles_xml = self.entries["xl/styles.xml"].decode("utf-8")
        styles_xml, style_id = self._ensure_formula_rate_style(styles_xml, base_sid)
        self._styles_xml_override = styles_xml
        self._formula_rate_style_cache[base_sid] = style_id
        return style_id


    def style_for_write(self, sheet: str, ref: str) -> Optional[str]:
        """为 F/G/H/I 写入选择样式；新增 I 强制四位小数并居中。"""
        col = re.match(r"([A-Z]+)", ref).group(1)
        row = int(re.search(r"(\d+)$", ref).group(1))
        rows = self.iter_rows(sheet)
        target_cells = next((cells for r, cells in rows if r == row), {})
        base_sid = self._style_id_from_attrs(target_cells.get(col).attrs) if target_cells.get(col) else None

        # 原单元格不存在时：F/G/H 继承同一行的相邻数据样式；I 优先找同一列的样式。
        if base_sid is None:
            preferred = ["I"] if col == "I" else ["F", "G", "H"]
            for candidate in preferred:
                cell = target_cells.get(candidate)
                sid = self._style_id_from_attrs(cell.attrs) if cell else None
                if sid is not None:
                    base_sid = sid
                    break
        if base_sid is None:
            distances = sorted(rows, key=lambda pair: abs(pair[0] - row))
            for _, cells in distances:
                cell = cells.get(col)
                sid = self._style_id_from_attrs(cell.attrs) if cell else None
                if sid is not None:
                    base_sid = sid
                    break
        if base_sid is None:
            return None
        variant = self._style_variant(base_sid, rate=(col == "I"))
        return str(variant if variant is not None else base_sid)

    @staticmethod
    def _with_style(attrs: str, style_id: Optional[str]) -> str:
        if style_id is None:
            return attrs or ""
        attrs = re.sub(r'\s+s="[^"]*"', "", attrs or "")
        return f'{attrs} s="{style_id}"'

    # ---------- 读取 ----------
    def sheet_xml(self, sheet: str) -> str:
        return self.entries[self.sheet_paths[sheet]].decode("utf-8")

    def _decode_cell(self, ref: str, col: str, row: int, attrs: str, inner: str) -> CellInfo:
        m_t = re.search(r'\bt="([^"]*)"', attrs)
        cell_type = m_t.group(1) if m_t else None
        m_f = re.search(r"<f(?:\s[^>]*)?(?:/>|>.*?</f>)", inner, re.S)
        formula_fragment = m_f.group(0) if m_f else None
        formula_text = None
        if formula_fragment and not formula_fragment.endswith("/>"):
            mt = re.search(r"<f(?:\s[^>]*)?>(.*)</f>", formula_fragment, re.S)
            formula_text = _unescape(mt.group(1)) if mt else None
        m_v = re.search(r"<v>(.*?)</v>", inner, re.S)
        value = _unescape(m_v.group(1)) if m_v else None
        inline = None
        if cell_type == "inlineStr":
            inline = _unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", inner, re.S)))
        if cell_type == "s" and value is not None:
            try:
                inline = self.shared[int(value)]
            except (ValueError, IndexError):
                inline = None
        return CellInfo(ref=ref, col=col, row=row, attrs=attrs,
                        formula=formula_text, formula_fragment=formula_fragment,
                        value=value, inline_text=inline, cell_type=cell_type)

    def iter_rows(self, sheet: str) -> List[Tuple[int, Dict[str, CellInfo]]]:
        xml = self.sheet_xml(sheet)
        rows = []
        for m in re.finditer(r"<row r=\"(\d+)\"[^>]*?(?:/>|>(.*?)</row>)", xml, re.S):
            rnum = int(m.group(1))
            cells: Dict[str, CellInfo] = {}
            if m.group(2):
                for cm in re.finditer(r'<c r="([A-Z]+)(\d+)"((?:\s[^>]*?)?)(?:/>|>(.*?)</c>)', m.group(2), re.S):
                    col, rw, attrs, inner = cm.group(1), int(cm.group(2)), cm.group(3), cm.group(4) or ""
                    cells[col] = self._decode_cell(f"{col}{rw}", col, rw, attrs, inner)
            rows.append((rnum, cells))
        return rows

    def find_header(self, sheet: str) -> Tuple[int, Dict[str, str]]:
        """按表头文字定位表头行与列映射，不依赖固定行号。

        fail-closed：找不到“微软账号”所在表头行，或该行缺少四个目标表头
        中的任意一个，都抛 HeaderError，绝不回退固定列。
        """
        for rnum, cells in self.iter_rows(sheet):
            if rnum > 20:
                break
            for col, c in cells.items():
                if c.text == HEADER_LABELS["account"]:
                    mapping = {"account": col}
                    missing = []
                    for key in ("F", "G", "H", "I"):
                        found = None
                        for col2, c2 in cells.items():
                            if c2.text == HEADER_LABELS[key]:
                                found = col2
                                break
                        if found is None:
                            missing.append(HEADER_LABELS[key])
                        mapping[key] = found
                    if missing:
                        raise HeaderError(
                            f"工作表「{sheet}」第 {rnum} 行表头缺少：{'、'.join(missing)}，"
                            "拒绝按固定列猜测，已中止写入")
                    return rnum, mapping
        raise HeaderError(f"工作表「{sheet}」前 20 行内找不到「微软账号」表头，已中止")

    def read_rows(self, sheet: str) -> Tuple[int, Dict[str, str], List[RowSnapshot]]:
        """读取表头行以下的全部数据行，返回快照。"""
        header_row, mapping = self.find_header(sheet)
        snapshots = []
        for rnum, cells in self.iter_rows(sheet):
            if rnum <= header_row:
                continue
            acct_cell = cells.get(mapping["account"])
            if acct_cell is None or not acct_cell.present:
                continue
            snap_cells = {k: cells.get(mapping[k]) for k in ("F", "G", "H", "I")}
            country_cell = cells.get("C")
            snapshots.append(RowSnapshot(sheet=sheet, row=rnum,
                                         account_raw=acct_cell.text,
                                         cells=snap_cells,
                                         country_raw=country_cell.text if country_cell else None,
                                         col_letters=dict(mapping)))
        return header_row, mapping, snapshots

    # ---------- 定点写 ----------
    @staticmethod
    def _cell_pattern(ref: str) -> re.Pattern:
        return re.compile(r'<c r="%s"((?:\s[^>]*?)?)(?:/>|>(.*?)</c>)' % ref, re.S)

    def get_cell(self, sheet: str, ref: str) -> Optional[CellInfo]:
        m = self._cell_pattern(ref).search(self.sheet_xml(sheet))
        if not m:
            return None
        col = re.match(r"([A-Z]+)", ref).group(1)
        row = int(re.search(r"(\d+)$", ref).group(1))
        return self._decode_cell(ref, col, row, m.group(1) or "", m.group(2) or "")

    @staticmethod
    def set_number(xml: str, ref: str, value: float,
                   style_id: Optional[str] = None) -> Tuple[str, str]:
        """把 ref 写成数字（覆盖公式），返回 (新 xml, 原单元格片段)。"""
        old = "(不存在)"
        m = WorkbookOOXML._cell_pattern(ref).search(xml)
        attrs = WorkbookOOXML._with_style("", style_id)
        new_cell = f'<c r="{ref}"{attrs}><v>{fmt_num(value)}</v></c>'
        if m:
            old = m.group(0)
            attrs = re.sub(r'\s+t="[^"]*"', "", m.group(1) or "")
            attrs = WorkbookOOXML._with_style(attrs, style_id)
            new_cell = f'<c r="{ref}"{attrs}><v>{fmt_num(value)}</v></c>'
            xml = xml[: m.start()] + new_cell + xml[m.end():]
        else:
            xml = WorkbookOOXML._insert_cell(xml, ref, new_cell)
        return xml, old

    @staticmethod
    def set_formula_cache(xml: str, ref: str, value: float,
                          style_id: Optional[str] = None) -> Tuple[str, str]:
        """仅更新公式单元格的缓存 <v>，<f> 原样保留。"""
        m = WorkbookOOXML._cell_pattern(ref).search(xml)
        if not m:
            raise ValueError(f"公式单元格不存在，无法更新缓存值: {ref}")
        inner = m.group(2) or ""
        fm = re.search(r"<f(?:\s[^>]*)?(?:/>|>.*?</f>)", inner, re.S)
        if not fm:
            raise ValueError(f"单元格不是公式，无法按公式处理: {ref}")
        old = m.group(0)
        attrs = WorkbookOOXML._with_style(m.group(1) or "", style_id)
        new_inner = re.sub(r"<v>.*?</v>", "", inner, flags=re.S)
        new_inner = fm.group(0) + f"<v>{fmt_num(value)}</v>"
        new_cell = f'<c r="{ref}"{attrs}>{new_inner}</c>'
        xml = xml[: m.start()] + new_cell + xml[m.end():]
        return xml, old

    @staticmethod
    def set_formula_with_cache(xml: str, ref: str, formula: str,
                               value: float, style_id: Optional[str] = None) -> Tuple[str, str]:
        """把单元格写成独立公式并同步写入缓存值，返回 (新 xml, 原片段)。

        公式参数不含前导等号；如果原单元格是共享公式，新的公式会被写成
        独立公式，避免继续引用旧的 shared formula 组。
        """
        formula = formula[1:] if formula.startswith("=") else formula
        formula_xml = escape(formula, quote=False)
        m = WorkbookOOXML._cell_pattern(ref).search(xml)
        attrs = WorkbookOOXML._with_style("", style_id)
        new_cell = f'<c r="{ref}"{attrs}><f>{formula_xml}</f><v>{fmt_num(value)}</v></c>'
        old = "(不存在)"
        if m:
            old = m.group(0)
            # 数值公式不应保留字符串/错误类型标记，但保留样式等其他属性。
            attrs = re.sub(r'\s+t="[^"]*"', "", m.group(1) or "")
            attrs = WorkbookOOXML._with_style(attrs, style_id)
            new_cell = (f'<c r="{ref}"{attrs}><f>{formula_xml}</f>'
                        f'<v>{fmt_num(value)}</v></c>')
            xml = xml[: m.start()] + new_cell + xml[m.end():]
        else:
            xml = WorkbookOOXML._insert_cell(xml, ref, new_cell)
        return xml, old

    @staticmethod
    def clear_cell(xml: str, ref: str) -> Tuple[str, str]:
        """清空单元格内容但保留单元格样式/其他属性，返回 (新 xml, 原片段)。"""
        m = WorkbookOOXML._cell_pattern(ref).search(xml)
        if not m:
            raise ValueError(f"要清空的单元格不存在: {ref}")
        old = m.group(0)
        attrs = re.sub(r'\s+t="[^"]*"', "", m.group(1) or "")
        new_cell = f'<c r="{ref}"{attrs}/>'
        xml = xml[: m.start()] + new_cell + xml[m.end():]
        return xml, old

    @staticmethod
    def _insert_cell(xml: str, ref: str, cell_fragment: str) -> str:
        col = re.match(r"([A-Z]+)", ref).group(1)
        row = re.search(r"(\d+)$", ref).group(1)
        m = re.search(r'<row r="%s"((?:\s[^>]*?)?)(?:/>|>(.*?)</row>)' % row, xml, re.S)
        if not m:
            raise ValueError(f"行 {row} 不存在，无法插入单元格 {ref}")
        target_idx = col_to_index(col)
        inner = m.group(2) or ""
        if not inner:
            new_row = f'<row r="{row}"{m.group(1)}>{cell_fragment}</row>'
        else:
            pos = None
            for cm in re.finditer(r'<c r="([A-Z]+)\d+"', inner):
                if col_to_index(cm.group(1)) > target_idx:
                    pos = cm.start()
                    break
            new_inner = inner + cell_fragment if pos is None else inner[:pos] + cell_fragment + inner[pos:]
            new_row = f'<row r="{row}"{m.group(1)}>{new_inner}</row>'
        return xml[: m.start()] + new_row + xml[m.end():]

    @staticmethod
    def force_recalc(workbook_xml: str) -> str:
        """给 calcPr 加 fullCalcOnLoad，打开文件时由 WPS/Excel 全量重算。"""
        if "<calcPr" not in workbook_xml:
            return workbook_xml.replace(
                "</workbook>", '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        def _fix(m):
            attrs = m.group(1)
            attrs = re.sub(r'\s+fullCalcOnLoad="[^"]*"', "", attrs)
            return f"<calcPr{attrs} fullCalcOnLoad=\"1\"/>"
        return re.sub(r"<calcPr([^>]*?)/>", _fix, workbook_xml, count=1)

    # ---------- 保存 ----------
    def save(self, out_path: str, replacements: Dict[str, str]):
        """replacements: zip 条目名 -> 新 XML 文本；其余条目逐字节复制。"""
        enc = {k: v.encode("utf-8") for k, v in replacements.items()}
        import os
        tmp = out_path + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in self.infos:
                data = enc.get(info.filename)
                if data is None:
                    data = self.entries[info.filename]
                new_info = copy.deepcopy(info)
                new_info.compress_type = zipfile.ZIP_DEFLATED if not info.filename.endswith("/") else zipfile.ZIP_STORED
                zout.writestr(new_info, data)
        os.replace(tmp, out_path)
