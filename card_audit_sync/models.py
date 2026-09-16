"""数据模型与账号标准化工具。"""
from dataclasses import dataclass, field
from typing import Optional, Dict, Any, List
import math
import unicodedata


@dataclass
class SourceRecord:
    """网站“加卡审计”一条记录。"""
    account: str
    date: Optional[str] = None
    country: Optional[str] = None
    total_face: Optional[Any] = None   # 总面额 -> new_G
    avg_rate: Optional[Any] = None     # 平均汇率 -> source_I
    total_value: Optional[Any] = None  # 总价值（仅报告）
    txn_count: Optional[Any] = None    # 笔数（仅报告）
    raw: Dict[str, Any] = field(default_factory=dict)

    @property
    def norm_account(self) -> str:
        return normalize_account(self.account)


_INVISIBLE = dict.fromkeys(
    [0x200B, 0x200C, 0x200D, 0x200E, 0x200F, 0xFEFF, 0x00A0, 0x034F, 0x2060, 0x180E],
    "",
)


def clean_account_display(value: Optional[str]) -> str:
    """清理首尾空格和不可见字符，但保留账号原始大小写用于页面展示。"""
    if value is None:
        return ""
    s = str(value).translate(_INVISIBLE)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Cc")
    return s.strip()


def normalize_account(value: Optional[str]) -> str:
    """匹配键：清理不可见字符后统一大小写。"""
    return clean_account_display(value).casefold()


def mask_account(value: Optional[str]) -> str:
    """报告脱敏：只保留账号本地部分前 3 位，同时保留原始大小写。"""
    if not value:
        return "***"
    s = clean_account_display(value)
    if "@" in s:
        local, dom = s.split("@", 1)
        head = (local[:3] + "***") if len(local) > 3 else local[:1] + "***"
        tld = dom.rsplit(".", 1)[-1] if "." in dom else "***"
        return f"{head}@***.{tld}"
    return (s[:2] + "***") if len(s) > 2 else "***"


@dataclass
class CellInfo:
    """工作簿中一个单元格的原始状态。"""
    ref: str
    col: str
    row: int
    attrs: str            # 原始 <c> 属性串（不含 r）
    formula: Optional[str] = None       # <f> 内文本；共享公式引用为 None 但有 fragment
    formula_fragment: Optional[str] = None  # 原始 <f ...>…</f> 片段
    value: Optional[str] = None         # 原始 <v> 文本
    inline_text: Optional[str] = None   # t="inlineStr" 文本
    cell_type: Optional[str] = None     # t 属性

    @property
    def is_formula(self) -> bool:
        return self.formula_fragment is not None

    @property
    def text(self) -> Optional[str]:
        """解码后的文本值（共享字符串/内联字符串/公式字符串结果）；纯数字单元格返回原 <v> 文本。"""
        if self.cell_type in ("s", "inlineStr"):
            return self.inline_text
        return self.value

    @property
    def present(self) -> bool:
        return bool(self.formula_fragment or (self.value not in (None, "")) or
                    (self.inline_text not in (None, "")))

    def as_number(self) -> Optional[float]:
        if self.is_formula:
            return None
        # 字符串/布尔/错误类型单元格的 <v> 不是数值（t="s" 时是共享字符串索引！）
        if self.cell_type in ("s", "inlineStr", "b", "e", "d"):
            return None
        raw = self.value
        if raw is None or raw == "":
            return None
        try:
            f = float(raw)
        except ValueError:
            return None
        return f if math.isfinite(f) else None   # NaN/±Inf 一律视为不可用数字

    def display_old(self) -> str:
        if self is None or not self.present:
            return "(空)"
        if self.is_formula:
            cached = self.value if self.value is not None else ""
            return f"={self.formula or '?'}{'' if not cached else '  [缓存值 ' + cached + ']'}"
        return self.value if self.value is not None else (self.inline_text or "(空)")


@dataclass
class RowSnapshot:
    """写入前快照：一行目标表数据。"""
    sheet: str
    row: int
    account_raw: Optional[str]
    cells: Dict[str, Optional[CellInfo]]  # 逻辑键 F/G/H/I -> CellInfo（列字母映射后）
    country_raw: Optional[str] = None  # C 列国家（用于平均汇率偏差检查）
    col_letters: Dict[str, str] = field(default_factory=dict)  # 逻辑键 -> 实际列字母

    @property
    def norm_account(self) -> str:
        return normalize_account(self.account_raw)


@dataclass
class Write:
    sheet: str
    row: int
    key: str          # F/G/H/I
    col: str          # 实际列字母
    ref: str          # 如 G11
    kind: str         # 'number' | 'formula_cache' | 'formula' | 'clear'
    value: Optional[float]
    old_display: str
    new_display: str
    note: str = ""
    # OOXML <f> 内容（不含前导等号）；仅 kind='formula' 使用。
    formula: Optional[str] = None


@dataclass
class Anomaly:
    kind: str         # 异常/原因类型
    sheet: Optional[str]
    row: Optional[int]
    account_masked: str
    detail: str = ""
    level: str = "skip"   # skip | info
    account_full: str = ""  # 原始账号（本机网页明细用；Markdown 报告仍用脱敏值）
