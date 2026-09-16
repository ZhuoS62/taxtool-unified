"""业务规则引擎：基于“写入前快照”计算 F/G/H/I 的写入计划。

规则编号与需求文档一致：
 R1 g_already_populated  R2 网站总面额写 G      R3 每日库存结转
 R4 H 公式保留            R5 网站汇率为 0 的批次按规则处理  R6 加权平均汇率
 R7 无旧库存              R8 I 为公式时取缓存值

数据红线：NaN/Infinity/-Infinity 等任何非有限数值（无论来自网站还是旧单元格）
一律整行跳过，不写入该任何单元格；这与“文本/缺失面额”的已确认规则区分处理。
规则 6 下写入新的独立公式并同步写入缓存值；公式不引用正在计算的 I 单元格自身。
旧 H 有效但旧 I 为空时，按财务成品表重置为本批数据：清空 F、G 写本批面额、
H 由 F+G 得到；网站汇率为 0 时，有旧库存且旧 I 有可信值则按零汇率批次重算 I，无法可信计算时保留 I。
"""
from __future__ import annotations

import math
import re
from typing import List, Optional, Tuple

from .models import (Anomaly, CellInfo, RowSnapshot, SourceRecord, Write,
                     clean_account_display, mask_account)


def is_blank(cell: Optional[CellInfo]) -> bool:
    """空白/None/真正空字符串算空；数字 0 与任何公式都算“有数据”。"""
    if cell is None or not cell.present:
        return True
    if cell.is_formula:
        return False
    if cell.cell_type in ("s", "inlineStr"):
        txt = cell.text
        return txt is None or txt.strip() == ""
    return cell.value is None or cell.value.strip() == ""


def _num(cell: Optional[CellInfo]) -> Optional[float]:
    """非公式单元格的有限数值；文本/NaN/Inf 返回 None。"""
    if cell is None or cell.is_formula:
        return None
    return cell.as_number()  # as_number 已过滤非有限值


def _formula_cached_value(cell: CellInfo) -> Tuple[Optional[float], str]:
    """公式单元格缓存检查，只信任 <v>，不解析公式。

    返回 (值, 状态)：状态 ok=可信有限数值；no_cache=公式但无缓存值；
    not_finite=缓存值为 NaN/±Inf（数据损坏，整行拒绝）。
    """
    if cell.value is None or cell.value == "":
        return None, "no_cache"
    try:
        f = float(cell.value)
    except ValueError:
        return None, "no_cache"
    if not math.isfinite(f):
        return None, "not_finite"
    return f, "ok"


class PlanResult:
    def __init__(self):
        self.writes: List[Write] = []
        self.anomalies: List[Anomaly] = []

    def anomaly(self, kind, sheet, row, account, detail="", level="skip"):
        self.anomalies.append(Anomaly(kind=kind, sheet=sheet, row=row,
                                      account_masked=mask_account(account),
                                      detail=detail, level=level,
                                      account_full=clean_account_display(account)))


def _old(cell: Optional[CellInfo]) -> str:
    if cell is None or is_blank(cell):
        return "(空)"
    if cell.is_formula:
        cached = f"，缓存值 {cell.value}" if cell.value else "，无缓存值"
        return f"公式 ={cell.formula if cell.formula is not None else '(共享公式引用)'}{cached}"
    return cell.text if cell.text is not None else "(空)"


def fmt(v: float) -> str:
    if not math.isfinite(v):
        return str(v)
    if v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    return f"{v:.10g}"


def _finite_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(float(v))


def _formula_literal(v: float) -> str:
    """生成可放入 Excel 公式的有限十进制数字字面量。"""
    if not math.isfinite(v):
        raise ValueError(f"公式不能包含非有限数值: {v!r}")
    f = float(v)
    if f.is_integer() and abs(f) < 1e15:
        return str(int(f))
    return repr(f)


def _append_batch_to_formula(old_formula: Optional[str], amount: float,
                             rate: float, h_col: str, row: int) -> Optional[str]:
    """在现有的 ``(分子)/分母`` 公式中追加一批面额×汇率。

    当前工作簿的历史 I 公式均为这一形态。分母统一改为当前 H 列引用，
    使公式能随结转后的总余额重算；无法安全识别形态时返回 None。
    """
    if not old_formula:
        return None
    expr = old_formula.strip()
    if expr.startswith("="):
        expr = expr[1:].strip()
    match = re.fullmatch(r"\((?P<numerator>.*)\)\s*/\s*(?P<denominator>.+)", expr, re.S)
    if not match or not match.group("numerator").strip():
        return None
    numerator = match.group("numerator").strip()
    return (f"({numerator}+{_formula_literal(amount)}*{_formula_literal(rate)})/"
            f"{h_col}{row}")


def plan_row(row: RowSnapshot, rec: SourceRecord, res: PlanResult) -> None:
    sheet, acct = row.sheet, row.account_raw
    f_col, g_col, h_col, i_col = (row.col_letters[k] for k in ("F", "G", "H", "I"))
    old_F, old_G, old_H, old_I = (row.cells[k] for k in ("F", "G", "H", "I"))

    def skip(kind, detail):
        res.anomaly(kind, sheet, row.row, acct, detail)
        return

    # ---- 规则 1：G 已有数据则整行不动 ----
    if not is_blank(old_G):
        skip("g_already_populated", f"旧「昨日加卡量」={_old(old_G)}，整行跳过")
        return

    # ---- 规则 2：网站总面额必须是有效非负数字（bool/NaN/Inf 整行拒绝）----
    new_G = rec.total_face
    if isinstance(new_G, bool) or new_G is None or isinstance(new_G, str) \
            or not isinstance(new_G, (int, float)):
        skip("invalid_source_amount", f"网站总面额缺失/布尔值/非数字: {new_G!r}，整行不写入")
        return
    if not math.isfinite(float(new_G)):
        skip("invalid_source_amount", f"网站总面额为非有限数值: {new_G!r}，整行不写入")
        return
    if new_G < 0:
        skip("invalid_source_amount", f"网站总面额为负数: {new_G}")
        return
    new_G = float(new_G)

    # ---- 网站平均汇率分类 ----
    source_I = rec.avg_rate
    rate_state = "ok"       # ok | invalid | reject_row
    rate_val: Optional[float] = None
    if isinstance(source_I, bool):
        # 审核问题二：bool 汇率是脏数据，整行拒绝，不得产生部分 F/G/H 写入
        skip("invalid_source_rate", f"网站平均汇率为布尔值: {source_I!r}，整行不写入")
        return
    if source_I is None or not isinstance(source_I, (int, float)):
        rate_state = "invalid"
    elif not math.isfinite(float(source_I)):
        # 红线：NaN/±Inf 汇率属于损坏数据，整行不写
        skip("invalid_source_rate", f"网站平均汇率为非有限数值: {source_I!r}，整行不写入")
        return
    elif float(source_I) < 0:
        rate_state = "invalid"
    else:
        rate_val = float(source_I)
    if rate_state == "invalid":
        res.anomaly("invalid_source_rate", sheet, row.row, acct,
                    f"网站平均汇率缺失/非数字/为负: {source_I!r}；本行「昨日余额」/「昨日加卡量」/「实时余额」仍按规则处理，「平均汇率」不写",
                    level="info")

    # ---- 读取 old_H 实际计算值（规则 3/4）；非有限缓存整行拒绝 ----
    h_is_formula = old_H is not None and old_H.is_formula
    h_val: Optional[float] = None
    if not is_blank(old_H):
        if h_is_formula:
            cached, status = _formula_cached_value(old_H)
            if status == "not_finite":
                skip("old_balance_not_finite", f"「实时余额」缓存值为非有限数值: {old_H.value!r}，整行不写入")
                return
            if status == "no_cache":
                skip("old_balance_formula_value_unavailable",
                     f"「实时余额」={_old(old_H)}，无法取得可信计算值，整行跳过")
                return
            h_val = cached
        else:
            h_val = _num(old_H)
            if h_val is None:
                skip("old_balance_not_numeric",
                     f"「实时余额」为文本或非有限数值: {_old(old_H)}，整行跳过")
                return

    # ---- F 校验（规则 3）----
    if old_F is not None and old_F.is_formula:
        skip("old_balance_formula_value_unavailable",
             f"「昨日余额」为公式: {_old(old_F)}，不做解析，整行跳过")
        return
    f_val = _num(old_F) if not is_blank(old_F) else None
    if not is_blank(old_F):
        if f_val is None:
            skip("f_h_conflict", f"「昨日余额」非数字或为非有限数值: {_old(old_F)}，跳过")
            return
        if (h_val if h_val is not None else 0.0) != f_val:
            skip("f_h_conflict", f"昨日余额={f_val} 与 实时余额={h_val} 不一致，不强行覆盖，跳过")
            return

    # ---- I 决策预计算（规则 5/6/7/8）----
    # 网站汇率为 0 时：有旧库存且旧 I 有可信值，按零汇率批次生成加权公式；
    # 旧 I 无法可信解析或没有旧库存时不猜测，保留原 I。
    has_inventory = h_val is not None and h_val != 0
    new_H_val = (h_val or 0.0) + new_G

    i_plan: Optional[Tuple] = None   # ("write", value, note) 或 ("formula", value, formula, note)
    i_info: Optional[Tuple] = None   # (kind, detail, level)
    i_is_formula = old_I is not None and old_I.is_formula
    reset_missing_rate = False

    if rate_state == "ok" and rate_val == 0:
        # 网站汇率为 0 的两种情况：
        # 1) 有旧库存且旧 I 有可信数值：仍导入 G/H，但新批次按 0 汇率进入加权公式；
        # 2) 旧 I 无法可信解析，或没有旧库存：不能猜测，保留原 I。
        # 这样示例 (185*6.35+540*0)/725 不会错误地把新批次按 6.35 计算。
        if has_inventory:
            old_i_val: Optional[float] = None
            i_cache_missing = False
            if not is_blank(old_I):
                if i_is_formula:
                    cached, status = _formula_cached_value(old_I)
                    if status == "ok":
                        old_i_val = cached
                    elif status == "not_finite":
                        i_cache_missing = True
                    else:
                        i_cache_missing = True
                else:
                    old_i_val = _num(old_I)
                    if old_i_val is None:
                        i_cache_missing = True
            if old_i_val is None:
                i_info = ("source_rate_zero_keep_old_i",
                          "网站平均汇率=0，但旧「平均汇率」无可信数值；「昨日余额」/「昨日加卡量」/「实时余额」已更新，「平均汇率」保留原值",
                          "info")
            else:
                new_I = (h_val * old_i_val) / new_H_val
                if not math.isfinite(new_I):
                    skip("old_rate_not_finite", f"汇率为0时加权平均结果非有限数值: {new_I!r}，整行不写入")
                    return
                old_amount = f_val if f_val is not None else h_val
                if i_is_formula:
                    formula = _append_batch_to_formula(old_I.formula, new_G, 0.0, h_col, row.row)
                else:
                    formula = None
                if formula is None:
                    formula = (f"({_formula_literal(old_amount)}*{_formula_literal(old_i_val)}"
                               f"+{_formula_literal(new_G)}*0)/{h_col}{row.row}")
                i_plan = ("formula", new_I, formula,
                          f"汇率为0，按零汇率批次追加公式 ={formula}；缓存值同步为计算结果")
                i_info = ("source_rate_zero_recalculate_i",
                          "网站平均汇率=0：F/G/H 更新，I 按零汇率批次重新计算",
                          "info")
        else:
            i_info = ("source_rate_zero_keep_old_i",
                      "网站平均汇率=0且无旧库存：F/G/H 更新，「平均汇率」保留原值",
                      "info")
    elif rate_state != "ok":
        pass  # 汇率缺失/文本/负：I 不写，旧 I 不校验（异常已记录）
    elif has_inventory:
        # 规则 6：需要可信 old_I
        old_i_val: Optional[float] = None
        i_cache_missing = False
        if not is_blank(old_I):
            if i_is_formula:
                cached, status = _formula_cached_value(old_I)
                if status == "not_finite":
                    skip("old_rate_not_finite",
                         f"「平均汇率」公式缓存值为非有限数值: {old_I.value!r}，整行不写入")
                    return
                if status == "ok":
                    old_i_val = cached
                else:
                    i_cache_missing = True
            else:
                old_i_val = _num(old_I)
                if old_i_val is None:
                    skip("old_rate_not_finite",
                         f"「平均汇率」为文本或非有限数值: {_old(old_I)}，整行不写入")
                    return
        if old_i_val is None:
            if i_cache_missing:
                i_info = ("old_rate_formula_value_unavailable",
                          f"「平均汇率」原公式 ={old_I.formula or '(共享引用)'} 无可信缓存值；"
                          "「昨日余额」/「昨日加卡量」/「实时余额」已更新，「平均汇率」保留原公式", "info")
            else:
                # 财务成品表的实际处理：旧 I 为空时，不使用旧 H 做加权，
                # 而是把本批数据作为新的基准，清空 F，G=本批面额，I=本批汇率。
                reset_missing_rate = True
                new_H_val = new_G
                i_info = ("old_rate_missing_reset",
                          "「实时余额」>0 但旧「平均汇率」为空，清空「昨日余额」，直接采用网站「平均汇率」",
                          "info")
                i_plan = ("write", rate_val, "旧平均汇率为空，按财务成品表重置，「平均汇率」直接采用网站「平均汇率」")
        elif new_H_val == 0:
            i_info = ("new_h_zero_skip_i", "旧「实时余额」+新「昨日加卡量」=0，无法计算加权平均，「平均汇率」保留原值", "info")
        else:
            new_I = (h_val * old_i_val + new_G * rate_val) / new_H_val
            if not math.isfinite(new_I):
                skip("old_rate_not_finite", f"加权平均结果非有限数值: {new_I!r}，整行不写入")
                return
            if not i_is_formula and abs(old_i_val - rate_val) <= 1e-12:
                # 财务人员的实际处理：新旧汇率相同，不重复改写 I。
                i_info = ("same_rate_keep_old_i", "新旧平均汇率相同，平均汇率保留原值", "info")
            else:
                old_amount = f_val if f_val is not None else h_val
                if i_is_formula:
                    formula = _append_batch_to_formula(
                        old_I.formula, new_G, rate_val, h_col, row.row)
                    if formula is None:
                        # 公式形态无法安全展开时，仍使用可信缓存生成独立公式，
                        # 不把不确定的原公式文本拼接进新公式。
                        formula = (f"({_formula_literal(old_amount)}*{_formula_literal(old_i_val)}"
                                   f"+{_formula_literal(new_G)}*{_formula_literal(rate_val)})"
                                   f"/{h_col}{row.row}")
                        note = (f"加权平均公式 ={formula}；原公式无法安全展开，"
                                "使用可信缓存值重建；缓存值同步为计算结果")
                    else:
                        note = f"在原公式分子中追加新批次；公式 ={formula}；缓存值同步为计算结果"
                else:
                    formula = (f"({_formula_literal(old_amount)}*{_formula_literal(old_i_val)}"
                               f"+{_formula_literal(new_G)}*{_formula_literal(rate_val)})"
                               f"/{h_col}{row.row}")
                    note = f"加权平均公式 ={formula}；缓存值同步为计算结果"
                i_plan = ("formula", new_I, formula, note)
    else:
        # 规则 7：没有旧库存，I 直接采用网站汇率（覆盖旧 I，含旧 I 为脏值的情况）
        i_info = ("no_previous_inventory",
                  "表格「实时余额」为0：「昨日加卡量」/「实时余额」正常写入，直接采用网站「平均汇率」", "info")
        i_plan = ("write", rate_val, "无旧库存，I=source_I")

    # ---- 全部校验通过，生成写入 ----
    def write(key: str, col: str, value: Optional[float], kind: str = "number", note: str = "",
              formula: Optional[str] = None):
        cell = {"F": old_F, "G": old_G, "H": old_H, "I": old_I}[key]
        new_display = "(空)" if kind == "clear" else fmt(value)
        res.writes.append(Write(sheet=sheet, row=row.row, key=key, col=col,
                                ref=f"{col}{row.row}", kind=kind, value=value,
                                old_display=_old(cell), new_display=new_display, note=note,
                                formula=formula))

    write("G", g_col, new_G)                                        # 规则 2
    if reset_missing_rate:
        if not is_blank(old_F):
            write("F", f_col, None, kind="clear", note="财务成品表处理: 清空 F，重置为本批数据")
    elif h_val is not None and is_blank(old_F):                     # 规则 3
        write("F", f_col, h_val, note="每日结转: 「昨日余额」=旧「实时余额」")
    if h_is_formula:                                                # 规则 4
        write("H", h_col, new_H_val, kind="formula_cache",
              note="保留原公式，仅更新缓存计算值")
    else:
        write("H", h_col, new_H_val, note="固定数字/空 -> 写入 new_H")

    if i_plan:
        if i_plan[0] == "formula":
            write("I", i_col, i_plan[1], kind="formula", note=i_plan[3], formula=i_plan[2])
        else:
            write("I", i_col, i_plan[1], note=i_plan[2])
    if i_info:
        res.anomaly(i_info[0], sheet, row.row, acct, i_info[1], level=i_info[2])
