"""同步流水线：读取快照 -> 规则计算 -> （可选）最小化写入 -> 重读校验。"""
from __future__ import annotations

import hashlib
import math
import os
import shutil
import time
from collections import Counter, defaultdict
from typing import Dict, List, Optional

from . import rules, source_adapter
from .models import RowSnapshot, SourceRecord, mask_account
from .workbook_adapter import HeaderError, WorkbookOOXML

TARGET_SHEETS = ["专加", "代加"]

# 审核问题五：存在这些“关键异常”（部分数据未被处理）时，默认不得产出
# 任何可上传文件；只有显式 allow_partial=True 才允许带缺口产出。
# 不列入：source_rate_zero_keep_old_i / source_rate_zero_recalculate_i /
# no_previous_inventory / old_rate_missing_reset（正常业务分支）。
CRITICAL_ANOMALY_KINDS = {
    "target_account_not_found", "source_duplicate_account", "target_duplicate_account",
    "g_already_populated", "invalid_source_amount", "invalid_source_rate",
    "f_h_conflict", "old_balance_formula_value_unavailable", "old_balance_not_finite",
    "old_balance_not_numeric", "old_rate_missing", "old_rate_not_finite",
    "old_rate_formula_value_unavailable", "new_h_zero_skip_i",
    "source_date_mismatch", "source_account_empty", "source_batch_date_mismatch",
    "target_header_invalid",
}


def sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def group_source(records: List[SourceRecord], date: str, res: rules.PlanResult):
    """按日期过滤 + 账号标准化 + 同账号多条检测。返回 {账号: 唯一记录}。"""
    by_acct: Dict[str, List[SourceRecord]] = defaultdict(list)
    usable: List[SourceRecord] = []
    for r in records:
        if r.date is not None and r.date != date:
            res.anomaly("source_date_mismatch", None, None, r.account,
                        f"记录日期 {r.date} != 目标日期 {date}，剔除", level="info")
            continue
        if not r.norm_account:
            res.anomaly("source_account_empty", None, None, r.account, "账号为空，剔除")
            continue
        by_acct[r.norm_account].append(r)
    unique: Dict[str, SourceRecord] = {}
    for acct, group in by_acct.items():
        if len(group) > 1:
            detail = " | ".join(
                f"面额={g.total_face!r} 汇率={g.avg_rate!r} 国家={g.country} 总价值={g.total_value} 笔数={g.txn_count}"
                for g in group)
            res.anomaly("source_duplicate_account", None, None, group[0].account,
                        f"网站同一账号 {len(group)} 条记录，第一阶段不求和，跳过。各条: {detail}")
            continue
        unique[acct] = group[0]
    return unique


def index_targets(wb: WorkbookOOXML, sheets: List[str], res: rules.PlanResult):
    """返回 ({标准化账号: RowSnapshot}, 表头错误列表)。

    任何目标表头不完整（HeaderError）都记入错误列表：fail-closed，
    调用方必须中止并报告 target_header_invalid，绝不回退固定列。"""
    index: Dict[str, RowSnapshot] = {}
    header_errors: List[str] = []
    for sheet in sheets:
        if sheet not in wb.sheet_paths:
            header_errors.append(f"工作表「{sheet}」不存在")
            res.anomaly("target_header_invalid", sheet, None, None, f"工作表 {sheet} 不存在")
            continue
        try:
            _, _, rows = wb.read_rows(sheet)
        except HeaderError as e:
            header_errors.append(str(e))
            res.anomaly("target_header_invalid", sheet, None, None, str(e))
            continue
        for snap in rows:
            key = snap.norm_account
            if key:
                index[key] = snap
    return index, header_errors


def run_sync(input_path: str, records: List[SourceRecord], date: str,
             apply_local: bool, report_dir: str = "reports",
             source_meta: Optional[dict] = None,
             output_path: Optional[str] = None,
             allow_partial: bool = False) -> dict:
    res = rules.PlanResult()
    input_sha_before = sha256_file(input_path)
    wb = WorkbookOOXML(input_path)

    unique_src = group_source(records, date, res)
    index, header_errors = index_targets(wb, TARGET_SHEETS, res)
    if header_errors:
        # fail-closed：表头异常时不生成任何写入计划，不碰工作簿
        summary = _build_summary(input_path, input_sha_before, date, len(records),
                                 unique_src, index, 0, res, apply_local,
                                 allow_partial=allow_partial)
        if source_meta:
            summary["source_meta"] = source_meta
        summary["modified"] = False
        summary["allow_partial"] = allow_partial
        summary["critical_anomaly_count"] = _critical_count(res)
        summary["final_result"] = "blocked"
        summary["apply_error"] = ("表头校验失败，已中止（未生成写入计划，未修改工作簿）："
                                  + "；".join(header_errors))
        return summary

    matched = 0
    for acct, rec in sorted(unique_src.items()):
        snap = index.get(acct)
        if snap is None:
            res.anomaly("target_account_not_found", None, None, rec.account,
                        f"目标表中未找到账号（已核对 {'/'.join(TARGET_SHEETS)}）")
            continue
        matched += 1
        rules.plan_row(snap, rec, res)

    # 两表重复检测：重新扫描确认
    dup_detail = _detect_target_duplicates(wb, unique_src, res)
    # 从写入计划中剔除重复账号所在行（若有）
    dup_rows = {(d[0], d[1]) for d in dup_detail}
    if dup_rows:
        res.writes = [w for w in res.writes if (w.sheet, w.row) not in dup_rows]

    summary = _build_summary(input_path, input_sha_before, date, len(records),
                             unique_src, index, matched, res, apply_local,
                             allow_partial=allow_partial)
    if source_meta:
        summary["source_meta"] = source_meta
    if output_path:
        summary["output_path"] = os.path.abspath(output_path)

    _attach_rate_deviation(summary, index, unique_src, res)

    # 审核问题五：关键异常（部分数据未处理）默认阻断产出，防止误上传残缺文件
    critical = [a for a in res.anomalies if a.kind in CRITICAL_ANOMALY_KINDS]
    summary["critical_anomaly_count"] = len(critical)
    if apply_local and critical and not allow_partial:
        kinds = "、".join(sorted({a.kind for a in critical}))
        summary["modified"] = False
        summary["final_result"] = "blocked"
        summary["apply_error"] = (
            f"存在关键异常 {len(critical)} 条（{kinds}），默认不产出文件；"
            "请人工处置后重试，或确认接受部分结果时显式使用 --allow-partial")
        return summary

    if not apply_local or not res.writes:
        summary["modified"] = False
        if not apply_local:
            summary["note"] = "dry-run：未写入任何文件"
            summary["final_result"] = "dry-run"
        else:
            summary["final_result"] = "no-writes-planned"
        if output_path:
            summary["input_sha256_after"] = input_sha_before  # 派生模式输入永不变
        return summary

    _apply(wb, input_path, res, summary, output_path=output_path,
           expected_input_sha=input_sha_before)
    summary["final_result"] = "written" if summary.get("modified") else "blocked"
    return summary


def _critical_count(res: rules.PlanResult) -> int:
    return sum(1 for a in res.anomalies if a.kind in CRITICAL_ANOMALY_KINDS)


def _detect_target_duplicates(wb: WorkbookOOXML, unique_src: Dict[str, SourceRecord],
                              res: rules.PlanResult):
    """同一账号在专加/代加两表都出现（或与本批来源账号交叉重复）时剔除。"""
    locations: Dict[str, List[RowSnapshot]] = defaultdict(list)
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheet_paths:
            continue
        _, _, rows = wb.read_rows(sheet)
        for snap in rows:
            if snap.norm_account in unique_src:
                locations[snap.norm_account].append(snap)
    dups = []
    for acct, snaps in locations.items():
        sheets = {s.sheet for s in snaps}
        if len(sheets) > 1 or len(snaps) > 1:
            where = "、".join(f"{s.sheet}!{s.row}" for s in snaps)
            res.anomaly("target_duplicate_account", None, None, snaps[0].account_raw,
                        f"账号在目标表出现多次（{where}），不自动选择，跳过")
            for s in snaps:
                dups.append((s.sheet, s.row))
    return dups


def _build_summary(input_path, sha_before, date, raw_total, unique_src, index, matched, res,
                   apply_local, allow_partial=False):
    reason_counts = Counter(a.kind for a in res.anomalies)
    write_counts = Counter(w.key for w in res.writes)
    affected_rows = {(w.sheet, w.row) for w in res.writes}
    return {
        "mode": "apply-local" if apply_local else "dry-run",
        "allow_partial": bool(allow_partial),
        "date": date,
        "input": os.path.abspath(input_path),
        "input_sha256_before": sha_before,
        "source_records_raw": raw_total,
        "source_records_unique": len(unique_src),
        "matched_rows": matched,
        "rows_written": len(affected_rows),
        "cells_written_by_column": dict(write_counts),
        "anomalies": [{"kind": a.kind, "sheet": a.sheet, "row": a.row,
                       "account": a.account_masked, "account_full": a.account_full,
                       "detail": a.detail, "level": a.level}
                      for a in res.anomalies],
        "anomaly_counts": dict(reason_counts),
        "changes": [{"sheet": w.sheet, "row": w.row, "ref": w.ref, "kind": w.kind,
                     "old": w.old_display, "new": w.new_display, "formula": w.formula,
                     "note": w.note}
                    for w in res.writes],
        "write_plan": [(w.sheet, w.ref, w.kind, w.value) for w in res.writes],
        "rate_deviation": {"threshold": 0.5, "basis": "website_avg_rate",
                           "baselines": {}, "items": [], "count": 0},
    }


def _cached_numeric_rate(cell):
    """读取 I 列可用于偏差统计的数值（公式使用缓存值）。"""
    if cell is None or cell.value in (None, ""):
        return None
    if cell.is_formula:
        raw = cell.value
    else:
        value = cell.as_number()
        return value if value is not None and math.isfinite(value) else None
    try:
        value = float(raw)
    except (TypeError, ValueError):
        return None
    return value if math.isfinite(value) else None


def _source_positive_rate(value):
    """网站汇率基准只接受正的有限数字；0 表示网页未提供有效汇率。"""
    if isinstance(value, bool):
        return None
    try:
        rate = float(value)
    except (TypeError, ValueError):
        return None
    return rate if math.isfinite(rate) and rate > 0 else None


def _projected_rate(row: RowSnapshot, planned: dict):
    """读取同步后预计的 I 值；没有 I 写入计划时使用当前缓存值。"""
    planned_i = planned.get((row.sheet, row.row, "I"))
    if planned_i is not None:
        if planned_i.kind == "clear" or planned_i.value is None:
            return None
        try:
            rate = float(planned_i.value)
        except (TypeError, ValueError):
            return None
        return rate if math.isfinite(rate) else None
    return _cached_numeric_rate(row.cells.get("I"))


def _attach_rate_deviation(summary: dict, index: Dict[str, RowSnapshot],
                           source_records: Dict[str, SourceRecord],
                           res: rules.PlanResult) -> None:
    """用网页平均汇率建立国家基准，再比较同步后预计的 I 列。

    国家仍以目标表 C 列为准；基准样本只取本批已匹配账号的网页平均汇率，
    0、空值、bool、NaN/Inf 和负数不参与众数统计。预计 I 使用写入计划值，
    未改写的 I 使用当前缓存值。样本少于 2 个或众数并列时不建立基准。
    """
    threshold = 0.5
    planned = {(w.sheet, w.row, w.key): w for w in res.writes}
    website_groups = defaultdict(list)
    matched_rows = {}

    for account_key, rec in source_records.items():
        row = index.get(account_key)
        if row is None:
            continue
        country = (row.country_raw or "").strip().upper()
        if not country:
            continue
        matched_rows[account_key] = (row, country)
        website_rate = _source_positive_rate(rec.avg_rate)
        if website_rate is not None:
            website_groups[country].append(website_rate)

    baselines = {}
    for country, rates in sorted(website_groups.items()):
        if len(rates) < 2:
            continue
        counts = Counter(round(rate, 4) for rate in rates)
        max_count = max(counts.values())
        modes = [rate for rate, count in counts.items() if count == max_count]
        if max_count < 2 or len(modes) != 1:
            continue
        baselines[country] = {
            "rate": modes[0],
            "count": max_count,
            "sampleCount": len(rates),
        }

    deviations = []
    for account_key, (row, country) in matched_rows.items():
        baseline = baselines.get(country)
        if baseline is None:
            continue
        rate = _projected_rate(row, planned)
        if rate is None:
            continue
        delta = rate - baseline["rate"]
        if abs(delta) > threshold:
            deviations.append({
                "account": mask_account(row.account_raw),
                "account_full": row.account_raw or "",
                "sheet": row.sheet,
                "row": row.row,
                "country": country,
                "rate": rate,
                "baseline": baseline["rate"],
                "delta": delta,
            })

    deviations.sort(key=lambda item: (-abs(item["delta"]), item["country"],
                                      item["sheet"], item["row"]))
    summary["rate_deviation"] = {
        "threshold": threshold,
        "basis": "website_avg_rate",
        "baselines": baselines,
        "items": deviations,
        "count": len(deviations),
    }


def _apply(wb: WorkbookOOXML, input_path: str, res: rules.PlanResult, summary: dict,
           output_path: Optional[str] = None, expected_input_sha: Optional[str] = None):
    """写入。output_path 为 None 时就地写 input（先备份）；
    指定 output_path 时写派生新文件，input 只读不碰、无需备份。"""
    # 0. 并发保护：真正写入前再次核对输入 SHA-256，快照后被改过则放弃
    if expected_input_sha is not None:
        current_sha = sha256_file(input_path)
        if current_sha != expected_input_sha:
            summary["modified"] = False
            summary["apply_error"] = ("输入文件在快照后已被修改（SHA-256 不一致），"
                                      "未写入、未替换任何文件")
            summary["anomalies"].append({
                "kind": "input_changed_before_apply", "sheet": None, "row": None,
                "account": "-", "level": "skip",
                "detail": f"快照 {expected_input_sha[:12]}… 当前 {current_sha[:12]}…，写入已中止"})
            summary["anomaly_counts"]["input_changed_before_apply"] = \
                summary["anomaly_counts"].get("input_changed_before_apply", 0) + 1
            return

    derived = output_path is not None
    dest = output_path or input_path

    # 并发保护：对整个临界区持有输入文件的排他锁（仅限协作式进程）。
    # POSIX 用 flock；Windows 无 fcntl，改用 msvcrt 字节锁，两者都拿不到则拒绝写入（fail-closed）。
    # 剩余竞态边界见模块注释。
    lock_kind, lock_fh = None, None
    try:
        import fcntl
        lock_fh = open(input_path, "rb")
        fcntl.flock(lock_fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        lock_kind = "flock"
    except ImportError:
        lock_fh = None
    except OSError as e:
        summary["modified"] = False
        summary["apply_error"] = f"无法获得输入文件独占锁（可能被其他同步进程占用）：{e}"
        if lock_fh:
            lock_fh.close()
        return
    if lock_kind is None:
        # Windows：msvcrt 字节锁是强制锁，若直接锁输入文件第 0 字节，后续 _verify
        # 用新句柄 testzip 读 ZIP 首条目（偏移 0）会被自己锁死（Errno 13）。
        # 故改锁独立的 <输入文件>.synclock 文件：并发进程同样会先抢这把锁，
        # 保护语义不变，且不干扰输入/输出文件自身的读写。
        try:
            import msvcrt
        except ImportError as e:
            summary["modified"] = False
            summary["apply_error"] = f"当前平台无可用文件锁机制（fcntl/msvcrt 均缺失），拒绝写入：{e}"
            return
        try:
            lock_fh = open(input_path + ".synclock", "a+b")
            lock_fh.seek(0)
            msvcrt.locking(lock_fh.fileno(), msvcrt.LK_NBLCK, 1)
            lock_kind = "msvcrt"
        except OSError as e:
            summary["modified"] = False
            summary["apply_error"] = f"无法获得输入文件独占锁（可能被其他同步进程占用）：{e}"
            if lock_fh:
                lock_fh.close()
                lock_fh = None
            return
    try:
        _apply_locked(wb, input_path, res, summary, derived=derived, dest=dest,
                      expected_input_sha=expected_input_sha)
    finally:
        if lock_fh is not None:
            try:
                if lock_kind == "flock":
                    import fcntl
                    fcntl.flock(lock_fh.fileno(), fcntl.LOCK_UN)
                else:
                    import msvcrt
                    msvcrt.locking(lock_fh.fileno(), msvcrt.LK_UNLCK, 1)
            except Exception:
                pass
            lock_fh.close()


def _apply_locked(wb: WorkbookOOXML, input_path: str, res: rules.PlanResult, summary: dict,
                  derived: bool, dest: str, expected_input_sha: Optional[str]):
    if not derived:
        # 就地写：备份
        os.makedirs("backups", exist_ok=True)
        stamp = time.strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join("backups", f"{os.path.basename(input_path)}.{stamp}.bak")
        shutil.copy2(input_path, backup_path)
        summary["backup"] = os.path.abspath(backup_path)
        summary["backup_sha256"] = sha256_file(backup_path)

    # 构建被修改 sheet 的新 XML（全部基于同一份写入前快照）
    replacements: Dict[str, str] = {}
    for w in res.writes:
        sheet_entry = wb.sheet_paths[w.sheet]
        xml = replacements.get(sheet_entry, wb.sheet_xml(w.sheet))
        if w.kind == "formula_cache":
            style_id = wb.style_for_write(w.sheet, w.ref)
            xml, _ = WorkbookOOXML.set_formula_cache(xml, w.ref, w.value, style_id=style_id)
        elif w.kind == "formula":
            if not w.formula:
                raise ValueError(f"公式写入缺少公式文本: {w.sheet}!{w.ref}")
            style_id = (wb.formula_rate_style_for_write(w.sheet, w.ref)
                        if w.key == "I" else wb.style_for_write(w.sheet, w.ref))
            xml, _ = WorkbookOOXML.set_formula_with_cache(
                xml, w.ref, w.formula, w.value, style_id=style_id)
        elif w.kind == "clear":
            xml, _ = WorkbookOOXML.clear_cell(xml, w.ref)
        else:
            style_id = wb.style_for_write(w.sheet, w.ref)
            xml, _ = WorkbookOOXML.set_number(xml, w.ref, w.value, style_id=style_id)
        replacements[sheet_entry] = xml
    wb_path = "xl/workbook.xml"
    replacements[wb_path] = WorkbookOOXML.force_recalc(wb.entries[wb_path].decode("utf-8"))
    if wb.styles_xml_replacement is not None:
        replacements["xl/styles.xml"] = wb.styles_xml_replacement

    # 写出到临时文件并校验，全部通过后才落到目标
    tmp_path = dest + ".pending"
    wb.save(tmp_path, replacements)
    ok, fail = _verify(input_path, tmp_path, res, replacements)
    if not ok:
        os.remove(tmp_path)
        summary["modified"] = False
        summary["apply_error"] = f"写入后校验失败，已放弃替换：{fail}"
        return
    # 审核问题三：_verify 读过输入磁盘内容之后、os.replace 之前，再核一次
    # 输入 SHA（覆盖 “校验通过后才发生的并发修改” 窗口）
    if expected_input_sha is not None:
        final_sha = sha256_file(input_path)
        if final_sha != expected_input_sha:
            os.remove(tmp_path)
            summary["modified"] = False
            summary["apply_error"] = ("输入文件在校验通过后、替换前又被修改（SHA-256 不一致），"
                                      "已放弃替换")
            summary["anomalies"].append({
                "kind": "input_changed_before_replace", "sheet": None, "row": None,
                "account": "-", "level": "skip",
                "detail": f"快照 {expected_input_sha[:12]}… 替换前 {final_sha[:12]}…，未替换任何文件"})
            summary["anomaly_counts"]["input_changed_before_replace"] = 1
            return
    try:
        os.replace(tmp_path, dest)
    except PermissionError as e:
        # Windows 特有：目标文件被 WPS/Excel 打开或被杀软/OneDrive 扫描时替换会被拒。
        # fail-closed：清理 pending，不碰目标，给出可操作的提示。
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        summary["modified"] = False
        summary["apply_error"] = (f"无法替换目标文件（可能被 WPS/Excel 打开或正被同步盘/杀软占用），"
                                  f"请关闭后重试：{dest}")
        summary["anomalies"].append({
            "kind": "replace_denied", "sheet": None, "row": None,
            "account": "-", "level": "skip",
            "detail": f"os.replace PermissionError: {e}；未替换任何文件"})
        summary["anomaly_counts"]["replace_denied"] = 1
        return
    summary["modified"] = True
    if derived:
        # 输入只读：写完派生文件后确认 input 未被改动
        summary["input_sha256_after"] = sha256_file(input_path)
        summary["output_sha256"] = sha256_file(dest)
    else:
        summary["input_sha256_after"] = sha256_file(input_path)
    summary["verify"] = {"entries_checked": True, "cells_verified": len(res.writes), "failures": []}


def _verify_style_extension(original: bytes, updated: bytes):
    """确认 styles.xml 只追加绿色 fill 和对应 cellXf，不改动原样式。"""
    import xml.etree.ElementTree as ET
    try:
        old_root = ET.fromstring(original)
        new_root = ET.fromstring(updated)
    except ET.ParseError as exc:
        return False, [f"styles.xml 解析失败: {exc}"]
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    old_fills = list(old_root.find(ns + "fills"))
    new_fills = list(new_root.find(ns + "fills"))
    old_xfs = list(old_root.find(ns + "cellXfs"))
    new_xfs = list(new_root.find(ns + "cellXfs"))
    if len(new_fills) < len(old_fills) or len(new_xfs) < len(old_xfs):
        return False, ["styles.xml 原有样式数量减少"]
    for old, new in zip(old_fills, new_fills[:len(old_fills)]):
        if ET.tostring(old, encoding="utf-8") != ET.tostring(new, encoding="utf-8"):
            return False, ["styles.xml 原有 fill 被修改"]
    for old, new in zip(old_xfs, new_xfs[:len(old_xfs)]):
        if ET.tostring(old, encoding="utf-8") != ET.tostring(new, encoding="utf-8"):
            return False, ["styles.xml 原有 cellXf 被修改"]
    green_fill_ids = {idx for idx, fill in enumerate(new_fills)
                      if any(el.get("rgb") == WorkbookOOXML.FORMULA_RATE_GREEN_RGB
                             for el in fill.iter() if el.tag.endswith("fgColor"))}
    if not green_fill_ids:
        return False, ["styles.xml 未找到公式绿色填充"]
    for xf in new_xfs[len(old_xfs):]:
        if int(xf.get("fillId", "0")) not in green_fill_ids:
            return False, ["styles.xml 新增样式不是公式绿色样式"]
    return True, []


def _verify(orig_path: str, tmp_path: str, res: rules.PlanResult, replacements: Dict[str, str]):
    """写入后全量差异校验（不仅验证 ZIP 可解压）：

    1) ZIP 条目名与顺序完全一致；
    2) 未在 replacements 中的条目逐字节一致（含其他工作表、共享字符串、媒体、
       WPS 部件）；
    3) workbook.xml 必须严格等于 force_recalc(原内容)，不允许 calcPr 之外的变化；
    4) 被改 sheet：把计划内单元格回退成原片段后，必须与原 XML 完全相等
       ——目标工作表的无关单元格（含格式/校验/行属性）也不允许变化；
    5) 计划内单元格重读值与预期一致（非有限值直接失败）。
    """
    import math
    import zipfile
    with zipfile.ZipFile(orig_path) as z:
        if z.testzip() is not None:
            return False, ["原 ZIP 损坏"]
        orig_entries = {i.filename: z.read(i.filename) for i in z.infolist()}
    with zipfile.ZipFile(tmp_path) as z:
        if z.testzip() is not None:
            return False, ["新 ZIP 损坏"]
        if [i.filename for i in z.infolist()] != list(orig_entries.keys()):
            return False, ["ZIP 条目列表变化"]
        new_entries = {i.filename: z.read(i.filename) for i in z.infolist()}

    for name, data in orig_entries.items():
        if name in replacements:
            continue
        if new_entries[name] != data:
            return False, [f"无关条目被改动: {name}"]

    wb_key = "xl/workbook.xml"
    if wb_key in replacements or wb_key in new_entries:
        expect_wb = WorkbookOOXML.force_recalc(
            orig_entries[wb_key].decode("utf-8")).encode("utf-8")
        if new_entries.get(wb_key) != expect_wb:
            return False, ["workbook.xml 存在 calcPr 预期之外的变化"]

    planned: Dict[str, Dict[str, object]] = {}
    for w in res.writes:
        planned.setdefault(w.sheet, {})[w.ref] = w

    # replacements 里除 workbook.xml/styles.xml 外都必须是计划内工作表
    wb_old = WorkbookOOXML(orig_path)
    wb_new = WorkbookOOXML(tmp_path)
    plan_paths = {wb_old.sheet_paths[s] for s in planned if s in wb_old.sheet_paths}
    for name in replacements:
        if name not in {wb_key, "xl/styles.xml"} and name not in plan_paths:
            return False, [f"非计划工作表被改动: {name}"]
    if "xl/styles.xml" in replacements:
        ok, style_failure = _verify_style_extension(
            orig_entries["xl/styles.xml"], new_entries["xl/styles.xml"])
        if not ok:
            return False, style_failure

    for sheet, refs in planned.items():
        path = wb_old.sheet_paths[sheet]
        old_xml = orig_entries[path].decode("utf-8")
        new_xml = new_entries[path].decode("utf-8")
        reverted = new_xml
        for ref in refs:
            m_new = WorkbookOOXML._cell_pattern(ref).search(reverted)
            if not m_new:
                return False, [f"{sheet}!{ref} 计划单元格缺失"]
            m_old = WorkbookOOXML._cell_pattern(ref).search(old_xml)
            frag = m_old.group(0) if m_old else ""   # 新增的单元格回退为删除
            reverted = reverted[: m_new.start()] + frag + reverted[m_new.end():]
        if reverted != old_xml:
            return False, [f"{sheet} 存在写入计划之外的变化（非计划单元格/格式/校验等）"]
        for ref, w in refs.items():
            cell = wb_new.get_cell(sheet, ref)
            if cell is None:
                return False, [f"重读不到 {sheet}!{ref}"]
            if w.kind in ("formula_cache", "formula") and not cell.is_formula:
                return False, [f"{sheet}!{ref} 公式丢失"]
            if w.kind == "formula" and cell.formula != w.formula:
                return False, [f"{sheet}!{ref} 公式不一致，期望 {w.formula!r} 实得 {cell.formula!r}"]
            if w.kind == "clear":
                if cell.is_formula or cell.present:
                    return False, [f"{sheet}!{ref} 未被正确清空"]
                continue
            if w.kind == "number" and cell.is_formula:
                return False, [f"{sheet}!{ref} 仍残留公式"]
            try:
                got = float(cell.value)
            except (TypeError, ValueError):
                return False, [f"{sheet}!{ref} 无法解析数值: {cell.value!r}"]
            if not math.isfinite(got):
                return False, [f"{sheet}!{ref} 写入了非有限数值: {cell.value!r}"]
            if abs(got - w.value) > 1e-9:
                return False, [f"{sheet}!{ref} 期望 {w.value} 实得 {got}"]
    return True, []
