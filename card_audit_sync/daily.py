"""每日本地同步入口（第二阶段收尾，不涉及任何云端写入）。

用法：
    python3 -m card_audit_sync.daily 收卡记录表-9.10.xlsx           # 干运行
    python3 -m card_audit_sync.daily 收卡记录表-9.10.xlsx --write   # 产出已同步文件

行为：
  - 数据源固定为网站只读采集（凭据只从 FINANCE_USERNAME/FINANCE_PASSWORD 读取）；
  - 业务日期 = 输入文件名里的“文件日 - 1 天”（表头 G 列语义为“昨日加卡量”），
    显式 --date 可覆盖；
  - 站点批次导入时间必须落在 {业务日, 业务日+1}，否则🔴告警；默认阻断：
    不匹配时 --write 返回非 0、不生成/不替换 -已同步.xlsx（dry-run 仍出报告），
    只有显式 --allow-batch-mismatch 才强制放行；
  - --write 生成 `<输入名去扩展>-已同步.xlsx`，输入文件全程只读；
    已同步文件是纯派生物，重跑覆盖即幂等；
  - 规则引擎、ZIP 最小侵入写、写后重读校验、报告全部复用。
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import shutil
import sys
from typing import Optional, Tuple

from . import report, site_adapter
from .source_adapter import SourceUnavailable
from .sync import run_sync

# Windows 控制台默认 GBK：本模块输出含中文/🔴，手动改 utf-8 防 UnicodeEncodeError（CLI 直跑不崩）
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

NAME_DATE_RE = re.compile(r"收卡记录表[-_](\d{1,2})\.(\d{1,2})")


def infer_business_date(path: str, today: Optional[dt.date] = None) -> Optional[dt.date]:
    """从 `收卡记录表-M.D.xlsx` 推断业务日 = 文件日 - 1。跨年时归到离文件日最近的年份。"""
    m = NAME_DATE_RE.search(os.path.basename(path))
    if not m:
        return None
    today = today or dt.date.today()
    try:
        file_day = dt.date(today.year, int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None
    # 文件名月日无年份：若比今天还靠后超过 1 天，视为去年的（如 1.2 的文件在 1 月初前导入）
    if (file_day - today).days > 1:
        file_day = dt.date(today.year - 1, file_day.month, file_day.day)
    return file_day - dt.timedelta(days=1)


def check_batch(batch_import_time: Optional[str], business_date: dt.date) -> Tuple[bool, str]:
    """站点汇总表固定为“最近导入批次”，忽略日期筛选，只能这样核对。"""
    if not batch_import_time:
        return False, "页面未显示“最近充值导入”时间，无法核对批次归属，请人工确认"
    try:
        imported = dt.datetime.fromisoformat(batch_import_time).date()
    except ValueError:
        return False, f"批次时间格式异常: {batch_import_time!r}，请人工确认"
    ok = imported in (business_date, business_date + dt.timedelta(days=1))
    if ok:
        return True, f"批次导入时间 {imported}，与业务日 {business_date} 匹配（当日或次日凌晨导入）"
    return False, (f"⚠⚠⚠ 批次核对失败：站点批次导入于 {imported}，不属于业务日 {business_date} "
                   "或其次日，可能不是你要的那天数据，请人工核对后再使用输出文件 ⚠⚠⚠")


def output_path_for(input_path: str) -> str:
    stem, ext = os.path.splitext(input_path)
    return f"{stem}-已同步{ext or '.xlsx'}"


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="card_audit_sync.daily",
                                description="每日：网站只读采集 -> 本地已同步新文件")
    p.add_argument("input", help="当天从 WPS 导出的工作簿，如 收卡记录表-9.10.xlsx")
    p.add_argument("--write", action="store_true",
                   help="产出 -已同步.xlsx（默认 dry-run 不写任何文件）")
    p.add_argument("--date", help="显式业务日期 YYYY-MM-DD（默认从文件名推断）")
    p.add_argument("--allow-batch-mismatch", action="store_true",
                   help="批次时间与业务日不匹配时仍强制生成已同步文件（默认禁止）")
    p.add_argument("--allow-partial", action="store_true",
                   help="存在关键异常（账号找不到/重复/旧数据无效等，部分数据未处理）时"
                        "仍强制生成已同步文件（默认禁止，防止误上传残缺文件）")
    p.add_argument("--report-dir", default="reports")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if not os.path.exists(args.input):
        print(f"[错误] 输入文件不存在: {args.input}", file=sys.stderr)
        return 2

    if args.date:
        try:
            business = dt.date.fromisoformat(args.date)
        except ValueError:
            print(f"[错误] --date 需为 YYYY-MM-DD: {args.date}", file=sys.stderr)
            return 2
        date_src = "显式参数"
    else:
        business = infer_business_date(args.input)
        if business is None:
            print("[错误] 无法从文件名推断业务日期（需要形如 收卡记录表-9.10.xlsx），"
                  "请显式传 --date YYYY-MM-DD", file=sys.stderr)
            return 2
        date_src = f"文件名推断（{os.path.basename(args.input)} 的文件日 - 1 天）"
    date_str = business.isoformat()

    try:
        records, meta = site_adapter.collect_from_site(date_str)
    except SourceUnavailable as e:
        print(f"[阻塞] {e}", file=sys.stderr)
        return 3

    ok, check_msg = check_batch(meta.get("batch_import_time"), business)
    meta["business_date"] = date_str
    meta["batch_check"] = ("OK: " if ok else "MISMATCH: ") + check_msg
    meta["force_allowed"] = bool(args.allow_batch_mismatch) and not ok
    print(f"业务日期: {date_str}（{date_src}）")
    print(("✅ " if ok else "🔴 ") + check_msg)

    if not ok and args.write and not args.allow_batch_mismatch:
        # fail-closed：批次不属于业务日/次日时，默认禁止生成已同步文件；
        # 仍产出一份 dry-run 报告供人工判断，不碰任何工作簿。
        print("🔴 批次核对未通过，已阻断写入（不生成/不替换 -已同步.xlsx）。"
              "确认批次无误后可加 --allow-batch-mismatch 强制放行。", file=sys.stderr)
        summary = run_sync(args.input, records, date_str, apply_local=False,
                           report_dir=args.report_dir, source_meta=meta)
        summary["mode"] = "daily-blocked-batch-mismatch"
        paths = report.save_all(summary, args.report_dir)
        print(f"报告: {paths['markdown']}")
        return 5

    out = output_path_for(args.input) if args.write else None
    summary = run_sync(args.input, records, date_str,
                       apply_local=bool(args.write),
                       report_dir=args.report_dir, source_meta=meta,
                       output_path=out, allow_partial=args.allow_partial)
    summary["mode"] = ("daily-write" if args.write
                       else "daily-dry-run")

    # 错误闭锁（审核问题一）：run_sync 报 apply_error（表头错误/校验失败/
    # 输入并发变化/关键异常阻断）时，绝不复制输入、绝不生成/替换已同步文件。
    if args.write and summary.get("apply_error"):
        print(f"🔴 写入被阻断：{summary['apply_error']}", file=sys.stderr)
        paths = report.save_all(summary, args.report_dir)
        print(f"报告: {paths['markdown']}")
        return 4

    if args.write and not summary.get("write_plan"):
        # 审核问题二：只有“零记录、零异常”才允许输出输入副本；
        # 存在关键异常（哪怕 --allow-partial）且无任何可写单元格时，
        # 绝不复制输入、绝不生成 -已同步.xlsx、返回非 0。
        crit = summary.get("critical_anomaly_count", 0)
        if crit:
            summary["final_result"] = "blocked"
            print(f"🔴 存在关键异常 {crit} 条且无任何可写单元格，拒绝产出/复制已同步文件。",
                  file=sys.stderr)
            paths = report.save_all(summary, args.report_dir)
            print(f"报告: {paths['markdown']}")
            return 4
        shutil.copy2(args.input, out)
        summary["output_path"] = os.path.abspath(out)
        summary["note"] = "无单元格需要写入，已同步文件为输入副本"
        summary["final_result"] = "input-copy"
    paths = report.save_all(summary, args.report_dir)
    print(f"来源 {summary['source_records_raw']} 条 → 匹配 {summary['matched_rows']} 行 → "
          f"写入 {summary['rows_written']} 行，单元格 {summary['cells_written_by_column']}")
    print(f"异常统计: {summary['anomaly_counts']}")
    if args.write:
        print(f"输出: {summary.get('output_path')}"
              + ("" if summary.get("modified") or "副本" in str(summary.get("note")) else "（未产出）"))
    else:
        print("模式: dry-run（未写任何工作簿文件）")
    if summary.get("apply_error"):
        print(f"[失败] {summary['apply_error']}（未产出已同步文件）", file=sys.stderr)
        return 4
    print(f"报告: {paths['markdown']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
