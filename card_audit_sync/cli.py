"""本地调试/回归用命令行入口。

默认 dry-run；只有显式 --apply-local 且 --input 为本地测试副本时才写入。
真实网站采集已打通（只读）；批次核对与 daily.py 共用同一逻辑，
默认在写入前阻断不匹配批次。不提供任何云端写入能力。
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from typing import List, Optional

from . import report, source_adapter, sync

# 原始工作簿与禁止写入名单
FORBIDDEN_BASENAMES = {"收卡记录表.xlsx", "收卡记录表-9.8.xlsx", "收卡记录表-9.9.xlsx"}
COPY_KEYWORD = "本地测试副本"


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="card_audit_sync",
                                description="网站加卡审计 -> 本地测试副本同步（第一阶段）")
    src = p.add_mutually_exclusive_group(required=True)
    src.add_argument("--source-fixture", help="本地 fixture JSON 数据源路径")
    src.add_argument("--source-site", action="store_true",
                     help="从网站只读采集（需 FINANCE_USERNAME/FINANCE_PASSWORD 环境变量）")
    p.add_argument("--input", required=True, help="目标 XLSX（本地测试副本）")
    p.add_argument("--date", required=True, help="业务日期 YYYY-MM-DD，必填，不默认当天")
    mode = p.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="默认行为：只报告不写入")
    mode.add_argument("--apply-local", action="store_true",
                      help=f"写入本地测试副本（文件名必须含“{COPY_KEYWORD}”）")
    p.add_argument("--allow-partial", action="store_true",
                   help="存在关键异常（部分数据未处理）时仍强制写入（默认禁止）")
    p.add_argument("--allow-batch-mismatch", action="store_true",
                   help="网站批次时间与 --date 不匹配时仍允许写入（默认写入前阻断）")
    p.add_argument("--report-dir", default="reports")
    return p


def main(argv: Optional[List[str]] = None) -> int:
    args = build_parser().parse_args(argv)

    try:
        dt.date.fromisoformat(args.date)
    except ValueError:
        print(f"[错误] --date 需为 YYYY-MM-DD: {args.date}", file=sys.stderr)
        return 2

    import os
    base = os.path.basename(args.input)
    if args.apply_local:
        if base in FORBIDDEN_BASENAMES:
            print(f"[拒绝] 禁止写入原始工作簿: {base}", file=sys.stderr)
            return 2
        if COPY_KEYWORD not in base:
            print(f"[拒绝] --apply-local 只允许写入本地测试副本（文件名需含“{COPY_KEYWORD}”），"
                  f"当前: {base}", file=sys.stderr)
            return 2

    if args.source_site:
        from . import daily as daily_mod, site_adapter
        try:
            records, meta = site_adapter.collect_from_site(args.date)
        except source_adapter.SourceUnavailable as e:
            print(f"[阻塞] {e}", file=sys.stderr)
            return 3
        # 审核问题一：批次核对复用 daily.py 同一逻辑，并在 run_sync 写入前拦截，
        # 绝不允许“先写入、事后才追加告警”。
        biz = dt.date.fromisoformat(args.date)
        ok, msg = daily_mod.check_batch(meta.get("batch_import_time"), biz)
        meta["business_date"] = args.date
        meta["batch_check"] = ("OK: " if ok else "MISMATCH: ") + msg
        meta["force_allowed"] = bool(args.allow_batch_mismatch) and not ok
        print(("✅ " if ok else "🔴 ") + msg)
        if not ok and args.apply_local and not args.allow_batch_mismatch:
            print("🔴 批次核对未通过，已在写入前阻断（未碰任何工作簿）。"
                  "确认后可加 --allow-batch-mismatch 强制继续。", file=sys.stderr)
            summary = sync.run_sync(args.input, records, args.date,
                                    apply_local=False, report_dir=args.report_dir,
                                    source_meta=meta)
            summary["mode"] = "cli-blocked-batch-mismatch"
            paths = report.save_all(summary, args.report_dir)
            print(f"报告: {paths['markdown']}")
            return 5
    else:
        records, meta = source_adapter.load_fixture(args.source_fixture), None

    summary = sync.run_sync(args.input, records, args.date,
                            apply_local=bool(args.apply_local),
                            report_dir=args.report_dir, source_meta=meta,
                            allow_partial=args.allow_partial)
    paths = report.save_all(summary, args.report_dir)
    print(f"模式: {summary['mode']}  日期: {summary['date']}")
    print(f"来源唯一账号 {summary['source_records_unique']}，匹配 {summary['matched_rows']}，"
          f"计划写入 {summary['rows_written']} 行，"
          f"单元格 {sum(summary['cells_written_by_column'].values())} 个: {summary['cells_written_by_column']}")
    print(f"异常统计: {summary['anomaly_counts']}")
    print(f"是否修改文件: {summary.get('modified', False)}")
    print(f"报告: {paths['markdown']}")
    if summary.get("apply_error"):
        print(f"[失败] {summary['apply_error']}", file=sys.stderr)
        return 4
    return 0


if __name__ == "__main__":
    sys.exit(main())
