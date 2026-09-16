"""审计报告输出：JSON + Markdown，账号脱敏。"""
from __future__ import annotations

import json
import os
import time
from collections import Counter


def render_markdown(s: dict) -> str:
    lines = [
        f"# 加卡审计同步报告（{s['mode']}）",
        "",
        f"- 读取日期：**{s['date']}**",
    ]
    meta = s.get("source_meta")
    if meta:
        lines += [
            f"- 数据来源：网站只读采集 `{meta.get('url', '')}`",
            f"- 业务日期：{meta.get('business_date', s['date'])}",
            f"- 页面日期范围（按文件日设置）：**{meta.get('requested_date_from') or '未设置'} ~ {meta.get('requested_date_to') or '未设置'}**",
            f"- 站点批次导入时间（实际读取的数据批次）：**{meta.get('batch_import_time') or '未知'}**",
            f"- 批次核对：{meta.get('batch_check', '未执行')}",
            f"- 强制放行：{'是（使用了 --allow-batch-mismatch，请人工复核！）' if meta.get('force_allowed') else '否'}",
            f"- 备注：{meta.get('note', '')}",
        ]
    else:
        lines.append("- 数据来源：本地 fixture（非真实网站数据）")
    lines += [
        f"- 输入文件：`{s['input']}`",
        f"- 写入前 SHA-256：`{s['input_sha256_before']}`",
    ]
    if s.get("input_sha256_after"):
        lines.append(f"- 写入后 SHA-256：`{s['input_sha256_after']}`")
    if s.get("output_sha256"):
        lines.append(f"- 输出文件 SHA-256：`{s['output_sha256']}`")
    if s.get("backup"):
        lines.append(f"- 写入前备份：`{s['backup']}`")
    lines += [
        f"- 来源记录：原始 {s.get('source_records_raw', s.get('source_records_unique'))} 条，"
        f"标准化去重后 {s['source_records_unique']} 条，匹配到目标行 {s['matched_rows']} 条",
        f"- 计划写入行：{s['rows_written']}；单元格按列统计：{json.dumps(s['cells_written_by_column'], ensure_ascii=False)}",
        "",
        f"- 是否修改文件：{s.get('modified', False)}",
        "",
        "## 放行与终态",
        "",
        f"- allow_partial 参数：{'是' if s.get('allow_partial') else '否'}",
        f"- 关键异常数 critical_anomaly_count：{s.get('critical_anomaly_count', 0)}",
        f"- 发生强制放行（allow_partial/批次放行）：{'🔴 是' if s.get('forced_release') else '否'}",
        f"- 终态 final_result：{s.get('final_result', '未设置')}",
        f"- 可作为最终结果直接使用：{'✅ 是' if s.get('usable_as_final') else '🔴 否（被阻断或经强制放行，需人工复核）'}",
        "",
        "## 单元格变化（before / after）",
        "",
        "| 工作表 | 单元格 | 旧值 | 新值/缓存 | 公式 | 说明 |",
        "|---|---|---|---|---|---|",
    ]
    for c in s["changes"]:
        lines.append(f"| {c['sheet']} | {c['ref']} | {c['old']} | {c['new']} | "
                     f"{c.get('formula') or ''} | {c['note']} |")
    lines += ["", "## 异常与处理原因统计", ""]
    for kind, n in sorted(Counter(a["kind"] for a in s["anomalies"]).items()):
        lines.append(f"- `{kind}`: {n}")
    lines += ["", "## 明细（账号已脱敏）", ""]
    for a in s["anomalies"]:
        loc = f"{a['sheet'] or '-'}!{a['row'] or '-'}"
        lines.append(f"- `{a['kind']}` [{a['level']}] {loc} {a['account']}：{a['detail']}")
    lines += [
        "",
        "## 当前规则与未决事项",
        "",
        "- 规则 6 下有旧库存且网站汇率非 0 时，I 写入新的独立加权平均公式，"
        "并同步写入缓存值；旧 I 为公式时保留其历史分子并追加新批次，"
        "旧 I 为数字且新旧汇率相同时不重复改写 I；旧 I 为空时按财务成品表重置；"
        "公式不引用 I 单元格自身。",
    ]
    return "\n".join(lines) + "\n"


def _finalize(summary: dict) -> dict:
    """审核问题三：显式记录 allow_partial、关键异常数、强制放行与终态。"""
    meta = summary.get("source_meta") or {}
    forced = bool(summary.get("allow_partial") and summary.get("critical_anomaly_count")) \
        or bool(meta.get("force_allowed"))
    summary["forced_release"] = forced
    fr = summary.get("final_result") or ("written" if summary.get("modified") else "undetermined")
    summary["final_result"] = fr
    summary["usable_as_final"] = fr in ("written", "input-copy") and not forced
    return summary


def save_all(summary: dict, report_dir: str = "reports") -> dict:
    summary = _finalize(summary)
    os.makedirs(report_dir, exist_ok=True)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    jp = os.path.join(report_dir, f"report_{summary['mode']}_{stamp}.json")
    mp = os.path.join(report_dir, f"report_{summary['mode']}_{stamp}.md")
    with open(jp, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    with open(mp, "w", encoding="utf-8") as f:
        f.write(render_markdown(summary))
    return {"json": os.path.abspath(jp), "markdown": os.path.abspath(mp)}
