#!/usr/bin/env python3
"""袋鼠報稅 — 資料夾監聽器（無人值守版）

財務只要把當天截圖丟進「收件」資料夾，這裡會自動：
  1. 識別（雲端）→ 出 Excel 到「出表」夾，檔名帶交易日期
  2. 把已處理的圖搬進「已處理\\時間」防重複計
  3. 寫一份摘要（筆數、總額、要人工核的提醒）到「出表」
  4. 識別失敗（額度用完 / 斷網 / 舊版式）→ 寫失敗說明、**圖留在原地**、不出表

為什麼要有這支：財務不想學 GUI，也不該經過任何人手。
用的是和 GUI / 命令列完全同一條 process_folder() 路徑，避免兩邊行為漂移。

用法：
    python3 watch_folder.py            # 持續監聽（預設每 60 秒掃一次）
    python3 watch_folder.py --once     # 只掃一輪就結束（手動測試 / 計劃任務用）
    python3 watch_folder.py --interval 30
"""

import argparse
import os
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import report_tax as rt

INBOX = rt.USER_DIR / "收件"
OUTBOX = rt.USER_DIR / "出表"
DONE = rt.USER_DIR / "已處理"
LOGS = rt.USER_DIR / "logs"

# 同一批失敗後不要每個循環都重試: 額度用完、斷網不是重試能解的。
RETRY_AFTER_SECONDS = 1800


def log(message: str) -> None:
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{stamp}] {message}"
    print(line, flush=True)
    try:
        LOGS.mkdir(parents=True, exist_ok=True)
        with open(LOGS / f"watch_{datetime.now():%Y%m%d}.log", "a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError as exc:
        print(f"[警告] 日誌寫入失敗: {exc}", flush=True)


def pending_images() -> list[Path]:
    """收件夹里的图片。**也支持把整个文件夹丢进来**（只看一层子夹）——
    人很自然会「把 9.9 这个文件夹拖进去」，只认图片文件会什么都不做还不报错。"""
    if not INBOX.exists():
        return []
    found = [p for p in INBOX.iterdir()
             if p.is_file() and p.suffix.lower() in rt.IMAGE_EXTS
             and not p.name.startswith(".")]
    for sub in INBOX.iterdir():
        if sub.is_dir() and not sub.name.startswith("."):
            found += [p for p in sub.iterdir()
                      if p.is_file() and p.suffix.lower() in rt.IMAGE_EXTS
                      and not p.name.startswith(".")]
    return sorted(found)


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for i in range(2, 100):
        candidate = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"檔名衝突無法解決: {path}")


def summarise(summary: dict, images: list[Path], stamp: str) -> Path:
    lines = [
        f"處理時間: {stamp}",
        f"圖片數量: {len(images)}",
        f"識別後端: {summary['backend']}",
        f"交易日: {summary['date']}（本批 {summary.get('date_count', 1)} 天）",
        f"入帳筆數: {summary['entries']}",
        f"總額: {sum(summary['amounts']):,}",
        "輸出檔: " + ("、".join(summary.get("output_names") or [])
                        or (summary['output'].name if summary['output'] else "（無）")),
    ]
    if summary["warnings"]:
        lines += ["", "=== 需要人工核對 ==="] + [f"- {w}" for w in summary["warnings"]]
    else:
        lines += ["", "無異常提醒。"]
    lines += ["", "圖片清單:"] + [f"- {p.name}" for p in images]
    path = unique_path(OUTBOX / f"摘要_{summary['date'].replace('/', '.')}.txt")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def fail_note(message: str, images: list[Path], stamp: str) -> Path:
    lines = [
        f"處理時間: {stamp}",
        "結果: 沒有出表（寧可不出表，也不出錯的表）",
        f"原因: {message}",
        "",
        "圖片仍留在「收件」夾，問題解決後會自動重試，不用重新丟圖。",
        "常見處理方式：額度用完 → 換有額度的密鑰（介面「配置密鑰」）；"
        "舊版式截圖 → 交給裝了 tesseract 的電腦。",
        "",
        "圖片清單:",
    ] + [f"- {p.name}" for p in images]
    path = unique_path(OUTBOX / f"失敗_{stamp}.txt")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def run_once(state: dict) -> int:
    """掃一輪。回傳 0=沒事或成功, 1=失敗。"""
    for folder in (INBOX, OUTBOX, DONE):
        folder.mkdir(parents=True, exist_ok=True)
    images = pending_images()
    if not images:
        return 0

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    signature = (tuple(p.name for p in images), tuple(p.stat().st_mtime for p in images))
    if state.get("fail_sig") == signature and \
            time.time() - state.get("fail_at", 0) < RETRY_AFTER_SECONDS:
        return 1                       # 同一批剛失敗過,等冷卻,別燒額度

    subs = sorted({p.parent.name for p in images if p.parent != INBOX})
    log(f"發現 {len(images)} 張圖，開始識別" + (f"（來自子夾: {', '.join(subs)}）" if subs else ""))
    tmp_out = OUTBOX / f"袋鼠报税{stamp}.xlsx"
    try:
        summary = rt.process_folder(INBOX, output=tmp_out, verbose=True, images=images)
    except rt.OcrUnavailable as exc:
        note = fail_note(str(exc), images, stamp)
        log(f"識別失敗：{exc}")
        log(f"已寫失敗說明 {note.name}，圖片保留在收件夾")
        state["fail_sig"], state["fail_at"] = signature, time.time()
        return 1

    if summary["output"] is None:
        note = fail_note(f"沒有識別到任何合格條目（{summary['note']}）", images, stamp)
        log(f"這批沒出表：{summary['note']}；已寫 {note.name}")
        state["fail_sig"], state["fail_at"] = signature, time.time()
        return 1

    finals = []
    for date, path, amounts in summary.get("outputs") or [(summary["date"], summary["output"],
                                                          summary["amounts"])]:
        final = unique_path(OUTBOX / f"袋鼠报税{date.replace('/', '.')}.xlsx")
        path.replace(final)
        finals.append(final)
    summary["output"] = finals[0]
    summary["output_names"] = [f.name for f in finals]
    note = summarise(summary, images, stamp)

    moved = DONE / stamp
    moved.mkdir(parents=True, exist_ok=True)
    for image in images:
        # 图片可能来自收件夹下的子夹(例如 9.9),搬过去时保留子夹结构,避免同名文件互压
        relative = image.relative_to(INBOX)
        target = moved / relative
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(image), str(target))
    # 子夹搬空后删掉,免得下次又被扫一遍
    for sub in INBOX.iterdir():
        if sub.is_dir() and not any(sub.iterdir()):
            sub.rmdir()

    log(f"完成：{len(images)} 張圖 → {final.name}，"
        f"{summary['entries']} 筆，總額 {sum(summary['amounts']):,}")
    if summary["warnings"]:
        log(f"有 {len(summary['warnings'])} 條提醒，詳見 {note.name}")
    state.pop("fail_sig", None)
    return 0


def _pid_alive(pid: int) -> bool:
    """那個進程號還活著吗。活著才算「真的有另一個監聽器」。"""
    if pid <= 0:
        return False
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True          # 存在但不屬於我 → 也算活著
    except OSError:
        return False
    return True


def acquire_lock() -> bool:
    """避免同時跑兩個監聽器（兩個都會搬圖，容易互相踩）。
    重點: 崩潰或測試殘留的鎖文件不能把正常啟動擋死 —— 以前只看檔案年齡,
    結果一個死進程留下的鎖會讓監聽器一啟動就自己退出。現在看進程號還活著没。"""
    LOGS.mkdir(parents=True, exist_ok=True)
    lock = LOGS / "watch.lock"
    if lock.exists():
        try:
            pid = int(lock.read_text(encoding="utf-8").strip() or 0)
        except (OSError, ValueError):
            pid = 0
        if _pid_alive(pid):
            log(f"已有另一個監聽器在跑（PID {pid}），本次結束")
            return False
        log(f"發現殘留的鎖（PID {pid} 已不存在），接手繼續")
        lock.unlink(missing_ok=True)
    fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    with os.fdopen(fd, "w") as fh:
        fh.write(str(os.getpid()))
    return True
    with os.fdopen(fd, "w") as fh:
        fh.write(str(os.getpid()))
    return True


def main() -> int:
    parser = argparse.ArgumentParser(description="袋鼠報稅資料夾監聽器")
    parser.add_argument("--once", action="store_true", help="只掃一輪")
    parser.add_argument("--interval", type=int, default=60, help="掃描間隔秒數")
    args = parser.parse_args()

    if not acquire_lock():
        return 0
    try:
        rt.check_tesseract()           # 雲端就緒時本機 OCR 缺席只提示,不退出
        log(f"監聽器啟動：收件夾 {INBOX}")
        log(rt.ocr_backend_note())
        state: dict = {}
        if args.once:
            return run_once(state)
        while True:
            try:
                run_once(state)
            except Exception as exc:   # 單次意外不該讓整個監聽器死掉
                log(f"[錯誤] 本輪處理異常：{type(exc).__name__}: {exc}")
            time.sleep(max(args.interval, 5))
    finally:
        (LOGS / "watch.lock").unlink(missing_ok=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
