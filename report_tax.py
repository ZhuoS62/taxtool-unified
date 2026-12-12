#!/usr/bin/env python3
"""
袋鼠報稅 - 自動處理腳本 (本機 OCR 版)

功能:
1. 詢問使用者要處理哪個子資料夾 (例如 5.21)
2. 用 Tesseract 對每張圖做 OCR,解析「轉入」交易明細
   支援兩種截圖版式,由圖片內容自動判別:
     - 舊版式 (5.19~): 入金明細單欄,金額寫成 $675
     - 新版式 (9.6~):  交易紀錄/餘額紀錄雙欄,金額寫成 NT$ +600
3. 過濾規則:
   - 任一筆若日期/時間/金額識別不完整則跳過
   - 跨圖自動去重 (同 日期+時間+金額 視為同一筆)
   - 只保留「轉入筆數最多」那一天的資料
4. 金額由低到高排序後填入 Excel
   - 訂單編號自動生成: KD05<dd>0001 ...
   - 模板固定為 袋鼠报税通用模板.xlsx,輸出檔為 袋鼠报税<資料夾名>.xlsx

依賴:
   brew install tesseract tesseract-lang
   pip3 install pytesseract pillow openpyxl
"""

import base64
import os
import re
import sys
from collections import Counter
from copy import copy
from pathlib import Path

try:
    import pytesseract
    from PIL import Image, ImageOps
except ImportError:
    print("缺少套件,請執行: pip install pytesseract pillow openpyxl")
    sys.exit(1)


# ============ PyInstaller 打包適配 ============
def _resource_dir() -> Path:
    """資源檔路徑 (模板、tessdata 等): 打包後解壓到 sys._MEIPASS"""
    if hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def _user_dir() -> Path:
    """使用者資料路徑 (圖片資料夾、輸出 xlsx): 打包後是 exe 所在目錄"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# Tesseract 路徑:
#   1) PyInstaller 打包後 → 用打包進 _MEIPASS 的 tesseract.exe
#   2) Windows 開發環境  → 用系統安裝路徑
#   3) macOS/Linux        → 用 PATH 中的 tesseract (brew/apt 裝的)
if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
    _bundled_tess = Path(sys._MEIPASS) / "Tesseract-OCR" / "tesseract.exe"
    if _bundled_tess.exists():
        pytesseract.pytesseract.tesseract_cmd = str(_bundled_tess)
        os.environ["TESSDATA_PREFIX"] = str(Path(sys._MEIPASS) / "tessdata")
elif sys.platform == "win32":
    _tess = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
    if _tess.exists():
        pytesseract.pytesseract.tesseract_cmd = str(_tess)

try:
    import openpyxl
except ImportError:
    print("缺少 openpyxl,請執行: pip3 install pytesseract pillow openpyxl")
    sys.exit(1)


# ============ 設定 ============
RESOURCE_DIR = _resource_dir()   # 找範本檔: 打包後在 _MEIPASS, 開發時在腳本目錄
USER_DIR = _user_dir()           # 圖片/輸出 xlsx: 打包後在 exe 旁邊, 開發時在腳本目錄
TEMPLATE_NAME = "袋鼠报税通用模板.xlsx"
IMAGE_EXTS = {".jpg", ".jpeg", ".png"}
ORDER_PREFIX = "KD"  # 月份由日期自動填入
OCR_LANG = "chi_tra+chi_sim+eng"  # 繁中+簡中+英文
DEBUG = False  # True 會印出 OCR 原始文字
OCR_TIMEOUT = 45
AMOUNT_OCR_TIMEOUT = 10


def disable_console_quick_edit() -> None:
    """Windows QuickEdit/選取模式會暫停控制台程式,導致看起來卡住。"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-10)  # STD_INPUT_HANDLE
        mode = ctypes.c_uint()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return
        ENABLE_QUICK_EDIT_MODE = 0x0040
        ENABLE_EXTENDED_FLAGS = 0x0080
        new_mode = (mode.value | ENABLE_EXTENDED_FLAGS) & ~ENABLE_QUICK_EDIT_MODE
        kernel32.SetConsoleMode(handle, new_mode)
    except Exception:
        pass


# ============ 1. OCR + 解析 ============
DATE_RE = re.compile(r"(\d{4})/(\d{1,2})/(\d{1,2})\D+(\d{1,2}):(\d{1,2})")
# 新版式 (9.6 起) 的金額與餘額錨點
NT_AMOUNT_RE = re.compile(r"NT\s*\$\s*([+\-—–一])\s*([\d,]{1,12})")
BALANCE_TAIL_RE = re.compile(r"([\d,]{2,})\s*$")
AMOUNT_RE = re.compile(r"-?\s*\d{1,3}(?:,\d{3})*(?!\d)|-?\s*\d+")
# 第三种版式(摘要列表): 「跳行轉帳 $1,350」 + 「09/08-流水号… $4,801」。
# 没 NT$、没正负号、日期只有月/日,金额在上一行行尾,餘額在本行行尾。
LEDGER_REF_RE = re.compile(r"^\s*(\d{1,2})/(\d{1,2})\s*[-\u2013\u2014]\s*(\d{6,})")
DOLLAR_TAIL_RE = re.compile(r"\$\s*([\d,]{2,12})\s*$")
NEGATIVE_SIGNS = "-—–−一"
EXPLICIT_NEGATIVE_DOLLAR_RE = re.compile(
    rf"(?:[{NEGATIVE_SIGNS}]\s*(?:NT\s*)?\$|(?:NT\s*)?\$\s*[{NEGATIVE_SIGNS}])\s*[\d,]+"
)
DEPOSIT_DETAIL_RE = re.compile(r"\b\d{3,4}\s*[-—–]+\s*\d{10,}\b")


class OcrUnavailable(RuntimeError):
    """没有任何可用识别后端时抛出。
    设计决定 (C 方案): 打包版不内置本机 OCR,云端不可用时就停下报错,
    绝不输出「半对」的表 —— 报税宁可当天不出表,也不能出错表。"""


_TESSERACT_STATUS = None


def local_ocr_status():
    """本机 tesseract + 中文语言包是否可用 (结果缓存,探测要起 subprocess)。"""
    global _TESSERACT_STATUS
    if _TESSERACT_STATUS is not None:
        return _TESSERACT_STATUS
    required = ("chi_tra", "chi_sim")
    try:
        pytesseract.get_tesseract_version()
    except Exception:
        _TESSERACT_STATUS = (False, "未安装 tesseract")
        return _TESSERACT_STATUS
    tessdata_dir = os.environ.get("TESSDATA_PREFIX")
    if tessdata_dir:
        missing = [l for l in required
                   if not (Path(tessdata_dir) / f"{l}.traineddata").is_file()]
    else:
        langs = pytesseract.get_languages()
        missing = [l for l in required if l not in langs]
    _TESSERACT_STATUS = (not missing, f"缺少語言包: {missing}" if missing else "可用")
    return _TESSERACT_STATUS


def check_tesseract():
    """启动检查。云端已就绪时允许本机 OCR 缺席 (打包版故意不内置),
    但要把代价说清楚;两边都没有才报错退出。"""
    ok, why = local_ocr_status()
    if ok:
        return
    if OCR_BACKEND != "local" and _tc_credentials() is not None:
        print(f"    [提示] 本機 OCR 不可用({why}),识别只走云端;"
              f"云端不可用或碰到旧版式截图会停下报错,不会出表。")
        return
    print("找不到可用的识别后端:")
    print(f"  本機: {why}")
    print(f"  雲端: 未設定 {TC_SECRET_FILE}")
    print("二选一: 填好 tencent_ocr.txt,或安装 tesseract: brew install tesseract tesseract-lang")
    sys.exit(1)


OCR_DIGIT_FIX = str.maketrans({
    "/": "7", "O": "0", "o": "0", "Q": "0", "D": "0",
    "l": "1", "I": "1", "i": "1", "|": "1",
    "S": "5", "s": "5", "B": "8", "g": "9", "q": "9", "Z": "2",
})


def parse_amount(s: str) -> int | None:
    """從字串中抽出最右側的金額。容忍常見 OCR 錯字 (例 270 -> 2/0, 1050 -> 1O5O)"""
    # 去掉中文字 (只保留 ASCII 可印字元)
    ascii_only = re.sub(r"[^\x20-\x7E]", "", s).strip()
    # 同時嘗試 (原樣, OCR 修正版),取兩者中數值較大者 (避免抓到單個數字)
    candidates: list[int] = []
    for text in (ascii_only, ascii_only.translate(OCR_DIGIT_FIX)):
        for m in AMOUNT_RE.findall(text):
            raw = m.replace(",", "").replace(" ", "")
            try:
                candidates.append(int(raw))
            except ValueError:
                continue
    if not candidates:
        return None
    return max(candidates)


def preprocess(img: Image.Image, aggressive: bool = False) -> Image.Image:
    """灰階 + 增強 + 放大,讓淡灰色日期文字也能被 Tesseract 讀到。
    aggressive=True 時改用二值化閾值 (用於日期漏讀時的二次嘗試,
    可處理橫幅/通知列佔據動態範圍導致 autocontrast 失效的情況)"""
    gray = img.convert("L")
    if aggressive:
        enhanced = gray.point(lambda x: 255 if x > 170 else 0)
        scale = 2
    else:
        enhanced = ImageOps.autocontrast(gray, cutoff=2)
        scale = 2
    w, h = enhanced.size
    return enhanced.resize((w * scale, h * scale), Image.LANCZOS)


def ocr_amount_strict(orig_gray: Image.Image, row: dict,
                      scale_in_row: int = 2) -> int | None:
    """對金額區域用 digits-only 模式二次 OCR,專門讀金額。
    避開全圖 autocontrast 對字形的扭曲 (例 535 -> 935 的 5/9 誤判)。

    orig_gray: 原圖的灰階版本 (未做 autocontrast、未放大)
    row: extract_transactions 內建立的 row,tokens 座標基於 preprocess 後的 2x 圖
    scale_in_row: row tokens 座標相對於原圖的放大倍率 (預設 2,對應 preprocess)
    """
    tokens = row["tokens"]
    # 把含數字或逗號/點的 token 都算進來 (避免 "1,330" 被拆成 "1" + ",330" 後丟掉 "1")
    amount_tokens = [t for t in tokens
                     if re.search(r"[\d,.]", t["text"])]
    if not amount_tokens:
        return None
    # 取最右側的連續數字/逗號 token
    amount_tokens.sort(key=lambda t: t["x"])
    group = [amount_tokens[-1]]
    for t in reversed(amount_tokens[:-1]):
        prev = group[0]
        gap = prev["x"] - (t["x"] + t["w"])
        if gap < prev["h"] * 1.2:  # 放寬間距容忍 (逗號分隔的數字間距較大)
            group.insert(0, t)
        else:
            break
    x0 = min(t["x"] for t in group) // scale_in_row
    y0 = min(t["y"] for t in group) // scale_in_row
    x1 = max(t["x"] + t["w"] for t in group) // scale_in_row + 1
    y1 = max(t["y"] + t["h"] for t in group) // scale_in_row + 1
    # 從原圖裁切並加 padding
    pad = max((y1 - y0) // 3, 8)
    box = (max(0, x0 - pad), max(0, y0 - pad),
           min(orig_gray.width, x1 + pad), min(orig_gray.height, y1 + pad))
    crop = orig_gray.crop(box)
    cw, ch = crop.size
    if cw < 10 or ch < 10:
        return None
    # scale=3 + 不做 autocontrast 是測試中最穩定的組合
    crop = crop.resize((cw * 3, ch * 3), Image.LANCZOS)
    # 多 PSM 投票: PSM 7 (單行) 有時會截斷首位數字,
    # PSM 8 (單詞) 和 PSM 13 (原始行) 更穩定
    candidates = []
    for psm in (7, 8, 13):
        try:
            text = pytesseract.image_to_string(
                crop, lang="eng",
                config=f"--psm {psm} -c tessedit_char_whitelist=0123456789,",
                timeout=AMOUNT_OCR_TIMEOUT,
            )
        except RuntimeError:
            continue
        except Exception:
            continue
        nums = re.findall(r"\d{1,3}(?:,\d{3})+|\d+", text)
        for n in nums:
            try:
                v = int(n.replace(",", ""))
                if v >= 10:
                    candidates.append(v)
            except ValueError:
                pass
    if not candidates:
        return None
    c = Counter(candidates)
    top_count = c.most_common(1)[0][1]
    top_vals = [v for v, cnt in c.items() if cnt == top_count]
    return min(top_vals)  # 平票取較小值 (OCR 錯誤傾向往大)


def _rows_from_data(data: dict, image_name: str) -> list[dict]:
    """把 image_to_data 的 token 依 Y 座標聚合成行 (舊/新版式共用)"""
    tokens = []
    for i, txt in enumerate(data["text"]):
        if not txt or not txt.strip():
            continue
        try:
            conf = int(data["conf"][i])
        except ValueError:
            conf = -1
        tokens.append({
            "text": txt.strip(),
            "x": data["left"][i],
            "y": data["top"][i],
            "w": data["width"][i],
            "h": data["height"][i],
            "conf": conf,
        })

    if not tokens:
        return []
    avg_h = sum(t["h"] for t in tokens) / len(tokens)
    row_tol = max(avg_h * 0.7, 10)

    tokens.sort(key=lambda t: (t["y"], t["x"]))
    rows = []
    for t in tokens:
        if rows and abs(t["y"] - rows[-1]["y"]) < row_tol:
            rows[-1]["tokens"].append(t)
            rows[-1]["y"] = (rows[-1]["y"] + t["y"]) / 2
        else:
            rows.append({"y": t["y"], "tokens": [t]})

    for r in rows:
        r["tokens"].sort(key=lambda t: t["x"])
        r["text"] = " ".join(t["text"] for t in r["tokens"])

    if DEBUG:
        print(f"\n  [DEBUG ROWS] {image_name}:")
        for r in rows:
            print(f"    y={r['y']:.0f}: {r['text']}")

    return rows


def _balance_of(row_text: str) -> int | None:
    """取日期行行尾「餘額 NT$ 109,549」的數字,讀不到回 None"""
    if "餘額" not in row_text and "余额" not in row_text:
        return None
    m = BALANCE_TAIL_RE.search(re.sub(r"\s+", "", row_text))
    if not m:
        return None
    try:
        return int(m.group(1).replace(",", ""))
    except ValueError:
        return None


def _check_balance_chain(items: list[dict]) -> None:
    """用 App 自己的餘額驗算金額: 相鄰兩筆應滿足 新餘額 - 舊餘額 == 該筆增減額。
    截圖由上而下是「新 → 舊」,反轉後依序驗算。對不上只標 warn 並列印,
    不丟棄該筆 (新版式有餘額可校驗,採提示不中斷策略)。"""
    seq = items[::-1]
    for older, newer in zip(seq, seq[1:]):
        if older["balance"] is None or newer["balance"] is None:
            continue
        gap = newer["balance"] - older["balance"]
        if abs(gap - newer["delta"]) <= 50:
            continue          # 差额在 50 元内视为持平(可能是零头/读数无关紧要)
        # 分两档: 余额涨得比金额多(>50) → 可能中间漏了入账,必须回原图看;
        # 其余(涨得少/下跌) → 都是这期间有转出,属常态,只印資訊不刷提醒。
        detail = f"餘額 {older['balance']}→{newer['balance']}(差 {gap:,}),金額 {newer['delta']:,}"
        if gap > newer["delta"] and gap - newer["delta"] > 50:
            msg = (f"{newer['src']} {newer['date']} {newer['time']}: {detail} —— "
                   f"差額 {gap - newer['delta']:,} 比金額多,可能中間有沒截到的入帳,請核對原圖")
            newer["warn"] = msg
            print(f"    [提醒] {msg}")
        else:
            # 其餘都歸「餘額漲得比金額少」: 收款帳戶一天裡頻繁轉出,這是常態,
            # 只印資訊不列提醒 —— 提醒一直響會讓人麻痺,比不提醒更危險。
            print(f"    [資訊] {newer['src']} {newer['date']} {newer['time']}: {detail} "
                  f"—— 期間有轉出/提領或截圖不連續(不影響本筆入帳)")


def _recover_delta_from_balance(date_rows: list[tuple], pos: int) -> int | None:
    """金額行識不出来時,改用餘額列反推本筆增減額。
    截圖由上而下是「新 → 舊」,所以 本筆增減額 = 本行餘額 - 下一行(舊一筆)餘額。
    兩行餘額任一讀不到、或本行已是最舊一行,回 None 交给人工。
    真實案例: 9.5 的「NT$ +1,525」被讀成「NT$ 41,525」,正負號丢了整行作废,
    等於少報 1,525 收入;餘額列 77,689 -> 79,214 能完整推出这笔。"""
    if pos + 1 >= len(date_rows):
        return None
    newer = _balance_of(date_rows[pos][1]["text"])
    older = _balance_of(date_rows[pos + 1][1]["text"])
    if newer is None or older is None:
        return None
    return newer - older


def _parse_two_column_layout(rows: list[dict], image_name: str) -> list[dict]:
    """解析 9.6 起的新版式截圖 (銀行 App 雙欄)。
    每筆交易三行: 銀行名[*帳號] / 「轉帳 [轉入] NT$ +600」 / 「日期 時間 餘額 NT$ 109,549」。
    金額仍落在日期行的上一行,但必須用 NT$ 後面的正負號取,
    同行的銀行帳號數字會被舊的「取最大值」邏輯誤當成金額 (曾錯取成 41000、43310)。
    收支方向只認正負號: + 計入, - / — 排除 (提領、轉出都是負數)。
    「一」也要當負號: 長破折號 — 常被 OCR 讀成國字一,漏掉就會整行配不上。
    新版式是真實入帳金額,不設 50 元下限,10 元也照收。
    正負號被 OCR 吃掉時改用餘額列反推补笔,并標 warn 要人复核。"""
    date_rows = [(idx, r, DATE_RE.search(r["text"])) for idx, r in enumerate(rows)]
    date_rows = [t for t in date_rows if t[2]]

    items = []
    unmatched = 0
    for pos, (idx, r, m) in enumerate(date_rows):
        year, mo, da, hh, mm = m.groups()
        item = {
            "date": f"{year}/{int(mo):02d}/{int(da):02d}",
            "time": f"{int(hh):02d}:{int(mm):02d}",
            "src": image_name,
            "balance": _balance_of(r["text"]),
        }
        # 金额可能跟日期同一行(没有余额栏的变体),也可能在上一行(双栏版式)
        n = NT_AMOUNT_RE.search(r["text"]) or (
            NT_AMOUNT_RE.search(rows[idx - 1]["text"]) if idx else None)
        if n:
            amount = int(n.group(2).replace(",", ""))
            item["amount"] = amount
            item["delta"] = -amount if n.group(1) in "-—–一" else amount
            items.append(item)
            continue
        recovered = _recover_delta_from_balance(date_rows, pos)
        if recovered is None:
            unmatched += 1
            continue
        item["amount"] = abs(recovered)
        item["delta"] = recovered
        if recovered > 0:
            # 補回来的入账笔必须留痕,提領(負數)照原规则不入帐,不噪
            item["warn"] = (f"{image_name} {item['date']} {item['time']}: 金額行未識別,"
                            f"已由餘額列反推為 {recovered},請人工核對")
            print(f"    [提醒] {item['warn']}")
        items.append(item)
    if not items:
        return []
    if unmatched:
        print(f"    [提醒] {image_name} 有 {unmatched} 行日期沒配到 NT$ 金額且餘額也推不出,"
              f"可能截圖被裁到或版式不同,請人工核對")
    _check_balance_chain(items)
    return [it for it in items if it["delta"] > 0]


def _parse_ocr_data(data: dict, orig_gray: Image.Image,
                     image_name: str, scale: int) -> list[dict]:
    """從 image_to_data 結果中解析交易條目 (內部函式)。
    先嘗試新版式, 識別到則直接採用;否則走舊版式邏輯 (行為不變)。"""
    rows = _rows_from_data(data, image_name)
    if not rows:
        return []
    if _looks_two_column(rows):
        parsed = _parse_two_column_layout(rows, image_name)
        if parsed:
            return parsed
    if _looks_ledger(rows):
        return _parse_ledger_layout(rows, image_name)   # 可能为空: 全是转出

    entries = []
    for idx, r in enumerate(rows):
        m = DATE_RE.search(r["text"])
        if not m:
            continue
        year, mo, da, hh, mm = m.groups()
        date_str = f"{year}/{int(mo):02d}/{int(da):02d}"
        time_str = f"{int(hh):02d}:{int(mm):02d}"

        if idx == 0:
            continue
        amount_row = rows[idx - 1]
        normalized_amount_row = amount_row["text"].translate(OCR_DIGIT_FIX)
        is_deposit_detail = (
            "$" in amount_row["text"]
            and DEPOSIT_DETAIL_RE.search(normalized_amount_row) is not None
        )
        minimum_amount = 10 if is_deposit_detail else 50

        ctx_text = " ".join(rows[j]["text"] for j in
                            range(max(0, idx - 1), idx + 1))
        ctx_compact = re.sub(r"\s+", "", ctx_text)
        ctx_n = ctx_compact.replace("转", "轉").replace("轉人", "轉入")
        if "轉出" in ctx_n or "電支儲值" in ctx_n or "电支储值" in ctx_compact:
            continue
        # 必須包含「轉入」才是轉入交易 (排除刷卡/海外手續費等非轉入條目)
        if (
            "轉入" not in ctx_n
            and "转入" not in ctx_compact
            and not is_deposit_detail
        ):
            continue

        amount_text = (
            amount_row["text"].split("$", 1)[-1]
            if is_deposit_detail
            else amount_row["text"]
        )
        amount = parse_amount(amount_text)
        refined = ocr_amount_strict(orig_gray, amount_row, scale_in_row=scale)
        if refined is not None and refined >= minimum_amount:
            if amount is not None and amount >= minimum_amount:
                digits_orig = len(str(amount))
                digits_ref = len(str(refined))
                if digits_ref < digits_orig or digits_ref > digits_orig + 1:
                    # 位數變少 → 截斷; 多了超過1位 → 誤讀噪音
                    if DEBUG:
                        print(f"    [SKIP REFINED] {amount} !-> {refined} (位數異常) @ {date_str} {time_str}")
                elif digits_ref == digits_orig and amount != refined:
                    # 位數相同但值不同: 取較小值
                    # (OCR 誤讀通常是往大了錯: 5→9, 3→8, 0→9 等)
                    pick = min(amount, refined)
                    if DEBUG:
                        print(f"    [MIN] min({amount}, {refined}) = {pick} @ {date_str} {time_str}")
                    amount = pick
                else:
                    if DEBUG and amount != refined:
                        print(f"    [REFINED] {amount} -> {refined} @ {date_str} {time_str}")
                    amount = refined
            else:
                amount = refined
        if amount is None or amount < minimum_amount:
            continue
        entries.append({"date": date_str, "time": time_str, "amount": amount,
                       "src": image_name})

    return entries


# ============ 雲端 OCR 後端 (騰訊雲 通用文字識別) ============
# 為什麼要換後端: 本機 tesseract 會把「NT$ +1,525」讀成「NT$ 41,525」、把長破折號
# 「—」讀成國字「一」,且 Windows / mac 版本不同導致結果不一致 (實測漏過 2 筆入帳)。
# 雲端通用版實測: 0.5 秒/張,三批已知真值 (9.5/9.6/9.8) 全數命中且零提醒。
# 只用標準庫簽名,不引第三方 SDK,打包體積不變。
TC_OCR_HOST = "ocr.tencentcloudapi.com"
TC_OCR_SERVICE = "ocr"
TC_OCR_VERSION = "2018-11-19"
TC_OCR_ACTION = os.environ.get("TC_OCR_ACTION", "GeneralBasicOCR")
TC_OCR_REGION = os.environ.get("TC_OCR_REGION", "ap-guangzhou")
OCR_BACKEND = os.environ.get("OCR_BACKEND", "auto")   # auto=雲端+雙欄才用雲端
TC_SECRET_FILE = "tencent_ocr.txt"                     # 兩行: SecretId / SecretKey
OCR_CACHE_DIR = USER_DIR / ".ocr_cache"


def _tc_credentials() -> tuple | None:
    """優先讀環境變數,否則讀腳本旁邊的 tencent_ocr.txt (已 gitignore)。"""
    sid = os.environ.get("TC_SECRET_ID", "").strip()
    skey = os.environ.get("TC_SECRET_KEY", "").strip()
    if sid and skey:
        return sid, skey
    f = USER_DIR / TC_SECRET_FILE
    if f.exists():
        lines = [l.strip() for l in
                 f.read_text(encoding="utf-8", errors="ignore").splitlines() if l.strip()]
        if len(lines) >= 2:
            return lines[0], lines[1]
    return None


def save_credentials(secret_id: str, secret_key: str) -> Path:
    """把密钥写进 USER_DIR/tencent_ocr.txt (已 gitignore,绝不入库)。
    打包版不含本机 OCR,这个文件就是唯一开关,所以 GUI 必须能配它。"""
    sid, skey = secret_id.strip(), secret_key.strip()
    if not sid or not skey:
        raise ValueError("SecretId 与 SecretKey 都不能为空")
    path = USER_DIR / TC_SECRET_FILE
    path.write_text(f"{sid}\n{skey}\n", encoding="utf-8")
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass
    return path


# 探测用的小图: 故意不是有效图片,所以云端不会真的做一次识别。
# 它只用来验证签名 / 鉴权 / 网络;真缺密钥或签名错会返回 AuthFailure 之类。
_PROBE_IMAGE = base64.b64encode(b"bagua-tax-key-probe").decode()

# 只有这些「图片本身不行」的错误才能当成“连通正常”,其余一律当失败。
# 偏严的理由: 把认不出的错误(例如某个没见过的额度码)当成功,比误报一次失败更危险。
_PING_BENIGN = ("ImageDecodeFailed", "ImageSizeTooSmall", "ImageSizeTooBig",
                "ImageSizeExceeded", "NoTextFound", "EmptyImage",
                "InvalidParameter.Image", "FailedOperation.Image")


def ping_cloud() -> tuple:
    """测一下密钥与网络能不能用。返 (可用, 人话说明)。"""
    import json
    creds = _tc_credentials()
    if creds is None:
        return False, f"未設定 {TC_SECRET_FILE},请先填入密钥"
    payload = json.dumps({"ImageBase64": _PROBE_IMAGE})
    try:
        try:
            _tc3_request(payload, creds)
        except OcrUnavailable as err:
            text = str(err)
            if any(k in text for k in _PING_BENIGN):
                return True, "云端连通正常（探测图不产生有效识别，仅验密钥与网络）"
            return False, text
        return True, "云端连通正常"
    except Exception as e:
        return False, f"连不上云端（网络或域名问题）：{type(e).__name__}: {str(e)[:80]}"


def _hmac256(key: bytes, msg: str) -> bytes:
    import hashlib
    import hmac
    return hmac.new(key, msg.encode("utf8"), hashlib.sha256).digest()


def _cloud_error_text(code, message):
    """把騰訊雲的错误码翻成人话。认不出的一律保留原文,不编说法。"""
    c = (code or "").lower()
    if any(k in c for k in ("qps", "concurrency", "frequency", "too many", "throttl")):
        return f"云端限流({code}),过一会儿重跑就好"
    if any(k in c for k in ("quota", "exhaust", "arrears", "insufficient", "balance", "limit")):
        return ("云端识别额度已用完(免贵 1000 次/月)。"
                "本机没内置 OCR,所以这批不会出表;请换有额度的 key 或联系小卓")
    return f"云端返回错误 {code}: {str(message)[:120]}"


def _tencent_ocr_blocks(image_path: Path, creds: tuple) -> list:
    """返 TextDetections;失败抛 OcrUnavailable。
    注意: 失敗絕不能當成「這張圖沒有交易」,否則就是静默漏账。
    騰訊雲的業務錯誤 (如額度用盡) 也是 HTTP 200 + Response.Error,要一起判失敗。"""
    import base64
    import hashlib
    import json
    import time
    import urllib.error
    import urllib.request
    from datetime import datetime, timezone

    img_md5 = hashlib.md5(image_path.read_bytes()).hexdigest()
    cache = OCR_CACHE_DIR / f"{TC_OCR_ACTION}_{img_md5}.json"
    if cache.exists():
        try:
            return json.loads(cache.read_text(encoding="utf-8"))["TextDetections"]
        except Exception:
            pass

    with open(image_path, "rb") as fh:
        payload = json.dumps({"ImageBase64": base64.b64encode(fh.read()).decode()})
    last = "unknown"
    for attempt in range(4):
        try:
            blocks = _tc3_request(payload, creds)
            OCR_CACHE_DIR.mkdir(parents=True, exist_ok=True)
            cache.write_text(json.dumps({"TextDetections": blocks}), encoding="utf-8")
            return blocks
        except OcrUnavailable as e:
            if "限流" not in str(e):
                raise                      # 重试也没用,直接停下
            last = str(e)
            time.sleep(1.5 * (attempt + 1))
        except (urllib.error.URLError, urllib.error.HTTPError, OSError, ValueError) as e:
            last = f"连不上云端 ({type(e).__name__}: {str(e)[:100]})"
            time.sleep(1.5 * (attempt + 1))
    raise OcrUnavailable(f"{image_path.name}: {last}")


def _tc3_request(payload: str, creds: tuple) -> list:
    """騰訊雲 TC3-HMAC-SHA256 簽名 + 發送。業務錯誤回 None。"""
    import hashlib
    import json
    import time
    import urllib.request
    from datetime import datetime, timezone

    sid, skey = creds
    ts = int(time.time())
    day = datetime.fromtimestamp(ts, timezone.utc).strftime("%Y-%m-%d")
    ct = "application/json; charset=utf-8"
    creq = ("POST\n/\n\n" + f"content-type:{ct}\nhost:{TC_OCR_HOST}\n\n"
            + "content-type;host\n" + hashlib.sha256(payload.encode()).hexdigest())
    scope = f"{day}/{TC_OCR_SERVICE}/tc3_request"
    sts = ("TC3-HMAC-SHA256\n" + str(ts) + "\n" + scope + "\n"
           + hashlib.sha256(creq.encode()).hexdigest())
    k = _hmac256(_hmac256(_hmac256(("TC3" + skey).encode(), day), TC_OCR_SERVICE), "tc3_request")
    sig = _hmac256(k, sts).hex()
    req = urllib.request.Request(f"https://{TC_OCR_HOST}", data=payload.encode(), method="POST")
    # headers 必須保留 X-TC-Timestamp 原樣大小寫;用 Request(headers=...) 會被
    # capitalize 成 x-tc-timestamp,騰訊雲後端會報 MissingParameter。
    req.headers.update({
        "Authorization": f"TC3-HMAC-SHA256 Credential={sid}/{scope}, "
                         f"SignedHeaders=content-type;host, Signature={sig}",
        "Content-Type": ct, "Accept": "application/json", "Host": TC_OCR_HOST,
        "X-TC-Action": TC_OCR_ACTION, "X-TC-Version": TC_OCR_VERSION,
        "X-TC-Region": TC_OCR_REGION, "X-TC-Timestamp": str(ts)})
    import urllib.error
    try:
        with urllib.request.urlopen(req, timeout=45) as r:
            info = json.loads(r.read())["Response"]
    except (urllib.error.URLError, urllib.error.HTTPError, OSError, KeyError, ValueError):
        raise
    if info.get("Error"):
        err = info["Error"]
        raise OcrUnavailable(_cloud_error_text(err.get("Code"), err.get("Message")))
    return info.get("TextDetections", [])


def _blocks_to_data(blocks: list) -> dict:
    """騰訊雲 TextDetections -> 與 pytesseract image_to_data 同形狀,解析層零改動。"""
    data = {"text": [], "left": [], "top": [], "width": [], "height": [], "conf": []}
    for b in blocks:
        p = b.get("ItemPolygon") or {}
        data["text"].append(b.get("DetectedText", ""))
        data["left"].append(p.get("X", 0))
        data["top"].append(p.get("Y", 0))
        data["width"].append(p.get("Width", 0))
        data["height"].append(p.get("Height", 0))
        data["conf"].append(str(b.get("Confidence", -1)))
    return data


def _ledger_year() -> int:
    """摘要列表只写月/日,年份得外给。
    默认用当年,跳年补报旧图时用环境变量 OCR_YEAR=2026 指定,不然年份会错。"""
    override = os.environ.get("OCR_YEAR", "").strip()
    if override.isdigit():
        return int(override)
    from datetime import date
    return date.today().year


def _looks_ledger(rows: list[dict]) -> bool:
    """至少两行「MM/DD-流水号 … $餘額」才当摘要列表,防误判。"""
    hits = [r for r in rows if LEDGER_REF_RE.match(r["text"]) and DOLLAR_TAIL_RE.search(r["text"])]
    return len(hits) >= 2


def _has_explicit_negative_amount(text) -> bool:
    """只识别紧邻金额的负号，避免把日期/流水号中的连字符误判为支出。"""
    return bool(EXPLICIT_NEGATIVE_DOLLAR_RE.search(str(text or "")))


def _parse_ledger_layout(rows: list[dict], image_name: str) -> list[dict]:
    """解析摘要列表版式。**收支方向不靠字样、不靠猜,靠餘額链算**:
    截图是新→旧,所以 本笔增减额 = 本行餘額 - 下一行(旧一笔)餘額。
    正数=入账计入,负数=转出排除。这样换银行不用改规则,也是金额读错的自校验。
    本页最旧一笔或餘額读不到时无法判定→计入并标提醒,逗比静默漏报。"""
    items = []
    for idx, r in enumerate(rows):
        m = LEDGER_REF_RE.match(r["text"])
        if not m or idx == 0:
            continue
        bal = DOLLAR_TAIL_RE.search(r["text"])
        amt = DOLLAR_TAIL_RE.search(rows[idx - 1]["text"])
        if not bal or not amt:
            continue
        month, day, ref = m.groups()
        amount_text = rows[idx - 1]["text"]
        items.append({
            "date": f"{_ledger_year()}/{int(month):02d}/{int(day):02d}",
            "time": ref,                       # 这种版式没有时间,用流水号做唯一键防误合并
            "amount": int(amt.group(1).replace(",", "")),
            "src": image_name,
            "balance": int(bal.group(1).replace(",", "")),
            "negative": _has_explicit_negative_amount(amount_text),
            "delta": 0,
        })

    kept = []
    for pos, item in enumerate(items):
        if item.pop("negative", False):
            continue                            # 原文明确负号 = 支出，即使是最旧一笔也排除
        if pos + 1 < len(items) and items[pos + 1]["balance"] is not None:
            delta = item["balance"] - items[pos + 1]["balance"]
        else:
            delta = None                        # 本页最旧一笔: 没有更旧的餘額可比
        item["delta"] = item["amount"] if delta is None or delta > 0 else -item["amount"]
        if delta is None:
            item["warn"] = (f"{image_name} {item['date']} {item['amount']}: "
                            f"本页最旧一笔无更旧餘額可比对,方向未经验算,请人工核对")
        elif delta <= 0:
            continue                            # 餘額在跌 = 转出,不是收入
        elif delta != item["amount"]:
            item["warn"] = (f"{image_name} {item['date']} {item['amount']}: "
                            f"金额与餘額差 {delta} 不符,请人工核对")
        kept.append(item)
    for item in kept:
        if item.get("warn"):
            print(f"    [提醒] {item['warn']}")
    return [{k: v for k, v in item.items() if k != "delta"} for item in kept]


def _looks_legacy(rows: list[dict]) -> bool:
    """旧版式(入金明細单栏)的硬特征: 出现「完整年月日 + 时分」的日期行。
    这类图有已验证的本机 OCR 路径,绝不能让模型兜底抢在前面 —— 实测模型对
    旧版式的转录是错的(5.19/5.21/5.22 三期会多出笔数,总额各错几千到四万)。"""
    return any(DATE_RE.search(r["text"]) for r in rows)


def _parse_rows_by_layout(rows: list[dict], image_name: str) -> list | None:
    """按版式分派。回 None = 这张图不属于任何已支持的版式。"""
    if _looks_two_column(rows):
        return _parse_two_column_layout(rows, image_name)
    if _looks_ledger(rows):
        return _parse_ledger_layout(rows, image_name)
    return None


def _looks_two_column(rows: list[dict]) -> bool:
    """新版式的特徵,兩種都算:
      1. 日期行行尾跟著「餘額 NT$ 數字」(交易紀錄+餘額紀錄兩欄都截到)
      2. 日期行本身就帶 `NT$ +金額`(只截到交易紀錄那一欄,沒有餘額欄)
    兩種都有 `NT$` 字樣;舊版式寫的是 `$675`(沒有 NT$),所以不會誤判。"""
    for row in rows:
        if not DATE_RE.search(row["text"]):
            continue
        if _balance_of(row["text"]) is not None or NT_AMOUNT_RE.search(row["text"]):
            return True
    return any(NT_AMOUNT_RE.search(r["text"]) for r in rows)


def ocr_backend_note() -> str:
    """给使用者看清这批用哪个识别后端 —— 出问题时第一件要问的就是这个。"""
    ok, why = local_ocr_status()
    local = "本機 OCR 可用" if ok else f"本機 OCR 不可用({why})"
    if OCR_BACKEND == "local" or _tc_credentials() is None:
        tag = "OCR_BACKEND=local" if OCR_BACKEND == "local" else f"未設定 {TC_SECRET_FILE}"
        return f"識別後端: 本機 tesseract ({local}; {tag})"
    tail = "云端失败会自动回退本机" if ok else "云端失败会停下报错、不出表"
    return (f"識別後端: 云端 騰訊雲 {TC_OCR_ACTION};{local}({tail});"
            f"{llm_status_note()}")


LLM_OCR_FILE = "llm_ocr.txt"
LLM_TIMEOUT = 120
LLM_RETRIES = int(os.environ.get("LLM_RETRIES", "3"))

_MODEL_PROMPT = """你是银行流水截图的转录工具,不是会计。
只做一件事: 把图中每一笔交易的字段逐字抄下来,不要计算、不要汇总、不要推断。
输出 JSON 数组,每个元素:
{"date":"YYYY/MM/DD","time":"HH:MM(没有就空字符串)","amount":"图上原样的金额,含符号",
 "balance":"这笔之后的餘額,没有就空字符串","raw":"这笔在图上出现的原文,一行一条用 | 连接"}
规则:
1. 金额原样抄,有 + 就带 +,有破折号就照抄,不要改成别的字。
2. 抄不到日期或金额的笔不要输出。
3. 只输出 JSON,不要解释,不要 markdown 代码块。"""


def _llm_config():
    """(base_url, api_key, model)。环境变量优先,其次 llm_ocr.txt(已 gitignore)。"""
    base = os.environ.get("LLM_BASE_URL", "").strip()
    key = os.environ.get("LLM_API_KEY", "").strip()
    model = os.environ.get("LLM_MODEL", "").strip()
    if base and key and model:
        return base.rstrip("/"), key, model
    f = USER_DIR / LLM_OCR_FILE
    if f.exists():
        lines = [l.strip() for l in f.read_text(encoding="utf-8", errors="ignore").splitlines()
                 if l.strip() and not l.strip().startswith("#")]
        if len(lines) >= 3:
            return lines[0].rstrip("/"), lines[1], lines[2]
    return None


def save_llm_config(base_url: str, api_key: str, model: str) -> Path:
    """写 llm_ocr.txt(三行: base_url / api_key / model)。
    这是「未知版式兜底」那一层的开关,GUI 上可配,不需要手写文件。"""
    base, key, name = base_url.strip().rstrip("/"), api_key.strip(), model.strip()
    if not (base and key and name):
        raise ValueError("Base URL、API Key、Model 三项都要填")
    path = USER_DIR / LLM_OCR_FILE
    path.write_text(f"{base}\n{key}\n{name}\n", encoding="utf-8")
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass
    return path


def ping_llm() -> tuple:
    """一次极小的文本请求,验证 base_url / key / model 能不能用。"""
    import json
    import urllib.error
    import urllib.request
    cfg = _llm_config()
    if cfg is None:
        return False, f"未設定 {LLM_OCR_FILE}（兜底层会跳过）"
    base, key, model = cfg
    payload = json.dumps({"model": model, "max_tokens": 8,
                          "messages": [{"role": "user", "content": "ping"}]}).encode()
    req = urllib.request.Request(f"{base}/chat/completions", data=payload,
        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            json.loads(resp.read())
        return True, f"可用（{model}）"
    except urllib.error.HTTPError as e:
        return False, f"HTTP {e.code}: {e.read().decode()[:150]}"
    except Exception as e:
        return False, f"{type(e).__name__}: {str(e)[:120]}"


def llm_status_note() -> str:
    cfg = _llm_config()
    if cfg is None:
        return f"大模型兜底: 未設定（設定後可識別沒見過的版式）"
    return f"大模型兜底: 已設定 {cfg[2]}（只在規則認不出的版式時才用）"


def _parse_model_json(text: str) -> list | None:
    """模型有时会裹 markdown 代码块,剥掉再解析。"""
    import json
    import re
    cleaned = re.sub(r"^\s*```(?:json)?|```\s*$", "", text.strip(), flags=re.M).strip()
    start, end = cleaned.find("["), cleaned.rfind("]")
    if start == -1 or end == -1:
        return None
    try:
        rows = json.loads(cleaned[start:end + 1])
    except ValueError:
        return None
    return rows if isinstance(rows, list) else None


def _model_extract_rows(image_path: Path) -> list | None:
    """未知版式兜底: 让模型按固定 schema 转录整张图。
    模型只输出字段与原文,不参与算钱;合理性由餘額链算术校验。"""
    import base64
    import json
    import time
    import urllib.error
    import urllib.request

    cfg = _llm_config()
    if cfg is None:
        return None
    base, key, model = cfg
    try:
        raw_bytes = image_path.read_bytes()
    except OSError as e:
        print(f"    [模型兜底跳过] 读不到 {image_path.name}: {e}")
        return None
    mime = "image/png" if image_path.suffix.lower() == ".png" else "image/jpeg"
    data_url = f"data:{mime};base64," + base64.b64encode(raw_bytes).decode()
    payload = json.dumps({
        "model": model, "temperature": 0, "max_tokens": 4000,
        "messages": [{"role": "user", "content": [
            {"type": "text", "text": _MODEL_PROMPT},
            {"type": "image_url", "image_url": {"url": data_url}}]}]}).encode()
    last = ""
    for attempt in range(max(1, LLM_RETRIES)):
        req = urllib.request.Request(f"{base}/chat/completions", data=payload,
            headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=LLM_TIMEOUT) as resp:
                body = json.loads(resp.read())
            rows = _parse_model_json(str(body["choices"][0]["message"]["content"]))
            if rows is not None:
                return rows
            last = "模型没回可解析的 JSON"
        except urllib.error.HTTPError as e:
            last = f"HTTP {e.code} {e.read().decode()[:120]}"
        except Exception as e:
            last = f"{type(e).__name__}: {str(e)[:120]}"
        time.sleep(2 * (attempt + 1))
    print(f"    [模型兜底失败] {image_path.name}: {last}")
    return None


def _digits(text: str) -> str:
    return "".join(ch for ch in str(text) if ch.isdigit())


def _items_from_model_rows(rows: list, image_name: str, reference_text: str = "") -> list[dict]:
    """模型转录结果 -> 标准条目。
    防幻觉: 金额必须在页面上真的出现过。优先对照**腾讯云识别出的文字**(reference_text,
    第三方来源),没有时才退回模型自报的 raw —— 只信模型自己抄的原文,等于让它自证清白。"""
    items = []
    dropped = 0
    for row in rows:
        if not isinstance(row, dict):
            continue
        raw_digits = _digits(reference_text) if reference_text else _digits(row.get("raw", ""))
        amount_digits = _digits(row.get("amount", ""))
        # 日期可能是完整年月日,也可能只有月/日(摘要列表型页面),后者年份用统一规则补
        date_text = str(row.get("date", "")).strip()
        full = re.match(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", date_text)
        short = re.match(r"^(\d{1,2})[/-](\d{1,2})$", date_text)
        if full:
            year, month, day = full.groups()
        elif short:
            year, month, day = str(_ledger_year()), short.group(1), short.group(2)
        else:
            dropped += 1
            continue
        if not amount_digits:
            dropped += 1
            continue
        if amount_digits not in raw_digits:
            # 金额对不上「腾讯云识别到的文字」→ 丢掉。
            # 曾试过「保留但标注」，实测在活存明细那种对账单上模型会把余额读成金额，
            # 8.27 那批因此从 25 笔 43,242 膨胀到 28 笔 198,257 —— 宁可少收一条提醒，
            # 也不让假数字进表。丢掉的笔数会明确列出来，人工可核。
            dropped += 1
            continue
        amount_text = str(row.get("amount", ""))
        raw_text = str(row.get("raw", ""))
        item = {
            "date": f"{year}/{int(month):02d}/{int(day):02d}",
            "time": str(row.get("time", "")).strip(),
            "amount": int(amount_digits),
            "src": image_name,
            "balance": int(_digits(row.get("balance"))) if _digits(row.get("balance")) else None,
            "negative": (any(ch in amount_text for ch in NEGATIVE_SIGNS)
                         or _has_explicit_negative_amount(raw_text)),
        }
        items.append(item)
    if dropped:
        print(f"    [提醒] {image_name} 模型输出有 {dropped} 笔金额在腾讯云识别结果里找不到,"
              f"已丢弃以免混进假数字,请人工核对这张图")
    return items


def _finalize_model_items(items: list[dict], image_name: str) -> list[dict]:
    """定方向: 有符号用符号;没符号用餘額链(本笔餘額 - 下一笔餘額),这条跨银行通用。
    最后跑一次餘額链校验,不平的标提醒交给人工,不静默丢笔。"""
    kept = []
    for pos, item in enumerate(items):
        if item.pop("negative", False):
            continue                                  # 图上写了减号 = 转出,不计收入
        nxt = items[pos + 1] if pos + 1 < len(items) else None
        has_pair = bool(nxt) and item["balance"] is not None and nxt["balance"] is not None
        if has_pair:
            delta = item["balance"] - nxt["balance"]
            if delta <= 0:
                continue                              # 餘額在跌 = 转出
            if delta != item["amount"]:
                item["warn"] = (f"{image_name} {item['date']} {item['time']}: "
                                f"金额 {item['amount']} 与餘額差 {delta} 不符,请人工核对")
        else:
            why = "本页最旧一笔,没有更旧的餘額可比对" if nxt is None else "图上没有可算的餘額"
            item["warn"] = (f"{image_name} {item['date']} {item['time']}: "
                            f"{why},方向未经验算,请人工核对")
        item["delta"] = item["amount"]
        kept.append(item)
    _check_balance_chain(kept)
    for item in kept:
        if item.get("warn"):
            print(f"    [提醒] {item['warn']}")
    return kept


def extract_transactions(image_path: Path) -> list[dict]:
    """雲端 OCR 只服務雙欄新版式 (三批真值已验)。
    旧版式一律走本機 tesseract: 雲端行切分不同,實測會把金額行配给相邻日期,
    5.24/5.19 因此各多出一筆 1,330 —— 旧路已用六期手工账锁死,不跟著換。"""
    if OCR_BACKEND != "local":
        creds = _tc_credentials()
        if creds is None:
            if OCR_BACKEND == "cloud":
                raise OcrUnavailable(
                    f"指定了云端后端,但找不到 {TC_SECRET_FILE} 或环境变量里的密钥")
        else:
            try:
                blocks = _tencent_ocr_blocks(image_path, creds)
            except OcrUnavailable as e:
                if local_ocr_status()[0] and OCR_BACKEND != "cloud":
                    print(f"    [錯誤] {e} —— 本张改用本機 OCR,请核对这批笔数")
                    return _local_extract(image_path)
                raise
            rows = _rows_from_data(_blocks_to_data(blocks), image_path.name)
            parsed = _parse_rows_by_layout(rows, image_path.name)
            if parsed is not None:
                return parsed
            # 优先级: 已支持版式 -> 旧版式(本机 OCR) -> 模型兜底 -> 如实报错。
            # 旧版式必须排模型前面,否则模型会给出错的笔数(九期回归实测过)。
            if _looks_legacy(rows) and local_ocr_status()[0]:
                print(f"    [提示] {image_path.name} 像旧版式,交给本机 tesseract")
                return _local_extract(image_path)
            # 没见过的新版式: 用模型兜底转录(只转录,不算钱),再靠餘額链校验。
            model_rows = _model_extract_rows(image_path)
            if model_rows is not None:
                # 参照文字用腾讯云读到的原文,不用模型自报的 —— 防它编数字
                ref = " ".join(r["text"] for r in rows)
                items = _finalize_model_items(
                    _items_from_model_rows(model_rows, image_path.name, ref), image_path.name)
                if items:
                    print(f"    [提示] {image_path.name} 是未见过的新版式,"
                          f"已用模型兜底转录 {len(items)} 笔(已按餘額链校验)")
                    return items
            # 模型也救不了: 本机有 OCR 就回退旧版式那条已验证的路,
            # 打包版没有本机 OCR 才如实报错。这里不能无条件抛错。
            ok, why = local_ocr_status()
            if ok:
                print(f"    [提示] {image_path.name} 非新版式,改用本机 tesseract")
                return _local_extract(image_path)
            raise OcrUnavailable(
                f"{image_path.name} 不属于任何已支持的版式: 既没有 `NT$ +金額`, "
                f"也没有 `日期+流水號…餘額` 这类摘要行。"
                f"请把这张图交给小卓加识别规则(带着图跑一次就能定位)")
            print(f"    [提示] {image_path.name} 非雙欄新版式,改用本機 tesseract")
    return _local_extract(image_path)


def _local_extract(image_path: Path) -> list[dict]:
    """利用 OCR 邊框,將每筆交易視為一個 Y 區段(條目高度)做空間配對。
    若第一輪 (標準預處理) 沒識別到任何日期行,自動用更激進的預處理重試。"""
    try:
        raw = Image.open(image_path)
        orig_gray = raw.convert("L")

        # 第一輪: 標準預處理 (2x + cutoff=2)
        img = preprocess(raw, aggressive=False)
        data = pytesseract.image_to_data(
            img, lang=OCR_LANG, output_type=pytesseract.Output.DICT,
            timeout=OCR_TIMEOUT,
        )
        entries = _parse_ocr_data(data, orig_gray, image_path.name, scale=2)

        if not entries:
            # 第二輪: 激進預處理 (二值化 + 2x),專門處理日期漏讀
            if DEBUG:
                print(f"    [RETRY] {image_path.name} 第一輪 0 筆,用激進模式重試...")
            img2 = preprocess(raw, aggressive=True)
            data2 = pytesseract.image_to_data(
                img2, lang=OCR_LANG, output_type=pytesseract.Output.DICT,
                timeout=OCR_TIMEOUT,
            )
            entries = _parse_ocr_data(data2, orig_gray, image_path.name, scale=2)

        return entries
    except RuntimeError as e:
        print(f" OCR 超時/失敗: {e}")
        return []


# ============ 2. 過濾 ============
def _is_truncation(longer: int, shorter: int) -> bool:
    """shorter 是否為 longer 的 OCR 截斷 (丟了首位或末位)"""
    s_l, s_s = str(longer), str(shorter)
    if len(s_l) <= len(s_s):
        return False
    return s_l.startswith(s_s) or s_l.endswith(s_s)


def dedupe(rows: list[dict]) -> list[dict]:
    """智慧去重: 同一分鐘可能有多筆不同交易,不能無腦合併。
    規則:
    - 同一張圖內同一時間的多筆 → 一定是不同交易,全部保留
    - 不同圖同時間同金額 → 截圖重疊的同一筆,去重
    - 不同圖同時間不同金額:
      - 短的是長的截斷 (如 97 vs 970) → OCR 錯誤,只保留長的
      - 否則 → 不同交易,全部保留"""
    from collections import defaultdict

    time_groups: dict[tuple, list[dict]] = defaultdict(list)
    for r in rows:
        time_groups[(r["date"], r["time"])].append(r)

    result = []
    for (date, time), items in time_groups.items():
        if len(items) == 1:
            result.append(items[0])
            continue

        # 按金額分組,統計每張圖出現的次數
        amount_src: dict[int, dict[str, int]] = defaultdict(lambda: defaultdict(int))
        for r in items:
            amount_src[r["amount"]][r.get("src", "?")] += 1

        # 每個金額的真實筆數 = 單張圖中出現的最大次數
        amount_counts: dict[int, int] = {}
        for amount, srcs in amount_src.items():
            amount_counts[amount] = max(srcs.values())

        # 清理 OCR 誤差:
        # 1) 截斷值 (位數少且是長值的前/後綴,如 97 vs 970)
        # 2) 相似值 (位數相同、差異 ≤ 10%,如 710 vs 770)
        # 但: 如果兩金額曾在同一張圖內共存 → 一定是不同交易,不合併
        amounts_desc = sorted(amount_counts.keys(), reverse=True)
        removed = set()
        for i, a in enumerate(amounts_desc):
            for b in amounts_desc[i + 1:]:
                if b in removed:
                    continue
                # 檢查 a 和 b 是否曾在同一張圖中出現
                srcs_a = set(amount_src[a].keys())
                srcs_b = set(amount_src[b].keys())
                coexist = bool(srcs_a & srcs_b)
                if coexist:
                    continue  # 同圖共存 = 不同交易
                if _is_truncation(a, b):
                    removed.add(b)
                elif len(str(a)) == len(str(b)) and abs(a - b) / max(a, b) <= 0.10:
                    removed.add(b)
                    amount_counts[a] = max(amount_counts[a], amount_counts[b])

        for amount, count in amount_counts.items():
            if amount in removed:
                continue
            # 重建記録時必須把 warn/src 帶過去。之前只留 date/time/amount,
            # 結果「餘額不符」「已由餘額反推」這類提醒会被去重吞掉 -> 护栏失效。
            reps = [r for r in items if r["amount"] == amount]
            rep = next((r for r in reps if r.get("warn")), reps[0] if reps else None)
            for _ in range(count):
                if rep is not None:
                    result.append(dict(rep))
                else:
                    result.append({"date": date, "time": time, "amount": amount})

    return result


def pick_dominant_date(rows: list[dict]) -> str:
    counter = Counter(r["date"] for r in rows)
    print(f"\n各日期轉入筆數: {dict(counter)}")
    top = counter.most_common()
    if len(top) >= 2 and top[0][1] == top[1][1]:
        # 平票: 讓使用者選
        tied = [d for d, c in top if c == top[0][1]]
        print(f"筆數相同的日期: {tied}")
        raw = input("請選擇要使用的日期 (輸入完整日期如 2026/05/22): ").strip()
        if raw in tied:
            print(f"-> 已選擇: {raw}")
            return raw
        print(f"輸入無效,自動選擇第一個: {tied[0]}")
        return tied[0]
    date, count = top[0]
    print(f"-> 採用筆數最多的日期: {date} ({count} 筆)")
    return date


# ============ 3. 寫入 Excel ============
def find_template() -> Path:
    # 優先找 exe 旁邊 (使用者自帶模板可覆蓋), 否則用打包內建的
    candidates = [USER_DIR / TEMPLATE_NAME, RESOURCE_DIR / TEMPLATE_NAME]
    for p in candidates:
        if p.exists():
            return p
    raise FileNotFoundError(f"找不到範本: {TEMPLATE_NAME}")


def fill_excel(template_path: Path, output_path: Path,
               amounts: list[int], date_str: str) -> None:
    parts = date_str.split("/")
    mm = parts[1].zfill(2)
    dd = parts[2].zfill(2)
    print("\n開始寫入 Excel...")
    wb = openpyxl.load_workbook(template_path)
    ws = wb["Sheet1"]

    template_row = 2
    tmpl = {}
    max_col = ws.max_column
    max_row = ws.max_row
    for col in range(1, max_col + 1):
        c = ws.cell(row=template_row, column=col)
        tmpl[col] = {
            "value": c.value, "font": copy(c.font), "fill": copy(c.fill),
            "border": copy(c.border), "alignment": copy(c.alignment),
            "number_format": c.number_format,
        }

    total = len(amounts)
    # 模板可能含大量歷史資料列。一次性缓存 max_row/max_column,
    # 避免在循环里反复触发 openpyxl 扫描工作表导致看起来卡住。
    last_data = max_row
    for row in range(2, last_data + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).value = None

    for i, amount in enumerate(amounts):
        row_num = i + 2
        order_id = f"{ORDER_PREFIX}{mm}{dd}{i + 1:04d}"
        for col, t in tmpl.items():
            cell = ws.cell(row=row_num, column=col)
            cell.font = copy(t["font"])
            cell.fill = copy(t["fill"])
            cell.border = copy(t["border"])
            cell.alignment = copy(t["alignment"])
            cell.number_format = t["number_format"]
            if col == 1:
                cell.value = order_id
            elif col == 15:
                cell.value = amount
            elif col == 16:
                n_val = tmpl[14]["value"] or 1
                cell.value = n_val * amount
            else:
                cell.value = t["value"]

    try:
        print(f"保存 Excel: {output_path.name} ...")
        wb.save(output_path)
    except PermissionError:
        print(f"\n[錯誤] 無法寫入 {output_path.name},請先關閉 Excel 再重新執行")
        sys.exit(1)
    print(f"\n[完成] 已寫入 {total} 筆到 {output_path.name}")
    print(f"訂單號範圍: {ORDER_PREFIX}{mm}{dd}0001 ~ {ORDER_PREFIX}{mm}{dd}{total:04d}")
    print(f"金額範圍: {min(amounts)} ~ {max(amounts)}, 總額: {sum(amounts)}")


# ============ 主流程 ============
def list_image_folders() -> list[Path]:
    out = []
    for p in sorted(USER_DIR.iterdir()):
        if not p.is_dir() or p.name.startswith("."):
            continue
        if any(c.suffix.lower() in IMAGE_EXTS for c in p.iterdir()):
            out.append(p)
    return out


def ask_folder() -> Path:
    folders = list_image_folders()
    if not folders:
        print("沒有任何含圖片的子資料夾,請先建立 (例如 5.21/) 並放入圖片")
        sys.exit(1)
    print("可選資料夾:")
    for i, p in enumerate(folders, 1):
        n = sum(1 for c in p.iterdir() if c.suffix.lower() in IMAGE_EXTS)
        print(f"  [{i}] {p.name}  ({n} 張圖)")
    raw = input("\n請輸入資料夾名稱或編號: ").strip()
    if raw.isdigit():
        idx = int(raw) - 1
        if 0 <= idx < len(folders):
            return folders[idx]
    for p in folders:
        if p.name == raw:
            return p
    candidate = USER_DIR / raw
    if candidate.is_dir():
        return candidate
    print(f"找不到資料夾: {raw}")
    sys.exit(1)


def process_folder(folder: Path, output: Path | None = None,
                   verbose: bool = True, images: list[Path] | None = None,
                   progress=None) -> dict:
    """跑一批图 → 出 Excel。GUI / 命令行 / 文件夹监听器共用这一条路径,
    避免各写一份慢慢跑偏。
    识别不可用或碰到旧版式且本机无 OCR 时抛 OcrUnavailable,
    由调用方决定怎么报（命令行退码 1、GUI 弹窗、监听器写失败说明）。
    返回摘要: images / entries / date / amounts / output / warnings / backend / note"""
    def notify(stage: str, current: int, total: int, message: str, percent: int) -> None:
        if progress is None:
            return
        try:
            progress({"stage": stage, "current": current, "total": total,
                      "message": message, "percent": max(0, min(100, percent))})
        except Exception:
            # 进度回调只服务于网页显示，不能影响 OCR/出表主流程。
            pass

    if images is None:
        images = sorted(
            p for p in folder.iterdir()
            if p.is_file() and p.suffix.lower() in IMAGE_EXTS and not p.name.startswith(".")
        )
    else:
        images = sorted(images)   # 監聽器會把「收件夹 + 一層子夹」的圖一次傳進來
    summary = {"folder": folder.name, "images": len(images), "entries": 0, "date": "",
               "amounts": [], "output": None, "warnings": [],
               "backend": ocr_backend_note(), "note": ""}
    if not images:
        summary["note"] = "没有图片"
        notify("failed", 0, 0, "没有可识别的图片", 100)
        return summary
    if verbose:
        print(f"\n使用資料夾: {folder.name},找到 {len(images)} 張圖片,開始 OCR...")
        print(ocr_backend_note())

    all_rows = []
    total_images = len(images)
    notify("ocr", 0, total_images, f"准备识别 {total_images} 张图片", 5)
    for index, img in enumerate(images, 1):
        notify("ocr", index - 1, total_images,
               f"正在识别第 {index}/{total_images} 张图片", 10 + int(65 * (index - 1) / total_images))
        if verbose:
            print(f"  - 處理 {img.name} ...", end="", flush=True)
        rows = extract_transactions(img)
        if verbose:
            print(f" 取得 {len(rows)} 筆")
        all_rows.extend(rows)
        notify("ocr", index, total_images,
               f"已完成第 {index}/{total_images} 张图片", 10 + int(65 * index / total_images))

    if not all_rows:
        summary["note"] = "沒有識別到任何合格條目"
        notify("failed", total_images, total_images, "没有识别到可用条目", 100)
        return summary

    notify("整理", total_images, total_images, "正在整理识别结果", 80)
    deduped = dedupe(all_rows)
    if verbose:
        print(f"\n去重後共 {len(deduped)} 筆轉入")

    # 一批图可能跨好几天(多間銀行混著發)。以前只出「筆數最多那天」,
    # 其他日期的錢會被静静丢掉 —— 这里改成逐日出表,一天一张,绝不丢。
    by_date: dict[str, list[int]] = {}
    for row in deduped:
        by_date.setdefault(row["date"], []).append(row["amount"])

    outputs = []
    for date in sorted(by_date):
        amounts = sorted(by_date[date])
        if len(by_date) > 1:
            base = output.parent if output else USER_DIR
            out = base / f"袋鼠报税{date.replace('/', '.')}.xlsx"
        else:
            out = output or (USER_DIR / f"袋鼠报税{folder.name}.xlsx")
        fill_excel(find_template(), out, amounts, date)
        outputs.append((date, out, amounts))
        notify("write", total_images, total_images, f"已生成 {date} 的结果文件", 85)

    if len(outputs) > 1 and verbose:
        print(f"\n這批跨 {len(outputs)} 天,已分別出表:")
        for date, out, amounts in outputs:
            print(f"  {date}: {len(amounts)} 筆 / {sum(amounts):,} -> {out.name}")

    warning_details = [
        {"date": row.get("date") or "", "time": row.get("time") or "",
         "amount": row.get("amount"), "source": row.get("src") or "",
         "message": row.get("warn") or ""}
        for row in deduped if row.get("warn")
    ]
    summary.update({
        "entries": sum(len(a) for _, _, a in outputs),
        "amounts": [v for _, _, a in outputs for v in a],
        "date": outputs[0][0],
        "date_count": len(outputs),
        "outputs": [(d, o, a) for d, o, a in outputs],
        "output": outputs[0][1],
        "warnings": [r["warn"] for r in deduped if r.get("warn")],
        "warning_details": warning_details,
    })
    notify("done", total_images, total_images, "处理完成", 100)
    return summary


def main():
    disable_console_quick_edit()
    if getattr(sys, "frozen", False):
        print("程序啟動中,首次打開會解壓內置 OCR 組件,請稍候...")
    check_tesseract()
    folder = ask_folder()
    summary = process_folder(folder)
    if summary["images"] == 0:
        print(f"資料夾 {folder.name} 內沒有圖片")
        sys.exit(1)
    if summary["output"] is None:
        print("沒有識別到任何合格條目")
        sys.exit(1)


if __name__ == "__main__":
    try:
        main()
    except OcrUnavailable as e:
        print(f"\n[識別失敗] {e}")
        print("程序没有输出 Excel —— 宁可不出表,也不出错表。")
        sys.exit(1)
