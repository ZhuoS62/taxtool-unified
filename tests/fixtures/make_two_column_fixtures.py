# -*- coding: utf-8 -*-
"""生成双栏版式 (9.6 起) 的合成测试截图,供 test_two_column_ocr.py 跑真实 OCR。

这些是编造的数据,不含任何真实交易;数值刻意保持餘額链自洽,
以便测试「识别正确时不该出现 [提醒]」。需要重新生成时:

    python tests/fixtures/make_two_column_fixtures.py

Windows 上若要改字体,把 FONT_CANDIDATES 里加上 msyh.ttc 之类的路径即可,
但改完记得重跑测试确认 OCR 仍能读通。
"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

FONT_CANDIDATES = [
    "/System/Library/Fonts/STHeiti Light.ttc",              # macOS
    "C:/Windows/Fonts/msyh.ttc",                            # Windows 微软雅黑
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",         # Linux
]
OUT_DIR = Path(__file__).resolve().parent
FONT_SIZE = 34
W, H = 1000, 500
COL_TYPE, COL_AMT, COL_BAL = 40, 560, 700


def _font():
    last_err = None
    for path in FONT_CANDIDATES:
        try:
            return ImageFont.truetype(path, FONT_SIZE)
        except OSError as e:
            last_err = e
    raise SystemExit(f"找不到可用的中文字体: {last_err}")


def render(path: Path, rows: list) -> None:
    """rows: [(银行行, 类型+金额行, 日期+餘額行)] 顺序与截图一致 (新 → 舊)"""
    font = _font()
    img = Image.new("RGB", (W, H), "white")
    draw = ImageDraw.Draw(img)
    y = 18
    for bank, (type_text, amount_text), (date_text, bal_text) in rows:
        draw.text((COL_TYPE, y), bank, font=font, fill="black")
        draw.text((COL_TYPE, y + 46), type_text, font=font, fill="black")
        draw.text((COL_AMT, y + 46), amount_text, font=font, fill="black")
        draw.text((COL_TYPE, y + 88), date_text, font=font, fill="black")
        draw.text((COL_BAL, y + 88), bal_text, font=font, fill="black")
        y += 150
    img.save(path)


def main() -> None:
    # 正常样本: 两笔转入 (+600 / +10) 和一笔提領 (—70,000),餘額链自洽
    render(OUT_DIR / "two_column_ok.png", [
        ("中華郵政 機動儲蓄存款[*54458」", ("轉帳  [轉入]", "NT$ +600"),
         ("2026/09/06  21:10", "餘額 NT$ 109,559")),
        ("元大銀行 活期儲蓄存款[*60817]", ("轉帳  [/SA]", "NT$ +10"),
         ("2026/09/06  20:30", "餘額 NT$ 108,959")),
        ("玉山銀行 活期存款[*19215]」", ("提領", "NT$ —70,000"),
         ("2026/09/06  20:00", "餘額 NT$ 108,949")),
    ])
    # 异常样本: 最旧那笔提領的餘額写成 108,259 (与中间那笔 +560 对不上),
    # 两笔入金仍要正常出账, 但 +560 那笔要带 [提醒]
    render(OUT_DIR / "two_column_bad_balance.png", [
        ("中華郵政 機動儲蓄存款[*54458」", ("轉帳  [轉入]", "NT$ +600"),
         ("2026/09/06  21:10", "餘額 NT$ 109,359")),
        ("元大銀行 活期儲蓄存款[*60817]", ("轉帳  [轉入]", "NT$ +560"),
         ("2026/09/06  20:30", "餘額 NT$ 108,759")),
        ("玉山銀行 活期存款[*19215]」", ("提領", "NT$ —70,000"),
         ("2026/09/06  20:00", "餘額 NT$ 108,259")),
    ])
    print(f"已生成: {OUT_DIR / 'two_column_ok.png'}")
    print(f"已生成: {OUT_DIR / 'two_column_bad_balance.png'}")


if __name__ == "__main__":
    main()
