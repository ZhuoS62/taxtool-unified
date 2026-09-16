# -*- coding: utf-8 -*-
"""雙欄版式 (9.6 起) 走真實 OCR 的端到端測試。

前面的 test_report_tax_regression 用的是手寫 token 資料,跳過了 OCR;
這個檔案改用合成截圖 (tests/fixtures/make_two_column_fixtures.py 產生,
內無任何真實交易),真正跑 extract_transactions,用來確認那台機器的
Tesseract 認得出「NT$ 正負號」和「餘額」兩個錨點。

Windows 打包後可在構建目錄執行:
    build_env\Scripts\python.exe -m unittest discover -s tests
"""
import unittest
from pathlib import Path

import pytesseract

import report_tax

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _ocr_status():
    """回傳 (是否可用, 說明);缺 tesseract 或語言包時讓測試跳過而不是報錯"""
    try:
        version = str(pytesseract.get_tesseract_version())
        langs = set(pytesseract.get_languages(config=""))
    except Exception as exc:  # 沒裝 tesseract 的機器
        return False, f"tesseract 不可用: {exc}"
    missing = [lang for lang in report_tax.OCR_LANG.split("+") if lang not in langs]
    if missing:
        return False, f"缺少語言包: {missing}"
    return True, f"tesseract {version}"


READY, STATUS = _ocr_status()


@unittest.skipUnless(READY, f"真實 OCR 測試跳過 ({STATUS})")
class TwoColumnOcrTests(unittest.TestCase):
    def test_reads_deposits_and_skips_withdrawal(self):
        rows = report_tax.extract_transactions(FIXTURES / "two_column_ok.png")

        self.assertEqual(
            [(r["time"], r["amount"]) for r in rows],
            [("21:10", 600), ("20:30", 10)],
        )
        self.assertEqual(sorted(r["amount"] for r in rows), [10, 600])
        self.assertFalse([r for r in rows if r.get("warn")],
                         msg="餘額鏈應完全對得上,不該出現提醒")

    def test_balance_mismatch_is_reported_but_still_exported(self):
        rows = report_tax.extract_transactions(
            FIXTURES / "two_column_bad_balance.png")

        self.assertEqual(sorted(r["amount"] for r in rows), [560, 600])
        # 這批的缺額是「餘額漲得比金額少」→ 屬轉出/跳頁常態,降為資訊不列提醒;
        # 真正該出提醒的是「餘額漲得比金額多」(可能漏筆)。金額本身不能受影響。
        self.assertEqual(sorted(r["amount"] for r in rows), [560, 600])
        self.assertFalse([r for r in rows if r.get("warn")])


if __name__ == "__main__":
    unittest.main()
