import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
from PIL import Image

import report_tax


def project_template():
    return Path(__file__).resolve().parents[1] / "袋鼠报税通用模板.xlsx"


class ReportTaxRegressionTests(unittest.TestCase):
    def test_new_deposit_layout_uses_dollar_amount_next_to_reference(self):
        data = {
            "text": [
                "822-0000056540569877",
                "$675",
                "2026/08/03",
                "23:56",
            ],
            "conf": ["95", "95", "95", "95"],
            "left": [80, 760, 80, 300],
            "top": [100, 100, 150, 150],
            "width": [300, 100, 190, 80],
            "height": [24, 24, 20, 20],
        }

        with patch.object(report_tax, "ocr_amount_strict", return_value=None):
            rows = report_tax._parse_ocr_data(
                data,
                Image.new("L", (1000, 300)),
                "new-layout.jpg",
                scale=2,
            )

        self.assertEqual(
            rows,
            [{
                "date": "2026/08/03",
                "time": "23:56",
                "amount": 675,
                "src": "new-layout.jpg",
            }],
        )

    def test_new_deposit_layout_accepts_noisy_reference_prefix(self):
        data = {
            "text": [
                "7Z00-0000513500079615",
                "$2,600",
                "2026/08/05",
                "21:06",
            ],
            "conf": ["80", "95", "95", "95"],
            "left": [80, 760, 80, 300],
            "top": [100, 100, 150, 150],
            "width": [320, 110, 190, 80],
            "height": [24, 24, 20, 20],
        }

        with patch.object(report_tax, "ocr_amount_strict", return_value=None):
            rows = report_tax._parse_ocr_data(
                data,
                Image.new("L", (1000, 300)),
                "noisy-reference.jpg",
                scale=2,
            )

        self.assertEqual(
            rows,
            [{
                "date": "2026/08/05",
                "time": "21:06",
                "amount": 2600,
                "src": "noisy-reference.jpg",
            }],
        )

    def test_new_deposit_layout_accepts_valid_amount_below_50(self):
        data = {
            "text": [
                "822-0000164540353519",
                "$30",
                "2026/08/09",
                "17:49",
            ],
            "conf": ["95", "95", "95", "95"],
            "left": [80, 760, 80, 300],
            "top": [100, 100, 150, 150],
            "width": [320, 90, 190, 80],
            "height": [24, 24, 20, 20],
        }

        with patch.object(report_tax, "ocr_amount_strict", return_value=30):
            rows = report_tax._parse_ocr_data(
                data,
                Image.new("L", (1000, 300)),
                "small-deposit.jpg",
                scale=2,
            )

        self.assertEqual(
            rows,
            [{
                "date": "2026/08/09",
                "time": "17:49",
                "amount": 30,
                "src": "small-deposit.jpg",
            }],
        )

    def test_check_tesseract_uses_bundled_language_files_without_console_decode(self):
        decode_error = UnicodeDecodeError(
            "utf-8", b"\xb4", 0, 1, "invalid start byte"
        )
        with tempfile.TemporaryDirectory() as tmp:
            tessdata = Path(tmp)
            for language in ("chi_tra", "chi_sim"):
                (tessdata / f"{language}.traineddata").touch()

            with (
                patch.dict(os.environ, {"TESSDATA_PREFIX": str(tessdata)}),
                patch.object(report_tax.pytesseract, "get_tesseract_version"),
                patch.object(
                    report_tax.pytesseract,
                    "get_languages",
                    side_effect=decode_error,
                ) as get_languages,
            ):
                try:
                    report_tax.check_tesseract()
                except UnicodeDecodeError as exc:
                    self.fail(f"不应解码 Tesseract 的本地化控制台输出: {exc}")

            get_languages.assert_not_called()

    def test_two_column_layout_reads_balance_screenshots(self):
        data = {
            "text": [
                "中華郵政[*54458」",
                "轉帳", "[轉入]", "NT$", "+600",
                "2026/09/06", "21:10", "餘額", "NT$", "109,559",
                "元大銀行[*60817]",
                "轉帳", "[轉入]", "NT$", "+10",
                "2026/09/06", "20:30", "餘額", "NT$", "108,959",
                "玉山銀行[*19215]」",
                "提領", "NT$", "—70,000",
                "2026/09/06", "20:00", "餘額", "NT$", "108,949",
            ],
            "conf": ["95"] * 29,
            "left": [80, 80, 220, 620, 700, 80, 230, 1500, 1560, 1620,
                     80, 80, 220, 620, 700, 80, 230, 1500, 1560, 1620,
                     80, 80, 620, 700, 80, 230, 1500, 1560, 1620],
            "top": [100, 140, 140, 140, 140, 180, 180, 180, 180, 180,
                    240, 280, 280, 280, 280, 320, 320, 320, 320, 320,
                    360, 400, 400, 400, 440, 440, 440, 440, 440],
            "width": [200] + [80] * 4 + [190, 80, 80, 60, 120] + \
                     [200] + [80] * 4 + [190, 80, 80, 60, 120] + \
                     [200] + [80] * 3 + [190, 80, 80, 60, 120],
            "height": [20] * 29,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (1800, 500)), "two-column.jpg", scale=2,
        )

        self.assertEqual(
            [(r["date"], r["time"], r["amount"]) for r in rows],
            [("2026/09/06", "21:10", 600), ("2026/09/06", "20:30", 10)],
        )
        self.assertNotIn("warn", rows[0])

    def test_two_column_variant_without_balance_column(self):
        """只截到「交易紀錄」那一栏的变体: 金额与日期同一行、没有余额栏。
        这种图带 + 号,方向明确,以前因为「日期行没有餘額」被整张丢掉。"""
        data = {
            "text": [
                "國泰世華[*85886]",
                "轉帳[轉入]",
                "2026/08/27 23:36 NT$ +2,750",
                "台新銀行[*13403]",
                "轉帳[轉入]",
                "2026/08/27 21:37 NT$ +1,000",
            ],
            "conf": ["95"] * 6,
            "left": [40, 40, 40, 40, 40, 40],
            "top": [1010, 1100, 1165, 1950, 2043, 2108],
            "width": [400] * 6,
            "height": [30] * 6,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (1280, 2774)), "no-balance.jpg", scale=1,
        )

        self.assertEqual([(r["date"], r["time"], r["amount"]) for r in rows],
                         [("2026/08/27", "23:36", 2750), ("2026/08/27", "21:37", 1000)])

    def test_dedupe_keeps_warning(self):
        """去重重建记录时不能把 warn 吞掉。
        曾发生: [提醒] 打印了但统计为 0 条 -> 财务看不到异常笔,护栏失效。"""
        rows = [
            {"date": "2026/09/05", "time": "21:45", "amount": 1400, "src": "a.jpg"},
            {"date": "2026/09/05", "time": "21:45", "amount": 1400, "src": "b.jpg",
             "warn": "金額 1400 與餘額不符,請人工核對"},
        ]

        out = report_tax.dedupe(rows)

        self.assertEqual(len(out), 1)
        self.assertIn("warn", out[0])
        self.assertIn("人工核對", out[0]["warn"])

    def test_cloud_backend_routes_only_two_column_layout(self):
        """云端 OCR 只吃双栏新版式;旧版式必须退回本机路径。
        实测云端在旧版式上会把金额行配给相邻日期,5.24/5.19 各多出一筆 1,330。"""
        blocks = [
            {"DetectedText": "轉帳[轉入] NT$+600", "Confidence": 99,
             "ItemPolygon": {"X": 39, "Y": 62, "Width": 178, "Height": 36}},
            {"DetectedText": "2026/09/06 21:10 餘額 NT$ 109,559", "Confidence": 100,
             "ItemPolygon": {"X": 39, "Y": 105, "Width": 287, "Height": 33}},
        ]
        rows = report_tax._rows_from_data(report_tax._blocks_to_data(blocks), "c.jpg")
        self.assertTrue(report_tax._looks_two_column(rows))
        self.assertEqual(
            [(r["date"], r["time"], r["amount"]) for r in
             report_tax._parse_two_column_layout(rows, "c.jpg")],
            [("2026/09/06", "21:10", 600)],
        )

        old = report_tax._rows_from_data(report_tax._blocks_to_data([
            {"DetectedText": "2026/05/24 17:08 轉入", "Confidence": 99,
             "ItemPolygon": {"X": 39, "Y": 1172, "Width": 200, "Height": 30}},
            {"DetectedText": "轉入 1,330", "Confidence": 100,
             "ItemPolygon": {"X": 1084, "Y": 1352, "Width": 120, "Height": 30}},
        ]), "old.jpg")
        self.assertFalse(report_tax._looks_two_column(old))

    def test_process_folder_accepts_explicit_image_list(self):
        """監聽器把「收件夹 + 一層子夹」的圖一次傳進來時,process_folder 不能只看頂層。"""
        import tempfile
        from unittest.mock import patch
        rows = [{"date": "2026/09/09", "time": "10:02", "amount": 560, "src": "sub.jpg"}]
        with tempfile.TemporaryDirectory() as tmp:
            sub = Path(tmp) / "收件" / "9.9"
            sub.mkdir(parents=True)
            image = sub / "sub.jpg"
            image.write_bytes(b"x")
            with patch.object(report_tax, "extract_transactions", return_value=rows), \
                    patch.object(report_tax, "fill_excel",
                                 side_effect=lambda t, o, a, d: o.write_bytes(b"x")), \
                    patch.object(report_tax, "USER_DIR", Path(tmp)):
                summary = report_tax.process_folder(Path(tmp) / "收件", verbose=False,
                                                    images=[image])
        self.assertEqual(summary["images"], 1)
        self.assertEqual(summary["entries"], 1)
        self.assertEqual(summary["date"], "2026/09/09")

    def test_multi_date_batch_writes_one_file_per_date(self):
        """跨日批次以前只出「笔数最多那天」,另一天的钱被静默丢掉。必须一天一张。"""
        import tempfile
        from unittest.mock import patch
        rows = [
            {"date": "2026/09/08", "time": "12:31", "amount": 1350, "src": "a.jpg"},
            {"date": "2026/09/08", "time": "14:05", "amount": 2750, "src": "a.jpg"},
            {"date": "2026/09/09", "time": "10:02", "amount": 560, "src": "b.jpg"},
        ]
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp) / "batch"
            folder.mkdir()
            (folder / "a.jpg").write_bytes(b"x")
            (folder / "b.jpg").write_bytes(b"x")
            with patch.object(report_tax, "extract_transactions",
                              side_effect=lambda p: [r for r in rows if r["src"] == p.name]), \
                    patch.object(report_tax, "find_template",
                                 return_value=project_template()), \
                    patch.object(report_tax, "fill_excel",
                                 side_effect=lambda tpl, out, amounts, date: out.write_bytes(b"x")), \
                    patch.object(report_tax, "USER_DIR", Path(tmp)):
                summary = report_tax.process_folder(folder, verbose=False)

        self.assertEqual(summary["date_count"], 2)
        self.assertEqual(summary["entries"], 3)
        self.assertEqual({d for d, _, _ in summary["outputs"]}, {"2026/09/08", "2026/09/09"})
        self.assertEqual(sum(sum(a) for _, _, a in summary["outputs"]), 4660)

    def test_ledger_layout_counts_deposits_by_balance_chain(self):
        """第三种版式(另一家银行的摘要列表): 金额写成 `$1,350`,没有 NT$、没有正负号、
        日期只有月/日且紧跟流水号,余额在第二行行尾。方向只能靠余额链判:
        列表是新→旧,反过来 2,751 +700 =3,451 +1,350 =4,801 → 三笔都是入账。"""
        data = {
            "text": [
                "\u8de8\u884c\u8f4b\u5e33 $1,350",
                "09/08-00111021447588 $4,801",
                "\u8de8\u884c\u8f4b\u5e33 $700",
                "09/08-01012331756742 $3,451",
                "\u8de8\u884c\u8f4b\u5e33 $2,750",
                "09/08-00000910481123 $2,751",
            ],
            "conf": ["95"] * 6,
            "left": [40, 40, 40, 40, 40, 40],
            "top": [30, 90, 270, 330, 510, 570],
            "width": [400] * 6,
            "height": [24] * 6,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (1290, 728)), "ledger.jpg", scale=1,
        )

        self.assertEqual(
            [(r["date"], r["amount"]) for r in rows],
            [("2026/09/08", 1350), ("2026/09/08", 700), ("2026/09/08", 2750)],
        )
        self.assertEqual(sum(r["amount"] for r in rows), 4800)

    def test_ledger_layout_skips_withdrawals(self):
        """余额往下走的是转出,不能计入收入。"""
        data = {
            "text": [
                "\u8de8\u884c\u63d0\u9818 $5,000",
                "09/08-00000000000002 $1,000",
                "\u8de8\u884c\u8f4b\u5e33 $800",
                "09/08-00000000000001 $6,000",
            ],
            "conf": ["95"] * 4,
            "left": [40] * 4,
            "top": [30, 90, 270, 330],
            "width": [400] * 4,
            "height": [24] * 4,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (1290, 728)), "ledger2.jpg", scale=1,
        )

        self.assertEqual([(r["date"], r["amount"]) for r in rows],
                         [("2026/09/08", 800)])

    def test_ledger_layout_skips_explicit_negative_oldest_transaction(self):
        """最旧一笔没有更旧余额可比，但原文明确有负号时必须当支出排除。"""
        data = {
            "text": [
                "跨行轉帳 $1,680",
                "09/15-900000000001 $7,660",
                "跨行轉帳 - $50,000",
                "09/15-900000000002 $5,980",
            ],
            "conf": ["95"] * 4,
            "left": [40] * 4,
            "top": [30, 90, 270, 330],
            "width": [400] * 4,
            "height": [24] * 4,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (614, 296)), "expense.png", scale=1,
        )

        self.assertEqual([(r["date"], r["amount"]) for r in rows],
                         [("2026/09/15", 1680)])

    def test_two_column_layout_recovers_missing_amount_from_balance(self):
        """金額行的 "+1" 被 OCR 融進數字讀成 "41,525" 時,整行配不上正負號。
        這種漏筆等於少報收入,要用餘額列反推補回 (新餘額 - 舊餘額)。"""
        data = {
            "text": [
                "元大銀行[*56061",
                "ck [ESA] NT$ 41,525",
                "2026/09/05 22:17 餘額 NT$ 79,214",
                "中國信託[*019351",
                "轉帳 [轉入] NT$ +560",
                "2026/09/05 22:01 餘額 NT$ 77,689",
            ],
            "conf": ["95"] * 6,
            "left": [80, 80, 80, 80, 80, 80],
            "top": [100, 140, 180, 240, 280, 320],
            "width": [400] * 6,
            "height": [20] * 6,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (1800, 500)), "recovered.jpg", scale=2,
        )

        self.assertEqual(
            [(r["date"], r["time"], r["amount"]) for r in rows],
            [("2026/09/05", "22:17", 1525), ("2026/09/05", "22:01", 560)],
        )
        self.assertIn("反推", rows[0]["warn"])
        self.assertNotIn("warn", rows[1])

    def test_two_column_layout_keeps_entry_when_balance_chain_warns(self):
        data = {
            "text": [
                "中華郵政[*54458」",
                "轉帳", "[轉入]", "NT$", "+600",
                "2026/09/06", "21:10", "餘額", "NT$", "999,999",
                "元大銀行[*60817]",
                "轉帳", "[轉入]", "NT$", "+560",
                "2026/09/06", "20:30", "餘額", "NT$", "108,949",
            ],
            "conf": ["95"] * 20,
            "left": [80, 80, 220, 620, 700, 80, 230, 1500, 1560, 1620,
                     80, 80, 220, 620, 700, 80, 230, 1500, 1560, 1620],
            "top": [100, 140, 140, 140, 140, 180, 180, 180, 180, 180,
                    240, 280, 280, 280, 280, 320, 320, 320, 320, 320],
            "width": [200] + [80] * 4 + [190, 80, 80, 60, 120] + \
                     [200] + [80] * 4 + [190, 80, 80, 60, 120],
            "height": [20] * 20,
        }

        rows = report_tax._parse_ocr_data(
            data, Image.new("L", (1800, 500)), "bad-chain.jpg", scale=2,
        )

        self.assertEqual([r["amount"] for r in rows], [600, 560])
        # 余额涨幅远大于金额 -> 要明确告诉人「可能中间有没截到的入账」
        self.assertIn("沒截到的入帳", rows[0]["warn"])

    def test_dedupe_removes_same_transaction_across_images(self):
        rows = [
            {"date": "2026/05/26", "time": "10:30", "amount": 540, "src": "a.jpg"},
            {"date": "2026/05/26", "time": "10:30", "amount": 540, "src": "b.jpg"},
        ]

        # 去重后保留代用记录的身份字段(src / 必要时 warn),提醒不能被吞掉
        self.assertEqual(
            report_tax.dedupe(rows),
            [{"date": "2026/05/26", "time": "10:30", "amount": 540, "src": "a.jpg"}],
        )

    def test_fill_excel_preserves_template_and_writes_expected_values(self):
        project_dir = Path(__file__).resolve().parents[1]
        template = project_dir / "袋鼠报税通用模板.xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "output.xlsx"
            report_tax.fill_excel(template, output, [100, 250], "2026/05/26")

            workbook = openpyxl.load_workbook(output, data_only=False)
            sheet = workbook["Sheet1"]
            self.assertEqual(sheet["A2"].value, "KD05260001")
            self.assertEqual(sheet["A3"].value, "KD05260002")
            self.assertEqual(sheet["O2"].value, 100)
            self.assertEqual(sheet["P2"].value, 100)
            self.assertEqual(sheet["O3"].value, 250)
            self.assertEqual(sheet["P3"].value, 250)


if __name__ == "__main__":
    unittest.main()
