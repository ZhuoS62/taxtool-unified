import types
import unittest
from pathlib import Path
from unittest.mock import patch

import gui
import report_tax as rt


class CloudOnlyBackendTests(unittest.TestCase):
    """C 方案：打包版不内置本机 OCR，识别只走云端。
    因此「云端不可用」必须是停下报错，不能静默出表，也不能静默跳图。"""

    NO_LOCAL = (False, "未安装 tesseract")
    OLD_BLOCKS = [{"DetectedText": "2026/05/24 17:08 轉入", "Confidence": 99,
                   "ItemPolygon": {"X": 39, "Y": 1172, "Width": 200, "Height": 30}}]

    def test_startup_ok_when_cloud_configured_without_local_ocr(self):
        with patch.object(rt, "_TESSERACT_STATUS", self.NO_LOCAL), \
                patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")):
            rt.check_tesseract()          # 不得 sys.exit

    def test_startup_fails_when_no_backend_at_all(self):
        with patch.object(rt, "_TESSERACT_STATUS", self.NO_LOCAL), \
                patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_tc_credentials", return_value=None):
            self.assertRaises(SystemExit, rt.check_tesseract)

    def test_cloud_failure_without_local_ocr_aborts_batch(self):
        for backend in ("auto", "cloud"):
            with self.subTest(backend=backend), \
                    patch.object(rt, "OCR_BACKEND", backend), \
                    patch.object(rt, "_TESSERACT_STATUS", self.NO_LOCAL), \
                    patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                    patch.object(rt, "_tencent_ocr_blocks",
                                 side_effect=rt.OcrUnavailable("云端识别额度已用完")):
                self.assertRaises(rt.OcrUnavailable,
                                  rt.extract_transactions, Path("a.jpg"))

    def test_cloud_failure_falls_back_when_local_ocr_available(self):
        with patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_TESSERACT_STATUS", (True, "可用")), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tencent_ocr_blocks",
                             side_effect=rt.OcrUnavailable("云端限流")), \
                patch.object(rt, "_local_extract", return_value=[{"sentinel": 1}]):
            self.assertEqual(rt.extract_transactions(Path("a.jpg")), [{"sentinel": 1}])

    def test_old_layout_without_local_ocr_aborts(self):
        """旧版式靠本机 OCR，缺它就必须报错，不能拿云端结果硬解。"""
        with patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_TESSERACT_STATUS", self.NO_LOCAL), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tencent_ocr_blocks", return_value=self.OLD_BLOCKS), \
                patch.object(rt, "_model_extract_rows", return_value=None):
            self.assertRaises(rt.OcrUnavailable,
                              rt.extract_transactions, Path("a.jpg"))

    def test_save_credentials_roundtrip(self):
        """GUI 的「配置密钥」靠它落盘,必须能被 _tc_credentials() 读回来。"""
        import tempfile
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(rt, "USER_DIR", Path(tmp)):
                path = rt.save_credentials("  AKIDtest  ", "secretvalue")
                self.assertEqual(path, Path(tmp) / rt.TC_SECRET_FILE)
                self.assertEqual(rt._tc_credentials(), ("AKIDtest", "secretvalue"))
                self.assertEqual(len(path.read_text(encoding="utf-8").splitlines()), 2)

    def test_save_credentials_rejects_empty(self):
        for sid, skey in (("", "x"), ("x", ""), ("  ", "y")):
            with self.assertRaises(ValueError):
                rt.save_credentials(sid, skey)

    def test_ping_cloud_without_credentials(self):
        with patch.object(rt, "_tc_credentials", return_value=None):
            ok, message = rt.ping_cloud()
        self.assertFalse(ok)
        self.assertIn("未設定", message)

    def test_ping_cloud_reports_auth_failure(self):
        """密钥错必须报失败 —— 否则「测试连接」就是个摆设。"""
        with patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tc3_request",
                             side_effect=rt.OcrUnavailable(
                                 "云端返回错误 AuthFailure.SecretIdNotFound: not found")):
            ok, message = rt.ping_cloud()
        self.assertFalse(ok)
        self.assertIn("AuthFailure", message)

    def test_ping_cloud_treats_image_error_as_connected(self):
        """探测图本身无效是预期的;只认「图片不行」类错误,其余一律当失败。"""
        for code in ("FailedOperation.ImageDecodeFailed", "FailedOperation.ImageSizeTooSmall"):
            with self.subTest(code=code), \
                    patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                    patch.object(rt, "_tc3_request",
                                 side_effect=rt.OcrUnavailable(f"云端返回错误 {code}: bad image")):
                ok, _ = rt.ping_cloud()
                self.assertTrue(ok)

    def test_ping_cloud_unknown_error_is_not_treated_as_ok(self):
        with patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tc3_request",
                             side_effect=rt.OcrUnavailable("云端返回错误 LimitExceeded.NewCode")):
            ok, message = rt.ping_cloud()
        self.assertFalse(ok)
        self.assertIn("LimitExceeded", message)

    def test_unknown_layout_falls_back_when_local_ocr_available(self):
        """回归锁: 旧版式截图走云端会「不属于任何版式」,此时本机有 OCR 就必须回退,
        不能无条件抛错 —— 曾经这样改坏过,五个五月的文件夹直接崩。"""
        old_blocks = [{"DetectedText": "2026/05/24 17:08 轉入 $675", "Confidence": 99,
                       "ItemPolygon": {"X": 39, "Y": 1172, "Width": 300, "Height": 30}}]
        with patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_TESSERACT_STATUS", (True, "可用")), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tencent_ocr_blocks", return_value=old_blocks), \
                patch.object(rt, "_model_extract_rows", return_value=None), \
                patch.object(rt, "_local_extract", return_value=[{"sentinel": "local"}]):
            self.assertEqual(rt.extract_transactions(Path("a.jpg")), [{"sentinel": "local"}])

    # 没见过的新版式：腾讯云读到的原文里含这些金额与日期（防幻觉检查就靠它对）
    UNKNOWN_BLOCKS = [
        {"DetectedText": "\u8de8\u884c\u8f4b\u5e33 $1,350", "Confidence": 99,
         "ItemPolygon": {"X": 39, "Y": 100, "Width": 200, "Height": 30}},
        {"DetectedText": "09/08-001110214475 $4,801", "Confidence": 99,
         "ItemPolygon": {"X": 39, "Y": 150, "Width": 200, "Height": 30}},
        {"DetectedText": "\u8de8\u884c\u8f4b\u5e33 $700", "Confidence": 99,
         "ItemPolygon": {"X": 39, "Y": 200, "Width": 200, "Height": 30}},
        {"DetectedText": "09/08-010123317567 $3,451", "Confidence": 99,
         "ItemPolygon": {"X": 39, "Y": 250, "Width": 200, "Height": 30}},
        {"DetectedText": "\u8de8\u884c\u8f4b\u5e33 $2,750", "Confidence": 99,
         "ItemPolygon": {"X": 39, "Y": 300, "Width": 200, "Height": 30}},
        {"DetectedText": "09/08-00000910481 $2,751", "Confidence": 99,
         "ItemPolygon": {"X": 39, "Y": 350, "Width": 200, "Height": 30}},
    ]

    def test_model_fallback_parses_unknown_layout(self):
        """没见过的新版式: 模型只转录,方向与合理性由餘額链算法负责。"""
        model_rows = [
            {"date": "2026/09/08", "time": "", "amount": "$1,350",
             "balance": "$4,801", "raw": "\u8de8\u884c\u8f4b\u5e33 $1,350 | 09/08-x $4,801"},
            {"date": "2026/09/08", "time": "", "amount": "$700",
             "balance": "$3,451", "raw": "\u8de8\u884c\u8f4b\u5e33 $700 | 09/08-y $3,451"},
            {"date": "2026/09/08", "time": "", "amount": "$2,750",
             "balance": "$2,751", "raw": "\u8de8\u884c\u8f4b\u5e33 $2,750 | 09/08-z $2,751"},
        ]
        with patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tencent_ocr_blocks", return_value=self.UNKNOWN_BLOCKS), \
                patch.object(rt, "_model_extract_rows", return_value=model_rows):
            entries = rt.extract_transactions(Path("new-bank.jpg"))
        self.assertEqual([e["amount"] for e in entries], [1350, 700, 2750])
        self.assertEqual(sum(e["amount"] for e in entries), 4800)

    def test_model_raw_negative_is_skipped_when_amount_loses_sign(self):
        """模型 amount 漏负号时，raw 中的明确负号仍必须阻止支出进入收入。"""
        model_rows = [
            {"date": "09/15", "time": "", "amount": "$1,680",
             "balance": "$7,660",
             "raw": "跨行轉帳 $1,680 | 09/15-900000000001 $7,660"},
            {"date": "09/15", "time": "", "amount": "$50,000",
             "balance": "$5,980",
             "raw": "跨行轉帳 - $50,000 | 09/15-900000000002 $5,980"},
        ]
        reference = " ".join(row["raw"] for row in model_rows)

        items = rt._items_from_model_rows(model_rows, "expense.png", reference)
        finalized = rt._finalize_model_items(items, "expense.png")

        self.assertEqual([item["amount"] for item in finalized], [1680])

    def test_save_llm_config_roundtrip(self):
        """GUI 上配 Base URL / Key / Model,要能被 _llm_config() 读回来。"""
        import tempfile
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(rt, "USER_DIR", Path(tmp)):
                path = rt.save_llm_config("https://example.com/v1/", "key123", " qwen-x ")
                self.assertEqual(path, Path(tmp) / rt.LLM_OCR_FILE)
                self.assertEqual(rt._llm_config(),
                                 ("https://example.com/v1", "key123", "qwen-x"))

    def test_save_llm_config_rejects_missing_fields(self):
        for args in (("", "k", "m"), ("u", "", "m"), ("u", "k", "")):
            with self.assertRaises(ValueError):
                rt.save_llm_config(*args)

    def test_ping_llm_reports_http_error(self):
        import urllib.error
        err = urllib.error.HTTPError("u", 401, "unauthorized", {}, None)
        with patch.object(rt, "_llm_config", return_value=("https://x/v1", "k", "m")), \
                patch("urllib.request.urlopen", side_effect=err):
            ok, message = rt.ping_llm()
        self.assertFalse(ok)
        self.assertIn("401", message)

    def test_backend_note_mentions_llm_layer(self):
        with patch.object(rt, "_TESSERACT_STATUS", (False, "未安装 tesseract")), \
                patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_llm_config", return_value=None):
            self.assertIn("未設定", rt.ocr_backend_note())

    def test_model_short_date_gets_year_filled(self):
        """模型常把日期抄成 09/08(没有年份),不能因此丢掉整笔。"""
        items = rt._items_from_model_rows([
            {"date": "09/08", "time": "", "amount": "$1,350", "balance": "$4,801",
             "raw": "\u8de8\u884c\u8f4b\u5e33|09/08-0011|$1,350|$4,801"},
        ], "img.jpg")
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["date"], f"{rt._ledger_year()}/09/08")
        self.assertEqual(items[0]["amount"], 1350)

    def test_legacy_layout_never_goes_to_model(self):
        """回归锁: 旧版式(完整年月日+时分)必须走本机 OCR,不能被模型兜底抢走。
        实测过: 被模型接管时 5.19/5.21/5.22 三期笔数与总额都会错。"""
        legacy = [{"DetectedText": "2026/05/24 17:08 轉入 $675", "Confidence": 99,
                   "ItemPolygon": {"X": 39, "Y": 1172, "Width": 300, "Height": 30}}]
        with patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_TESSERACT_STATUS", (True, "可用")), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")), \
                patch.object(rt, "_tencent_ocr_blocks", return_value=legacy), \
                patch.object(rt, "_model_extract_rows", return_value=None) as model, \
                patch.object(rt, "_local_extract", return_value=[{"sentinel": "local"}]):
            self.assertEqual(rt.extract_transactions(Path("a.jpg")), [{"sentinel": "local"}])
        model.assert_not_called()

    def test_model_row_is_dropped_when_amount_not_in_raw(self):
        """防幻觉: 模型报的金额必须在它自己给的原文里找得到,否则丢掉。"""
        items = rt._items_from_model_rows([
            {"date": "2026/09/08", "amount": "$9,999", "balance": "$1,000",
             "raw": "\u8de8\u884c\u8f4b\u5e33 $1,350 | 09/08-x $4,801"},
        ], "img.jpg")
        self.assertEqual(items, [])

    def test_model_items_exclude_withdrawal_by_balance_chain(self):
        """余额往下走 = 转出,不计入收入。"""
        items = rt._items_from_model_rows([
            {"date": "2026/09/08", "amount": "$5,000", "balance": "$1,000",
             "raw": "\u8de8\u884c\u63d0\u9818 $5,000 | 09/08-b $1,000"},
            {"date": "2026/09/08", "amount": "$800", "balance": "$6,000",
             "raw": "\u8de8\u884c\u8f4b\u5e33 $800 | 09/08-a $6,000"},
        ], "img.jpg")
        kept = rt._finalize_model_items(items, "img.jpg")
        self.assertEqual([i["amount"] for i in kept], [800])

    def test_backend_note_states_missing_local_ocr(self):
        with patch.object(rt, "_TESSERACT_STATUS", self.NO_LOCAL), \
                patch.object(rt, "OCR_BACKEND", "auto"), \
                patch.object(rt, "_tc_credentials", return_value=("id", "key")):
            note = rt.ocr_backend_note()
            self.assertIn("本機 OCR 不可用", note)
            self.assertIn("停下报错", note)


class RuntimeLoadingTests(unittest.TestCase):
    def test_load_runtime_checks_tesseract(self):
        runtime = types.SimpleNamespace(check_tesseract=lambda: None)
        with patch("gui.importlib.import_module", return_value=runtime) as importer:
            self.assertIs(gui.load_tax_runtime(), runtime)
        importer.assert_called_once_with("report_tax")

    def test_system_exit_from_tesseract_becomes_visible_error(self):
        runtime = types.SimpleNamespace(
            check_tesseract=lambda: (_ for _ in ()).throw(SystemExit(1))
        )
        with self.assertRaises(gui.RuntimeLoadError):
            gui.load_tax_runtime(importer=lambda _name: runtime)


if __name__ == "__main__":
    unittest.main()
