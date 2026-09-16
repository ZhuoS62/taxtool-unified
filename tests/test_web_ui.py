import io
import os
import unittest
from pathlib import Path
import zipfile
from unittest import mock

from fastapi.testclient import TestClient

import webapp


class UnifiedTaxWebUiTests(unittest.TestCase):
    def setUp(self):
        self.client = TestClient(webapp.app)

    def test_public_home_contains_only_tax_module(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = self.client.get("/")

        self.assertEqual(response.status_code, 200)
        self.assertIn("袋鼠报税", response.text)
        self.assertNotIn("匹配代理汇率", response.text)
        self.assertNotIn("module-match", response.text)
        self.assertIn("styles.css", response.text)
        self.assertIn("app.js", response.text)
        self.assertNotIn("免登录模式：打开网页即可使用", response.text)
        self.assertNotIn('action="/login"', response.text)

    def test_public_ui_hides_internal_status_copy(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = self.client.get("/")

        for text in ("免登录使用", "选择附件后才可以开始识别", "每张图约 1 秒"):
            self.assertNotIn(text, response.text)

    def test_static_assets_are_served(self):
        self.assertEqual(self.client.get("/styles.css").status_code, 200)
        self.assertEqual(self.client.get("/app.js").status_code, 200)

    def test_public_page_uses_card_tool_visual_vocabulary(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = self.client.get("/")

        for text in ("服务器运行", "附件临时处理", "原始文件不会被修改", "选择报税附件"):
            self.assertIn(text, response.text)

    def test_tax_ui_accumulates_files_across_picker_selections(self):
        js = (Path(__file__).parents[1] / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn("mergeFiles", js)
        self.assertIn("state.files = mergeFiles", js)

    def test_tax_ui_has_progress_and_warning_detail_contract(self):
        html = (Path(__file__).parents[1] / "static" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).parents[1] / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn("tax-progress", html)
        self.assertIn("tax-download", html)
        self.assertIn("warningDetails", js)
        self.assertIn("查看详情", js)
        self.assertIn("progressTarget", js)
        self.assertIn("progressStartedAt", js)
        self.assertIn("setDownloadState(false)", js)

    def test_tax_ui_places_start_before_download_and_hides_file_links(self):
        html = (Path(__file__).parents[1] / "static" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).parents[1] / "static" / "app.js").read_text(encoding="utf-8")
        css = (Path(__file__).parents[1] / "static" / "styles.css").read_text(encoding="utf-8")
        self.assertLess(html.index('id="tax-submit"'), html.index('id="tax-download"'))
        self.assertIn("progressTicker", js)
        self.assertNotIn('${links ? `<div>${links}</div>` : ""}', js)
        self.assertIn('classList.toggle("primary-button", ready)', js)
        self.assertIn('classList.toggle("secondary-button", !ready)', js)
        self.assertNotIn("download-ready-button", js)
        self.assertNotIn("download-ready-button", css)

    def test_tax_ui_has_home_button_and_current_version(self):
        html = (Path(__file__).parents[1] / "static" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).parents[1] / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn("返回主页", html)
        self.assertIn("V1.0.2", html)
        self.assertNotIn("袋鼠报税 · 结果文件临时保存", html)
        self.assertNotIn('module-result__title">处理完成', js)

    def test_output_name_uses_month_and_day(self):
        self.assertEqual(webapp.format_tax_output_name("2026/09/13"), "袋鼠报税-9.13.xlsx")
        self.assertEqual(webapp.format_tax_output_name("2026/01/05"), "袋鼠报税-1.5.xlsx")

    def test_public_tax_upload_accepts_zip_with_images(self):
        class NoopThread:
            def __init__(self, *args, **kwargs):
                pass

            def start(self):
                pass

        payload = io.BytesIO()
        with zipfile.ZipFile(payload, "w") as archive:
            archive.writestr("截图/当天.png", b"fake-image")

        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}), \
             mock.patch.object(webapp, "UPLOADS", self._tmp_dir("uploads")), \
             mock.patch.object(webapp, "RESULTS", self._tmp_dir("results")), \
             mock.patch.object(webapp.threading, "Thread", NoopThread):
            response = self.client.post(
                "/upload",
                files={"files": ("当天.zip", payload.getvalue(), "application/zip")},
            )

        self.assertEqual(response.status_code, 200, response.text)
        self.assertIn("batch", response.json())
        webapp._queue.clear()
        webapp._jobs.clear()

    def _tmp_dir(self, name):
        path = getattr(self, "_test_tmp", None)
        if path is None:
            import tempfile
            from pathlib import Path
            self._test_tmp = Path(tempfile.mkdtemp(prefix="tax-web-ui-"))
            path = self._test_tmp
        return path / name


if __name__ == "__main__":
    unittest.main()
