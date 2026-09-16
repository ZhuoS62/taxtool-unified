import io
import os
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from fastapi.testclient import TestClient

import match_webapp
import webapp


class ModuleSplitTests(unittest.TestCase):
    def test_tax_home_only_contains_tax_module(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = TestClient(webapp.app).get("/")

        self.assertEqual(response.status_code, 200)
        self.assertIn("袋鼠报税", response.text)
        self.assertNotIn("匹配代理汇率", response.text)
        self.assertNotIn("module-match", response.text)

    def test_match_home_only_contains_match_module(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = TestClient(match_webapp.app).get("/")

        self.assertEqual(response.status_code, 200)
        self.assertIn("匹配代理汇率", response.text)
        self.assertNotIn("报税截图出表", response.text)
        self.assertNotIn("module-tax", response.text)

    def test_match_page_has_top_left_home_link(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = TestClient(match_webapp.app).get("/")

        self.assertEqual(response.status_code, 200)
        self.assertIn('<a class="back-home-button" href="https://taxtool.top">← 返回主页</a>', response.text)
        self.assertNotIn("返回财务工具中心", response.text)
        self.assertNotIn("结果文件临时保存", response.text)

    def test_match_page_supports_drag_and_drop_for_both_excel_slots(self):
        html = (Path(__file__).parents[1] / "match_static" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).parents[1] / "match_static" / "app.js").read_text(encoding="utf-8")
        css = (Path(__file__).parents[1] / "static" / "styles.css").read_text(encoding="utf-8")

        self.assertIn('id="match-xbox-drop"', html)
        self.assertIn('id="match-bill-drop"', html)
        self.assertIn('dataTransfer.files', js)
        self.assertIn('"dragenter"', js)
        self.assertIn('"dragover"', js)
        self.assertIn('"drop"', js)
        self.assertIn('is-dragging', js)
        self.assertIn('.match-file-card.is-dragging', css)

    def test_match_static_assets_are_served(self):
        client = TestClient(match_webapp.app)
        self.assertEqual(client.get("/styles.css").status_code, 200)
        self.assertEqual(client.get("/app.js").status_code, 200)

    def test_match_upload_is_public_and_uses_its_own_job_root(self):
        class NoopThread:
            def __init__(self, *args, **kwargs):
                pass

            def start(self):
                pass

        root = Path(__import__("tempfile").mkdtemp(prefix="match-web-test-"))
        xbox = io.BytesIO()
        bill = io.BytesIO()
        for stream in (xbox, bill):
            import openpyxl
            wb = openpyxl.Workbook()
            wb.active.append(["卡密", "代理", "汇率"])
            wb.save(stream)
            stream.seek(0)

        try:
            with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}), \
                 mock.patch.object(match_webapp, "UPLOADS", root / "uploads"), \
                 mock.patch.object(match_webapp, "RESULTS", root / "results"), \
                 mock.patch.object(match_webapp.threading, "Thread", NoopThread):
                response = TestClient(match_webapp.app).post(
                    "/upload_match",
                    files={
                        "xbox": ("XboxAccount.xlsx", xbox.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                        "bill": ("账单.xlsx", bill.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                    },
                )
            self.assertEqual(response.status_code, 200, response.text)
            self.assertIn("batch", response.json())
        finally:
            match_webapp._queue.clear()
            match_webapp._jobs.clear()
            import shutil
            shutil.rmtree(root, ignore_errors=True)

    def test_tax_app_no_longer_exposes_match_upload_route(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = TestClient(webapp.app).post("/upload_match")
        self.assertEqual(response.status_code, 404)

    def test_match_service_can_read_code_from_home_directory(self):
        service = Path(__file__).parents[1] / "deploy" / "taxtool-match.service"
        text = service.read_text(encoding="utf-8")
        self.assertIn("ProtectHome=read-only", text)
        self.assertNotIn("ProtectHome=true", text)


if __name__ == "__main__":
    unittest.main()
