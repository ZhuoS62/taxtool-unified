import os
import unittest
from unittest import mock

from fastapi.testclient import TestClient

import webapp


class WebAuthModeTests(unittest.TestCase):
    def setUp(self):
        self.client = TestClient(webapp.app)

    def test_login_is_required_by_default(self):
        with mock.patch.dict(os.environ, {}, clear=False):
            os.environ.pop("WEB_AUTH_REQUIRED", None)
            response = self.client.get("/")

        self.assertEqual(response.status_code, 200)
        self.assertIn('action="/login"', response.text)

    def test_public_mode_shows_tools_without_login_form(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = self.client.get("/")

        self.assertEqual(response.status_code, 200)
        self.assertNotIn("免登录模式：打开网页即可使用", response.text)
        self.assertNotIn('action="/login"', response.text)

    def test_public_mode_allows_job_status_without_cookie(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = self.client.get("/api/job/not-a-real-batch")

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["status"], "unknown")

    def test_login_mode_blocks_job_status_without_cookie(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "1"}):
            response = self.client.get("/api/job/not-a-real-batch")

        self.assertEqual(response.status_code, 401)
        self.assertEqual(response.json()["error"], "未登录")

    def test_public_mode_login_endpoint_does_not_require_credentials(self):
        with mock.patch.dict(os.environ, {"WEB_AUTH_REQUIRED": "0"}):
            response = self.client.post(
                "/login", data={"user": "", "password": ""}, follow_redirects=False
            )

        self.assertEqual(response.status_code, 303)
        self.assertEqual(response.headers["location"], "/")


if __name__ == "__main__":
    unittest.main()
