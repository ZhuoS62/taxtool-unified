import unittest
from pathlib import Path

import generate_spec


class PackagingTests(unittest.TestCase):
    def test_spec_uses_onedir_collect(self):
        spec = generate_spec.render_spec(Path("C:/build"))
        self.assertIn("exclude_binaries=True", spec)
        self.assertIn("COLLECT(", spec)
        self.assertIn("name='袋鼠报税-小卓版'", spec)

    def test_watcher_has_its_own_console_spec(self):
        """監聽器要無視窗以外的另一個 exe（console），否則財務看不到任何輸出。"""
        spec = generate_spec.render_spec(Path("C:/build"), entry="watch_folder.py",
                                        name="袋鼠报税-监听", console=True)
        self.assertIn("'watch_folder.py'", spec)
        self.assertIn("name='袋鼠报税-监听'", spec)
        self.assertIn("console=True", spec)

    def test_build_script_builds_both_exes(self):
        text = Path("build_windows.bat").read_text(encoding="utf-8-sig")
        self.assertIn('pyinstaller --clean --noconfirm "袋鼠报税-监听.spec"', text)
        self.assertIn("袋鼠报税-监听.exe", text)

    def test_build_script_uses_valid_spec_name(self):
        text = Path("build_windows.bat").read_text(encoding="utf-8-sig")
        self.assertIn('pyinstaller --clean --noconfirm "袋鼠报税.spec"', text)
        self.assertIn("python --version 2>nul", text)
        self.assertNotIn("/dev/null", text)
        self.assertNotIn("è¢", text)

        attributes = Path(".gitattributes").read_text(encoding="utf-8")
        self.assertIn("*.bat text eol=crlf", attributes)


if __name__ == "__main__":
    unittest.main()
