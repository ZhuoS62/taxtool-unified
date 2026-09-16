import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import gui


class GuiStartupTests(unittest.TestCase):
    def test_importing_gui_does_not_import_report_tax(self):
        result = subprocess.run(
            [sys.executable, "-c", "import sys, gui; print('report_tax' in sys.modules)"],
            cwd=Path(__file__).resolve().parents[1],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertEqual(result.stdout.strip(), "False")

    def test_scan_image_folders_returns_only_supported_images(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "5.26").mkdir()
            (root / "5.26" / "a.jpg").touch()
            (root / "5.26" / "b.PNG").touch()
            (root / "empty").mkdir()
            (root / ".hidden").mkdir()
            (root / ".hidden" / "c.jpg").touch()

            self.assertEqual(gui.scan_image_folders(root), [("5.26", 2)])


if __name__ == "__main__":
    unittest.main()
