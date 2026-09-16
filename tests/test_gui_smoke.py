import subprocess
import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path

from gui import TaxApp


def _tk_display_available() -> bool:
    """Tk 在无桌面环境下可能直接 abort，不一定抛 TclError。"""
    try:
        probe = subprocess.run(
            [
                sys.executable,
                "-c",
                "import tkinter as tk; r=tk.Tk(); r.withdraw(); r.destroy()",
            ],
            capture_output=True,
            timeout=5,
        )
    except (OSError, subprocess.TimeoutExpired):
        return False
    return probe.returncode == 0


class GuiSmokeTests(unittest.TestCase):
    def setUp(self):
        if not _tk_display_available():
            self.skipTest("Tk display unavailable in current environment")
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tk display unavailable: {exc}")
        self.root.withdraw()

    def tearDown(self):
        if hasattr(self, "root"):
            self.root.destroy()

    def test_three_steps_and_collapsed_log_exist(self):
        with tempfile.TemporaryDirectory() as tmp:
            app = TaxApp(self.root, user_dir=Path(tmp), auto_initialize=False)
            self.assertEqual(set(app.step_frames), {"select", "processing", "complete"})
            self.assertFalse(app.log_visible)
            self.assertEqual(app.state.step, "select")


if __name__ == "__main__":
    unittest.main()
