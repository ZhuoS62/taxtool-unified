import unittest
from pathlib import Path
from unittest.mock import patch

import gui


class OpenOutputTests(unittest.TestCase):
    @patch("gui.subprocess.Popen")
    def test_macos_uses_open(self, popen):
        gui.open_output_file(Path("report.xlsx"), platform="darwin")
        popen.assert_called_once_with(["open", str(Path("report.xlsx").resolve())])

    @patch("gui.subprocess.Popen")
    def test_linux_uses_xdg_open(self, popen):
        gui.open_output_file(Path("report.xlsx"), platform="linux")
        popen.assert_called_once_with(["xdg-open", str(Path("report.xlsx").resolve())])

    def test_windows_uses_startfile(self):
        with patch("gui.os.startfile", create=True) as startfile:
            gui.open_output_file(Path("report.xlsx"), platform="win32")
        startfile.assert_called_once_with(Path("report.xlsx").resolve())


if __name__ == "__main__":
    unittest.main()
