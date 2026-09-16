import unittest
from pathlib import Path

from gui import TaxApp


class GuiVisualContractTests(unittest.TestCase):
    def test_uses_spacious_finance_workspace_tokens(self):
        self.assertEqual(TaxApp.WINDOW_SIZE, "860x640")
        self.assertEqual(TaxApp.MIN_WINDOW_SIZE, (760, 560))
        self.assertEqual(TaxApp.SIDEBAR_WIDTH, 208)
        self.assertEqual(TaxApp.APP_BG, "#F3F6FA")

    def test_ui_version_is_centralized_and_documented(self):
        self.assertEqual(TaxApp.APP_VERSION, "1.4.8")
        docs = Path(__file__).resolve().parents[1] / "docs" / "版本记录.md"
        self.assertIn("| 1.4.8 | 2026-09-12 |", docs.read_text(encoding="utf-8"))

    def test_empty_state_has_actionable_copy(self):
        self.assertEqual(TaxApp.EMPTY_STATE_TITLE, "还没有可处理的账单")
        self.assertEqual(TaxApp.EMPTY_STATE_HINT, "把账单截图放入程序同级目录中的文件夹")

    def test_selection_status_uses_clear_action_language(self):
        self.assertEqual(TaxApp.SELECTION_HINT, "请选择一个文件夹")
        self.assertEqual(TaxApp.BATCH_COUNT_SUFFIX, "个批次")


class _RecordingWidget:
    def __init__(self):
        self.configures = []

    def configure(self, **kwargs):
        self.configures.append(kwargs)


class GuiProgressRenderingTests(unittest.TestCase):
    def test_current_image_keeps_progress_bar_in_sync_with_counter(self):
        app = object.__new__(TaxApp)
        app.process_title = _RecordingWidget()
        app.current_file = _RecordingWidget()
        app.progress_count = _RecordingWidget()
        app.progress_percent = _RecordingWidget()
        app.progress = _RecordingWidget()
        app._log = lambda _message: None

        app._set_current_image("second.jpg", index=2, total=5)

        self.assertEqual(app.progress.configures[-1]["value"], 2)
        self.assertEqual(app.progress_percent.configures[-1]["text"], "40%")


if __name__ == "__main__":
    unittest.main()
