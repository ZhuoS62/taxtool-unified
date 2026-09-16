import unittest
from pathlib import Path

from gui import WorkflowState


class WorkflowStateTests(unittest.TestCase):
    def test_runtime_must_be_ready_before_processing(self):
        state = WorkflowState()
        state.select_folder("5.26")
        self.assertFalse(state.can_start)

        state.mark_runtime_ready()
        self.assertTrue(state.can_start)

    def test_processing_and_completion_steps(self):
        state = WorkflowState()
        state.mark_runtime_ready()
        state.select_folder("5.26")
        state.start_processing()
        self.assertEqual(state.step, "processing")

        output = Path("袋鼠报税5.26.xlsx")
        state.complete(output_path=output, count=17, date="2026/05/26", total=8420)
        self.assertEqual(state.step, "complete")
        self.assertEqual(state.output_path, output)
        self.assertEqual(state.total, 8420)

        state.reset()
        self.assertEqual(state.step, "select")
        self.assertIsNone(state.selected_folder)

    def test_runtime_error_can_be_retried(self):
        state = WorkflowState()
        state.mark_runtime_error("缺少 Tesseract")
        self.assertEqual(state.runtime_status, "error")
        self.assertTrue(state.can_retry)
        self.assertFalse(state.can_start)


if __name__ == "__main__":
    unittest.main()
