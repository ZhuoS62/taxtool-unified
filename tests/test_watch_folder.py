import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import report_tax as rt
import watch_folder as wf


class WatchFolderTests(unittest.TestCase):
    """監聽器是「財務只丟圖、不經過任何人手」那條路的實作，行為必須可驗：
    成功才搬圖、失敗留圖、失敗不重試燒額度。"""

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        root = Path(self._tmp.name)
        self.inbox, self.outbox = root / "收件", root / "出表"
        self.done, self.logs = root / "已處理", root / "logs"
        self.inbox.mkdir()
        self.patches = [
            patch.object(wf, "INBOX", self.inbox),
            patch.object(wf, "OUTBOX", self.outbox),
            patch.object(wf, "DONE", self.done),
            patch.object(wf, "LOGS", self.logs),
        ]
        for p in self.patches:
            p.start()
        self.addCleanup(self._tmp.cleanup)
        for p in self.patches:
            self.addCleanup(p.stop)

    def _put(self, name="a.jpg"):
        image = self.inbox / name
        image.write_bytes(b"fake-image")
        return image

    def _fake_success(self, count=3, date="2026/09/08", warnings=None):
        def runner(folder, output=None, verbose=True, images=None):
            output.write_bytes(b"xlsx")
            return {"folder": "收件", "images": 1, "entries": count, "date": date,
                    "amounts": [100] * count, "output": output,
                    "warnings": warnings or [], "backend": "云端", "note": ""}
        return runner

    def test_images_inside_a_subfolder_are_picked_up(self):
        """人常会把「9.9」这种日期文件夹直接拖进收件,不能被忽略。
        以前只看收件夹这一层的文件,丢文件夹进去什么都不做也不报错。"""
        sub = self.inbox / "9.9"
        sub.mkdir()
        (sub / "a.jpg").write_bytes(b"x")
        (sub / "b.jpg").write_bytes(b"x")
        self._put("top.jpg")

        with patch.object(wf.rt, "process_folder", side_effect=self._fake_success()):
            self.assertEqual(wf.run_once({}), 0)

        moved = sorted(p.name for p in self.done.rglob("*.jpg"))
        self.assertEqual(moved, ["a.jpg", "b.jpg", "top.jpg"])
        self.assertEqual(list(sub.parent.glob("9.9")), [])      # 空子夹已清掉

    def test_once_without_images_is_noop(self):
        self.assertEqual(wf.run_once({}), 0)
        self.assertFalse(self.outbox.exists() and any(self.outbox.iterdir()))

    def test_success_moves_images_and_writes_summary(self):
        self._put("a.jpg")
        self._put("b.jpg")
        with patch.object(wf.rt, "process_folder", side_effect=self._fake_success()):
            code = wf.run_once({})

        self.assertEqual(code, 0)
        self.assertEqual(list(self.inbox.iterdir()), [])          # 圖搬走了
        moved = list(self.done.rglob("*.jpg"))
        self.assertEqual(len(moved), 2)
        names = [p.name for p in self.outbox.iterdir()]
        self.assertIn("袋鼠报税2026.09.08.xlsx", names)            # 檔名帶交易日
        self.assertTrue(any(n.startswith("摘要_") for n in names))

    def test_failure_keeps_images_and_writes_note(self):
        self._put("a.jpg")
        with patch.object(wf.rt, "process_folder",
                          side_effect=rt.OcrUnavailable("云端识别额度已用完")):
            code = wf.run_once({})

        self.assertEqual(code, 1)
        self.assertEqual(len(list(self.inbox.iterdir())), 1)       # 圖還在，能重試
        self.assertFalse(list(self.outbox.glob("*.xlsx")))         # 沒有出表
        note = next(self.outbox.glob("失敗_*.txt"))
        text = note.read_text(encoding="utf-8")
        self.assertIn("额度已用完", text)
        self.assertIn("a.jpg", text)

    def test_failure_is_not_retried_immediately(self):
        """額度用完不是重試能解的，冷卻期內不該繼續燒。"""
        self._put("a.jpg")
        state = {}
        with patch.object(wf.rt, "process_folder",
                          side_effect=rt.OcrUnavailable("云端识别额度已用完")) as call:
            wf.run_once(state)
            wf.run_once(state)
        self.assertEqual(call.call_count, 1)

    def test_stale_lock_from_dead_process_is_taken_over(self):
        """崩溃留下的锁不能把启动挡死: 锁里的进程号已经不在了,就该接手。"""
        self.logs.mkdir(parents=True, exist_ok=True)
        (self.logs / "watch.lock").write_text("999999", encoding="utf-8")
        self.assertTrue(wf.acquire_lock())
        self.assertEqual((self.logs / "watch.lock").read_text(encoding="utf-8"),
                         str(os.getpid()))
        (self.logs / "watch.lock").unlink()

    def test_live_lock_blocks_second_instance(self):
        self.logs.mkdir(parents=True, exist_ok=True)
        (self.logs / "watch.lock").write_text(str(os.getpid()), encoding="utf-8")
        self.assertFalse(wf.acquire_lock())

    def test_notes_do_not_overwrite_each_other(self):
        self._put("a.jpg")
        with patch.object(wf.rt, "process_folder",
                          side_effect=rt.OcrUnavailable("boom")):
            wf.run_once({})
        with patch.object(wf.rt, "process_folder",
                          side_effect=rt.OcrUnavailable("boom")):
            wf.run_once({})
        self.assertEqual(len(list(self.outbox.glob("失敗_*.txt"))), 2)


if __name__ == "__main__":
    unittest.main()
