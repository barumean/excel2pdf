import gc
import os
import tempfile
import time
import types
import unittest
from pathlib import Path
from unittest import mock

from tests.fake_excel import FakeExcel, Workbook

try:
    import tkinter as tk
    tk.Tk().destroy()
except Exception as exc:  # tkinter 미설치 또는 화면 없음
    raise unittest.SkipTest(f"tkinter 를 사용할 수 없음: {exc}")

from app import gui


class GuiTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        patcher = mock.patch.object(gui, "messagebox")
        self.box = patcher.start()
        self.addCleanup(patcher.stop)

        self.root = tk.Tk()
        self.alive = True
        self.root.bind("<Destroy>", self._on_destroy)
        self.addCleanup(self._dispose_root)
        self.app = gui.App(self.root)
        self.root.update()

    def _on_destroy(self, event):
        if event.widget is self.root:
            self.alive = False

    def _dispose_root(self):
        if self.alive:
            self.root.destroy()
        # 다음 테스트의 워커 스레드가 이 창의 Tk 객체를 수거하면 Tcl 이 중단된다
        self.root = self.app = None
        gc.collect()

    def pump(self, done, seconds=10):
        deadline = time.monotonic() + seconds
        while not done():
            self.assertLess(time.monotonic(), deadline, "시간 초과")
            self.root.update()
            time.sleep(0.01)

    def add(self, *names):
        for name in names:
            (self.dir / name).touch()
        return self.app._append_files([str(self.dir / n) for n in names])

    def start(self, excel):
        patcher = excel.install()
        patcher.start()
        self.addCleanup(patcher.stop)
        self.app._start_conversion()

    def assert_start_button_visible(self):
        button = self.app._start_btn
        self.assertTrue(button.winfo_ismapped())
        bottom = button.winfo_rooty() + button.winfo_height()
        self.assertLessEqual(bottom, self.root.winfo_rooty() + self.root.winfo_height())

    def test_start_button_is_visible(self):
        self.assert_start_button_visible()

    def test_start_button_stays_visible_in_a_short_window(self):
        self.root.minsize(1, 1)
        self.root.geometry("700x450")
        self.pump(lambda: self.root.winfo_height() == 450)
        self.assert_start_button_visible()

    def test_append_files_ignores_duplicates_and_other_types(self):
        self.assertEqual(self.add("a.xlsx", "note.txt"), 1)
        self.assertEqual(self.app._append_files([f"{self.dir}{os.sep}.{os.sep}a.xlsx"]), 0)

    def test_conversion_end_to_end(self):
        self.add("a.xlsx", "b.xls")
        self.start(FakeExcel())
        self.app._on_drop(types.SimpleNamespace(data=str(self.dir / "a.xlsx")))
        self.assertEqual(len(self.app._files), 2)
        self.pump(lambda: not self.app._converting)
        self.box.showinfo.assert_called_once()
        self.assertEqual(len(list(self.dir.glob("*.pdf"))), 2)
        self.assertEqual(str(self.app._start_btn["state"]), "normal")
        self.assertIn("a.xlsx → a.pdf", self.app._log.get("1.0", "end"))

    def test_excel_start_failure_is_not_reported_as_success(self):
        self.add("a.xlsx")
        self.start(FakeExcel(start_error="서버 실행 실패"))
        self.pump(lambda: not self.app._converting)
        self.box.showinfo.assert_not_called()
        self.assertIn("서버 실행 실패", self.box.showerror.call_args[0][1])

    def test_invalid_timeout_is_rejected(self):
        self.add("a.xlsx")
        self.app._timeout_var.set("abc")
        self.app._start_conversion()
        self.box.showwarning.assert_called_once()
        self.assertFalse(self.app._converting)

    def test_closing_during_conversion_cleans_up_excel(self):
        self.add("h.xlsx")
        excel = FakeExcel({"h.xlsx": Workbook(hang=True)})
        self.start(excel)
        self.pump(excel.hanging.is_set)
        self.app._on_close()
        self.assertTrue(self.alive)  # Excel 정리를 기다린다
        self.pump(lambda: not self.alive)
        self.assertTrue(excel.apps[0].exited.is_set())


if __name__ == "__main__":
    unittest.main()
