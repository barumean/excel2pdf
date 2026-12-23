import tempfile
import threading
import unittest
from pathlib import Path

from app.converter import (
    ConversionOptions,
    Converter,
    OverwritePolicy,
    SheetScope,
    collect_excel_files,
)
from tests.fake_excel import FakeExcel, Sheet, Workbook


class ConverterTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def convert(self, names, excel=None, **options):
        self.excel = excel or FakeExcel()
        finished = []
        with self.excel.install():
            Converter(
                [str(self.dir / n) for n in names],
                ConversionOptions(**options),
                on_finished=finished.append,
            ).run()
        self.assertEqual(len(finished), 1)
        self.assertTrue(all(a.exited.is_set() for a in self.excel.apps), "EXCEL.EXE 잔류")
        self.assertEqual(list(self.dir.rglob("~excel2pdf_*")), [], "임시 파일 잔류")
        return finished[0]

    def pdfs(self):
        return sorted(p.relative_to(self.dir).as_posix() for p in self.dir.rglob("*.pdf"))

    def convert_book(self, book, **options):
        result = self.convert(["a.xlsx"], FakeExcel({"a.xlsx": book}), **options).results[0]
        self.assertTrue(book.closed)
        pdf = self.dir / "a.pdf"
        return result, pdf.read_text() if pdf.exists() else None

    # ── 시트 선택 ──

    def test_all_sheets_go_into_one_pdf_in_order(self):
        book = Workbook(Sheet("A"), Sheet("차트", kind="chart"), Sheet("B"), Sheet("M", kind="macro"))
        result, content = self.convert_book(book)
        self.assertTrue(result.success, result.message)
        self.assertEqual(content, "A,차트,B")
        self.assertEqual(book.Sheets[0].PageSetup.FitToPagesWide, 1)

    def test_active_sheet_only_even_if_saved_with_group_selection(self):
        _, content = self.convert_book(
            Workbook(Sheet("A"), Sheet("B"), active=1), sheet_scope=SheetScope.ACTIVE
        )
        self.assertEqual(content, "B")

    def test_hidden_sheets(self):
        make = lambda: Workbook(Sheet("A"), Sheet("숨김", visible=0), Sheet("깊이숨김", visible=2))
        self.assertEqual(self.convert_book(make())[1], "A")
        self.assertEqual(
            self.convert_book(make(), skip_hidden_sheets=False)[1], "A,숨김,깊이숨김"
        )

    def test_blank_sheets_are_excluded_and_reported(self):
        result, content = self.convert_book(Workbook(Sheet("A"), Sheet("빈칸", value=None)))
        self.assertEqual(content, "A")
        self.assertIn("빈칸", result.message)

    def test_workbook_with_only_blank_sheets_fails(self):
        result, content = self.convert_book(Workbook(Sheet("빈칸", value=None)))
        self.assertFalse(result.success)
        self.assertIsNone(content)

    # ── 출력 파일 이름 ──

    def test_same_names_do_not_overwrite_each_other(self):
        out = self.dir / "out"
        progress = self.convert(
            ["x/r.xlsx", "y/r.xlsx", "r.xls", "r_1.xlsx"],
            output_same_folder=False, output_folder=str(out),
        )
        names = [Path(r.output_path).name for r in progress.results]
        self.assertEqual(names, ["r.pdf", "r_2.pdf", "r_3.pdf", "r_1.pdf"])
        self.assertEqual(len(self.pdfs()), 4)

    def test_rename_keeps_original_name_and_existing_files(self):
        for name in ("보고서_2010.pdf", "보고서_2010_1.pdf"):
            (self.dir / name).write_text("old")
        progress = self.convert(["보고서_2010.xlsx"], overwrite_policy=OverwritePolicy.RENAME)
        self.assertEqual(Path(progress.results[0].output_path).name, "보고서_2010_2.pdf")
        self.assertEqual((self.dir / "보고서_2010.pdf").read_text(), "old")

    def test_skip_is_stable_across_runs(self):
        names = ["a.xls", "a.xlsx"]
        self.convert(names, overwrite_policy=OverwritePolicy.SKIP)
        again = self.convert(names, overwrite_policy=OverwritePolicy.SKIP)
        self.assertTrue(all(r.skipped for r in again.results))
        self.assertEqual(self.pdfs(), ["a.pdf", "a_1.pdf"])

    def test_overwrite(self):
        (self.dir / "a.pdf").write_text("old")
        self.convert(["a.xlsx"])
        self.assertEqual((self.dir / "a.pdf").read_text(), "Sheet1")

    def test_failed_export_keeps_existing_pdf(self):
        (self.dir / "a.pdf").write_text("old")
        result, content = self.convert_book(Workbook(export_error="문서를 저장하지 못했습니다."))
        self.assertEqual((result.success, result.message), (False, "문서를 저장하지 못했습니다."))
        self.assertEqual(content, "old")

    # ── 오류와 중단 ──

    def test_password_file_fails_and_batch_continues(self):
        progress = self.convert(["p.xlsx", "b.xlsx"], FakeExcel({"p.xlsx": Workbook(password=True)}))
        self.assertEqual([r.success for r in progress.results], [False, True])
        self.assertIn("암호", progress.results[0].message)

    def test_hanging_file_times_out_and_excel_restarts(self):
        progress = self.convert(
            ["h.xlsx", "b.xlsx"], FakeExcel({"h.xlsx": Workbook(hang=True)}), timeout_seconds=0.2
        )
        self.assertEqual([r.success for r in progress.results], [False, True])
        self.assertIn("제한 시간", progress.results[0].message)
        self.assertEqual(len(self.excel.apps), 2)

    def test_excel_start_failure_is_reported(self):
        progress = self.convert(["a.xlsx"], FakeExcel(start_error="서버 실행 실패"))
        self.assertEqual(progress.error, "서버 실행 실패")
        self.assertEqual(progress.results, [])

    def test_stop_finishes_current_file_only(self):
        excel, finished = FakeExcel(), []
        with excel.install():
            converter = Converter(
                [str(self.dir / n) for n in ("a.xlsx", "b.xlsx")], ConversionOptions(),
                on_file_start=lambda p: converter.stop(), on_finished=finished.append,
            )
            # 첫 파일을 시작한 뒤 중지되도록 Excel 을 미리 띄워 둔다
            from app.converter import _ExcelSession
            converter._session = _ExcelSession()
            converter.run()
        self.assertTrue(finished[0].stopped)
        self.assertEqual(self.pdfs(), ["a.pdf"])

    def test_abort_kills_excel_while_a_file_is_open(self):
        excel, finished = FakeExcel({"h.xlsx": Workbook(hang=True)}), []
        with excel.install():
            converter = Converter(
                [str(self.dir / "h.xlsx"), str(self.dir / "b.xlsx")],
                ConversionOptions(), on_finished=finished.append,
            )
            worker = threading.Thread(target=converter.run)
            worker.start()
            self.assertTrue(excel.hanging.wait(5))
            converter.abort()
            worker.join(5)
        self.assertFalse(worker.is_alive())
        self.assertTrue(finished[0].stopped)
        self.assertEqual(len(excel.apps), 1)

    # ── 파일 수집 ──

    def test_collect_excel_files(self):
        (self.dir / "sub").mkdir()
        for name in ("a.xlsx", "B.XLS", "~$a.xlsx", "note.txt", "sub/c.xlsm"):
            (self.dir / name).touch()
        names = lambda recursive: {
            Path(f).name for f in collect_excel_files(str(self.dir), recursive)
        }
        self.assertEqual(names(False), {"a.xlsx", "B.XLS"})
        self.assertEqual(names(True), {"a.xlsx", "B.XLS", "c.xlsm"})


if __name__ == "__main__":
    unittest.main()
