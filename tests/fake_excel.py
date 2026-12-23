"""Excel 과 pywin32 없이 변환 로직을 돌려보기 위한 가짜 COM 객체."""

import sys
import threading
import types
from pathlib import Path
from unittest import mock


class ComError(Exception):
    def __init__(self, text):
        super().__init__(-2147352567, "예외가 발생했습니다.", None, None)
        self.excepinfo = (0, "Microsoft Excel", text, None, 0, -2146827284)


class Sheet:
    def __init__(self, name, kind="worksheet", visible=-1, value="x"):
        self.Name = name
        self.kind = kind
        self.Visible = visible
        self.PageSetup = types.SimpleNamespace()
        self.UsedRange = types.SimpleNamespace(Count=1, Value=value)
        self.Shapes = types.SimpleNamespace(Count=0)
        self.book = None

    def Select(self, Replace=True):
        if self.Visible != -1:
            raise ComError("Select 메서드 오류")
        if Replace:
            self.book.selected = []
        self.book.selected.append(self)

    def ExportAsFixedFormat(self, Type, Filename, *args):
        Path(Filename).write_text(",".join(s.Name for s in self.book.selected))
        if self.book.export_error:
            raise ComError(self.book.export_error)


class Workbook:
    def __init__(self, *sheets, active=0, password=False, hang=False, export_error=""):
        self.Sheets = list(sheets) or [Sheet("Sheet1")]
        self.ActiveSheet = self.Sheets[active]
        self.selected = list(self.Sheets)  # 그룹 선택된 채 저장된 파일을 흉내 낸다
        self.password, self.hang, self.export_error = password, hang, export_error
        self.closed = False
        for sheet in self.Sheets:
            sheet.book = self

    Worksheets = property(lambda s: [x for x in s.Sheets if x.kind == "worksheet"])
    Charts = property(lambda s: [x for x in s.Sheets if x.kind == "chart"])

    def Activate(self):
        pass

    def Close(self, SaveChanges):
        self.closed = True


class FakeExcel:
    """books: {파일 이름: Workbook}. 없는 이름은 기본 통합 문서로 열린다."""

    def __init__(self, books=None, start_error=None):
        self.books = books or {}
        self.start_error = start_error
        self.apps = []
        self.hanging = threading.Event()

    def dispatch(self, progid):
        if self.start_error:
            raise ComError(self.start_error)
        app = _App(self)
        self.apps.append(app)
        return app

    def install(self):
        """pywin32 모듈을 가짜로 바꾸는 patch 를 돌려준다."""
        def module(name, **attrs):
            mod = types.ModuleType(name)
            mod.__dict__.update(attrs)
            return mod

        client = module("win32com.client", DispatchEx=self.dispatch)
        by_pid = lambda pid: self.apps[pid]
        return mock.patch.dict(sys.modules, {
            "pythoncom": module("pythoncom", CoInitialize=lambda: None, CoUninitialize=lambda: None),
            "win32com": module("win32com", client=client),
            "win32com.client": client,
            "win32con": module("win32con", PROCESS_TERMINATE=1, SYNCHRONIZE=0x100000),
            "win32api": module("win32api", OpenProcess=lambda access, inherit, pid: by_pid(pid)),
            "win32process": module(
                "win32process",
                GetWindowThreadProcessId=lambda hwnd: (0, hwnd),
                TerminateProcess=lambda process, code: process.exited.set(),
            ),
            "win32event": module(
                "win32event", WAIT_TIMEOUT=258,
                WaitForSingleObject=lambda process, ms: 0 if process.exited.is_set() else 258,
            ),
        })


class _App:
    def __init__(self, fake):
        self.fake = fake
        self.pid = len(fake.apps)
        self.exited = threading.Event()
        self.opened = []
        self.Workbooks = self

    @property
    def Hwnd(self):
        self._check()
        return self.pid

    def _check(self):
        if self.exited.is_set():
            raise ComError("RPC 서버를 사용할 수 없습니다.")

    def Open(self, path, UpdateLinks, ReadOnly, Password, IgnoreReadOnlyRecommended):
        self._check()
        assert self.AutomationSecurity == 3, "매크로가 차단되지 않았다"
        self.opened.append(path)
        book = self.fake.books.get(Path(path).name) or Workbook()
        if book.password:
            assert Password, "암호를 넘기지 않으면 입력창이 떠서 멈춘다"
            raise ComError("입력한 암호가 잘못되었습니다.")
        if book.hang:
            self.fake.hanging.set()
            assert self.exited.wait(10), "강제 종료되지 않았다"
            self._check()
        return book

    def Quit(self):
        self._check()
        self.exited.set()
