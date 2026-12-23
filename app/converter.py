"""
Excel → PDF 변환 핵심 로직.
win32com.client 을 통해 Excel COM 객체를 제어한다.
UI 스레드와 분리되어 별도 스레드에서 실행된다.
"""

import copy
import gc
import os
import threading
import time
import uuid
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Callable, List, Optional

EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb"}

# Excel / Office 상수
XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0
XL_SHEET_VISIBLE = -1
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

# 암호가 없는 파일에서는 무시되고, 암호가 걸린 파일에서는 (보이지 않는) 암호
# 입력창 대신 즉시 오류가 나게 한다.
DUMMY_PASSWORD = "~no-pw~"

QUIT_TIMEOUT_SECONDS = 10


class SheetScope(Enum):
    ALL = "all"        # 모든 시트
    ACTIVE = "active"  # 파일을 저장할 때 활성화되어 있던 시트만


class OverwritePolicy(Enum):
    OVERWRITE = "overwrite"   # 기존 PDF 덮어쓰기
    SKIP = "skip"             # 기존 PDF 건너뛰기
    RENAME = "rename"         # 이름 뒤에 _1, _2 ... 붙이기


@dataclass
class ConversionOptions:
    sheet_scope: SheetScope = SheetScope.ALL
    fit_to_page: bool = True           # 열 너비를 한 페이지에 맞춤
    output_same_folder: bool = True    # 원본 파일과 같은 폴더에 저장
    output_folder: str = ""            # output_same_folder=False 일 때 사용
    skip_hidden_sheets: bool = True
    overwrite_policy: OverwritePolicy = OverwritePolicy.OVERWRITE
    timeout_seconds: float = 180       # 파일 1개당 제한 시간


@dataclass
class ConversionResult:
    path: str
    success: bool
    message: str = ""        # 실패 사유, 또는 성공했지만 알려야 할 내용
    duration: float = 0.0
    skipped: bool = False
    output_path: str = ""


@dataclass
class ConversionProgress:
    total: int = 0
    done: int = 0
    current_file: str = ""
    results: List[ConversionResult] = field(default_factory=list)
    stopped: bool = False    # 사용자가 중지해 남은 파일이 있음
    error: str = ""          # Excel 시작 실패 등 작업 전체를 멈춘 오류

    @property
    def percent(self) -> float:
        return (self.done / self.total * 100) if self.total else 0.0


class _ExcelSession:
    """이 프로그램 전용 Excel 프로세스 하나. 응답이 없으면 강제 종료할 수 있다."""

    def __init__(self):
        import win32api
        import win32com.client
        import win32con
        import win32process

        self._killed = False
        self._process = None
        self.app = win32com.client.DispatchEx("Excel.Application")
        try:
            _, pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)
            self._process = win32api.OpenProcess(
                win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE, False, pid
            )
            self.app.Visible = False
            self.app.DisplayAlerts = False
            self.app.AskToUpdateLinks = False
            self.app.EnableEvents = False
            # 자동화로 연 파일은 기본적으로 매크로가 허용되므로 명시적으로 막는다
            self.app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            self.close()
            raise

    def is_alive(self) -> bool:
        if self._killed:
            return False
        try:
            self.app.Hwnd
            return True
        except Exception:
            return False

    def kill(self):
        """Excel 을 강제 종료한다. 다른 스레드에서 호출해도 된다."""
        self._killed = True
        if self._process is None:
            return
        try:
            import win32process
            win32process.TerminateProcess(self._process, 1)
        except Exception:
            pass  # 이미 종료된 프로세스

    def close(self):
        """정상 종료를 시도하고, 그래도 남아 있으면 강제 종료한다."""
        timer = threading.Timer(QUIT_TIMEOUT_SECONDS, self.kill)
        timer.daemon = True
        timer.start()
        try:
            self.app.Quit()
        except Exception:
            pass
        finally:
            timer.cancel()
        # COM 참조가 남아 있으면 Quit 후에도 EXCEL.EXE 가 종료되지 않는다
        self.app = None
        gc.collect()

        if self._process is not None:
            import win32event
            waited = win32event.WaitForSingleObject(
                self._process, QUIT_TIMEOUT_SECONDS * 1000
            )
            if waited == win32event.WAIT_TIMEOUT:
                self.kill()


class Converter:
    """
    엑셀 파일을 PDF 로 변환하는 워커.
    run() 을 별도 스레드에서 호출한다.

    콜백에는 모두 ConversionProgress 의 스냅샷 복사본이 전달된다.
        on_file_start - 파일 1개 변환 시작 시
        on_progress   - 파일 1개 처리 완료 시 (results[-1] 이 그 결과)
        on_finished   - 전체 종료 시. 오류나 중지로 끝나도 반드시 한 번 호출된다.
    """

    def __init__(
        self,
        files: List[str],
        options: ConversionOptions,
        on_progress: Optional[Callable] = None,
        on_finished: Optional[Callable] = None,
        on_file_start: Optional[Callable] = None,
    ):
        self._files = files
        self._options = options
        self._on_progress = on_progress
        self._on_finished = on_finished
        self._on_file_start = on_file_start
        self._stop_event = threading.Event()
        self._session: Optional[_ExcelSession] = None
        self._progress = ConversionProgress(total=len(files))
        self._reserved: set = set()  # 이번 작업에서 이미 배정한 PDF 경로

    def stop(self):
        """현재 파일까지만 처리하고 멈춘다."""
        self._stop_event.set()

    def abort(self):
        """처리 중인 파일도 포기하고 Excel 을 즉시 종료한다."""
        self._stop_event.set()
        session = self._session
        if session is not None:
            session.kill()

    # ------------------------------------------------------------------
    # Public entry point
    # ------------------------------------------------------------------

    def run(self):
        """
        별도 스레드 진입점.
        Windows COM은 스레드마다 CoInitialize/CoUninitialize 가 필요하다.
        """
        com_initialized = False
        try:
            import pythoncom
            pythoncom.CoInitialize()
            com_initialized = True
            self._run_batch()
        except Exception as exc:
            self._progress.error = _describe_error(exc)
        finally:
            try:
                self._close_session()
                if com_initialized:
                    pythoncom.CoUninitialize()
            finally:
                self._progress.stopped = (
                    self._stop_event.is_set()
                    and self._progress.done < self._progress.total
                )
                self._emit(self._on_finished)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _emit(self, callback: Optional[Callable]):
        if callback:
            # UI 스레드가 읽는 동안 워커가 값을 바꾸지 않도록 복사본을 전달한다
            snapshot = copy.copy(self._progress)
            snapshot.results = list(self._progress.results)
            callback(snapshot)

    def _run_batch(self):
        targets = self._assign_targets()
        for file_path, target in zip(self._files, targets):
            if self._stop_event.is_set():
                return
            self._progress.current_file = file_path
            self._emit(self._on_file_start)

            # 시간 초과로 종료했거나 Excel 이 스스로 죽었으면 새로 띄운다
            if self._session is not None and not self._session.is_alive():
                self._close_session()
            if self._session is None:
                self._session = _ExcelSession()
                if self._stop_event.is_set():
                    return

            result = self._convert_file(self._session, file_path, target)
            self._progress.done += 1
            self._progress.results.append(result)
            self._emit(self._on_progress)

    def _close_session(self):
        session, self._session = self._session, None
        if session is not None:
            session.close()

    # ── 출력 경로 ──────────────────────────────────────────────────

    def _assign_targets(self) -> List[Path]:
        """
        파일마다 서로 다른 PDF 경로를 배정한다.
        a.xls 와 a.xlsx, 또는 다른 폴더의 같은 이름 파일이 한 PDF 를 덮어쓰지
        않도록 먼저 온 파일이 원래 이름을 갖고 나머지는 번호를 붙인다.
        """
        natural = []
        for file_path in self._files:
            src = Path(os.path.abspath(file_path))
            folder = (
                src.parent if self._options.output_same_folder
                else Path(os.path.abspath(self._options.output_folder))
            )
            natural.append(folder / (src.stem + ".pdf"))

        targets: List[Optional[Path]] = []
        for path in natural:
            free = self._key(path) not in self._reserved
            if free:
                self._reserved.add(self._key(path))
            targets.append(path if free else None)
        return [
            target or self._reserve_numbered(path)
            for target, path in zip(targets, natural)
        ]

    def _reserve_numbered(self, path: Path, avoid_existing: bool = False) -> Path:
        """이름 뒤에 _1, _2 ... 를 붙여 아직 배정되지 않은 경로를 확보한다."""
        number = 1
        while True:
            candidate = path.with_name(f"{path.stem}_{number}.pdf")
            if self._key(candidate) not in self._reserved and not (
                avoid_existing and candidate.exists()
            ):
                self._reserved.add(self._key(candidate))
                return candidate
            number += 1

    @staticmethod
    def _key(path: Path) -> str:
        return os.path.normcase(str(path))

    # ── 파일 1개 변환 ──────────────────────────────────────────────

    def _convert_file(
        self, session: _ExcelSession, file_path: str, target: Path
    ) -> ConversionResult:
        t0 = time.monotonic()
        timed_out = threading.Event()

        def on_timeout():
            timed_out.set()
            session.kill()

        timer = threading.Timer(self._options.timeout_seconds, on_timeout)
        timer.daemon = True
        result = ConversionResult(path=file_path, success=False)
        try:
            if target.exists():
                if self._options.overwrite_policy == OverwritePolicy.SKIP:
                    result.success = result.skipped = True
                    result.message = "기존 PDF 존재 — 건너뜀"
                    result.output_path = str(target)
                    return result
                if self._options.overwrite_policy == OverwritePolicy.RENAME:
                    target = self._reserve_numbered(target, avoid_existing=True)

            target.parent.mkdir(parents=True, exist_ok=True)
            timer.start()
            result.message = self._export(session.app, os.path.abspath(file_path), target)
            result.output_path = str(target)
            result.success = True
        except Exception as exc:
            if timed_out.is_set():
                result.message = (
                    f"제한 시간({self._options.timeout_seconds:g}초) 초과 — "
                    "응답이 없어 건너뜀"
                )
            else:
                result.message = _describe_error(exc)
        finally:
            timer.cancel()
            result.duration = time.monotonic() - t0
        return result

    def _export(self, app, src: str, target: Path) -> str:
        """
        src 를 target 으로 내보내고 사용자에게 알릴 내용을 돌려준다.
        도중에 실패해도 기존 PDF 가 망가지거나 불완전한 PDF 가 남지 않도록
        임시 파일로 내보낸 뒤 교체한다.
        """
        temp = target.with_name(f"~excel2pdf_{uuid.uuid4().hex}.pdf")
        try:
            wb = app.Workbooks.Open(
                src,
                UpdateLinks=0,
                ReadOnly=True,
                Password=DUMMY_PASSWORD,
                IgnoreReadOnlyRecommended=True,
            )
            try:
                notes = self._select_sheets(wb)
                # 여러 시트가 선택된 상태에서는 선택된 시트 전체가 한 PDF 로 출력된다
                wb.ActiveSheet.ExportAsFixedFormat(
                    XL_TYPE_PDF, str(temp), XL_QUALITY_STANDARD, True, False
                )
            finally:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            try:
                os.replace(temp, target)
            except PermissionError:
                raise RuntimeError(
                    f"{target.name} 에 저장할 수 없습니다. "
                    "다른 프로그램에서 열려 있는지 확인해 주세요."
                )
            return ", ".join(notes)
        finally:
            _remove_quietly(temp)

    def _select_sheets(self, wb) -> List[str]:
        """내보낼 시트를 준비해 함께 선택하고, 사용자에게 알릴 내용을 돌려준다."""
        # Sheets 에는 매크로 시트 등도 섞여 있어 종류를 이름으로 구분한다
        worksheets = {sh.Name for sh in wb.Worksheets}
        printable = worksheets | {sh.Name for sh in wb.Charts}
        only_active = self._options.sheet_scope == SheetScope.ACTIVE

        selected, blank, unfitted = [], [], []
        for sh in [wb.ActiveSheet] if only_active else list(wb.Sheets):
            name = sh.Name
            if name not in printable:
                continue
            hidden = sh.Visible != XL_SHEET_VISIBLE
            if hidden and self._options.skip_hidden_sheets:
                continue
            if name in worksheets and _is_blank(sh):
                blank.append(name)
                continue
            if hidden:
                sh.Visible = XL_SHEET_VISIBLE  # 숨겨진 시트는 선택할 수 없다
            if name in worksheets and self._options.fit_to_page:
                if not _fit_columns_to_page(sh):
                    unfitted.append(name)
            selected.append(sh)

        if not selected:
            raise RuntimeError("변환할 내용이 있는 시트가 없습니다.")

        wb.Activate()
        for index, sh in enumerate(selected):
            sh.Select(index == 0)  # 첫 시트는 기존 선택을 대체, 나머지는 추가

        notes = []
        if blank:
            notes.append("빈 시트 제외: " + ", ".join(blank))
        if unfitted:
            notes.append("페이지 맞춤 적용 실패: " + ", ".join(unfitted))
        return notes


# ------------------------------------------------------------------
# 유틸
# ------------------------------------------------------------------

def _is_blank(sheet) -> bool:
    try:
        used = sheet.UsedRange
        return used.Count == 1 and used.Value is None and sheet.Shapes.Count == 0
    except Exception:
        return False  # 판단할 수 없으면 내보내기를 시도한다


def _fit_columns_to_page(sheet) -> bool:
    try:
        ps = sheet.PageSetup
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = False  # 세로는 제한 없음
        return True
    except Exception:
        return False


def _remove_quietly(path: Path):
    # 강제 종료 직후에는 Excel 이 잡고 있던 파일이 잠깐 잠겨 있을 수 있다
    for _ in range(10):
        try:
            path.unlink(missing_ok=True)
            return
        except OSError:
            time.sleep(0.2)


def _describe_error(exc: Exception) -> str:
    """COM 오류는 Excel 이 준 설명만 꺼내고, 그 외에는 예외 메시지를 쓴다."""
    info = getattr(exc, "excepinfo", None)
    if info and len(info) > 2 and info[2]:
        return str(info[2]).strip()
    return str(exc) or type(exc).__name__


def collect_excel_files(folder: str, recursive: bool) -> List[str]:
    """folder 안에서 엑셀 파일 목록을 수집한다."""
    result = []
    folder_path = Path(folder)
    files = folder_path.rglob("*") if recursive else folder_path.glob("*")
    for p in sorted(files):
        if p.is_file() and p.suffix.lower() in EXCEL_EXTENSIONS:
            if not p.name.startswith("~$"):  # 열려 있는 임시 파일 제외
                result.append(str(p))
    return result


def is_excel_installed() -> bool:
    """Excel 이 COM 서버로 등록되어 있는지 확인한다 (Excel 을 실행하지 않는다)."""
    try:
        import pywintypes
        pywintypes.IID("Excel.Application")
        return True
    except Exception:
        return False
