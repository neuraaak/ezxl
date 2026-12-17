# ///////////////////////////////////////////////////////////////
# EZXL - WorkbookProxy and SheetProxy lookup unit tests
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""Unit tests for how the COM proxies bind to their workbook and sheet.

The COM layer is replaced by doubles, so no Excel process is involved.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
import gc
import sys
import threading
import weakref
from typing import Any

# Third-party imports
import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="core imports pywintypes (Windows-only)"
)

# ///////////////////////////////////////////////////////////////
# DOUBLES
# ///////////////////////////////////////////////////////////////

# DISP_E_EXCEPTION carrying DISP_E_BADINDEX, as Excel reports a missing key.
_MISS_ARGS = (-2147352567, "Exception occurred.", (0, None, None, None, 0, -2147352565))
# RPC_E_DISCONNECTED, as pywin32 reports a dead Excel.
_DISCONNECTED_ARGS = (-2147417848, "The object invoked has disconnected", None)


def _com_error(args: tuple[object, ...]) -> BaseException:
    import pywintypes

    return pywintypes.com_error(*args, None)


class FakeCollection:
    """A COM collection that raises a chosen error for unknown keys."""

    def __init__(self, items: dict[str, Any], error_args: tuple[object, ...]) -> None:
        self.items = items
        self.error_args = error_args

    def __call__(self, key: str) -> Any:
        if key in self.items:
            return self.items[key]
        raise _com_error(self.error_args)


class FakeSheet:
    def __init__(self, name: str = "Data") -> None:
        self.Name = name
        self.calculate_calls = 0

    def Calculate(self) -> None:  # noqa: N802 - mirrors the COM method name
        self.calculate_calls += 1


class FakeWorkbook:
    """A COM Workbook. Once ``closed``, every access reports a disconnect."""

    def __init__(self, name: str, error_args: tuple[object, ...] = _MISS_ARGS) -> None:
        self._name = name
        self.closed = False
        self.Sheets = FakeCollection({"Data": FakeSheet()}, error_args)
        self.save_calls = 0
        self.close_calls = 0

    @property
    def Name(self) -> str:  # noqa: N802 - mirrors the COM property name
        if self.closed:
            raise _com_error(_DISCONNECTED_ARGS)
        return self._name

    def Save(self) -> None:  # noqa: N802 - mirrors the COM method name
        if self.closed:
            raise _com_error(_DISCONNECTED_ARGS)
        self.save_calls += 1

    def Close(self, SaveChanges: bool = False) -> None:  # noqa: N802, N803, ARG002
        self.close_calls += 1
        self.closed = True


class FakeWorkbooks(FakeCollection):
    def __init__(self) -> None:
        super().__init__({}, _MISS_ARGS)
        self.dead = False

    @property
    def Count(self) -> int:  # noqa: N802 - mirrors the COM property name
        if self.dead:
            raise _com_error(_DISCONNECTED_ARGS)
        return len(self.items)


class FakeApp:
    def __init__(self) -> None:
        self.Workbooks = FakeWorkbooks()

    def open(self, wb: FakeWorkbook) -> FakeWorkbook:
        self.Workbooks.items[wb.Name] = wb
        return wb


class FakeExcelApp:
    """Stands in for ExcelApp: only what the proxies read from it."""

    def __init__(self, com: FakeApp) -> None:
        self._app: FakeApp | None = com
        self._thread_id = threading.get_ident()

    def _get_app(self) -> FakeApp | None:
        return self._app


def _workbook_proxy(app: FakeExcelApp, wb: FakeWorkbook) -> Any:
    from ezxl.core._workbook import WorkbookProxy

    return WorkbookProxy(app, wb)  # type: ignore[arg-type]


def _session(wb: FakeWorkbook) -> tuple[FakeApp, FakeExcelApp, Any]:
    com = FakeApp()
    app = FakeExcelApp(com)
    return com, app, _workbook_proxy(app, com.open(wb))


# ///////////////////////////////////////////////////////////////
# TESTS — binding to the original workbook
# ///////////////////////////////////////////////////////////////


def test_should_not_touch_a_same_name_replacement_when_the_original_was_closed() -> (
    None
):
    """Regression guard: the proxy re-resolved by name on every call, so after
    the original closed it sent save and close to a newer same-name workbook.
    """
    from ezxl.exceptions import WorkbookNotFoundError

    original = FakeWorkbook("budget.xlsx")
    com, _app, proxy = _session(original)
    original.closed = True  # closed outside the proxy, e.g. by the user
    replacement = com.open(FakeWorkbook("budget.xlsx"))

    with pytest.raises(WorkbookNotFoundError):
        proxy.save()
    with pytest.raises(WorkbookNotFoundError):
        proxy.close()

    assert replacement.save_calls == 0
    assert replacement.close_calls == 0


def test_should_invalidate_the_proxy_when_it_closes_the_workbook() -> None:
    from ezxl.exceptions import WorkbookNotFoundError

    original = FakeWorkbook("budget.xlsx")
    com, _app, proxy = _session(original)
    proxy.close()
    replacement = com.open(FakeWorkbook("budget.xlsx"))

    with pytest.raises(WorkbookNotFoundError, match="has been closed"):
        proxy.save()
    assert original.close_calls == 1
    assert replacement.save_calls == 0


@pytest.mark.parametrize(
    "invalidation", ["close", "external_close", "detach", "replace"]
)
def test_should_release_the_application_when_the_proxy_is_invalidated(
    invalidation: str,
) -> None:
    from ezxl.exceptions import ExcelSessionLostError, WorkbookNotFoundError

    original = FakeWorkbook("budget.xlsx")
    com, app, proxy = _session(original)
    application_ref = weakref.ref(com)

    if invalidation == "close":
        proxy.close()
    elif invalidation == "external_close":
        original.closed = True
        with pytest.raises(WorkbookNotFoundError):
            proxy.save()
    else:
        app._app = FakeApp() if invalidation == "replace" else None
        with pytest.raises(ExcelSessionLostError):
            proxy.save()

    app._app = None
    del com
    gc.collect()

    assert application_ref() is None
    with pytest.raises(WorkbookNotFoundError, match="has been closed"):
        proxy.save()


@pytest.mark.parametrize("disconnected", [False, True])
def test_should_preserve_the_proxy_and_diagnostic_when_close_fails(
    monkeypatch: pytest.MonkeyPatch, disconnected: bool
) -> None:
    from ezxl.exceptions import COMOperationError, ExcelSessionLostError

    original = FakeWorkbook("budget.xlsx")
    com, _app, proxy = _session(original)
    error = _com_error(_DISCONNECTED_ARGS if disconnected else _MISS_ARGS)

    def fail_close(SaveChanges: bool = False) -> None:  # noqa: N803, ARG001
        raise error

    with monkeypatch.context() as patch:
        patch.setattr(original, "Close", fail_close)
        expected = ExcelSessionLostError if disconnected else COMOperationError
        with pytest.raises(expected) as raised:
            proxy.close()

    assert raised.value.__cause__ is error
    assert proxy._wb is original
    assert proxy._session is com
    assert not original.closed
    proxy.close()
    assert original.close_calls == 1


def test_should_preserve_the_proxy_when_close_is_called_from_another_thread() -> None:
    from ezxl.exceptions import ExcelThreadViolationError

    original = FakeWorkbook("budget.xlsx")
    com, app, proxy = _session(original)
    app._thread_id = -1

    with pytest.raises(ExcelThreadViolationError):
        proxy.close()

    assert original.close_calls == 0
    assert proxy._wb is original
    assert proxy._session is com


def test_should_invalidate_the_proxy_when_its_excel_session_ends() -> None:
    from ezxl.exceptions import ExcelSessionLostError

    original = FakeWorkbook("budget.xlsx")
    _com, app, proxy = _session(original)
    app._app = FakeApp()  # quit, then a new session on the same ExcelApp

    with pytest.raises(ExcelSessionLostError):
        proxy.save()
    assert original.save_calls == 0


def test_should_raise_session_lost_when_excel_itself_is_gone() -> None:
    """A dead Excel disconnects the workbook too, but it is not "closed"."""
    from ezxl.exceptions import ExcelSessionLostError

    original = FakeWorkbook("budget.xlsx")
    com, _app, proxy = _session(original)
    original.closed = True
    com.Workbooks.dead = True

    with pytest.raises(ExcelSessionLostError):
        proxy.save()


def test_should_follow_the_workbook_through_a_save_as() -> None:
    original = FakeWorkbook("budget.xlsx")
    _com, _app, proxy = _session(original)
    original._name = "budget_2027.xlsx"  # renamed by a Save As in Excel

    proxy.save()

    assert proxy.name == "budget_2027.xlsx"
    assert original.save_calls == 1


# ///////////////////////////////////////////////////////////////
# TESTS — sheet lookup misses versus lost sessions
# ///////////////////////////////////////////////////////////////


def test_should_raise_sheet_not_found_when_the_sheet_is_gone() -> None:
    from ezxl.core._sheet import SheetProxy
    from ezxl.exceptions import SheetNotFoundError

    _com, _app, proxy = _session(FakeWorkbook("budget.xlsx"))
    sheet = SheetProxy(proxy, "Deleted")

    with pytest.raises(SheetNotFoundError):
        sheet.calculate()


def test_should_raise_session_lost_when_excel_disconnects_during_sheet_lookup() -> None:
    """Regression guard: a disconnect used to surface as SheetNotFoundError."""
    from ezxl.core._sheet import SheetProxy
    from ezxl.exceptions import ExcelSessionLostError

    _com, _app, proxy = _session(
        FakeWorkbook("budget.xlsx", error_args=_DISCONNECTED_ARGS)
    )
    sheet = SheetProxy(proxy, "Deleted")

    with pytest.raises(ExcelSessionLostError):
        sheet.calculate()


def test_should_resolve_the_sheet_when_it_exists() -> None:
    from ezxl.core._sheet import SheetProxy

    wb = FakeWorkbook("budget.xlsx")
    _com, _app, proxy = _session(wb)

    SheetProxy(proxy, "Data").calculate()

    assert wb.Sheets.items["Data"].calculate_calls == 1


class CountingSheets(FakeCollection):
    """Model Excel's case-insensitive keys and record collection accesses."""

    def __init__(self, error_args: tuple[object, ...] = _MISS_ARGS) -> None:
        super().__init__(
            {f"Sheet{i}": FakeSheet(f"Sheet{i}") for i in range(200)}, error_args
        )
        self.calls: list[str | int] = []
        self.count_reads = 0

    @property
    def Count(self) -> int:  # noqa: N802
        self.count_reads += 1
        return len(self.items)

    def __call__(self, key: str | int) -> Any:
        self.calls.append(key)
        if isinstance(key, int):
            return list(self.items.values())[key - 1]
        for name, sheet in self.items.items():
            if name.casefold() == key.casefold():
                return sheet
        raise _com_error(self.error_args)


def test_should_resolve_a_named_sheet_without_enumerating_tabs() -> None:
    wb = FakeWorkbook("budget.xlsx")
    sheets = CountingSheets()
    wb.Sheets = sheets
    _com, _app, proxy = _session(wb)

    sheet = proxy.sheet("Sheet199")

    assert sheet._name == "Sheet199"
    assert sheets.calls == ["Sheet199"]
    assert sheets.count_reads == 0


@pytest.mark.parametrize("name", ["Absent", "sheet199"])
def test_should_enumerate_once_for_missing_or_wrong_case_sheet(name: str) -> None:
    from ezxl.exceptions import SheetNotFoundError

    wb = FakeWorkbook("budget.xlsx")
    sheets = CountingSheets()
    wb.Sheets = sheets
    _com, _app, proxy = _session(wb)

    with pytest.raises(SheetNotFoundError, match="Available sheets") as raised:
        proxy.sheet(name)

    assert "Sheet199" in str(raised.value)
    assert sheets.calls == [name, *range(1, 201)]
    assert sheets.count_reads == 1


@pytest.mark.parametrize(
    ("error_args", "exception_name"),
    [
        (_DISCONNECTED_ARGS, "ExcelSessionLostError"),
        ((-2147418111, "Busy", None), "COMOperationError"),
    ],
)
def test_should_preserve_com_failures_without_enumerating_for_diagnostics(
    error_args: tuple[object, ...], exception_name: str
) -> None:
    from ezxl import exceptions

    wb = FakeWorkbook("budget.xlsx")
    sheets = CountingSheets(error_args)
    wb.Sheets = sheets
    _com, _app, proxy = _session(wb)

    with pytest.raises(getattr(exceptions, exception_name)):
        proxy.sheet("Absent")

    assert sheets.calls == ["Absent"]
    assert sheets.count_reads == 0
