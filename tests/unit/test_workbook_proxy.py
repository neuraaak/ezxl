# ///////////////////////////////////////////////////////////////
# EZXL - WorkbookProxy and SheetProxy lookup unit tests
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""Unit tests for how the COM proxies resolve their workbook and sheet.

The COM layer is replaced by doubles, so no Excel process is involved.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
import sys
import threading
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
    def __init__(self) -> None:
        self.calculate_calls = 0

    def Calculate(self) -> None:  # noqa: N802 - mirrors the COM method name
        self.calculate_calls += 1


class FakeWorkbook:
    def __init__(self, name: str, error_args: tuple[object, ...] = _MISS_ARGS) -> None:
        self.Name = name
        self.Sheets = FakeCollection({"Data": FakeSheet()}, error_args)
        self.save_calls = 0

    def Save(self) -> None:  # noqa: N802 - mirrors the COM method name
        self.save_calls += 1


class FakeApp:
    def __init__(self, error_args: tuple[object, ...] = _MISS_ARGS) -> None:
        self.Workbooks = FakeCollection({}, error_args)


class FakeExcelApp:
    """Stands in for ExcelApp: only what the proxies read from it."""

    def __init__(self, com: FakeApp) -> None:
        self._app = com
        self._thread_id = threading.get_ident()

    def _get_app(self) -> FakeApp:
        return self._app


def _workbook_proxy(app: FakeApp, name: str) -> Any:
    from ezxl.core._workbook import WorkbookProxy

    return WorkbookProxy(FakeExcelApp(app), name)  # type: ignore[arg-type]


# ///////////////////////////////////////////////////////////////
# TESTS — lookup misses versus lost sessions
# ///////////////////////////////////////////////////////////////


def test_should_raise_workbook_not_found_when_the_workbook_is_not_open() -> None:
    from ezxl.exceptions import WorkbookNotFoundError

    proxy = _workbook_proxy(FakeApp(_MISS_ARGS), "gone.xlsx")

    with pytest.raises(WorkbookNotFoundError):
        proxy.save()


def test_should_raise_session_lost_when_excel_disconnects_during_workbook_lookup() -> (
    None
):
    """Regression guard: a disconnect used to surface as WorkbookNotFoundError."""
    from ezxl.exceptions import ExcelSessionLostError

    proxy = _workbook_proxy(FakeApp(_DISCONNECTED_ARGS), "budget.xlsx")

    with pytest.raises(ExcelSessionLostError):
        proxy.save()


def test_should_raise_sheet_not_found_when_the_sheet_is_gone() -> None:
    from ezxl.core._sheet import SheetProxy
    from ezxl.exceptions import SheetNotFoundError

    com = FakeApp()
    com.Workbooks.items["budget.xlsx"] = FakeWorkbook("budget.xlsx")
    sheet = SheetProxy(_workbook_proxy(com, "budget.xlsx"), "Deleted")

    with pytest.raises(SheetNotFoundError):
        sheet.calculate()


def test_should_raise_session_lost_when_excel_disconnects_during_sheet_lookup() -> None:
    """Regression guard: a disconnect used to surface as SheetNotFoundError."""
    from ezxl.core._sheet import SheetProxy
    from ezxl.exceptions import ExcelSessionLostError

    com = FakeApp()
    com.Workbooks.items["budget.xlsx"] = FakeWorkbook(
        "budget.xlsx", error_args=_DISCONNECTED_ARGS
    )
    sheet = SheetProxy(_workbook_proxy(com, "budget.xlsx"), "Deleted")

    with pytest.raises(ExcelSessionLostError):
        sheet.calculate()
