# ///////////////////////////////////////////////////////////////
# _excel_app - ExcelApp COM lifecycle manager
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""
ExcelApp — entry point for all COM automation sessions.

Manages the full COM lifecycle of an Excel Application object: dispatch
(create a new Excel instance) or attach (bind to an already-running one).
Implements the context manager protocol for deterministic cleanup.

All COM calls are guarded by thread-identity assertions and wrapped via
``_com_utils.wrap_com_error`` so that ``pywintypes.com_error`` never
escapes this module.

Threading note:
    Excel COM operates under the Single-Threaded Apartment (STA) model.
    ``ExcelApp`` is NOT thread-safe. Create one instance per thread, and
    never share an instance across threads. The thread identity is recorded
    at construction time and enforced on every COM call.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
import threading
from pathlib import Path
from typing import TYPE_CHECKING, Any, Literal

# Third-party imports
import win32com.client as win32
from ezplog.lib_mode import get_logger, get_printer

# Local imports
from ..exceptions import ExcelNotAvailableError
from ..utils._com_utils import assert_main_thread, wait_until_ready, wrap_com_error

if TYPE_CHECKING:
    from ._workbook import WorkbookProxy

# ///////////////////////////////////////////////////////////////
# CONSTANTS
# ///////////////////////////////////////////////////////////////

logger = get_logger(__name__)
printer = get_printer()

# ///////////////////////////////////////////////////////////////
# CLASSES
# ///////////////////////////////////////////////////////////////


class ExcelApp:
    """COM automation session for a single Excel Application instance.

    Provides a unified interface for opening, navigating, and controlling
    Excel via COM, regardless of whether the Application object was
    dispatched (new process) or attached (existing process).

    Threading:
        This class is **not thread-safe**. Excel COM uses the STA model.
        All method calls must originate from the thread that constructed
        the instance. Calls from other threads raise
        ``ExcelThreadViolationError`` immediately.

    Lifecycle
    ---------
    Two usage patterns are supported:

    **Context manager** (recommended for short, bounded sessions) — cleanup
    is automatic on exit::

        with ExcelApp(mode="dispatch", visible=False) as xl:
            wb = xl.open("C:/reports/budget.xlsx")
            wb.save()
        # Excel quit automatically

    **Manual lifecycle** (long-running sessions, e.g. consumer libraries) —
    call :meth:`quit` explicitly when done.  On an attached instance
    ``quit`` is a no-op beyond releasing the reference; Excel keeps
    running::

        xl = ExcelApp(mode="attach")
        wb = xl.open("C:/reports/budget.xlsx")
        # ... many operations spread across multiple calls ...
        xl.quit()   # releases only — the user's Excel stays running

    **Attach or create** — use ``mode="auto"`` to drive the Excel the user
    already has open, and start a private one only when none is::

        with ExcelApp(mode="auto") as xl:
            wb = xl.workbook()      # the user's active workbook, if any
        # Excel is quit only if this session started it

    The COM object is resolved **lazily** on the first public method call;
    constructing an ``ExcelApp`` instance does not connect to COM.

    Args:
        mode: ``"dispatch"`` to start a private Excel instance,
            ``"attach"`` to bind to an already-running one, or ``"auto"``
            to attach when Excel is running and start a private instance
            otherwise.
        visible: Whether to make the Excel window visible. Applies only to
            an instance this session starts; an attached window is never
            shown or hidden, since it belongs to the user.

    Raises:
        ExcelNotAvailableError: If ``mode="attach"`` and no Excel instance
            is currently running, or if the COM object cannot be obtained.

    Ownership:
        Excel is quit on context-manager exit only when this session
        started it. In ``attach`` mode — and in ``auto`` mode when an
        existing instance was found — exiting merely releases the Python
        reference and leaves Excel, and the user's unsaved work, alone.
    """

    # ///////////////////////////////////////////////////////////////
    # INIT
    # ///////////////////////////////////////////////////////////////

    def __init__(
        self,
        mode: Literal["dispatch", "attach", "auto"] = "dispatch",
        visible: bool = True,
    ) -> None:
        self._mode: Literal["dispatch", "attach", "auto"] = mode
        self._visible: bool = visible
        # COM object resolved lazily on first access via _get_app().
        self._app: Any = None
        # True only when this session started the Excel process, which is
        # what decides whether __exit__ is allowed to quit it.
        self._owns_app: bool = False
        # Record the creating thread — enforced on every COM call.
        self._thread_id: int = threading.get_ident()
        logger.debug(
            "ExcelApp created (mode=%s, visible=%s, thread=%d)",
            mode,
            visible,
            self._thread_id,
        )

    # ///////////////////////////////////////////////////////////////
    # CONTEXT MANAGER
    # ///////////////////////////////////////////////////////////////

    def __enter__(self) -> ExcelApp:
        """Resolve the COM object and return self.

        Returns:
            ExcelApp: This instance, ready for use.

        Raises:
            ExcelThreadViolationError: If entered from a thread other than
                the one that constructed this instance.
        """
        self._get_app()
        return self

    def __exit__(self, *_args: Any) -> None:
        """Clean up the COM session.

        Quits Excel only when this session started it. An instance that was
        already running — ``attach`` mode, or ``auto`` mode that found one —
        is left alive, together with the user's unsaved work.

        Raises:
            ExcelThreadViolationError: If exited from a thread other than
                the one that constructed this instance. The COM reference
                is then left untouched: releasing it there would cross the
                STA boundary.
        """
        # Checked before anything is released: quit() alone would not cover
        # the borrowed-instance branch below, nor an instance never acquired.
        self._check_thread()
        if self._owns_app:
            self.quit(save_changes=False)
        else:
            logger.debug("ExcelApp detaching (Excel was not ours — left running).")
            printer.system("ExcelApp detached (Excel left running).")
            self._app = None

    # ///////////////////////////////////////////////////////////////
    # PRIVATE HELPERS
    # ///////////////////////////////////////////////////////////////

    def _get_app(self) -> Any:
        """Resolve and return the underlying COM Application object.

        Performs lazy initialisation: the first call dispatches or attaches.
        Subsequent calls return the cached object.

        Returns:
            The win32com Application COM object.

        Raises:
            ExcelThreadViolationError: If called from a thread other than
                the one that constructed this instance.
            ExcelNotAvailableError: If pywin32 is not installed or the COM
                object cannot be obtained.
        """
        # Every path to the COM object goes through here, including
        # __enter__ and the GUI backends: checking the thread before the
        # lazy acquisition keeps the object from being created, and cached,
        # in another thread's apartment.
        self._check_thread()
        if self._app is not None:
            return self._app

        if self._mode == "auto":
            # Prefer the instance already on screen, fall back to a private
            # one. This is what win32.Dispatch did implicitly, except that
            # ownership is now recorded, so __exit__ never quits an instance
            # that was already there.
            try:
                self._attach()
            except ExcelNotAvailableError:
                logger.debug("auto: no running Excel — starting a private one.")
                self._dispatch()
        elif self._mode == "dispatch":
            self._dispatch()
        else:
            self._attach()

        return self._app

    def _dispatch(self) -> None:
        """Start a private Excel process and take ownership of it.

        Raises:
            ExcelNotAvailableError: If the instance cannot be started.
        """
        try:
            # DispatchEx, not Dispatch: Dispatch returns the *already
            # running* Excel when there is one (verified — two calls hand
            # back the same Hwnd). Adopting the user's session would then
            # hide their window via Visible below and close it on __exit__,
            # discarding their unsaved work. `auto` mode offers that
            # attach-or-create fallback explicitly, with ownership tracked.
            self._app = win32.DispatchEx("Excel.Application")
            self._owns_app = True
            self._app.Visible = self._visible
            logger.debug("Excel dispatched (Visible=%s).", self._visible)
            printer.system(f"Excel.Application dispatched (Visible={self._visible}).")
        except Exception as exc:
            # Release a half-initialised instance: DispatchEx may have
            # succeeded before the Visible assignment failed, and leaving
            # _app set would both leak the process and make every later call
            # return the broken object (see the early return in _get_app).
            self._release_failed_app()
            raise ExcelNotAvailableError(
                f"Failed to dispatch Excel.Application: {exc}", cause=exc
            ) from exc

    def _attach(self) -> None:
        """Bind to the running Excel instance without taking ownership.

        ``Visible`` is deliberately not touched: the window belongs to the
        user, and hiding it makes Excel look as though it crashed.

        Raises:
            ExcelNotAvailableError: If no Excel instance is running.
        """
        try:
            self._app = win32.GetActiveObject("Excel.Application")
            self._owns_app = False
            logger.debug("Attached to running Excel instance.")
            printer.detect("Attached to running Excel instance.")
        except Exception as exc:
            self._release_failed_app()
            raise ExcelNotAvailableError(
                "No running Excel instance found. "
                "Start Excel before using mode='attach', or use mode='auto' "
                "to start one when none is open.",
                cause=exc,
            ) from exc

    def _release_failed_app(self) -> None:
        """Drop a COM object that failed to initialise, quitting it if we own it.

        Only used on the error path of :meth:`_get_app`. An attached instance
        belongs to the user, so it is released but never quit.
        """
        app, self._app = self._app, None
        owned, self._owns_app = self._owns_app, False
        if app is None or not owned:
            return
        try:
            app.DisplayAlerts = False
            app.Quit()
        except Exception as exc:  # pragma: no cover — best-effort cleanup
            logger.debug("Could not quit the failed Excel instance: %s", exc)

    def _check_thread(self) -> None:
        """Assert the call originates from the COM apartment thread."""
        assert_main_thread(self._thread_id)

    # ///////////////////////////////////////////////////////////////
    # PUBLIC METHODS
    # ///////////////////////////////////////////////////////////////

    @wrap_com_error
    def open(self, path: str | Path) -> WorkbookProxy:
        """Open a workbook file and return a proxy for it.

        Args:
            path: Absolute path to the workbook file.

        Returns:
            WorkbookProxy: A proxy bound to the opened workbook.

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            COMOperationError: If Excel cannot open the file.

        Example:
            >>> wb = xl.open("C:/data/report.xlsx")
        """
        from ._workbook import WorkbookProxy  # local import avoids circular dep

        self._check_thread()
        resolved = Path(path).resolve()
        logger.debug("Opening workbook: %s", resolved)
        xl = self._get_app()
        # Name the workbook from the handle Open() returns, not from
        # ActiveWorkbook: if a dialog or another window takes focus,
        # ActiveWorkbook is somebody else and the proxy would bind to the
        # wrong file.
        proxy = WorkbookProxy(self, xl.Workbooks.Open(str(resolved)))
        logger.debug("Workbook opened: %s", proxy.name)
        printer.system(f"Workbook opened: {proxy.name}")
        return proxy

    @wrap_com_error
    def workbook(self, name: str | None = None) -> WorkbookProxy:
        """Return a proxy for an already-open workbook.

        Args:
            name: The workbook name as displayed in Excel's title bar
                (e.g. ``"report.xlsx"``). Pass ``None`` to get the active
                workbook.

        Returns:
            WorkbookProxy: A proxy bound to the named workbook.

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            WorkbookNotFoundError: If no workbook with that name is open, or
                if ``name`` is ``None`` and Excel has no active workbook.
            COMOperationError: If the COM call fails.

        Example:
            >>> wb = xl.workbook("report.xlsx")
        """
        from ..exceptions import WorkbookNotFoundError
        from ._workbook import WorkbookProxy

        self._check_thread()
        xl = self._get_app()

        if name is None:
            # Excel reports no active workbook as None, not as a COM error.
            active = xl.ActiveWorkbook
            if active is None:
                raise WorkbookNotFoundError(
                    "No active workbook: Excel has no workbook open."
                )
            proxy = WorkbookProxy(self, active)
            logger.debug("Using active workbook: %s", proxy.name)
            return proxy

        # Validate the name exists before returning the proxy, so callers
        # get a clean WorkbookNotFoundError rather than a late COM fault.
        for i in range(1, xl.Workbooks.Count + 1):
            candidate = xl.Workbooks(i)
            if candidate.Name == name:
                logger.debug("Resolved workbook by name: %s", name)
                return WorkbookProxy(self, candidate)

        raise WorkbookNotFoundError(
            f"No open workbook named '{name}'. "
            f"Open workbooks: {[xl.Workbooks(i).Name for i in range(1, xl.Workbooks.Count + 1)]}"
        )

    @wrap_com_error
    def run_macro(self, name: str, *args: Any) -> Any:
        """Execute a VBA macro by name with optional arguments.

        Args:
            name: Fully qualified macro name (e.g. ``"Module1.MyMacro"`` or
                ``"'report.xlsm'!Module1.MyMacro"``).
            *args: Positional arguments forwarded to the macro.

        Returns:
            Any: The return value of the macro, if any.

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            COMOperationError: If the macro call fails.

        Example:
            >>> xl.run_macro("Module1.FormatSheet", "Sheet1")
        """
        self._check_thread()
        logger.debug("Running macro: %s (args=%s)", name, args)
        xl = self._get_app()
        return xl.Run(name, *args)

    @wrap_com_error
    def execute_ribbon(self, mso_id: str) -> None:
        """Execute a built-in ribbon command by its MSO identifier.

        Uses ``Application.CommandBars.ExecuteMso`` to trigger any built-in
        Excel ribbon button programmatically without navigating a menu tree.

        Args:
            mso_id: The MSO control identifier string
                (e.g. ``"FileSave"``, ``"Copy"``, ``"PasteValues"``).

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            COMOperationError: If the MSO ID is unknown or execution fails.

        Example:
            >>> xl.execute_ribbon("FileSave")
        """
        self._check_thread()
        logger.debug("Executing ribbon command: %s", mso_id)
        xl = self._get_app()
        xl.CommandBars.ExecuteMso(mso_id)

    @wrap_com_error
    def wait_ready(self, timeout: float = 30.0) -> None:
        """Block until Excel reports it is ready.

        Delegates to ``_com_utils.wait_until_ready``. Useful after
        operations that trigger asynchronous recalculation or file I/O.

        Args:
            timeout: Maximum seconds to wait. Defaults to 30.

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            COMOperationError: If the timeout is exceeded.

        Example:
            >>> xl.wait_ready(timeout=60.0)
        """
        self._check_thread()
        logger.debug("Waiting for Excel to become ready (timeout=%.1fs).", timeout)
        wait_until_ready(self._get_app(), timeout)

    @property
    def gui(self) -> Any:
        """Access GUI interaction helpers (ribbon, menus, dialogs, keys).

        Returns a ``GUIProxy`` that bundles all GUI automation surfaces.
        The proxy is created fresh on each access; it holds no state of
        its own beyond a reference to this ``ExcelApp`` instance.

        Surfaces available via the proxy:

        - ``gui.ribbon``         — MSO ribbon execution and state queries.
        - ``gui.menu``           — Legacy CommandBar traversal and execution.
        - ``gui.dialog``         — File-open, file-save, and alert dialogs.
        - ``gui.send_keys(…)``   — ``Application.SendKeys`` pass-through.

        Returns:
            GUIProxy: Facade bound to this ``ExcelApp`` instance.

        Raises:
            ExcelThreadViolationError: If accessed from the wrong thread.

        Example:
            >>> with ExcelApp(mode="attach") as xl:
            ...     xl.gui.ribbon.execute("FileSave")
            ...     path = xl.gui.dialog.get_file_open()
        """
        # Imported here rather than at module scope: gui imports nothing from
        # core, so the layer contract allows core -> gui, but a top-level
        # import would still drag the GUI backends into every core import.
        from ..gui._gui_proxy import GUIProxy

        self._check_thread()
        return GUIProxy(self)

    @property
    @wrap_com_error
    def hwnd(self) -> int:
        """Win32 window handle of this Excel Application instance.

        Returns the ``Application.Hwnd`` COM property. Used to bind
        pywinauto backends to the exact same Excel window managed by
        this ``ExcelApp`` session, preventing cross-instance interference
        when multiple Excel processes are running simultaneously.

        Returns:
            int: The Win32 HWND of the Excel main window.

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            COMOperationError: If the COM call fails.

        Example:
            >>> hwnd = xl.hwnd
            >>> gui = GUIProxy(xl, keys=PywinautoKeysBackend(hwnd=hwnd))
        """
        self._check_thread()
        return int(self._get_app().Hwnd)

    @wrap_com_error
    def quit(self, save_changes: bool = False) -> None:
        """Quit the Excel Application.

        Only an instance this session started is quit. One that was already
        running — ``attach`` mode, or ``auto`` mode that found one — is
        released instead, so a stray ``quit()`` cannot close the user's
        Excel and lose their unsaved work.

        This method is safe to call multiple times; subsequent calls after
        the first are no-ops.

        Args:
            save_changes: If ``True``, Excel is allowed to prompt for unsaved
                workbooks. If ``False``, alerts are suppressed and unsaved
                changes are discarded. Defaults to ``False``. Ignored for an
                instance this session does not own, which is never quit.

        Note:
            An Excel instance started by automation reports
            ``UserControl=False`` and quits without prompting either way, so
            the flag has no visible effect on a dispatched instance.

        Raises:
            ExcelThreadViolationError: If called from the wrong thread.
            COMOperationError: If the quit call fails unexpectedly.

        Example:
            >>> xl.quit(save_changes=False)
        """
        self._check_thread()
        if self._app is None:
            return
        if not self._owns_app:
            logger.debug("quit(): Excel was not started by us — releasing only.")
            printer.system("ExcelApp released (Excel was already running).")
            self._app = None
            return
        logger.debug("Quitting Excel (save_changes=%s).", save_changes)
        try:
            # Application.Quit takes no argument — passing one is a TypeError.
            # DisplayAlerts is the only lever: False discards silently, True
            # lets Excel ask (which it only does for a user-owned instance).
            self._app.DisplayAlerts = save_changes
            self._app.Quit()
            printer.system("Excel.Application quit.")
        except Exception as exc:
            # Swallow errors on quit — the process may already be gone.
            logger.warning("Error during Excel quit (may be harmless): %s", exc)
        finally:
            self._app = None
            self._owns_app = False
