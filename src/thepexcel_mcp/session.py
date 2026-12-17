"""ExcelSession — STA COM worker thread + workbook/sheet routing helpers.

Architecture (Phase 3 hardening)
---------------------------------
Excel COM objects are STA (Single-Threaded Apartment). FastMCP may dispatch
tool handlers on arbitrary threads, causing RPC_E_WRONG_THREAD crashes.

Solution: a single background thread owns the STA apartment.
  - Thread calls pythoncom.CoInitialize() once at startup.
  - All COM creation AND usage happens only on that thread.
  - Public API: run_com(fn, *args, **kwargs) submits a callable to the
    thread via queue.Queue and returns the result (or re-raises an exception)
    via concurrent.futures.Future.
  - Per-call timeout defaults to 120 s (THEPEXCEL_MCP_COM_TIMEOUT env var).

ExcelSession methods still expose get_app / get_workbook / get_sheet as
convenience helpers — but they now run INSIDE the worker (called from
domain callables passed to run_com). The old per-call CoInitialize() is gone.

Which Excel
-----------
Several Excels can run at once, and ``GetActiveObject`` hands back whichever registered first. So
instances are found through their windows (``_visible_pids`` / ``_app_of_pid``):
  - a named workbook is looked up in every instance, and the action runs in the one that holds it;
  - no name, one visible Excel: that one, as always;
  - no name, several visible: refused, with the open workbooks listed (``_ambiguous``);
  - a hidden Excel is never picked by default, because it is some program's working copy;
  - ``instance="private"`` works in a hidden Excel of our own (private_excel.py).
The same file name open twice is told apart as ``"Book1@<instance>"`` or by its full path.

excel_guard context manager
----------------------------
Sets app.DisplayAlerts = False inside save/close/delete operations (guards
against modal dialogs on the worker thread) and restores the earlier value.
Interactive=False is NOT set globally — that would lock the user out of
their own Excel.

wait_calculation
----------------
Polls app.CalculationState with pythoncom.PumpWaitingMessages() to avoid
deadlocking the STA message queue. Never a bare sleep loop.

THEPEXCEL_MCP_EARLYBIND (default ON — kill-switch, flipped 2026-07-24)
-----------------------------------------------------------------------
get_app() swaps the late-bound Application handle for an early-bound
(win32com.client.gencache) wrapper of the SAME running instance, via a
zero-activation rewrap (see ``_rewrap_earlybound``): the makepy cache is
generated from the already-attached object's own typelib (no COM activation,
so it cannot spin up a duplicate Excel process), then the same underlying
IDispatch pointer is re-wrapped early-bound. Set THEPEXCEL_MCP_EARLYBIND to a
falsy value (0/false/no/off) to force late binding (kill-switch); any
rewrap failure also silently falls back to an explicitly dynamic wrapper.
Flipped to default-ON on 2026-07-24. Corrected 2026-08-04 benchmarks that
force both wrapper types around the same IDispatch pointer measured modest
gains (9% faster property reads in the latest run); live effect smoke is
the compatibility oracle. Corrupt makepy recovery clears both the on-disk
cache and loaded ``win32com.gen_py.*`` modules so retry works in-process. See
docs/superpowers/plans/2026-07-24-perf-round2-constant-factor.md.
"""

from __future__ import annotations

import contextlib
import ctypes
import importlib
import os
import queue
import shutil
import sys
import threading
import time
from concurrent.futures import Future
from typing import Any, Callable

import pythoncom
import win32com
import win32com.client
import win32gui
import win32process
from fastmcp.exceptions import ToolError

from .private_excel import PrivateExcel

# Default per-call timeout in seconds; override via env var.
_DEFAULT_TIMEOUT = int(os.environ.get("THEPEXCEL_MCP_COM_TIMEOUT", "120"))

# Slow-call diagnostic threshold in seconds; override via env var. Logged to
# stderr only (stdout is the stdio transport — never write diagnostics there).
_SLOW_LOG_THRESHOLD = float(os.environ.get("THEPEXCEL_MCP_SLOW_LOG_S", "5.0"))

# xlCalculationStateIdle = 0 (Excel.XlCalculationState enum)
_XL_CALCULATION_IDLE = 0
_CALC_POLL_INTERVAL = 0.05  # seconds between CalculationState polls

# XlCalculation.xlCalculationManual — used by bulk_guard(). Never hardcode the
# "automatic" counterpart on restore; bulk_guard restores whatever the caller's
# Calculation mode actually was before the guard ran.
_XL_CALCULATION_MANUAL = -4135

# Cached Application handle. Accessed only from the single STA worker thread
# (see _COMWorker._run), so no lock is needed despite being module-level.
_cached_app: win32com.client.CDispatch | None = None
_cached_pid: int | None = None

# The hidden Excel behind instance="private". Worker thread only, like the cache.
_private: PrivateExcel | None = None


# ── Busy Excel: retry instead of failing ──────────────────────────────────────
# A COM message filter: a call Excel turns away because it is still loading or finishing the last
# step is tried again for a few seconds. A cell left in edit mode or an open dialog still ends in
# the usual error after that. pywin32 does not wrap IMessageFilter, hence the hand-made vtable;
# everything it points to must stay referenced, so it lives at module level.

_RETRY_FOR_MS = 10_000
_PTR, _DWORD = ctypes.c_void_p, ctypes.c_uint32


def _retry_rejected(_this, _callee, ticks, _reason):
    return 150 if ticks < _RETRY_FOR_MS else 0xFFFFFFFF  # retry after this many ms / give up


def _query_interface(this, _iid, out):
    out[0] = this
    return 0


_FILTER_METHODS = (
    ctypes.WINFUNCTYPE(ctypes.c_long, _PTR, _PTR, ctypes.POINTER(_PTR))(_query_interface),
    ctypes.WINFUNCTYPE(_DWORD, _PTR)(lambda _this: 1),  # AddRef
    ctypes.WINFUNCTYPE(_DWORD, _PTR)(lambda _this: 1),  # Release
    ctypes.WINFUNCTYPE(_DWORD, _PTR, _DWORD, _PTR, _DWORD, _PTR)(lambda *_: 0),  # incoming call: handle it
    ctypes.WINFUNCTYPE(_DWORD, _PTR, _PTR, _DWORD, _DWORD)(_retry_rejected),
    ctypes.WINFUNCTYPE(_DWORD, _PTR, _PTR, _DWORD, _DWORD)(lambda *_: 2),  # pending message: default
)
_FILTER_VTABLE = (_PTR * 6)(*(ctypes.cast(m, _PTR).value for m in _FILTER_METHODS))
_FILTER_OBJECT = (_PTR * 1)(ctypes.addressof(_FILTER_VTABLE))


def _install_retry_filter() -> None:
    """For the calling STA thread. Without it calls still work, they just fail sooner."""
    previous = _PTR()
    result = ctypes.windll.ole32.CoRegisterMessageFilter(
        _PTR(ctypes.addressof(_FILTER_OBJECT)), ctypes.byref(previous))
    if result != 0:
        print(f"[thepexcel-mcp] no busy-retry filter: 0x{result & 0xFFFFFFFF:08X}", file=sys.stderr)


class _COMWorker:
    """Background STA thread that owns all COM object lifetimes.

    Lazily started on first run_com() call (so import is cheap on non-Windows).
    """

    def __init__(self) -> None:
        self._queue: queue.Queue[tuple[Future, Callable, tuple, dict] | None] = queue.Queue()
        self._thread: threading.Thread | None = None
        self._lock = threading.Lock()

    def _ensure_started(self) -> None:
        if self._thread is not None and self._thread.is_alive():
            return
        with self._lock:
            if self._thread is not None and self._thread.is_alive():
                return
            t = threading.Thread(target=self._run, name="excel-com-worker", daemon=True)
            t.start()
            self._thread = t

    def _run(self) -> None:
        """Main loop — runs entirely on the dedicated STA thread."""
        pythoncom.CoInitialize()
        _install_retry_filter()
        try:
            while True:
                item = self._queue.get()
                if item is None:
                    break  # shutdown signal
                future, fn, args, kwargs = item
                start = time.perf_counter()
                try:
                    result = fn(*args, **kwargs)
                    future.set_result(result)
                except Exception as exc:
                    future.set_exception(exc)
                finally:
                    duration = time.perf_counter() - start
                    if duration > _SLOW_LOG_THRESHOLD:
                        name = getattr(fn, "__qualname__", repr(fn))
                        print(
                            f"[thepexcel-mcp] slow COM call: {name} took {duration:.1f}s",
                            file=sys.stderr,
                        )
        finally:
            pythoncom.CoUninitialize()

    def submit(self, fn: Callable, *args: Any, **kwargs: Any) -> Any:
        """Submit *fn* to the COM worker and return its result (blocking).

        Raises ToolError on timeout, re-raises any exception from fn.
        """
        self._ensure_started()
        future: Future = Future()
        self._queue.put((future, fn, args, kwargs))
        try:
            return future.result(timeout=_DEFAULT_TIMEOUT)
        except TimeoutError:
            raise ToolError(
                f"Excel COM call timed out after {_DEFAULT_TIMEOUT}s. "
                "Excel may be busy or showing a dialog. "
                "Dismiss any open dialogs, then retry."
            )


# Module-level singleton worker
_worker = _COMWorker()


@contextlib.contextmanager
def excel_guard(app):
    """Context manager: suppress Excel modal dialogs during risky COM calls.

    Sets DisplayAlerts=False and restores the earlier value on exit (a private hidden
    instance keeps alerts off: nobody could answer one).
    Use around save / close / delete operations only — not globally.
    (Interactive=False is intentionally NOT set here; that locks the user out.)
    """
    before = app.DisplayAlerts is not False
    app.DisplayAlerts = False
    try:
        yield
    finally:
        app.DisplayAlerts = before


@contextlib.contextmanager
def bulk_guard(app):
    """Context manager: suppress screen/event churn for a batch of COM writes.

    Saves ScreenUpdating / EnableEvents / Calculation, sets them to
    False / False / xlCalculationManual, then restores the SAVED values on
    exit (never hardcodes xlCalculationAutomatic — respects whatever mode the
    caller/user actually had). If we put Calculation into Manual (i.e. it
    wasn't already Manual), forces one Calculate() before restoring the mode
    so writes made during the guard aren't left uncalculated.

    Use only around genuinely bulk write loops (table append_rows, an
    all/inside border loop, find/replace, the load_to_table sheet-rebuild
    step) — never around PQ refresh / datamodel / cube calls, which have
    their own documented deadlock and async-calculation semantics.
    """
    prev_screen_updating = app.ScreenUpdating
    prev_enable_events = app.EnableEvents
    prev_calculation = app.Calculation
    app.ScreenUpdating = False
    app.EnableEvents = False
    app.Calculation = _XL_CALCULATION_MANUAL
    try:
        yield
    finally:
        if prev_calculation != _XL_CALCULATION_MANUAL:
            try:
                app.Calculate()
            except Exception:
                pass
        app.Calculation = prev_calculation
        app.EnableEvents = prev_enable_events
        app.ScreenUpdating = prev_screen_updating


def wait_calculation(app, timeout: float = 60.0) -> None:
    """Block until Excel finishes calculating (CalculationState == Idle).

    Pumps the STA message queue between polls to avoid deadlock.
    Raises ToolError on timeout.
    """
    deadline = time.monotonic() + timeout
    while app.CalculationState != _XL_CALCULATION_IDLE:
        pythoncom.PumpWaitingMessages()
        if time.monotonic() > deadline:
            raise ToolError(
                "Excel is still calculating after "
                f"{timeout:.0f}s. Retry when calculation completes."
            )
        time.sleep(_CALC_POLL_INTERVAL)


def _rewrap_earlybound(app: win32com.client.CDispatch) -> win32com.client.CDispatch:
    """Construct an early-bound wrapper of *app* — zero-activation rewrap.

    The old approach (`gencache.EnsureDispatch("Excel.Application")`) *activates*
    COM — it can spin up a brand new Excel process instead of attaching to the
    running one (hence the old Hwnd-match-or-discard dance). This construction
    never activates anything:

    1. Read the typelib straight off the already-attached late-bound object
       (``app._oleobj_.GetTypeInfo()`` → ``GetContainingTypeLib()`` →
       ``GetLibAttr()``) — version-exact for whatever Office build is actually
       running, no hard-coded typelib version.
    2. ``gencache.EnsureModule(guid, lcid, major, minor)`` generates/loads the
       makepy module for that exact typelib (no COM activation).
    3. ``win32com.client.Dispatch(app._oleobj_)`` re-wraps the SAME underlying
       IDispatch pointer — this consults gencache and returns the generated
       early-bound class around the same running instance. Child objects
       (Workbooks -> Workbook -> Range) come back early-bound automatically.

    Raises on any failure (missing typelib info, gencache errors, etc.) —
    callers decide the fallback; this function never silently returns the
    late-bound app itself, so a caller checking "did I get early-bound back"
    can rely on a clean exception instead of an ambiguous same-type return.
    """
    ti = app._oleobj_.GetTypeInfo()
    tlb, _idx = ti.GetContainingTypeLib()
    la = tlb.GetLibAttr()  # (guid, lcid, ?, major, minor, ...) — verified via a
    # live Application on this machine 2026-07-24: (guid, 0, 1, 1, 9, 8) with
    # gencache module name ...x0x1x9 → la[3]/la[4] are indeed major/minor.
    win32com.client.gencache.EnsureModule(la[0], la[1], la[3], la[4])
    return win32com.client.Dispatch(app._oleobj_)


def _force_latebound(app: win32com.client.CDispatch) -> win32com.client.CDispatch:
    """Wrap *app* dynamically around the same underlying COM pointer.

    ``GetActiveObject`` may return a generated ``gen_py`` wrapper whenever a
    makepy cache exists, so merely skipping the early-bind rewrap does not
    actually force late binding. The kill-switch and benchmark both need an
    explicit dynamic wrapper to make the selected mode real and measurable.
    """
    if type(app).__module__ == "win32com.client.dynamic":
        return app
    return win32com.client.dynamic.Dispatch(app._oleobj_)


def _maybe_earlybind(app: win32com.client.CDispatch) -> win32com.client.CDispatch:
    """Default ON as of 2026-07-24; THEPEXCEL_MCP_EARLYBIND is now a KILL-SWITCH.

    Swap a late-bound Application handle for an early-bound
    (win32com.client.gencache) wrapper of the SAME running instance via
    ``_rewrap_earlybound`` (zero-activation rewrap — see its docstring).
    The kill-switch explicitly constructs a dynamic wrapper because
    ``GetActiveObject`` itself may return a generated wrapper when ``gen_py``
    exists. Any early-bind failure also falls back to that explicit dynamic
    wrapper. This call never activates COM or spawns a process.

    Corrected 2026-08-04 benchmarks measured modest gains (9% faster property
    reads in the latest run). The live smoke suite remains
    the effect oracle — see
    docs/superpowers/plans/2026-07-24-perf-round2-constant-factor.md.
    Set THEPEXCEL_MCP_EARLYBIND=0 (or false/no/off) to force late binding.
    """
    flag = os.environ.get("THEPEXCEL_MCP_EARLYBIND", "1").strip().lower()
    if flag in ("0", "false", "no", "off"):
        try:
            return _force_latebound(app)
        except Exception:
            return app  # keep Excel reachable if dynamic wrapping itself fails
    try:
        return _rewrap_earlybound(app)
    except Exception:
        # Never replace a handle that already works with an unproven one on an
        # error path: *app* is the object GetActiveObject/_launch just returned
        # and is known reachable. Constructing a fresh dynamic wrapper here
        # (the 2026-08-04 behaviour) turns a recoverable rewrap failure into a
        # hard break when that wrapper's .Range/.Name access fails.
        return app


def _clear_gen_py_cache() -> None:
    """Clear a corrupt pywin32 makepy cache for an in-process retry.

    Deleting the on-disk ``gen_py`` directory alone is insufficient: the
    broken generated module remains in ``sys.modules`` and the immediate
    retry imports that same object again. Evict generated children and
    invalidate import caches so recovery does not require restarting the
    Python process.

    Deliberately does NOT call ``gencache.Rebuild()``: that regenerates the
    makepy cache for EVERY registered typelib on the machine, not just the one
    this process broke — a machine-wide side effect taken on a recovery path,
    and the suspected trigger of the 2026-08-04 live-COM incident. Dispatch
    regenerates the exact typelib lazily on next use, so the eviction above is
    the whole cure.
    """
    shutil.rmtree(win32com.__gen_path__, ignore_errors=True)
    for module_name in list(sys.modules):
        if module_name.startswith("win32com.gen_py."):
            sys.modules.pop(module_name, None)
    importlib.invalidate_caches()


def _enum_rot_workbooks(name: str):
    """Scan the Running Object Table for a workbook named *name*.

    GetActiveObject returns only the first Excel instance registered in the ROT.
    When a workbook lives in a second/third instance, enumerate all ROT monikers
    looking for the workbook by name.

    Returns the Workbook COM object if found, else None.
    """
    try:
        rot = pythoncom.GetRunningObjectTable()
        enum = rot.EnumRunning()
        while True:
            monikers = enum.Next(1)
            if not monikers:
                break
            moniker = monikers[0]
            ctx = pythoncom.CreateBindCtx(0)
            try:
                display = moniker.GetDisplayName(ctx, None)
            except Exception:
                continue
            # Excel workbook monikers look like "C:\path\to\Book.xlsx"
            if not display.endswith((".xlsx", ".xlsm", ".xlsb", ".xls", ".xlam")):
                continue
            try:
                obj = rot.GetObject(moniker)
                # QueryInterface to IDispatch so win32com can wrap it
                dispatch = win32com.client.Dispatch(
                    obj.QueryInterface(pythoncom.IID_IDispatch)
                )
                # dispatch is the Workbook itself in Excel's ROT entries
                if dispatch.Name == name or dispatch.Name.lower() == name.lower():
                    return dispatch
                # Might be the Application; try Workbooks collection
                try:
                    return dispatch.Workbooks(name)
                except Exception:
                    pass
            except Exception:
                continue
    except Exception:
        pass
    return None


# ── Finding the running instances ─────────────────────────────────────────────

def _excel_windows() -> dict[int, list[int]]:
    """{process id: its XLMAIN windows} for every running Excel."""
    found: dict[int, list[int]] = {}

    def note(hwnd, _):
        if win32gui.GetClassName(hwnd) == "XLMAIN":
            found.setdefault(win32process.GetWindowThreadProcessId(hwnd)[1], []).append(hwnd)

    win32gui.EnumWindows(note, None)
    return found


def _visible_pids() -> list[int]:
    """Instances somebody can see. Ours is hidden and never in this list."""
    own = _private.pid if _private is not None else 0
    return sorted(pid for pid, windows in _excel_windows().items()
                  if pid != own and any(win32gui.IsWindowVisible(w) for w in windows))


def _hidden_pids() -> list[int]:
    shown = set(_visible_pids()) | ({_private.pid} if _private is not None else set())
    return sorted(set(_excel_windows()) - shown)


def _app_of_pid(pid: int):
    """The Application of one instance, through its workbook window; None when it has none
    (start screen) or does not answer."""
    for window in _excel_windows().get(pid, []):
        panes: list[int] = []

        def note(child, _, panes=panes):
            if win32gui.GetClassName(child) == "EXCEL7":
                panes.append(child)

        try:
            win32gui.EnumChildWindows(window, note, None)
        except Exception:
            continue
        for pane in panes:
            try:
                return _native_object(pane).Application
            except Exception:
                continue
    return None


def _native_object(hwnd: int):
    """The Excel Window object behind a workbook pane (OBJID_NATIVEOM)."""
    iid = (ctypes.c_ubyte * 16).from_buffer_copy(bytes(pythoncom.IID_IDispatch))
    pointer = ctypes.c_void_p()
    ctypes.oledll.oleacc.AccessibleObjectFromWindow(
        ctypes.c_void_p(hwnd), ctypes.c_uint32(0xFFFFFFF0), ctypes.byref(iid), ctypes.byref(pointer))
    try:
        return win32com.client.dynamic.Dispatch(
            pythoncom.ObjectFromAddress(pointer.value, pythoncom.IID_IDispatch))
    finally:
        # ObjectFromAddress took a reference of its own. Give this one back, or Excel would
        # stay in memory after its user closes it.
        table = ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
        ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(table[2])(pointer)


def _pid_of(app) -> int | None:
    try:
        return win32process.GetWindowThreadProcessId(int(app.Hwnd))[1]
    except Exception:
        return None


def _books(app) -> list:
    try:
        return [app.Workbooks(i + 1) for i in range(app.Workbooks.Count)]
    except Exception:
        return []  # busy (a cell in edit mode, a dialog) or closing


def _find_book(app, name: str):
    """The workbook *name* (file name or full path) in this instance, or None."""
    if any(mark in name for mark in "\\/"):
        wanted = os.path.normcase(os.path.normpath(name))
        return next((b for b in _books(app) if os.path.normcase(str(b.FullName)) == wanted), None)
    try:
        return app.Workbooks(name)
    except Exception:
        return None


def _ambiguous(why: str) -> ToolError:
    lines = []
    for pid in _visible_pids():
        app = _app_of_pid(pid)
        names = [f"{b.Name}@{pid}" for b in _books(app)] if app is not None else []
        lines.append(f"instance {pid}: {', '.join(names) or '(no workbook, or busy)'}")
    return ToolError(f"{why} Open now: {'; '.join(lines)}.")


class ExcelSession:
    """Thin wrapper — resolves Excel COM objects via the STA worker thread.

    Domain callables passed to run_com() receive no pre-resolved objects;
    they call get_app() / get_workbook() / get_sheet() themselves INSIDE
    the worker (since those helpers access COM objects).

    Usage in domain modules
    -----------------------
    All action functions must be called via _session.run_com(...):

        def some_action(workbook, ...):
            def _do(wb):
                return ...
            return _session.run_com(lambda: _do(_session.get_workbook(workbook)))

    Or, equivalently, wrap the entire domain function body:

        def workbook_action(action, workbook=None):
            def _impl():
                ...use get_app/get_workbook/get_sheet here...
            return _session.run_com(_impl)
    """

    def run_com(self, fn: Callable, *args: Any, **kwargs: Any) -> Any:
        """Execute *fn* on the dedicated STA COM worker thread."""
        return _worker.submit(fn, *args, **kwargs)

    def get_app(self) -> win32com.client.CDispatch:
        """Return the running Excel.Application COM object, auto-launching one
        if none is found.

        Auto-launch is ON by default so tools "just work" when Excel is closed;
        opt out with a falsy ``THEPEXCEL_MCP_AUTOLAUNCH`` (0/false/no/off).

        Also self-heals a corrupt win32com early-binding cache: a stale
        ``gen_py`` cache raises ``AttributeError: module '...' has no attribute
        'CLSIDToClassMap'`` on Dispatch/GetActiveObject *even when Excel is
        running fine* — which otherwise looks like "Excel is not running". On
        that error we clear the cache and retry once.

        With several Excels on screen there is no "the" Excel: raises a ToolError that
        lists them instead of picking one.

        Caches the resolved Application handle across calls (module-level,
        worker-thread-only — safe without a lock since only the single STA
        worker thread ever calls this). The cache serves only while its process is
        still the one visible Excel and answers a cheap probe (``app.Name``).

        Must be called from within the COM worker thread (i.e. inside a
        callable passed to run_com).
        """
        global _cached_app, _cached_pid

        pids = _visible_pids()
        if len(pids) > 1:
            raise _ambiguous(
                f"{len(pids)} Excel instances are open, so name the workbook to work in "
                "(for open / create pass instance=<number>, or instance=\"private\").")
        pid = pids[0] if pids else None

        if _cached_app is not None and _cached_pid == pid:
            try:
                _ = _cached_app.Name  # cheap liveness probe
                return _cached_app
            except Exception:
                pass  # stale handle (Excel closed/crashed) — re-resolve
        _cached_app = _cached_pid = None

        app: win32com.client.CDispatch | None = None
        if pid is not None:
            app = _app_of_pid(pid) or self._attach_registered(pid)
            if app is None:
                raise ToolError(
                    "Excel is open but has no workbook this tool can reach (its start screen, or a "
                    "file in Protected View). Open a workbook or click Enable Editing, then retry.")
        else:
            autolaunch = os.environ.get("THEPEXCEL_MCP_AUTOLAUNCH", "1").strip().lower()
            if autolaunch in ("0", "false", "no", "off"):
                raise ToolError(
                    "Excel is not running and auto-launch is disabled "
                    "(THEPEXCEL_MCP_AUTOLAUNCH is falsy). Open Excel yourself, or "
                    "re-enable auto-launch (unset the var or set it to 1) so the "
                    "tool can open Excel for you."
                )
            try:
                app = self._launch()
            except AttributeError:
                _clear_gen_py_cache()
                app = self._launch()
            pid = _pid_of(app)

        app = _maybe_earlybind(app)
        _cached_app, _cached_pid = app, pid
        return app

    @staticmethod
    def _attach_registered(pid: int):
        """The registered Excel, if it is the instance we mean (it may be a hidden one)."""
        try:
            app = win32com.client.GetActiveObject("Excel.Application")
        except AttributeError:
            # A corrupt gen_py cache fails like this even when Excel is running
            _clear_gen_py_cache()
            try:
                app = win32com.client.GetActiveObject("Excel.Application")
            except Exception:
                return None
        except Exception:
            return None
        return app if _pid_of(app) == pid else None

    @staticmethod
    def _launch():
        app = win32com.client.Dispatch("Excel.Application")
        app.Visible = True
        # A freshly-launched Excel has no workbook; add a blank one so
        # get_workbook()/ActiveWorkbook is immediately usable.
        try:
            if app.Workbooks.Count == 0:
                app.Workbooks.Add()
        except Exception:
            pass
        return app

    def app_for(self, instance: str | int | None = None) -> win32com.client.CDispatch:
        """The Excel to open or create a workbook in: the only visible one, the visible one
        numbered *instance*, or ``"private"`` — our hidden one, started when needed."""
        if instance is None or instance == "":
            return self.get_app()
        if str(instance).lower() == "private":
            return self._private_app()
        app = None
        if str(instance).isdigit() and int(instance) in _visible_pids():
            app = _app_of_pid(int(instance)) or self._attach_registered(int(instance))
        if app is None:
            raise _ambiguous(f"No open Excel instance '{instance}' (use its number, or \"private\").")
        return app

    @staticmethod
    def _private_app():
        global _private
        if _private is not None:
            try:
                _ = _private.app.Name
                return _private.app
            except Exception:
                _private.stop(discard=True)
                _private = None
        fresh = PrivateExcel()
        try:
            fresh.start()
            fresh.app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable: nobody sees a prompt
        except Exception:
            fresh.stop(discard=True)
            raise
        _private = fresh
        return fresh.app

    @staticmethod
    def is_private(app) -> bool:
        return _private is not None and _pid_of(app) == _private.pid

    @staticmethod
    def close_private(only_if_empty: bool = False) -> bool:
        """End our hidden Excel, unsaved work included. True when one was ended."""
        global _private
        if _private is None or (only_if_empty and _books(_private.app)):
            return False
        ending, _private = _private, None
        ending.stop(discard=True)
        return True

    @staticmethod
    @contextlib.contextmanager
    def private_deadline(seconds: float):
        """End our hidden Excel if the step inside takes longer: a prompt nobody can see would
        otherwise hold the worker thread for good. The step then fails with a COM error."""
        timer = threading.Timer(seconds, _private.kill)
        timer.daemon = True
        timer.start()
        try:
            yield
        finally:
            timer.cancel()

    @staticmethod
    def instances() -> list[tuple[int, object, bool]]:
        """(number, Application, private) of every visible instance, then our hidden one."""
        found = [(pid, _app_of_pid(pid), False) for pid in _visible_pids()]
        if _private is not None:
            found.append((_private.pid, _private.app, True))
        return [f for f in found if f[1] is not None]

    def get_workbook(self, workbook: str | None = None) -> win32com.client.CDispatch:
        """Return a Workbook COM object.

        Args:
            workbook: File name ("Sales.xlsx"), full path, or "name@instance" when the same
                name is open in two Excels. Found in whichever instance holds it.
                None = active workbook of the only visible Excel.

        Must be called from within the COM worker thread.
        """
        if workbook:
            return self._named_workbook(workbook)
        if not _visible_pids() and _private is not None and _books(_private.app):
            return _private.app.ActiveWorkbook or _books(_private.app)[0]
        wb = self.get_app().ActiveWorkbook
        if wb is None:
            raise ToolError("No active workbook — open an Excel file first.")
        return wb

    def _named_workbook(self, workbook: str) -> win32com.client.CDispatch:
        def search(instances) -> list[tuple[int, object]]:
            hits = []
            for pid, app, _own in instances:
                book = _find_book(app, name)
                if book is not None:
                    hits.append((pid, book))
            return hits

        name = workbook
        instances = self.instances()
        hits = search(instances)
        if not hits and "@" in workbook:
            name, _, number = workbook.rpartition("@")
            instances = [i for i in instances if str(i[0]) == number]
            hits = search(instances)
        if not hits:
            # The last places to look: the Running Object Table, then other programs' hidden Excels
            book = _enum_rot_workbooks(name) if name == workbook else None
            if book is not None:
                return book
            hits = search([(pid, app, False) for pid in _hidden_pids()
                           if (name == workbook or str(pid) == number) and (app := _app_of_pid(pid)) is not None])
        if len(hits) > 1:
            raise ToolError(
                f"'{workbook}' is open in {len(hits)} Excel instances. Say which one: "
                + ", ".join(f"{book.Name}@{pid}" for pid, book in hits) + ".")
        if hits:
            return hits[0][1]
        if not self.instances():
            self.get_app()  # nothing is running: the usual launch, or its error
        available = [b.Name for _, app, _own in self.instances() for b in _books(app)]
        raise ToolError(f"Workbook '{workbook}' not found. Open workbooks: {available or ['(none)']}")

    def get_sheet(
        self, name: str | None, workbook: str | None = None
    ) -> win32com.client.CDispatch:
        """Return a Worksheet COM object.

        Args:
            name: Sheet name. Pass None for active sheet.
            workbook: Workbook name. Pass None for active workbook.

        Must be called from within the COM worker thread.
        """
        wb = self.get_workbook(workbook)
        if name is None:
            return wb.ActiveSheet
        try:
            return wb.Sheets(name)
        except Exception:
            available = [wb.Sheets(i + 1).Name for i in range(wb.Sheets.Count)]
            raise ToolError(
                f"Sheet '{name}' not found. Available: {available}"
            )

    @staticmethod
    def wrap(exc: Exception, context: str = "") -> ToolError:
        """Convert a raw COM exception to an actionable ToolError."""
        prefix = f"{context}: " if context else ""
        return ToolError(f"{prefix}{exc}")
