"""A hidden Excel of our own: started for a job, closed after it.

It never attaches to a running Excel, and nothing is left when it ends: the process sits in a
Windows job that closes with this one, so even a crash here takes it along.
``IgnoreRemoteRequests`` keeps a file double-clicked in Explorer from opening inside the hidden
instance, and is put back before quitting because Excel saves it as a user setting. Should a
workbook of somebody else be in there all the same, the window is handed over to them.
"""

from __future__ import annotations

import gc
import time
from typing import Any, Callable

import pythoncom
import win32api
import win32com.client
import win32con
import win32event
import win32job
import win32process

# RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER: Excel is loading or between two steps
_BUSY = (-2147418111, -2147417846)


def _job_limits(job, flags: int) -> dict:
    info = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
    info["BasicLimitInformation"]["LimitFlags"] = flags
    return info


class PrivateExcel:
    def __init__(self) -> None:
        self._app = None
        self._pid = 0
        self._job = None
        self._ignored_before = False

    @property
    def app(self):
        return self._app

    @property
    def pid(self) -> int:
        return self._pid

    def start(self) -> None:
        """Start it. Call from the thread that will use it, with COM initialised."""
        # DispatchEx always starts a new process; it never attaches to a running Excel.
        app = win32com.client.dynamic.Dispatch(
            pythoncom.CoCreateInstanceEx("Excel.Application", None, pythoncom.CLSCTX_LOCAL_SERVER, None,
                                         (pythoncom.IID_IDispatch,))[0]
        )
        self._app = app
        self._pid = win32process.GetWindowThreadProcessId(self._call(lambda: app.Hwnd))[1]
        self._bind_job()
        self._set(app, "Visible", False)
        self._set(app, "DisplayAlerts", False)
        self._ignored_before = bool(self._call(lambda: app.IgnoreRemoteRequests))
        self._set(app, "IgnoreRemoteRequests", True)

    def _bind_job(self) -> None:
        """End the hidden Excel, and the M processes it starts, when this process ends."""
        try:
            job = win32job.CreateJobObject(None, "")
            win32job.SetInformationJobObject(
                job, win32job.JobObjectExtendedLimitInformation,
                _job_limits(job, win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE))
            handle = win32api.OpenProcess(
                win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE, False, self._pid)
            try:
                win32job.AssignProcessToJobObject(job, handle)
            finally:
                handle.Close()
            self._job = job
        except Exception:
            self._job = None  # close() still ends the process by its id

    def stop(self, discard: bool = False) -> None:
        """Quit, and end the process if it does not go by itself. Workbooks still open belong to
        somebody else and keep the instance alive, unless *discard* says they are ours to drop."""
        app, self._app = self._app, None
        if app is not None:
            self._quietly(lambda: setattr(app, "IgnoreRemoteRequests", self._ignored_before))
            if not discard and self._quietly(lambda: app.Workbooks.Count):
                self._hand_over(app)
                return
            self._quietly(lambda: setattr(app, "DisplayAlerts", False))
            self._quietly(lambda: app.Quit())
        app = None  # Excel stays while somebody holds a reference
        gc.collect()
        self._end_process(grace=5.0)

    def kill(self) -> None:
        """End the process at once, from any thread: the way out of a call that never returns."""
        try:
            handle = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, self._pid)
            win32api.TerminateProcess(handle, 1)
            handle.Close()
        except Exception:
            pass

    def _hand_over(self, app) -> None:
        if self._job is not None:
            win32job.SetInformationJobObject(
                self._job, win32job.JobObjectExtendedLimitInformation, _job_limits(self._job, 0))
            self._job.Close()
        self._job, self._pid = None, 0
        for name in ("EnableEvents", "DisplayAlerts", "Visible", "UserControl"):
            self._quietly(lambda name=name: setattr(app, name, True))

    def _quietly(self, step: Callable[[], Any]) -> Any:
        try:
            return self._call(step, wait=5)
        except Exception:
            return None  # the process may already be gone

    def _end_process(self, grace: float = 0.0) -> None:
        pid, self._pid = self._pid, 0
        job, self._job = self._job, None
        if pid:
            try:
                handle = win32api.OpenProcess(win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, pid)
            except Exception:
                handle = None  # already gone
            if handle is not None:
                if win32event.WaitForSingleObject(handle, int(grace * 1000)) != win32con.WAIT_OBJECT_0:
                    try:
                        win32api.TerminateProcess(handle, 1)
                    except Exception:
                        pass
                handle.Close()
        if job is not None:
            job.Close()  # takes any M process still running with it

    # COM

    @staticmethod
    def _call(step: Callable[[], Any], wait: float = 60.0) -> Any:
        """Run one COM step, waiting out the moments Excel answers "busy"."""
        deadline = time.monotonic() + wait
        while True:
            try:
                return step()
            except pythoncom.com_error as exc:
                if exc.hresult not in _BUSY or time.monotonic() > deadline:
                    raise
            except AttributeError:
                # A dynamic COM object reports a refused name lookup this way
                if time.monotonic() > deadline:
                    raise
            time.sleep(0.25)

    def _set(self, target, name: str, value) -> None:
        self._call(lambda: setattr(target, name, value))
