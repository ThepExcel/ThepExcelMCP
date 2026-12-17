"""Live proof that an action reaches the Excel that holds the workbook, and no other.

    uv run python tests/live_instances.py

Starts two Excels of its own, HIDDEN, as stand-ins for two that a person has open; the only thing
faked is that the session is told these two are the visible ones. Every other Excel on the machine
is kept out of its sight, so an open workbook is never touched. Ends with no process left.
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _excel_lifecycle import running_excel_pids  # noqa: E402

import thepexcel_mcp.session as session_mod  # noqa: E402
from thepexcel_mcp.domains.charts import chart_action  # noqa: E402
from thepexcel_mcp.domains.powerquery import powerquery_action  # noqa: E402
from thepexcel_mcp.domains.ranges import range_action  # noqa: E402
from thepexcel_mcp.domains.sheets import sheet_action  # noqa: E402
from thepexcel_mcp.domains.snapshot import snapshot_action  # noqa: E402
from thepexcel_mcp.domains.workbook import workbook_action  # noqa: E402
from thepexcel_mcp.private_excel import PrivateExcel  # noqa: E402

session = session_mod.ExcelSession()
on_worker = session.run_com
failures: list[str] = []
stand_ins: list[PrivateExcel] = []


def check(name: str, ok: bool, seen: object = "") -> None:
    print(f"  [{'PASS' if ok else 'FAIL'}] {name}" + ("" if ok else f"  saw {str(seen)[:400]}"))
    if not ok:
        failures.append(name)


def refused(fn) -> str:
    try:
        return f"NOT REFUSED: {fn()}"
    except Exception as exc:
        return str(exc)


def start_stand_in(name: str | None, folder: Path) -> PrivateExcel:
    excel = PrivateExcel()
    excel.start()
    book = excel.app.Workbooks.Add()
    book.Worksheets(1).Range("A1").Value = "original"
    if name:
        book.SaveAs(str(folder / name), FileFormat=51)
    else:
        book.Saved = True
    stand_ins.append(excel)
    return excel


def state(excel: PrivateExcel) -> list:
    """Everything the checks could have disturbed, read straight from the instance."""
    return [(b.Name, bool(b.Saved), b.Worksheets.Count, b.Queries.Count, b.Worksheets("Sheet1").ChartObjects().Count,
             b.Worksheets("Sheet1").UsedRange.Address, b.Worksheets("Sheet1").Range("A1").Value)
            for b in [excel.app.Workbooks(i + 1) for i in range(excel.app.Workbooks.Count)]]


def run(folder: Path) -> None:
    first = on_worker(start_stand_in, "Class.xlsx", folder)
    second = on_worker(start_stand_in, "Sales.xlsx", folder)
    shown = [first.pid, second.pid]
    real_windows = session_mod._excel_windows

    def own_windows():
        mine = {e.pid for e in stand_ins} | ({session_mod._private.pid} if session_mod._private else set())
        return {pid: w for pid, w in real_windows().items() if pid in mine}

    session_mod._excel_windows = own_windows
    session_mod._visible_pids = lambda: sorted(shown)

    print("\nTwo instances, the workbook named")
    untouched = on_worker(state, first)
    range_action("write", range="B1:B3", workbook="Sales.xlsx", values=[[1], [2], [3]])
    sheet_action("add", name="Extra", workbook="Sales.xlsx")
    powerquery_action("create", name="Q", formula="let a = 1 in a", workbook="Sales.xlsx")
    chart = chart_action("create", sheet="Sheet1", source="Sheet1!B1:B3", chart_type="line", workbook="Sales.xlsx")["name"]
    chart_action("set_source", name=chart, source="Sheet1!B1:B2", workbook="Sales.xlsx")
    now = on_worker(state, second)[0]
    check("the right one changed", now[2:6] == (2, 1, 1, "$A$1:$B$3"), now)
    check("the other is untouched", on_worker(state, first) == untouched and untouched[0][1], on_worker(state, first))
    check("the untouched check can fail", on_worker(state, second) != untouched)

    print("\nTwo instances, nothing named")
    before = on_worker(state, first), on_worker(state, second)
    for label, call in {
        "write": lambda: range_action("write", range="A1", values=[["wrong"]]),
        "open": lambda: workbook_action("open", path=str(folder / "Class.xlsx")),
        "create": lambda: workbook_action("create"),
    }.items():
        text = refused(call)
        check(f"{label} is refused and names both", f"Class.xlsx@{first.pid}" in text and f"Sales.xlsx@{second.pid}" in text, text)
    check("nothing changed anywhere", (on_worker(state, first), on_worker(state, second)) == before)
    listed = workbook_action("list")["workbooks"]
    check("list shows both with their instance", [(w["name"], w["instance"]) for w in sorted(listed, key=lambda w: w["name"])]
          == [("Class.xlsx", first.pid), ("Sales.xlsx", second.pid)], listed)

    print("\nThe same name open in both")
    same = "Same.xlsx"
    for excel, sub in ((first, "a"), (second, "b")):
        workbook_action("create", path=str(folder / sub / same), instance=excel.pid)
    text = refused(lambda: range_action("write", range="A1", workbook=same, values=[["x"]]))
    check("refused with both addresses", f"{same}@{first.pid}" in text and f"{same}@{second.pid}" in text, text)
    range_action("write", range="A1", workbook=f"{same}@{second.pid}", values=[["second"]])
    seen = [on_worker(lambda e=e: e.app.Workbooks(same).Worksheets(1).Range("A1").Value) for e in (first, second)]
    check("name@instance writes to that one only", seen == [None, "second"], seen)
    got = range_action("read", range="A1", workbook=str(folder / "Class.xlsx").replace("\\", "/"))
    check("a full path works", "original" in str(got), got)

    print("\nA private instance beside them")
    beside = on_worker(state, first), on_worker(state, second)
    workbook_action("create", path=str(folder / "Job.xlsx"), instance="private")
    private_pid = session_mod._private.pid
    check("it is a new process", private_pid in running_excel_pids() and private_pid not in shown, private_pid)
    range_action("write", range="A1", workbook="Job.xlsx", values=[["private work"]])
    workbook_action("save", workbook="Job.xlsx")
    check("alerts stay off in there", on_worker(lambda: session_mod._private.app.DisplayAlerts) is False)
    snap = snapshot_action("snapshot", workbook="Job.xlsx")
    restored = snapshot_action("restore", snapshot_id=snap["id"])["opened_workbook"]
    check("a snapshot of private work opens in there", on_worker(lambda: session_mod._private.app.Workbooks(restored).Name) == restored)
    workbook_action("close", workbook=restored)
    snapshot_action("delete", snapshot_id=snap["id"])
    check("the two others did not notice", (on_worker(state, first), on_worker(state, second)) == beside)
    out = workbook_action("close", workbook="Job.xlsx")
    check("closing its last workbook ends it", out.get("private_instance_ended") is True and private_pid not in running_excel_pids(), out)
    workbook_action("open", path=str(folder / "Job.xlsx"), instance="private")
    check("the saved work is in the file", "private work" in str(range_action("read", range="A1", workbook="Job.xlsx")))

    def lock() -> None:
        book = first.app.Workbooks.Add()
        book.SaveAs(str(folder / "Locked.xlsx"), FileFormat=51, Password="synthetic")
        book.Close(False)

    on_worker(lock)
    text = refused(lambda: workbook_action("open", path=str(folder / "Locked.xlsx"), instance="private"))
    check("a protected file is refused, not asked about", "password-protected" in text, text)

    def stuck() -> str:
        with session.private_deadline(3):
            session_mod._private.app.Workbooks.Open(str(folder / "Locked.xlsx"))  # asks, unseen
        return "opened"

    text = refused(lambda: on_worker(stuck))
    check("a prompt nobody sees cannot hang the server", "NOT REFUSED" not in text and "timed out" not in text, text)
    workbook_action("open", path=str(folder / "Job.xlsx"), instance="private")
    check("and the next private job gets a new one", "private work" in str(range_action("read", range="A1", workbook="Job.xlsx")))
    private_pid = session_mod._private.pid
    workbook_action("close", instance="private")
    check("close instance=private ends it", private_pid not in running_excel_pids())

    print("\nOne instance, as before")
    on_worker(second.stop, True)
    shown.remove(second.pid or next(p for p in shown if p != first.pid))
    workbook_action("close", workbook=same)
    got = range_action("read", range="A1")
    check("no name needed", "original" in str(got), got)
    check("list keeps its old shape", all(set(w) == {"name", "active"} for w in workbook_action("list")["workbooks"]))


def let_go() -> bool:
    """Close the last stand-in the way a person would: the process must go without being ended."""
    import gc
    import time

    excel = stand_ins[0]
    pid = excel.pid
    session_mod._cached_app = session_mod._cached_pid = None
    gc.collect()
    app = excel._app
    for i in range(app.Workbooks.Count, 0, -1):
        app.Workbooks(i).Close(False)
    app.IgnoreRemoteRequests = excel._ignored_before
    app.Quit()
    del app
    excel._app = None
    gc.collect()
    for _ in range(40):
        if pid not in running_excel_pids():
            return True
        time.sleep(0.25)
    return False


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    before, started = running_excel_pids(), set()
    original = PrivateExcel.start

    def start(self) -> None:
        original(self)
        started.add(self.pid)

    PrivateExcel.start = start
    try:
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
            try:
                run(Path(folder))
                check("no reference of ours keeps a closed Excel alive", on_worker(let_go))
            finally:
                on_worker(session.close_private)
                for excel in stand_ins:
                    on_worker(excel.stop, True)
    finally:
        # Only our own: another program may start an Excel while this runs
        left = started & running_excel_pids()
        check("no Excel left behind", bool(started) and not left, left)
        check("no Excel of ours was one already open", not started & before, started & before)
    print(f"\n{'FAILED: ' + ', '.join(failures) if failures else 'all passed'}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
