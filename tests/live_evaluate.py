"""Live proof of excel_powerquery(action="evaluate") against the real M engine.

    uv run python tests/live_evaluate.py
    uv run python tests/live_evaluate.py --beside-visible   # also the two checks that put a window on screen

Separate from smoke_com.py, which attaches to a running Excel: this action must never do that.
Checks values, errors, refusals and recovery, then that the Excel processes and the DDE setting
are the same after as before. ``--beside-visible`` shows Excel for a few seconds.
"""

from __future__ import annotations

import argparse
import sys
import time
import winreg
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _excel_lifecycle import running_excel_pids  # noqa: E402

from thepexcel_mcp.domains import pq_evaluate as pe  # noqa: E402
from thepexcel_mcp.domains.powerquery import powerquery_action  # noqa: E402

LOOP = "List.Count(List.Generate(() => 0, each true, each _ + 1))"

# expression → the M literal expected back, or ("error", reason, part of the message)
CASES = [
    ("1 + 1", "2"),
    ("= List.Select({1, -3, 4}, each _ > 0)", "{1, 4}"),
    ("let a = 2, b = a * 3 in b", "6"),
    ("null", "null"),
    ('"ก""b#(lf)c"', '"ก""b#(lf)c"'),
    ("#date(2025, 1, 8)", "#date(2025, 1, 8)"),
    ("#datetimezone(2025, 1, 8, 9, 5, 0.5, 7, 0)", "#datetimezone(2025, 1, 8, 9, 5, 0.5, 7, 0)"),
    ("#duration(1, 2, 3, 4)", "#duration(1, 2, 3, 4)"),
    ("[a = 1, b = {2, [c = 3]}]", "[a = 1, b = {2, [c = 3]}]"),
    ("#table(type table [A = Int64.Type, B = text], {{1, \"x\"}, {2, null}})",
     "#table(type table [A = Int64.Type, B = Text.Type], {{1, \"x\"}, {2, null}})"),
    ("type table [A = number]", "type table [A = number]"),
    ("type {text}", "type {text}"),
    ("(x as number, optional y) => x", "function (x as number, optional y as any) as any"),
    ("#binary({1, 2, 3})", '#binary("AQID")'),
    ("0 / 0", "#nan"),
    ("Text.Length(Text.Repeat(\"ก\", 70000))", "70000"),
    ('{1, error "boom"}', "{1, error Expression.Error: boom}"),
    ('Expression.Evaluate("List.Sum({1, 2})", #shared)', "3"),
    ('Number.FromText("abc")', ("error", "DataFormat.Error", "convert to Number")),
    ("Text.Upper()", ("error", "Expression.Error", "0 arguments")),
    ("List.Sum({1, 2", ("error", "Expression.Error", "Token")),
    ('text.upper("a")', ("error", "Expression.Error", "text.upper")),
    ('Table.SelectColumns(#table({"A"}, {{1}}), "B")', ("error", "Expression.Error", "'B'")),
    ('Sql.Database("server", "db")', ("error", "Refused", "Sql.Database")),
    ('Record.HasFields(#shared, {"Web.Contents", "List.Sum"})', "true"),
    ('Record.Field(#shared, "Web." & "Contents")("https://example.com")', ("error", "Refused", "outside")),
    ("Excel.CurrentWorkbook()", ("error", "Refused", "Excel.CurrentWorkbook")),
]

failures: list[str] = []


def check(name: str, ok: bool, seen: object = "") -> None:
    print(f"  [{'PASS' if ok else 'FAIL'}] {name}" + ("" if ok else f"  saw {str(seen)[:300]}"))
    if not ok:
        failures.append(name)


def dde_setting() -> object:
    """Excel's saved options, which is where IgnoreRemoteRequests would be left behind."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\16.0\Excel\Options") as key:
            return {n: winreg.QueryValueEx(key, n)[0] for n in ("Options", "Options3", "Options5", "OptionFormat")
                    if _has(key, n)}
    except OSError:
        return None


def _has(key, name: str) -> bool:
    try:
        winreg.QueryValueEx(key, name)
        return True
    except OSError:
        return False


def values() -> None:
    out = powerquery_action("evaluate", formulas=[m for m, _ in CASES])
    for (m, want), got in zip(CASES, out["results"]):
        if isinstance(want, str):
            check(m, got["ok"] and got["m"] == want, got)
        else:
            check(m, not got["ok"] and got["error"]["reason"] == want[1] and want[2] in got["error"]["message"], got)
    check("error count", out["errors"] == sum(not isinstance(w, str) for _, w in CASES), out["errors"])
    # A checker that cannot fail proves nothing: a wrong expectation must show
    check("a wrong expectation is noticed", out["results"][0]["m"] != "3", out["results"][0])


def recovery() -> None:
    with pe.PrivateEngine(refresh_timeout=8) as engine:
        out = engine.evaluate(["1", LOOP, "3"])
        check("an endless loop costs only itself", [r["ok"] for r in out] == [True, False, True], out)
        check("and says so", out[1].get("error", {}).get("reason") == "Timeout", out[1])
        many = engine.evaluate([f"{i} * 2" for i in range(120)])
        check("120 expressions in order", [r["value"] for r in many] == [i * 2 for i in range(120)])


def taken_over() -> None:
    """A workbook somebody opened inside the hidden instance survives close()."""
    engine = pe.PrivateEngine().__enter__()
    app, pid = engine._app, engine._pid
    theirs = app.Workbooks.Add()
    theirs.Worksheets(1).Range("A1").Value = "theirs"
    engine.close()
    alive = pid in running_excel_pids()
    check("somebody else's workbook is left open", alive and theirs.Worksheets(1).Range("A1").Value == "theirs", alive)
    if alive:
        app.DisplayAlerts = False
        theirs.Close(False)
        app.Quit()


def beside_visible() -> None:
    import win32com.client

    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.Visible = True
        book = app.Workbooks.Add()
        book.Worksheets(1).Range("A1").Value = "mine"
        before = (app.Workbooks.Count, book.Name, book.Queries.Count, book.Worksheets.Count)
        out = powerquery_action("evaluate", formula="1 + 1")
        after = (app.Workbooks.Count, book.Name, book.Queries.Count, book.Worksheets.Count)
        check("a visible workbook is untouched",
              out["results"][0]["value"] == 2 and before == after and app.Visible
              and book.Worksheets(1).Range("A1").Value == "mine", (before, after))
        book.Close(False)
    finally:
        app.Quit()


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--beside-visible", action="store_true")
    args = ap.parse_args()
    pids, options = running_excel_pids(), dde_setting()
    started: set[int] = set()
    original = pe.PrivateEngine._start

    def start(self) -> None:
        original(self)
        started.add(self._pid)

    pe.PrivateEngine._start = start
    values()
    recovery()
    if args.beside_visible:
        beside_visible()
        taken_over()
    time.sleep(1)
    now = running_excel_pids()
    check("the private Excels are all gone", bool(started) and not started & now, started & now)
    check("no private Excel was one already open", not started & pids, started & pids)
    check("Excel's saved options are unchanged", dde_setting() == options, (options, dde_setting()))
    print(f"\n{'FAILED: ' + ', '.join(failures) if failures else 'all passed'}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
