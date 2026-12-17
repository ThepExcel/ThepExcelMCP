"""Evaluate Power Query M and return the value, or the engine's own error.

A private Excel does the work: hidden, started for the job and closed after it. It never goes
through ``ExcelSession``, so an Excel somebody has open is neither used nor touched.

How it works
------------
One workbook holds one query. The query receives a batch of M texts, runs each through
``Expression.Evaluate`` inside its own ``try``, and returns a typed description of every value as
JSON. One refresh answers the whole batch and an error stays with its own expression. A batch the
engine cannot finish (a crash, an endless loop) is halved until the expression that breaks it
stands alone.

Outside sources are refused before anything runs: a text that names a function reading a file, a
site, a database or a service gets a ``Refused`` error, and those functions are also missing from
the scope the texts run in. So no credential, privacy or permission dialog has a reason to appear.

Lifetime of the private Excel
-----------------------------
Its process is put in a Windows job that ends with this one, so a crash here leaves nothing
behind. ``IgnoreRemoteRequests`` keeps a file double-clicked in Explorer from opening inside the
hidden instance, and is put back before quitting because Excel saves it as a user setting.
"""

from __future__ import annotations

import json
import re
import threading
import time
from collections import defaultdict
from typing import Any, Callable, Iterable

import pythoncom
import win32api
import win32com.client
import win32con
import win32event
import win32job
import win32process
from fastmcp.exceptions import ToolError

QUERY_NAME = "ThepExcelEvaluate"
BATCH_SIZE = 50
MAX_EXPRESSIONS = 1000
REFRESH_TIMEOUT = 60.0  # seconds one batch may take before its Excel is ended and the batch halved
_CELL_CHARS = 30000  # an Excel cell holds 32,767 characters; longer answers span rows

# RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER: Excel is loading or between two steps
_BUSY = (-2147418111, -2147417846)

#: Library functions that read something outside the workbook, by the part before the first dot.
_EXTERNAL_FAMILIES = (
    "Access|ActiveDirectory|AdobeAnalytics|AdoDotNet|AnalysisServices|AzureDataExplorer|AzureStorage|Cdm|CommonDataService|"
    "Cube|Databricks|DataLake|Dataverse|DB2|DeltaLake|Dremio|Embedded|Essbase|Exchange|Fabric|Facebook|File|Folder|"
    "GoogleAnalytics|GoogleBigQuery|Graph|Hadoop|HdInsight|Hdfs|Hive|Html|Impala|Informix|Kusto|Lakehouse|MicrosoftGraph\\w*|MQ|"
    "MySQL|OData|Odbc|Office|OleDb|OneLake|Oracle|Parquet|Pdf|PostgreSQL|Power[A-Z]\\w*|Python|R|RData|Resource|Salesforce|SapBusiness\\w*|"
    "SapHana|SharePoint|Snowflake|Soda|Spark|Sql|SqlExpression|Sybase|Teradata|Warehouse|Web|WebAction"
)
_EXTERNAL = re.compile(
    rf"(?<![\w.])(?:(?:{_EXTERNAL_FAMILIES})\.[A-Za-z]\w*(?:\.[A-Za-z]\w*)*"
    r"|Excel\.(?:CurrentWorkbook|RichDocument|ShapeTable)|Geography\.FromService)(?![\w.])"
)
#: Same families, but these work only on values the expression already holds.
_PURE = frozenset({
    "Html.Table", "Pdf.Tables", "SqlExpression.SchemaFrom", "SqlExpression.ToExpression",
    "Cube.Transform", "RData.FromBinary", "Parquet.Document",
    "Access.Type", "R.Type",
})

# ── The M side ────────────────────────────────────────────────────────────────

_SERIALIZER = r'''
    Ser = (val as any, d as number) as any =>
        if val = null then [t = "null"]
        else if d > 8 then [t = "deep"]
        else if val is logical then [t = "logical", v = val]
        else if val is number then [t = "number", v = Number.ToText(val, "R", "en-US")]
        else if val is text then [t = "text", v = val]
        else if val is datetimezone then [t = "datetimezone", v = DateTimeZone.ToText(val, "yyyy-MM-ddTHH:mm:ss.FFFFFFFzzz", "en-US")]
        else if val is datetime then [t = "datetime", v = DateTime.ToText(val, "yyyy-MM-ddTHH:mm:ss.FFFFFFF", "en-US")]
        else if val is date then [t = "date", v = Date.ToText(val, "yyyy-MM-dd", "en-US")]
        else if val is time then [t = "time", v = Time.ToText(val, "HH:mm:ss.FFFFFFF", "en-US")]
        else if val is duration then [t = "duration", v = Number.ToText(Duration.TotalSeconds(val), "R", "en-US"),
            p = {Duration.Days(val), Duration.Hours(val), Duration.Minutes(val), Number.ToText(Duration.Seconds(val), "R", "en-US")}]
        else if val is binary then
            let b = Binary.Buffer(val), n = Binary.Length(b)
            in [t = "binary", len = n, v = Binary.ToText(Binary.Range(b, 0, List.Min({n, 4096})), BinaryEncoding.Base64)]
        else if val is list then
            let some = List.Buffer(List.FirstN(val, Limit + 1)), count = List.Count(some)
            in [t = "list", more = count > Limit,
                v = List.Transform(List.Positions(List.FirstN(some, Limit)), each Cell(() => some{_}, d + 1))]
        else if val is table then
            let names = Table.ColumnNames(val), rows = List.Buffer(Table.ToRecords(Table.FirstN(val, Limit + 1))), count = List.Count(rows)
            in [t = "table", n = names, c = Table.Schema(val)[TypeName], more = count > Limit,
                v = List.Transform(List.Positions(List.FirstN(rows, Limit)),
                        (r) => List.Transform(names, (c) => Cell(() => Record.Field(rows{r}, c), d + 1)))]
        else if val is record then
            [t = "record", n = Record.FieldNames(val),
             v = List.Transform(Record.FieldNames(val), (c) => Cell(() => Record.Field(val, c), d + 1))]
        else if val is function then [t = "function", v = TypeText(Value.Type(val), 0)]
        else if val is type then [t = "type", v = TypeText(val, 0)]
        else [t = "other"],
    Cell = (f as function, d as number) as any =>
        let a = try Ser(f(), d) in if a[HasError] then Err(a[Error], d) else a[Value],
    Err = (e as any, d as number) as record =>
        [t = "error", reason = try Text.From(e[Reason]) otherwise "Expression.Error",
         v = try Text.From(e[Message]) otherwise "", detail = if d > 6 then [t = "deep"] else try Ser(e[Detail], d + 2) otherwise [t = "null"]],
    TypeText = (y as type, d as number) as text =>
        let
            core = Type.NonNullable(y),
            fields = (rec as record) => Text.Combine(List.Transform(Record.FieldNames(rec), (c) =>
                        let f = Record.Field(rec, c), o = try f[Optional] otherwise false, ft = try f[Type] otherwise f
                        in (if o then "optional " else "") & c & " = " & @TypeText(ft, d + 1)), ", "),
            base = if Type.Is(core, type none) then "none"
                else if d > 4 then "any"
                else if Type.Is(core, type table) then (let f = try fields(Type.RecordFields(Type.TableRow(core))) otherwise ""
                    in if f = "" then "table" else "table [" & f & "]")
                else if Type.Is(core, type record) then (let f = try fields(Type.RecordFields(core)) otherwise "",
                        o = try Type.IsOpenRecord(core) otherwise true
                    in if f = "" and o then "record" else "[" & f & (if o then ", ..." else "") & "]")
                else if Type.Is(core, type list) then (let i = try @TypeText(Type.ListItem(core), d + 1) otherwise "any"
                    in if i = "any" then "list" else "{" & i & "}")
                else if Type.Is(core, type function) then (try
                        (let ps = Type.FunctionParameters(core), req = Type.FunctionRequiredParameters(core), names = Record.FieldNames(ps)
                         in "function (" & Text.Combine(List.Transform(List.Positions(names), (i) =>
                                (if i >= req then "optional " else "") & names{i} & " as " & @TypeText(Record.Field(ps, names{i}), d + 1)), ", ")
                            & ") as " & @TypeText(Type.FunctionReturn(core), d + 1))
                        otherwise "function")
                else (try #table(type table [x = core], {}) otherwise null),
            named = if base is text then base else
                let n = Table.Schema(base)[TypeName]{0} in
                if Text.StartsWith(n, "Any.") then "any"
                else if List.Contains({"Null.Type", "Logical.Type", "Number.Type", "Text.Type", "Date.Type", "Time.Type", "DateTime.Type",
                                       "DateTimeZone.Type", "Duration.Type", "Binary.Type", "Type.Type"}, n)
                then Text.Lower(Text.BeforeDelimiter(n, ".")) else n
        in (if Type.IsNullable(y) and not List.Contains({"any", "null"}, named) then "nullable " else "") & named,
'''

# The query must end in an expression, never in a step's name: with `in Out` the engine splits the
# steps apart and answers "A cyclic reference was encountered" for functions that call each other.
_QUERY = r'''let
    Limit = {limit},
{serializer}
    Blocked = {blocked},
    Base = Record.RemoveFields(#shared, Blocked, MissingField.Ignore),
    Env = Record.AddField(Base, "Shared.Environment", Base),
    Work = {work},
    One = (w as list) as list =>
        let
            text = (v as any) as text => Text.FromBinary(Json.FromValue(v), TextEncoding.Utf8),
            sent = try text(Cell(() => Expression.Evaluate(w{{1}}, Env), 0)),
            json = if sent[HasError] then text(Err(sent[Error], 0)) else sent[Value],
            parts = if Text.Length(json) <= {cell} then {{json}} else Splitter.SplitTextByRepeatedLengths({cell})(json)
        in List.Transform(List.Positions(parts), (i) => {{w{{0}}, i, "j" & parts{{i}}}})
in
    #table(type table [id = text, part = number, body = text], List.Combine(List.Transform(Work, One)))'''

_LIBRARY = (
    'let names = List.Transform(Record.FieldNames(#shared), each {_, 0, "n"}), '
    'all = names & {{Culture.Current, 1, "c"}} '
    "in #table(type table [id = text, part = number, body = text], all)"
)


def m_text(value: str) -> str:
    """A Python string as an M text literal."""
    out = value.replace("#(", "#(#)(").replace('"', '""')
    return '"' + out.replace("\r\n", "#(lf)").replace("\n", "#(lf)").replace("\r", "#(lf)").replace("\t", "#(tab)") + '"'


def normalize(expression: str) -> str:
    """Accept a formula-bar text too: a leading ``=`` and a trailing ``;`` are not part of the M."""
    return re.sub(r"^\s*=(?![=>])\s*", "", expression.strip()).rstrip().removesuffix(";").strip()


_TOKEN = re.compile(r'"(?:[^"]|"")*"|//[^\n]*|/\*.*?\*/|#shared\b', re.S)


def _outside_strings(expression: str) -> str:
    """``#shared`` would hand back every function; give it the same safe scope instead."""
    return _TOKEN.sub(lambda m: "Shared.Environment" if m.group(0) == "#shared" else m.group(0), expression)


def external_functions(expression: str) -> list[str]:
    """Names of library functions in *expression* that read an outside source, strings included
    (an inner ``Expression.Evaluate`` takes its code as a string), comments left out."""
    code = re.sub(r'("(?:[^"]|"")*")|//[^\n]*|/\*.*?\*/', lambda m: m.group(1) or " ", expression, flags=re.S)
    return sorted({m.group(0) for m in _EXTERNAL.finditer(code)} - _PURE)


def _refusal(names: list[str]) -> dict:
    return {"t": "error", "reason": "Refused", "detail": {"t": "null"},
            "v": f"{', '.join(names)} reads a source outside the expression; evaluate() runs self-contained M only."}


# ── The private Excel ─────────────────────────────────────────────────────────

def _job_limits(job, flags: int) -> dict:
    info = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
    info["BasicLimitInformation"]["LimitFlags"] = flags
    return info


class PrivateEngine:
    """A hidden Excel of its own, used from the thread that created it.

    ::

        with PrivateEngine() as engine:
            engine.evaluate(["List.Sum({1, 2})", "Text.Upper()"])
    """

    def __init__(self, refresh_timeout: float = REFRESH_TIMEOUT) -> None:
        self.refresh_timeout = refresh_timeout
        self.library: frozenset[str] = frozenset()
        self.culture = ""
        self._app = self._book = self._query = self._table = None
        self._pid = 0
        self._job = None
        self._ignored_before = False

    def __enter__(self) -> "PrivateEngine":
        pythoncom.CoInitialize()
        try:
            self._start()
        except BaseException:
            self.close()
            pythoncom.CoUninitialize()
            raise
        return self

    def __exit__(self, *_exc) -> None:
        self.close()
        pythoncom.CoUninitialize()

    # lifetime

    def _start(self) -> None:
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
        self._set(app, "EnableEvents", False)
        self._ignored_before = bool(self._call(lambda: app.IgnoreRemoteRequests))
        self._set(app, "IgnoreRemoteRequests", True)
        self._book = self._call(lambda: app.Workbooks.Add())
        rows = self._refresh(_LIBRARY)
        self.library = frozenset(r[0] for r in rows if r[2] == "n") - {QUERY_NAME}
        self.culture = next((r[0] for r in rows if r[2] == "c"), "")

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

    def close(self) -> None:
        """Quit the private Excel; end its process if it does not go by itself."""
        app, self._app = self._app, None
        book, self._book = self._book, None
        self._query = self._table = None
        if app is not None and self._taken_over(app, book):
            return
        self._quietly(lambda: app.Quit())
        app = book = None  # Excel stays while somebody holds a reference
        self._end_process(grace=5.0)

    def _taken_over(self, app, book) -> bool:
        """Close our workbook. If another one is open in this instance somebody put it there:
        hand the window over to them instead of quitting under their work."""
        self._quietly(lambda: setattr(app, "IgnoreRemoteRequests", self._ignored_before))
        if book is not None:
            self._quietly(lambda: book.Close(False))
        if not self._quietly(lambda: app.Workbooks.Count):
            return False
        if self._job is not None:
            win32job.SetInformationJobObject(
                self._job, win32job.JobObjectExtendedLimitInformation, _job_limits(self._job, 0))
            self._job.Close()
        self._job, self._pid = None, 0
        for name in ("EnableEvents", "DisplayAlerts", "Visible", "UserControl"):
            self._quietly(lambda name=name: setattr(app, name, True))
        return True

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

    def _refresh(self, formula: str) -> list[tuple]:
        """Give the query this M, refresh it, and return its rows. Raises on an engine failure."""
        if self._query is None:
            self._query = self._call(lambda: self._book.Queries.Add(QUERY_NAME, formula))
            sheet = self._call(lambda: self._book.Worksheets(1))
            source = f"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={QUERY_NAME}"
            cell = self._call(lambda: sheet.Range("A1"))
            table = self._call(lambda: sheet.ListObjects.Add(0, source, None, 1, cell))
            self._table = self._call(lambda: table.QueryTable)
            self._set(self._table, "CommandType", 2)
            self._set(self._table, "CommandText", f"SELECT * FROM [{QUERY_NAME}]")
            self._set(self._table, "BackgroundQuery", False)
            self._set(self._table, "AdjustColumnWidth", False)
        else:
            self._set(self._query, "Formula", formula)
        expired = threading.Event()

        def end() -> None:
            expired.set()
            try:
                handle = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, pid)
                win32api.TerminateProcess(handle, 1)
                handle.Close()
            except Exception:
                pass

        pid = self._pid
        watchdog = threading.Timer(self.refresh_timeout, end)
        watchdog.daemon = True
        watchdog.start()
        try:
            self._call(lambda: self._table.Refresh(False))
            rows = self._call(lambda: self._table.ResultRange.Value)
        except Exception as exc:
            if expired.is_set():
                raise TimeoutError(f"no answer within {self.refresh_timeout:g} s") from exc
            raise
        finally:
            watchdog.cancel()
        return list(rows[1:])

    def _restart(self) -> None:
        self._app = self._book = self._query = self._table = None  # the process is gone
        self._end_process()
        self._start()

    def _alive(self) -> bool:
        try:
            return self._app is not None and bool(self._call(lambda: self._app.Name, wait=5))
        except Exception:
            return False

    # evaluating

    def evaluate_typed(self, expressions: Iterable[str], max_items: int = 100) -> list[dict]:
        """One typed value per expression, in order. ``t`` names the kind; see ``_SERIALIZER``."""
        texts = [normalize(e) for e in expressions]
        answers: list[dict | None] = []
        for text in texts:
            outside = external_functions(text)
            answers.append(_refusal(outside) if outside else None)
        todo = [i for i, a in enumerate(answers) if a is None]
        for start in range(0, len(todo), BATCH_SIZE):
            chunk = todo[start:start + BATCH_SIZE]
            for i, answer in self._batch({i: texts[i] for i in chunk}, max_items).items():
                answers[i] = answer
        return [a or {"t": "error", "reason": "Engine", "v": "no answer came back", "detail": {"t": "null"}}
                for a in answers]

    def _batch(self, work: dict[int, str], limit: int) -> dict[int, dict]:
        listing = "{" + ",\n".join(f'{{"{i}", {m_text(_outside_strings(t))}}}' for i, t in work.items()) + "}"
        blocked = "{" + ", ".join(m_text(n) for n in sorted(self._blocked())) + "}"
        formula = _QUERY.format(limit=limit, serializer=_SERIALIZER, blocked=blocked, work=listing, cell=_CELL_CHARS)
        try:
            rows = self._refresh(formula)
        except Exception as exc:
            if not self._alive():
                self._restart()
            if len(work) == 1:
                reason = "Timeout" if isinstance(exc, TimeoutError) else "Engine"
                return {next(iter(work)): {"t": "error", "reason": reason, "v": _com_message(exc), "detail": {"t": "null"}}}
            items = list(work.items())
            half = len(items) // 2
            return self._batch(dict(items[:half]), limit) | self._batch(dict(items[half:]), limit)
        parts: dict[int, dict[int, str]] = defaultdict(dict)
        for key, part, body in rows:
            parts[int(key)][int(part)] = str(body)[1:]
        return {k: json.loads("".join(p[i] for i in sorted(p))) for k, p in parts.items()}

    def _blocked(self) -> set[str]:
        return {QUERY_NAME} | {n for n in self.library if external_functions(n)}

    def evaluate(self, expressions: Iterable[str], max_items: int = 100) -> list[dict]:
        """One result per expression, in order, as ``describe`` shapes it."""
        return [describe(v) for v in self.evaluate_typed(expressions, max_items)]


def _com_message(exc: Exception) -> str:
    info = getattr(exc, "excepinfo", None)
    return str((info and info[2]) or exc).strip()


# ── Typed value → what a caller reads ─────────────────────────────────────────

_BARE_FIELD = re.compile(r"[A-Za-z_][\w.]*(?: [\w.]+)*")


def _field(name: str) -> str:
    return name if _BARE_FIELD.fullmatch(name) else "#" + m_text(name)


def _clock(text: str) -> str:
    return ", ".join(str(int(x)) if "." not in x else x.lstrip("0") if not x.startswith("00.") else x[1:]
                     for x in text.split(":"))


def to_m(value: dict) -> str:
    """A typed value written as M. An error, a function or a cut-off list is not a literal and
    shows as a short note in its place."""
    kind, v = value["t"], value.get("v")
    if kind == "null":
        return "null"
    if kind == "logical":
        return "true" if v else "false"
    if kind == "number":
        return {"NaN": "#nan", "∞": "#infinity", "Infinity": "#infinity", "-∞": "-#infinity",
                "-Infinity": "-#infinity"}.get(v, v)
    if kind == "text":
        return m_text(v)
    if kind == "date":
        return "#date({})".format(", ".join(str(int(x)) for x in v.split("-")))
    if kind == "time":
        return f"#time({_clock(v)})"
    if kind in ("datetime", "datetimezone"):
        day, clock = v.split("T")
        head = ", ".join(str(int(x)) for x in day.split("-"))
        if kind == "datetime":
            return f"#datetime({head}, {_clock(clock)})"
        at, sign, hours, minutes = re.fullmatch(r"(.+)([+-])(\d\d):(\d\d)", clock).groups()
        sign = "-" if sign == "-" else ""
        return f"#datetimezone({head}, {_clock(at)}, {sign}{int(hours)}, {sign if int(minutes) else ''}{int(minutes)})"
    if kind == "duration":
        return "#duration({})".format(", ".join(str(x) for x in value["p"]))
    if kind == "binary":
        note = "" if value["len"] <= 4096 else f" /* first 4096 of {value['len']} bytes */"
        return f"#binary({m_text(v)}){note}"
    if kind == "list":
        return "{" + ", ".join([to_m(x) for x in v] + (["…"] if value["more"] else [])) + "}"
    if kind == "record":
        return "[" + ", ".join(f"{_field(n)} = {to_m(x)}" for n, x in zip(value["n"], v)) + "]"
    if kind == "table":
        columns = ", ".join(f"{_field(n)} = {c}" for n, c in zip(value["n"], value["c"]))
        rows = ["{" + ", ".join(to_m(c) for c in r) + "}" for r in v] + (["…"] if value["more"] else [])
        return f"#table(type table [{columns}], {{{', '.join(rows)}}})"
    if kind == "type":
        return v if re.match(r"(?:nullable )?[A-Z]\w*\.Type$", v) else f"type {v}"
    if kind == "error":
        return f"error {value['reason']}: {v}"
    return v if kind == "function" else f"({kind})"


def to_plain(value: dict) -> Any:
    """A typed value as JSON: numbers, text, lists and objects; dates and times in ISO form;
    a duration in seconds; a binary in base64."""
    kind, v = value["t"], value.get("v")
    if kind in ("null", "deep", "other"):
        return None
    if kind in ("number", "duration"):
        number = float(v.replace("∞", "inf")) if not re.fullmatch(r"-?\d+", v) else int(v)
        return number if abs(number) < float("inf") else v  # NaN and the infinities stay text
    if kind == "list":
        return [to_plain(x) for x in v]
    if kind == "record":
        return {n: to_plain(x) for n, x in zip(value["n"], v)}
    if kind == "table":
        return [{n: to_plain(c) for n, c in zip(value["n"], r)} for r in v]
    if kind == "error":
        return {"error": {"reason": value["reason"], "message": v, "detail": to_plain(value["detail"])}}
    return v


def describe(value: dict) -> dict:
    """The public shape of one result."""
    if value["t"] == "error":
        return {"ok": False, **to_plain(value)}
    out = {"ok": True, "type": value["t"], "value": to_plain(value), "m": to_m(value)}
    if value["t"] == "table":
        out["columns"] = [{"name": n, "type": c} for n, c in zip(value["n"], value["c"])]
    if value.get("more"):
        out["truncated"] = True
    return out


# ── The tool action ───────────────────────────────────────────────────────────

def evaluate(expressions: list[str], max_items: int = 100) -> dict:
    """Start a private Excel, evaluate, close it. Runs on a thread of its own, so neither the
    caller's COM state nor the shared session worker is involved."""
    if not expressions or not all(isinstance(e, str) and e.strip() for e in expressions):
        raise ToolError("action='evaluate' requires 'formula' or 'formulas': M text, none of them empty.")
    if len(expressions) > MAX_EXPRESSIONS:
        raise ToolError(f"action='evaluate' takes at most {MAX_EXPRESSIONS} expressions a call; got {len(expressions)}.")
    if not 1 <= max_items <= 1000:
        raise ToolError("'max_items' must be between 1 and 1000.")
    box: dict[str, Any] = {}

    def work() -> None:
        try:
            with PrivateEngine() as engine:
                box["results"] = engine.evaluate(expressions, max_items)
                box["culture"] = engine.culture
        except Exception as exc:  # carried over to the calling thread
            box["failed"] = exc

    thread = threading.Thread(target=work, name="pq-evaluate", daemon=True)
    thread.start()
    thread.join()
    if "failed" in box:
        raise ToolError(f"evaluate: the private Excel could not do it: {_com_message(box['failed'])}")
    return {"results": box["results"], "count": len(expressions),
            "errors": sum(not r["ok"] for r in box["results"]), "culture": box["culture"]}
