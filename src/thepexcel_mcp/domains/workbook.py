"""Workbook-level operations: list, info, open, save, close."""

from __future__ import annotations

import os

from fastmcp.exceptions import ToolError

from ..session import ExcelSession, excel_guard

_session = ExcelSession()

PRIVATE_OPEN_SECONDS = 60.0


def workbook_action(
    action: str,
    workbook: str | None = None,
    path: str | None = None,
    instance: str | int | None = None,
) -> dict:
    """Dispatch a workbook action.

    Actions
    -------
    list
        Return names + active-flag for every open workbook. With several Excels open,
        or a private one, each entry also says which ``instance`` holds it.
    info
        Return sheet / table / query / defined-name counts for a workbook.
    open
        Open a workbook from a file path (requires ``path``).
    save
        Save the workbook (Ctrl+S equivalent).
    close
        Close without saving. Does NOT prompt — caller's responsibility.
    create
        Create a new blank workbook via Workbooks.Add(). If ``path`` is given,
        immediately SaveAs to that path (format inferred from extension).
        Returns the new workbook name.
    save_as
        SaveAs the active/named workbook to a new ``path``. File format is
        inferred from the extension (.xlsx=51, .xlsm=52, .xlsb=50, .xls=56,
        .csv=6). DisplayAlerts is suppressed to avoid overwrite prompts.

    ``instance`` (open / create): an instance number from ``list``, or "private" for a hidden
    Excel of our own. It ends when its last workbook is closed, with
    close + instance="private", or when the server stops.
    """
    # Validate args outside run_com (pure Python, no COM needed)
    if action == "open" and not path:
        raise ToolError("action='open' requires the 'path' parameter.")
    if action == "save_as" and not path:
        raise ToolError("action='save_as' requires the 'path' parameter.")
    if action not in ("list", "info", "open", "save", "close", "create", "save_as"):
        raise ToolError(
            f"Unknown action '{action}'. Valid: list, info, open, save, close, create, save_as."
        )
    if instance is not None and action not in ("open", "create") and not (
            action == "close" and str(instance).lower() == "private" and not workbook):
        raise ToolError("'instance' goes with open and create, or close with instance=\"private\" "
                        "and no workbook. Elsewhere name the workbook: \"Book1@<instance>\".")
    return _session.run_com(_dispatch, action, workbook, path, instance)


def _dispatch(action: str, workbook: str | None, path: str | None, instance: str | int | None = None) -> dict:
    """Executed on the COM worker thread."""
    if action == "list":
        return _list()
    if action == "info":
        return _info(workbook)
    if action == "open":
        return _open(path, instance)
    if action == "save":
        return _save(workbook)
    if action == "create":
        return _create(path, instance)
    if action == "save_as":
        return _save_as(workbook, path)
    if instance is not None:  # close the private Excel and all in it
        return {"closed": "private instance", "was_open": _session.close_private()}
    return _close(workbook)  # action == "close"


def _list() -> dict:
    found = list(_session.instances())
    if len(found) > 1 or any(own for _, _, own in found):
        return _list_instances(found)
    app = _session.get_app()
    active_name = app.ActiveWorkbook.Name if app.ActiveWorkbook else None
    workbooks = []
    for i in range(app.Workbooks.Count):
        wb = app.Workbooks(i + 1)  # bind once — avoid a second indexed COM call per item
        workbooks.append({"name": wb.Name, "active": wb.Name == active_name})
    return {"workbooks": workbooks, "count": len(workbooks)}


def _list_instances(found: list) -> dict:
    workbooks = []
    for number, app, own in found:
        active = app.ActiveWorkbook
        active_name = active.Name if active else None
        for i in range(app.Workbooks.Count):
            name = app.Workbooks(i + 1).Name
            workbooks.append({"name": name, "active": name == active_name, "instance": number}
                             | ({"private": True} if own else {}))
    return {"workbooks": workbooks, "count": len(workbooks), "instances": len(found)}


def _info(workbook: str | None) -> dict:
    wb = _session.get_workbook(workbook)
    # Single pass over sheets: bind each sheet once, collect its name AND
    # ListObjects.Count together (was two separate loops over the same sheets).
    sheet_names = []
    table_count = 0
    for i in range(wb.Sheets.Count):
        ws = wb.Sheets(i + 1)
        sheet_names.append(ws.Name)
        table_count += ws.ListObjects.Count
    # Count queries
    query_count = wb.Queries.Count
    # Count defined names
    name_count = wb.Names.Count
    return {
        "name": wb.Name,
        "path": wb.FullName,
        "sheets": sheet_names,
        "sheet_count": len(sheet_names),
        "table_count": table_count,
        "query_count": query_count,
        "defined_name_count": name_count,
        "saved": wb.Saved,
    }


def _open(path: str, instance: str | int | None = None) -> dict:
    app = _session.app_for(instance)
    private = instance is not None and str(instance).lower() == "private"
    try:
        if private:
            # Nobody can answer a prompt in there. Excel asks for a missing password even with
            # alerts off, so an encrypted file never reaches it, and any other prompt ends the
            # private instance instead of hanging this server.
            if _is_encrypted(path):
                raise ToolError(f"'{path}' is password-protected. Open it in the visible Excel and type the password there.")
            with _session.private_deadline(PRIVATE_OPEN_SECONDS):
                wb = app.Workbooks.Open(_winpath(path), UpdateLinks=0, IgnoreReadOnlyRecommended=True)
        else:
            wb = app.Workbooks.Open(_winpath(path))
        return {"opened": wb.Name, "path": wb.FullName} | ({"private": True} if private else {})
    except ToolError:
        raise
    except Exception as e:
        raise _session.wrap(e, f"Cannot open '{path}'")


def _is_encrypted(path: str) -> bool:
    """An .xlsx family file is a zip; encrypted with a password it becomes an OLE container."""
    if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".xlam"):
        return False
    try:
        with open(path, "rb") as file:
            return file.read(8) == bytes.fromhex("D0CF11E0A1B11AE1")
    except OSError:
        return False  # let Excel say what is wrong with it


def _save(workbook: str | None) -> dict:
    wb = _session.get_workbook(workbook)
    try:
        with excel_guard(wb.Application):
            wb.Save()
        return {"saved": wb.Name}
    except Exception as e:
        raise _session.wrap(e, "Save failed")


def _close(workbook: str | None) -> dict:
    wb = _session.get_workbook(workbook)
    name = wb.Name
    app = wb.Application
    private = _session.is_private(app)
    try:
        with excel_guard(app):
            wb.Close(SaveChanges=False)
        if private is True:
            del wb, app
            return {"closed": name, "private_instance_ended": _session.close_private(only_if_empty=True)}
        return {"closed": name}
    except Exception as e:
        raise _session.wrap(e, "Close failed")


# XlFileFormat enum values used for SaveAs
_FILE_FORMAT = {
    ".xlsx": 51,   # xlOpenXMLWorkbook
    ".xlsm": 52,   # xlOpenXMLWorkbookMacroEnabled
    ".xlsb": 50,   # xlExcel12 (binary)
    ".xls":  56,   # xlExcel8
    ".csv":   6,   # xlCSV
}


def _infer_file_format(path: str) -> int:
    """Return the XlFileFormat constant for path's extension.

    Raises ToolError for unrecognised extensions.
    """
    import os
    ext = os.path.splitext(path)[1].lower()
    fmt = _FILE_FORMAT.get(ext)
    if fmt is None:
        raise ToolError(
            f"Cannot infer file format from extension '{ext}'. "
            f"Supported: {', '.join(_FILE_FORMAT)}."
        )
    return fmt


def _winpath(path: str) -> str:
    """Normalise a user-supplied path for the Excel COM API.

    Excel's ``Workbooks.Open`` / ``SaveAs`` mis-handle forward slashes: a path like
    ``D:/Cowork-Demo/x.xlsx`` came back as ``Microsoft Excel cannot access the file
    'D:\//Cowork-Demo/AC218400'`` (seen 2026-08-16 from a Cowork session, which
    writes POSIX-style paths by habit). ``os.path.normpath`` turns every ``/`` into ``\``
    on Windows and collapses ``..``; it leaves already-correct paths untouched."""
    return os.path.normpath(path)


def _save_target(path: str) -> str:
    """Return the COM-ready path for a SaveAs, creating its folder if missing.

    Excel's SaveAs cannot create folders: a missing one fails as
    ``cannot access the file '<folder>\\D4011000'``."""
    target = _winpath(path)
    folder = os.path.dirname(target)
    if folder:
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError as e:
            raise ToolError(f"Cannot create folder '{folder}': {e}") from e
    return target


def _create(path: str | None, instance: str | int | None = None) -> dict:
    """Create a new blank workbook. If path is given, SaveAs immediately."""
    fmt = _infer_file_format(path) if path else None
    target = _save_target(path) if path else None
    app = _session.app_for(instance)
    wb = None
    try:
        with excel_guard(app):
            wb = app.Workbooks.Add()
            name = wb.Name
            if target:
                wb.SaveAs(target, FileFormat=fmt)
                name = wb.Name
        return {"created": name, "path": wb.FullName if path else None}
    except Exception as e:
        # A failed SaveAs would leave an unsaved BookN open behind the error.
        if wb is not None and target:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if isinstance(e, ToolError):
            raise
        raise _session.wrap(e, "Create workbook failed")


def _save_as(workbook: str | None, path: str) -> dict:
    """SaveAs an existing workbook to a new path, inferring format from extension."""
    wb = _session.get_workbook(workbook)
    fmt = _infer_file_format(path)
    target = _save_target(path)
    try:
        with excel_guard(wb.Application):
            wb.SaveAs(target, FileFormat=fmt)
        return {"saved_as": wb.Name, "path": wb.FullName}
    except ToolError:
        raise
    except Exception as e:
        raise _session.wrap(e, f"SaveAs to '{path}' failed")
