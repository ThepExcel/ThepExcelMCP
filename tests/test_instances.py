"""Unit tests for choosing the right Excel when several run — no Excel required.

Live counterpart, with real instances: tests/live_instances.py.
"""

from __future__ import annotations

from unittest.mock import MagicMock

import pytest
from fastmcp.exceptions import ToolError

import thepexcel_mcp.session as session_mod
from thepexcel_mcp.domains.workbook import workbook_action
from thepexcel_mcp.session import ExcelSession, excel_guard


class FakeBook:
    def __init__(self, name: str, folder: str = "") -> None:
        self.Name = name
        self.FullName = f"{folder}\\{name}" if folder else name


class FakeApp:
    def __init__(self, *books: FakeBook) -> None:
        self.books = list(books)
        self.Name = "Microsoft Excel"
        self.ActiveWorkbook = self.books[0] if self.books else None

    @property
    def Workbooks(self):
        def lookup(key):
            if isinstance(key, int):
                return self.books[key - 1]
            for b in self.books:
                if b.Name.lower() == key.lower():
                    return b
            raise Exception("Subscript out of range")

        collection = MagicMock(side_effect=lookup)
        collection.Count = len(self.books)
        return collection


@pytest.fixture
def excels(monkeypatch):
    """excels(visible={pid: app}, hidden={pid: app}, private=(pid, app)) sets the scene."""
    def scene(visible=None, hidden=None, private=None):
        visible, hidden = visible or {}, hidden or {}
        apps = visible | hidden
        monkeypatch.setattr(session_mod, "_visible_pids", lambda: sorted(visible))
        monkeypatch.setattr(session_mod, "_hidden_pids", lambda: sorted(hidden))
        monkeypatch.setattr(session_mod, "_app_of_pid", apps.get)
        monkeypatch.setattr(session_mod, "_enum_rot_workbooks", lambda name: None)
        monkeypatch.setattr(session_mod, "_maybe_earlybind", lambda app: app)
        monkeypatch.setattr(session_mod, "_cached_app", None)
        monkeypatch.setattr(session_mod, "_cached_pid", None)
        own = None
        if private:
            own = MagicMock(pid=private[0], app=private[1])
        monkeypatch.setattr(session_mod, "_private", own)
        return ExcelSession()
    return scene


class TestNamedWorkbook:
    def test_found_in_the_second_instance(self, excels):
        target = FakeBook("Sales.xlsx")
        s = excels({1: FakeApp(FakeBook("Class.xlsx")), 2: FakeApp(target)})
        assert s.get_workbook("sales.xlsx") is target

    def test_same_name_twice_is_refused_then_addressable(self, excels):
        a, b = FakeBook("Book1", "C:\\a"), FakeBook("Book1", "C:\\b")
        s = excels({1: FakeApp(a), 2: FakeApp(b)})
        with pytest.raises(ToolError, match=r"Book1@1, Book1@2"):
            s.get_workbook("Book1")
        assert s.get_workbook("Book1@2") is b
        assert s.get_workbook("c:/a/Book1") is a

    def test_at_sign_in_a_real_file_name(self, excels):
        odd = FakeBook("sales@2.xlsx")
        assert excels({1: FakeApp(odd)}).get_workbook("sales@2.xlsx") is odd

    def test_private_workbook_is_found_by_name(self, excels):
        own = FakeBook("Job.xlsx")
        s = excels({1: FakeApp(FakeBook("Class.xlsx"))}, private=(9, FakeApp(own)))
        assert s.get_workbook("Job.xlsx") is own

    def test_other_hidden_instance_only_by_name(self, excels):
        hid = FakeBook("Batch.xlsx")
        s = excels({1: FakeApp(FakeBook("Class.xlsx"))}, hidden={5: FakeApp(hid)})
        assert s.get_workbook("Batch.xlsx") is hid
        assert s.get_workbook().Name == "Class.xlsx"

    def test_not_found_lists_every_instance(self, excels):
        s = excels({1: FakeApp(FakeBook("A.xlsx")), 2: FakeApp(FakeBook("B.xlsx"))})
        with pytest.raises(ToolError, match=r"A\.xlsx.*B\.xlsx"):
            s.get_workbook("C.xlsx")


class TestNoName:
    def test_several_visible_is_refused_with_the_choices(self, excels):
        s = excels({1: FakeApp(FakeBook("A.xlsx")), 2: FakeApp(FakeBook("B.xlsx"))})
        with pytest.raises(ToolError, match=r"A\.xlsx@1.*B\.xlsx@2"):
            s.get_workbook()

    def test_a_second_instance_ends_the_cached_default(self, excels, monkeypatch):
        s = excels({1: FakeApp(FakeBook("A.xlsx"))})
        assert s.get_workbook().Name == "A.xlsx"
        monkeypatch.setattr(session_mod, "_visible_pids", lambda: [1, 2])
        with pytest.raises(ToolError, match="2 Excel instances"):
            s.get_workbook()

    def test_hidden_excel_is_never_the_default(self, excels, monkeypatch):
        s = excels(hidden={5: FakeApp(FakeBook("Batch.xlsx"))})
        monkeypatch.setenv("THEPEXCEL_MCP_AUTOLAUNCH", "0")
        with pytest.raises(ToolError, match="not running"):
            s.get_workbook()

    def test_private_is_the_default_only_when_alone(self, excels):
        own = FakeApp(FakeBook("Job.xlsx"))
        assert excels(private=(9, own)).get_workbook().Name == "Job.xlsx"
        assert excels({1: FakeApp(FakeBook("Class.xlsx"))}, private=(9, own)).get_workbook().Name == "Class.xlsx"

    def test_registered_excel_is_refused_when_it_is_another_process(self, excels, monkeypatch):
        s = excels({1: None})
        monkeypatch.setattr(session_mod.win32com.client, "GetActiveObject", MagicMock())
        monkeypatch.setattr(session_mod, "_pid_of", lambda app: 5)
        with pytest.raises(ToolError, match="start screen"):
            s.get_app()


class TestInstanceArgument:
    def test_number_picks_that_excel(self, excels):
        two = FakeApp()
        s = excels({1: FakeApp(), 2: two})
        assert s.app_for(2) is two and s.app_for("2") is two

    def test_unknown_number(self, excels):
        with pytest.raises(ToolError, match="No open Excel instance '7'"):
            excels({1: FakeApp()}).app_for(7)

    @pytest.mark.parametrize("kwargs", [
        {"action": "save", "instance": "private"}, {"action": "close", "instance": 3},
        {"action": "close", "instance": "private", "workbook": "A.xlsx"},
    ])
    def test_refused_where_it_has_no_meaning(self, kwargs):
        with pytest.raises(ToolError, match="'instance' goes with"):
            workbook_action(**kwargs)


class TestExcelGuard:
    @pytest.mark.parametrize("before", [True, False])
    def test_restores_what_was_there(self, before):
        app = MagicMock(DisplayAlerts=before)
        with excel_guard(app):
            assert app.DisplayAlerts is False
        assert app.DisplayAlerts is before
