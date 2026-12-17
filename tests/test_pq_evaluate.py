"""Unit tests for excel_powerquery(action="evaluate") — everything that needs no Excel.

The engine itself is proved by tests/live_evaluate.py.
"""

from __future__ import annotations

from unittest.mock import patch

import pytest
from fastmcp.exceptions import ToolError

from thepexcel_mcp.domains import pq_evaluate as pe
from thepexcel_mcp.domains.powerquery import powerquery_action

NULL = {"t": "null"}


def num(v) -> dict:
    return {"t": "number", "v": str(v)}


class TestTextIn:
    def test_formula_bar_text(self):
        assert pe.normalize("  = List.Sum({1})  ") == "List.Sum({1})"

    def test_arrow_is_not_a_leading_equals(self):
        assert pe.normalize("=> 1") == "=> 1"

    def test_m_text_escapes(self):
        assert pe.m_text('a"b\n\t#(lf)') == '"a""b#(lf)#(tab)#(#)(lf)"'

    def test_shared_is_swapped_outside_strings_only(self):
        assert pe._outside_strings('Record.Count(#shared) & "#shared"') == 'Record.Count(Shared.Environment) & "#shared"'


class TestOutsideSources:
    @pytest.mark.parametrize("m", [
        'Web.Contents("https://example.com")', 'Sql.Database("s", "d")', "Excel.CurrentWorkbook(){0}",
        'File.Contents("C:/a.csv")', "Fabric.Warehouse(null)", 'Expression.Evaluate("File.Contents(""a"")", #shared)',
    ])
    def test_named(self, m):
        assert pe.external_functions(m)

    @pytest.mark.parametrize("m", [
        "List.Sum({1})", "// Web.Contents\n1", "/* Sql.Database */ 1", 'Html.Table("<p>", {})', "Table.Profile(t)", "Cube.Dimensions(1)", '{"Web.Contents"}', "Excel.ShapeTable(t)",
        "Excel.Workbook(b)", "My.Web.Contents", "[Web = 1][Web]",
    ])
    def test_not_named(self, m):
        assert pe.external_functions(m) == []


class TestToM:
    @pytest.mark.parametrize("value, m", [
        (NULL, "null"),
        ({"t": "logical", "v": True}, "true"),
        (num("NaN"), "#nan"),
        ({"t": "date", "v": "2025-01-08"}, "#date(2025, 1, 8)"),
        ({"t": "time", "v": "09:05:00"}, "#time(9, 5, 0)"),
        ({"t": "datetime", "v": "2025-01-08T00:00:00.5"}, "#datetime(2025, 1, 8, 0, 0, 0.5)"),
        ({"t": "datetimezone", "v": "2025-01-08T09:00:00-03:30"}, "#datetimezone(2025, 1, 8, 9, 0, 0, -3, -30)"),
        ({"t": "duration", "v": "86400", "p": [1, 0, 0, "0"]}, "#duration(1, 0, 0, 0)"),
        ({"t": "list", "v": [num(1), NULL], "more": True}, "{1, null, …}"),
        ({"t": "record", "n": ["a b", "x-y"], "v": [num(1), num(2)]}, '[a b = 1, #"x-y" = 2]'),
        ({"t": "type", "v": "nullable text"}, "type nullable text"),
        ({"t": "type", "v": "Int64.Type"}, "Int64.Type"),
    ])
    def test_literals(self, value, m):
        assert pe.to_m(value) == m

    def test_table(self):
        table = {"t": "table", "n": ["A"], "c": ["Int64.Type"], "v": [[num(1)]], "more": False}
        assert pe.to_m(table) == "#table(type table [A = Int64.Type], {{1}})"
        out = pe.describe(table)
        assert out["value"] == [{"A": 1}]
        assert out["columns"] == [{"name": "A", "type": "Int64.Type"}]
        assert "truncated" not in out


class TestDescribe:
    def test_whole_numbers_stay_whole(self):
        assert pe.to_plain(num(12345678901234567890)) == 12345678901234567890
        assert pe.to_plain(num("1.5E-07")) == 1.5e-07

    def test_infinity_is_json_safe(self):
        assert pe.to_plain(num("∞")) == "∞"
        assert pe.to_plain(num("NaN")) == "NaN"

    def test_error(self):
        err = {"t": "error", "reason": "Expression.Error", "v": "no", "detail": num(1)}
        assert pe.describe(err) == {
            "ok": False, "error": {"reason": "Expression.Error", "message": "no", "detail": 1}}

    def test_error_inside_a_list_does_not_fail_the_list(self):
        err = {"t": "error", "reason": "Expression.Error", "v": "no", "detail": NULL}
        out = pe.describe({"t": "list", "v": [num(1), err], "more": False})
        assert out["ok"] and out["value"][1]["error"]["message"] == "no"


class FakeEngine(pe.PrivateEngine):
    """Answers like the engine, dies on any batch that holds a text it cannot finish."""

    def __init__(self, poison: str) -> None:
        super().__init__()
        self.library = frozenset({"Sql.Database"})
        self.poison, self.restarts = poison, 0

    def _refresh(self, formula):
        if self.poison in formula:
            raise RuntimeError("stack overflow")
        import re

        ids = re.findall(r'\{"(\d+)", "', formula.split("Work = ")[1])
        return [(i, 0.0, 'j{"t": "number", "v": "' + i + '"}') for i in ids]

    def _alive(self):
        return False

    def _restart(self):
        self.restarts += 1


class TestBatching:
    def test_one_bad_expression_costs_only_itself(self):
        engine = FakeEngine("boom()")
        out = engine.evaluate(["1", "2", "boom()", "4", 'Sql.Database("a", "b")'])
        assert [r["ok"] for r in out] == [True, True, False, True, False]
        assert out[3]["value"] == 3  # its own id: answers are matched by id, not by position
        assert out[2]["error"]["reason"] == "Engine"
        assert out[4]["error"]["reason"] == "Refused"
        assert engine.restarts > 0


    def test_a_connector_this_excel_lacks_gets_the_engines_answer(self):
        out = FakeEngine("boom()").evaluate(['Cdm.Contents(null)', 'Sql.Database("a", "b")'])
        assert out[0]["ok"] is True  # it reached the (fake) engine
        assert out[1]["error"]["reason"] == "Refused"


class TestAction:
    def test_single_and_batch_reach_the_evaluator(self):
        with patch.object(pe, "evaluate", return_value={"ok": 1}) as ev:
            powerquery_action("evaluate", formula="1+1")
            powerquery_action("evaluate", formulas=["1", "2"], max_items=5)
        assert [c.args for c in ev.call_args_list] == [(["1+1"], 100), (["1", "2"], 5)]

    @pytest.mark.parametrize("kwargs", [
        {}, {"formula": "1", "formulas": ["2"]}, {"formulas": ["1", " "]}, {"formula": "1", "max_items": 0},
        {"formulas": ["1"] * 1001},
    ])
    def test_bad_arguments_start_no_excel(self, kwargs):
        with patch.object(pe, "PrivateEngine", side_effect=AssertionError("started Excel")):
            with pytest.raises(ToolError):
                powerquery_action("evaluate", **kwargs)

    def test_never_uses_the_shared_session(self):
        with patch("thepexcel_mcp.domains.powerquery._session") as session, patch.object(pe, "evaluate", return_value={}):
            powerquery_action("evaluate", formula="1")
        session.run_com.assert_not_called()

    def test_query_ends_in_an_expression(self):
        # `in Out` brings back "A cyclic reference was encountered during evaluation"
        assert pe._QUERY.rstrip().split("\nin\n")[1].lstrip().startswith("#table(")
