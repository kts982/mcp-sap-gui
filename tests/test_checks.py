"""``sap_assert`` and the ``checks`` of ``sap_act``: what passes, what fails
and, above all, what is no answer. Fakes only: no SAP GUI, no COM.

``passed`` is used as evidence, so most tests here are about checks that must
not get it.
"""

from __future__ import annotations

import json
import logging
import math
from decimal import Decimal
from types import SimpleNamespace

import pytest
from fastmcp import Client

from mcp_sap_gui import server
from mcp_sap_gui.audit import _mask_secrets
from mcp_sap_gui.checks import (
    MAX_CHECKS,
    Check,
    CheckError,
    Entry,
    all_passed,
    check_of,
    checks_of,
    compare,
    number_of,
)
from tests.test_act_grids import SHELL, TBL, grid, table
from tests.test_act_running import Logon, Screen
from tests.test_act_steps import User, act, serving
from tests.test_look import Children, Element, Session, controller, main_window

FIELD = "wnd[0]/usr/txtF"
PWD = "wnd[0]/usr/pwdNEW"


def verdict(element, check, **more):
    """The one entry *check* gets on a screen with *element*."""
    ctrl = controller(Session(main_window(element)))
    (found,) = ctrl.run_checks(checks_of([{**check, **more}]))
    assert found.pop("check") == 1
    return found


def text(value, kind="GuiTextField", path="txtF", **more):
    return Element(kind, path, Text=value, **more)


class TestWhatIsACheck:
    @pytest.mark.parametrize("item, words", [
        ("x", "a check is an object with one of field, cell, row_count"),
        ({}, "exactly one of field, cell, row_count"),
        ({"field": FIELD, "cell": SHELL, "expected": "1"}, "not field and cell"),
        ({"field": FIELD}, "either 'expected' or 'contains'"),
        ({"field": FIELD, "expected": "1", "contains": "1"}, "either 'expected' or 'contains'"),
        ({"cell": SHELL, "row": 1, "expected": "1"}, "needs 'column'"),
        ({"cell": SHELL, "expected": "1"}, "needs 'row' and 'column'"),
        # A key left over would make it another check than the caller meant.
        ({"field": FIELD, "expected": "1", "op": "not_equals"}, "takes no 'op'"),
        ({"field": FIELD, "expected": "1", "row": 2}, "takes no 'row'"),
        ({"field": FIELD, "contains": "1", "case_sensitive": False}, "takes no 'case_sensitive'"),
        ({"field": FIELD, "expected": "1,5", "decimal_separator": ","},
         "takes no 'decimal_separator' ('expected' has to be a number for it, not a text)"),
        ({"field": FIELD, "expected": True, "tolerance": 1}, "takes no 'tolerance'"),
        ({"row_count": SHELL, "expected": 3, "tolerance": 1}, "takes no 'tolerance'"),
        ({"field": " ", "expected": "1"}, "takes the full ID"),
        ({"field": {"id": SHELL}, "expected": "1"}, "takes the full ID"),
        ({"cell": SHELL, "row": -1, "column": "A", "expected": "1"}, "counted from 0"),
        ({"cell": SHELL, "row": True, "column": "A", "expected": "1"}, "counted from 0"),
        ({"cell": SHELL, "row": 0, "column": "", "expected": "1"}, "name of a column"),
        ({"field": FIELD, "contains": ""}, "a text that is not empty"),
        ({"field": FIELD, "contains": " \u00a0"}, "a text that is not empty"),
        ({"field": FIELD, "contains": 5}, "a text that is not empty"),
        ({"row_count": SHELL, "contains": "3"}, "compared with 'expected'"),
        ({"field": FIELD, "expected": None}, "a text, a number, or true or false"),
        ({"field": FIELD, "expected": ["EUR"]}, "a text, a number, or true or false"),
        ({"field": FIELD, "expected": math.nan}, "a text, a number, or true or false"),
        ({"row_count": SHELL, "expected": "3"}, "a whole number"),
        ({"row_count": SHELL, "expected": True}, "a whole number"),
        ({"field": FIELD, "expected": 1, "decimal_separator": ";"}, "is '.' or ','"),
        ({"field": FIELD, "expected": 1, "decimal_separator": ["."]}, "is '.' or ','"),
        ({"field": FIELD, "expected": 1, "tolerance": -1}, "0 or more"),
        ({"field": FIELD, "expected": 1, "tolerance": math.inf}, "0 or more"),
        ({"field": FIELD, "expected": 1, "tolerance": "1"}, "0 or more"),
        ({"field": FIELD, "expected": 1, "tolerance": True}, "0 or more"),
    ])
    def test_anything_else_is_an_error(self, item, words):
        with pytest.raises(CheckError) as caught:
            check_of(item)
        assert words in str(caught.value)

    def test_the_list(self):
        for wrong in (None, [], {}, "x", 5):
            with pytest.raises(CheckError, match="at least one check"):
                checks_of(wrong)
        one = {"field": FIELD, "expected": "1"}
        assert len(checks_of([one] * MAX_CHECKS)) == MAX_CHECKS
        with pytest.raises(CheckError, match="at most 50"):
            checks_of([one] * (MAX_CHECKS + 1))
        good, wrong = checks_of([one, {}])
        assert isinstance(good, Check) and isinstance(wrong, CheckError)


class TestNumbers:
    @pytest.mark.parametrize("shown, separator, number", [
        ("1.234,50", ",", "1234.50"), ("1,234.50", ".", "1234.50"), ("1 234,50", ",", "1234.50"),
        ("1\u00a0234\u00a0567,8", ",", "1234567.8"), ("1.234", ",", "1234"),
        ("1.234", ".", "1.234"), ("12,50-", ",", "-12.50"), ("12,50 -", ",", "-12.50"),
        ("-12.50", ".", "-12.50"), ("+5", "", "5"), ("200", "", "200"), ("0001234", "", "1234"),
        ("1234567,5", ",", "1234567.5"), (",5", ",", "0.5"), ("0,00", ",", "0"),
        ("1234567890123456789012345678,901", ",", "1234567890123456789012345678.901"),
    ])
    def test_as_sap_shows_them(self, shown, separator, number):
        assert number_of(shown, separator) == Decimal(number)

    @pytest.mark.parametrize("shown, separator", [
        ("", ","), ("-", ","), ("N/A", ","), ("12,50 EUR", ","), ("12%", "."), ("1.23", ","),
        ("1.2345", ","), ("1.234.56", ","), ("1,23,456.00", "."), ("1.234 567", ","),
        ("1234.567,0", ","), ("12,", ","), ("1,2,3", ","), ("-5-", ","), (".", "."), (",", "."),
        ("\u0661\u0662", ""), ("\u00b2", ""), ("1e5", ""), ("0x10", ""), ("5\n", ""),
    ])
    def test_anything_else_is_none(self, shown, separator):
        with pytest.raises(CheckError):
            number_of(shown, separator)

    @pytest.mark.parametrize("shown", ["1.234", "1,234", "0,500", "12.500-", "-1.000"])
    def test_what_can_be_two_numbers_is_never_guessed(self, shown):
        with pytest.raises(CheckError, match="give 'decimal_separator'"):
            number_of(shown)

    @pytest.mark.parametrize("shown, number", [
        ("422,94", "422.94"), ("422.94", "422.94"), ("1.234,50", "1234.50"),
        ("1,234.50", "1234.50"), ("1.234.567", "1234567"), ("1 234", "1234"),
        ("1234,500", "1234.5"), ("1234.500-", "-1234.5"), ("0,5", "0.5"), (",500", "0.5"),
    ])
    def test_without_a_separator_where_there_is_one_way_to_read_it(self, shown, number):
        assert number_of(shown) == Decimal(number)

    @pytest.mark.parametrize("expected, tolerance, passes", [
        (1234.5, 0, True), (1234.51, 0, False), (1234.51, 0.01, True), (1234.511, 0.01, False),
        (-1234.5, 0, False), (1234, 0.5, True), (1234, 0, False),
    ])
    def test_tolerance(self, expected, tolerance, passes):
        check = check_of({"field": FIELD, "expected": expected, "decimal_separator": ",",
                          "tolerance": tolerance})
        assert compare(check, "1.234,50") is passes

    def test_no_rounding_of_floats(self):
        check = check_of({"field": FIELD, "expected": 0.3, "decimal_separator": ".",
                          "tolerance": 0.1})
        assert compare(check, "0.4") and compare(check, "0.2") and not compare(check, "0.41")


class TestFields:
    @pytest.mark.parametrize("shown, check, result", [
        ("EUR   ", {"expected": "EUR"}, "passed"),
        ("EUR", {"expected": " EUR "}, "passed"),
        ("EUR", {"expected": "eur"}, "failed"),
        ("EUR", {"expected": "EU"}, "failed"),
        ("EUR", {"contains": "EU"}, "passed"),
        ("0001234", {"expected": "1234"}, "failed"),
        ("0001234", {"expected": 1234}, "passed"),
        ("", {"expected": ""}, "passed"),
        ("x", {"expected": ""}, "failed"),
        ("", {"expected": 0}, "error"),
        ("None", {"expected": None}, "error"),
        ("Error: not saved", {"contains": ""}, "error"),
        ("True", {"expected": True}, "error"),
        ("1", {"expected": True}, "error"),
        ("1.234", {"expected": 1234}, "error"),
        ("1.234", {"expected": "1.234"}, "passed"),
        ("a\rb", {"expected": "a\nb"}, "passed"),
    ])
    def test_a_text(self, shown, check, result):
        found = verdict(text(shown), check, field=FIELD)
        assert found["verdict"] == result
        assert ("error" in found) is (result == "error")

    def test_what_the_entry_holds(self):
        assert verdict(text("USD "), {"field": FIELD, "expected": "EUR"}) == {
            "verdict": "failed", "expected": "EUR", "actual": "USD"}
        assert verdict(text("Saved"), {"field": FIELD, "contains": "ave"}) == {
            "verdict": "passed", "contains": "ave", "actual": "Saved"}
        assert verdict(text("N/A"), {"field": FIELD, "expected": 1}) == {
            "verdict": "error", "expected": 1, "actual": "N/A",
            "error": "Not checked: it is not a number"}

    def test_a_long_text_is_cut_in_the_answer_and_not_in_the_comparison(self):
        found = verdict(text("x" * 400 + "END"), {"field": FIELD, "contains": "END"})
        assert found["verdict"] == "passed" and found["actual"] == "x" * 300 + "..."

    @pytest.mark.parametrize("kind, path", [
        ("GuiCheckBox", "chkF"), ("GuiRadioButton", "radF")])
    def test_a_box_takes_true_or_false_and_not_its_label(self, kind, path):
        target = {"field": f"wnd[0]/usr/{path}"}
        box = {on: Element(kind, path, Text="Released", Selected=on) for on in (True, False)}
        for on in (True, False):
            for expected in (True, False):
                found = verdict(box[on], target, expected=expected)
                assert found["verdict"] == ("passed" if on is expected else "failed")
                assert found["actual"] is on
            for other in ("Released", "X", "true", "", 1, 0):
                assert verdict(box[on], target, expected=other)["verdict"] == "error"
            assert verdict(box[on], target, contains="Rel")["verdict"] == "error"

    def test_a_box_whose_state_cannot_be_read(self):
        found = verdict(Element("GuiCheckBox", "chkF", Text="Released"),
                        {"field": "wnd[0]/usr/chkF", "expected": False})
        assert found["verdict"] == "error" and "actual" not in found

    def test_a_dropdown_by_its_key_or_its_text(self):
        box = Element("GuiComboBox", "cmbF", Text="EN English   ", Value="English  ", Key="EN ")
        target = {"field": "wnd[0]/usr/cmbF"}
        assert verdict(box, target, expected="English") == {
            "verdict": "passed", "expected": "English", "actual": "English", "key": "EN"}
        assert verdict(box, target, expected="EN")["verdict"] == "passed"
        assert verdict(box, target, expected="DE")["verdict"] == "failed"
        assert verdict(box, target, contains="EN")["verdict"] == "failed"
        assert verdict(box, target, expected=1)["verdict"] == "error"

    def test_the_dropdown_control(self):
        pairs = Children([SimpleNamespace(Key="F", Value="Function Group"),
                          SimpleNamespace(Key="P", Value="Program")])
        box = Element("GuiShell", "shell", SubType="ComboBox", Selected="P", Entries=pairs,
                      Text="P  Program")
        assert verdict(box, {"field": SHELL, "expected": "Program"})["verdict"] == "passed"
        box._selected = "?"
        assert verdict(box, {"field": SHELL, "expected": "Program"})["verdict"] == "error"

    def test_the_title_of_a_window(self):
        ctrl = controller(Session(main_window(text("1"), title="Change Material")))
        title, other = ctrl.run_checks(checks_of([
            {"field": "wnd[0]", "contains": "Material"}, {"field": "wnd[1]", "contains": "x"}]))
        assert title["verdict"] == "passed" and other["verdict"] == "error"

    def test_an_editor_and_an_input_field_control(self):
        for kind in ("TextEdit", "Inputfield"):
            shell = Element("GuiShell", "shell", SubType=kind, Text="a\r\nb")
            assert verdict(shell, {"field": SHELL, "contains": "a\nb"})["verdict"] == "passed"

    @pytest.mark.parametrize("element, target, words", [
        (Element("GuiSimpleContainer", "sub"), "wnd[0]/usr/sub", "GuiSimpleContainer"),
        (Element("GuiShell", "shell", SubType="GridView"), SHELL, "use 'cell' or 'row_count'"),
        (Element("GuiTableControl", "tblT"), TBL, "use 'cell' or 'row_count'"),
        (Element("GuiShell", "shell", SubType="AbapEditor", Text=""), SHELL, "AbapEditor"),
        (Element("GuiPasswordField", "pwdNEW", Text=""), PWD, "password field"),
    ])
    def test_an_element_without_a_value_is_not_an_empty_field(self, element, target, words):
        found = verdict(element, {"field": target, "expected": ""})
        assert found["verdict"] == "error" and words in found["error"]

    def test_an_id_that_is_not_there(self):
        found = verdict(text("1"), {"field": "wnd[0]/usr/txtGONE", "expected": ""})
        assert found["verdict"] == "error" and "no element with this ID" in found["error"]


class TestTheRulesForIds:
    @pytest.mark.usefixtures("real_id_check")
    def test_an_element_that_is_not_the_one_asked_for(self):
        element = text("1")
        ctrl = controller(Session(main_window(element)))
        element.Id = "/app/con[0]/ses[0]/wnd[0]/usr/txtOTHER"
        (found,) = ctrl.run_checks(checks_of([{"field": FIELD, "expected": "1"}]))
        assert found["verdict"] == "error"


class TestGrids:
    CELL = {"cell": SHELL, "column": "VBELN"}

    def test_as_sap_gui_reports_one(self):
        """Its Type is GuiShell; GridView is only its SubType."""
        shell, _ = grid()
        assert (shell.Type, shell.SubType) == ("GuiShell", "GridView")
        assert verdict(shell, {"row_count": SHELL, "expected": 100}) == {
            "verdict": "passed", "expected": 100, "actual": 100}
        assert verdict(shell, {"row_count": SHELL, "expected": 99})["verdict"] == "failed"

    def test_a_cell_on_the_screen(self):
        shell, moves = grid()
        assert verdict(shell, self.CELL, row=3, expected="VBELN-3") == {
            "verdict": "passed", "expected": "VBELN-3", "actual": "VBELN-3"}
        assert verdict(shell, self.CELL, row=3, expected="VBELN-4")["verdict"] == "failed"
        assert moves == []

    def test_a_cell_off_the_screen_is_scrolled_to_and_back(self):
        shell, moves = grid(first=20)
        assert verdict(shell, self.CELL, row=62, expected="VBELN-62")["verdict"] == "passed"
        assert moves == [62, 20]

    @pytest.mark.parametrize("expected", ["0000000062", "VBELN-62"])
    def test_the_number_of_a_row_is_never_taken_for_its_value(self, expected):
        for shown in (0, 10):
            shell, _ = grid(visible=shown)
            shell.__class__ = type("Fixed", (type(shell),), {
                "FirstVisibleRow": property(lambda self: 0)})  # cannot be set
            found = verdict(shell, self.CELL, row=62, expected=expected)
            assert found["verdict"] == "error" and "actual" not in found

    def test_a_row_or_a_column_that_is_not_there(self):
        shell, _ = grid(rows=3)
        found = verdict(shell, self.CELL, row=3, expected="")
        assert found["verdict"] == "error" and "the rows are 0 to 2" in found["error"]
        found = verdict(shell, {"cell": SHELL, "row": 0, "column": "NOPE", "expected": ""})
        assert "The columns: VBELN, MENGE, PASSWORD" in found["error"]
        assert "no rows" in verdict(grid(rows=0)[0], self.CELL, row=0, expected="")["error"]

    def test_a_checkbox_cell(self):
        shell, _ = grid()
        shell.GetCellType = lambda row, column: "CheckBox"
        shell.GetCellCheckBoxChecked = lambda row, column: row == 1
        for row, expected, result in ((1, True, "passed"), (2, True, "failed"),
                                      (2, False, "passed"), (1, "X", "error"), (2, "", "error")):
            assert verdict(shell, self.CELL, row=row, expected=expected)["verdict"] == result

    def test_a_cell_sap_gui_cannot_read(self):
        shell, _ = grid()
        shell.GetCellValue = lambda row, column: 1 / 0
        assert verdict(shell, self.CELL, row=1, expected="")["verdict"] == "error"

    def test_another_control(self):
        found = verdict(Element("GuiShell", "shell", SubType="Tree"), self.CELL, row=0, expected="")
        assert found["verdict"] == "error" and "this is neither" in found["error"]


class TestTableControls:
    CELL = {"cell": TBL, "column": "VBELN"}

    def test_a_row_counts_from_the_top_of_the_table(self):
        control, bar = table()
        assert verdict(control, self.CELL, row=25, expected="VBELN-25")["verdict"] == "passed"
        found = verdict(control, self.CELL, row=5, expected="VBELN-5")
        assert found["verdict"] == "error" and "rows 20 to 29 are" in found["error"]
        assert bar.Position == 20  # not scrolled

    def test_a_checkbox_and_a_dropdown(self):
        control, _ = table()
        done = {"cell": TBL, "row": 20, "column": "DONE"}
        assert verdict(control, done, expected=True)["verdict"] == "passed"
        assert verdict(control, done, expected=False)["verdict"] == "failed"
        assert verdict(control, done, expected="X")["verdict"] == "error"
        control.GetCell = lambda shown, column: SimpleNamespace(
            Name=("VBELN", "DONE")[column], Type="GuiComboBox", Key="1",
            Value="Open", Text="1 Open")
        for expected in ("1", "Open"):
            assert verdict(control, self.CELL, row=20, expected=expected)["verdict"] == "passed"

    def test_a_row_without_cells_keeps_no_other_check_from_its_answer(self):
        control, _ = table(rows=25)
        cell = control.GetCell
        control.GetCell = lambda shown, column: cell(shown if shown < 3 else 99, column)
        ctrl = controller(Session(main_window(control)))
        found = ctrl.run_checks(checks_of([
            {**self.CELL, "row": 24, "expected": ""},
            {**self.CELL, "row": 21, "expected": "VBELN-21"},
            {"row_count": TBL, "expected": 25}]))
        assert [one["verdict"] for one in found] == ["error", "passed", "passed"]
        assert "no such cell" in found[0]["error"] and "actual" not in found[0]

    def test_a_column_by_its_title_when_it_is_the_only_one(self):
        control, _ = table()
        titles = ["Document", "Done"]
        control.Columns = type("Columns", (), {
            "Count": 2, "__call__": lambda self, i: SimpleNamespace(Title=titles[i], Tooltip="")})()
        by_title = {"cell": TBL, "row": 20, "column": "Document", "expected": "VBELN-20"}
        assert verdict(control, by_title)["verdict"] == "passed"
        titles[1] = "Document"
        found = verdict(control, by_title)
        assert found["verdict"] == "error" and "2 columns are called" in found["error"]


class TestSecrets:
    """Compared, but not shown: a look masks such a value, too."""

    def test_a_column_that_looks_secret(self):
        check = {"cell": SHELL, "row": 1, "column": "PASSWORD"}
        for expected, result in (("PASSWORD-1", "passed"), ("guess", "failed")):
            assert verdict(grid()[0], check, expected=expected) == {
                "verdict": result, "expected": "***", "actual": "***"}

    def test_a_dropdown_that_looks_secret(self):
        box = Element("GuiComboBox", "cmbPASSWORD", Text="Open", Value="Open", Key="1")
        assert verdict(box, {"field": "wnd[0]/usr/cmbPASSWORD", "contains": "Op"}) == {
            "verdict": "passed", "contains": "***", "actual": "***"}


    def test_a_password_cell_has_no_value(self):
        control, _ = table()
        control.GetCell = lambda shown, column: SimpleNamespace(
            Name=("USER", "NEWP")[column], Type="GuiPasswordField", Text="s3cret")
        found = verdict(control, {"cell": TBL, "row": 20, "column": "NEWP", "expected": ""})
        assert found["verdict"] == "error" and "password field" in found["error"]
        assert "actual" not in found


@pytest.mark.parametrize("shown, key, expected, result", [
    ("Standard item", " ", "", "failed"), ("Standard item", "", "", "failed"),
    ("Standard item", "N", "N", "passed"), ("", " ", "", "passed"), ("", "", "", "passed"),
])
def test_an_empty_expectation_is_for_an_empty_dropdown(shown, key, expected, result):
    box = Element("GuiComboBox", "cmbF", Text=shown, Value=shown, Key=key)
    assert verdict(box, {"field": "wnd[0]/usr/cmbF"}, expected=expected)["verdict"] == result


def test_a_title_that_two_columns_have_where_one_has_no_cell():
    """Without a cell in the first row a column has its title for a name."""
    def cell(shown, column):
        if shown == 0 and column == 0:
            raise RuntimeError("no cell")
        return SimpleNamespace(Name=("AMOUNT", "TAX")[column], Type="GuiTextField", Text="1")

    class Columns:
        Count = 2

        def __call__(self, index):
            return SimpleNamespace(Title="Amount", Tooltip="")

    control, _ = table()
    control.GetCell, control.Columns = cell, Columns()
    check = {"cell": TBL, "row": 21, "expected": "1"}
    assert "2 columns are called" in verdict(control, {**check, "column": "Amount"})["error"]
    assert verdict(control, {**check, "column": "TAX"})["verdict"] == "passed"


def test_nothing_checked_is_not_passed():
    assert all_passed([]) is False


def test_entry_and_number():
    with pytest.raises(CheckError, match="text or the key"):
        compare(check_of({"field": FIELD, "expected": 1}), Entry("1", "1"))


async def called(ctrl, tool, arguments, handler=None, **settings):
    with serving(ctrl, **settings):
        async with Client(server.mcp, elicitation_handler=handler) as client:
            return await client.call_tool(tool, arguments, raise_on_error=False)


class TestTheTool:
    def screen(self):
        return controller(Session(main_window(
            text("EUR"), Element("GuiPasswordField", "pwdNEW", Text="***"))))

    async def test_every_check_gets_an_answer_and_a_failed_one_is_no_error(self, caplog):
        caplog.set_level(logging.INFO, "mcp_sap_gui.audit")
        result = await called(self.screen(), "sap_assert", {"checks": [
            {"field": FIELD, "expected": "EUR"}, {"field": FIELD, "expected": "USD"},
            {"field": FIELD, "expcted": "USD"}, {"field": PWD, "expected": "s3cret"}]},
            strict_errors=True)
        assert not result.is_error
        found = result.structured_content
        assert found["all_passed"] is False
        assert [(c["check"], c["verdict"]) for c in found["checks"]] == [
            (1, "passed"), (2, "failed"), (3, "error"), (4, "error")]
        (line,) = [json.loads(r.message) for r in caplog.records if "tool_call" in r.message]
        assert line["status"] == "ok"
        assert line["verdicts"] == ["passed", "failed", "error", "error"]
        assert "s3cret" not in caplog.text

    async def test_what_was_read_is_not_in_the_log(self, caplog):
        caplog.set_level(logging.DEBUG)
        result = await called(self.screen(), "sap_assert",
                              {"checks": [{"field": FIELD, "expected": "USD"}]})
        assert result.structured_content["checks"][0]["actual"] == "EUR"
        assert "USD" in caplog.text and "EUR" not in caplog.text

    async def test_all_passed(self):
        result = await called(self.screen(), "sap_assert",
                              {"checks": [{"field": FIELD, "contains": "EU"}]})
        assert result.structured_content["all_passed"] is True

    async def test_no_checks(self):
        result = await called(self.screen(), "sap_assert", {"checks": []})
        assert "at least one check" in str(result.structured_content or result.content)

    async def test_it_is_a_read_tool(self):
        tool = await server.mcp.get_tool("sap_assert")
        assert "read" in tool.tags and tool.annotations.read_only_hint is True
        result = await called(self.screen(), "sap_assert",
                              {"checks": [{"field": FIELD, "expected": "EUR"}]}, read_only=True)
        assert result.structured_content["all_passed"] is True


@pytest.mark.parametrize("target", [
    {"field": PWD}, {"cell": SHELL, "row": 0, "column": "PASSWORD"}, {"field": [PWD]},
    {"field": {"id": PWD}}, {"target": {"id": SHELL, "column": "PASSWORD", "row": 0}},
    {"field": json.dumps({"id": PWD})}, {"field": json.dumps([PWD])}])
@pytest.mark.parametrize("key", ["expected", "contains", "expcted"])
def test_what_is_expected_of_a_secret_field_is_masked(target, key):
    masked = _mask_secrets({"checks": [{**target, key: "s3cret"},
                                       {"field": FIELD, key: "M-01"}]})["checks"]
    assert masked[0][key] == "***" and masked[1][key] == "M-01"


def test_a_text_that_begins_like_json_stays_in_the_log():
    check = {"field": FIELD, "contains": "[token"}
    assert _mask_secrets({"checks": [check]}) == {"checks": [check]}


class Checked(Screen):
    """The fake of the sap_act tests, with values to check."""

    order = ()

    def run_checks(self, checks):
        self.order = [*self.order, "checks"]
        return [{"check": i, "verdict": "passed"} for i, _ in enumerate(checks, 1)]

    def look(self):
        self.order = [*self.order, "look"]
        return super().look()


class TestAfterTheSteps:
    CHECKS = [{"field": FIELD, "expected": "EUR"}]
    FILL = {"set": "wnd[0]/usr/ctxtMATNR", "value": "1"}
    ENTER = {"key": "Enter"}

    async def done(self, *steps, controller=None, checks=CHECKS, **more):
        sap = controller or Checked()
        result, text_, asked = await act(*steps, controller=sap, checks=checks, **more)
        return result.structured_content or json.loads(text_), sap, asked

    async def test_they_run_once_on_the_screen_after_the_steps(self):
        found, sap, _ = await self.done(self.FILL, self.ENTER)
        assert found["outcome"] == "done" and found["all_passed"] is True
        assert found["checks"] == [{"check": 1, "verdict": "passed"}]
        assert sap.order[-2:] == ["look", "checks"] and sap.order.count("checks") == 1

    @pytest.mark.parametrize("none", [None, []])
    async def test_without_any_nothing_is_said_about_them(self, none):
        found, _, _ = await self.done(self.FILL, checks=none)
        assert found["outcome"] == "done"
        assert "checks" not in found and "all_passed" not in found

    async def test_also_when_sap_answers_with_an_error(self):
        """The error can be what the test step expects."""
        sap = Checked()
        sap.message = {"message": "No such plant", "message_type": "E"}
        found, _, _ = await self.done(self.ENTER, controller=sap)
        assert found["outcome"] == "sap_error" and found["all_passed"] is True

    async def test_a_failed_one_changes_no_outcome(self):
        sap = Checked()
        sap.run_checks = lambda checks: [{"check": 1, "verdict": "failed"}]
        found, _, _ = await self.done(self.ENTER, controller=sap)
        assert found["outcome"] == "done" and found["all_passed"] is False

    async def test_not_when_a_step_was_not_done(self):
        sap = Checked()
        sap.send_vkey = lambda vkey, window=None: {"error": "no", "status": "rejected"}
        found, _, _ = await self.done(self.FILL, self.ENTER, controller=sap)
        assert found["outcome"] == "stopped" and found["checks"] == "not_run"
        assert "all_passed" not in found and "checks" not in sap.order

    @pytest.mark.parametrize("client, run", [("100", False), ("200", True)])
    async def test_not_on_a_screen_the_assistant_may_not_see(self, client, run):
        class LoggedOn(Logon):
            leads_to = client

            def run_checks(self, checks):
                return [{"check": 1, "verdict": "failed", "actual": "SALARIES"}]

        rules = json.dumps({"systems": {"PRD/100": {"attach": "deny"}}})
        result, text_, _ = await act(self.ENTER, controller=LoggedOn(), rules=rules,
                                     checks=self.CHECKS)
        assert ("SALARIES" in text_) is run
        assert ((result.structured_content or json.loads(text_))["checks"] == "not_run") is not run

    async def test_a_save_is_asked_about_once_and_then_checked(self):
        found, sap, asked = await self.done({"key": "F11"})
        assert len(asked) == 1 and found["confirmed_by_user"] is True
        assert found["all_passed"] is True and sap.order.count("checks") == 1

    async def test_a_no_checks_nothing(self):
        found, sap, _ = await self.done({"key": "F11"}, user=User("decline"))
        assert found["checks"] == "not_run" and "checks" not in sap.order

    @pytest.mark.parametrize("wrong, words", [
        ([*CHECKS, {"field": FIELD}], "Check 2: a check has either"),
        (CHECKS * (MAX_CHECKS + 1), "at most 50")])
    async def test_a_wrong_list_is_refused_before_the_first_step(self, wrong, words):
        found, sap, asked = await self.done(self.FILL, {"key": "F11"}, checks=wrong)
        assert found["outcome"] == "refused" and found["error_code"] == "wrong_check"
        assert words in found["error"] and "Nothing was done" in found["error"]
        assert sap.sent() == [] and asked == []

    async def test_the_log_has_the_verdicts(self, caplog):
        caplog.set_level(logging.INFO, "mcp_sap_gui.audit")
        await self.done(self.ENTER)
        lines = [json.loads(r.message) for r in caplog.records if "tool_call" in r.message]
        assert [line.get("verdicts") for line in lines] == [None, ["passed"]]
