"""The steps of ``sap_act`` on grids, table controls and trees: what has to be
there for them, and what they say. Fakes only, no SAP GUI."""

from __future__ import annotations

import json
import logging
from types import SimpleNamespace

import pytest

from mcp_sap_gui import server
from mcp_sap_gui.act import calls_of, what_changed
from mcp_sap_gui.confirmation import build_steps_prompt
from tests.test_act_running import Fake
from tests.test_act_steps import FIELD, GRID, TABLE, TREE, Sap, act
from tests.test_look import Element, Session, controller, main_window

ENTER = {"key": "Enter"}
SHELL = "wnd[0]/usr/shell"
TBL = "wnd[0]/usr/tblT"


def grid(rows=100, first=0, visible=10, columns=("VBELN", "MENGE", "PASSWORD")):
    """An ALV grid that, as SAP GUI's, gives a row off the screen no value."""
    shell = Element("GuiShell", "shell", SubType="GridView", RowCount=rows,
                    ColumnCount=len(columns), VisibleRowCount=visible, SelectedRows="")
    moves = []

    class Grid(type(shell)):
        @property
        def FirstVisibleRow(self):  # noqa: N802 - COM name
            return self._first

        @FirstVisibleRow.setter
        def FirstVisibleRow(self, row):  # noqa: N802
            moves.append(row)
            self._first = row

        firstVisibleRow = FirstVisibleRow  # noqa: N815 - SAP GUI ignores case

    shell.__class__ = Grid
    shell._first = first
    shell.GetCellChangeable = lambda row, column: column != "VBELN"
    shell.ColumnOrder = lambda i: columns[i]
    shell.ToolbarButtonCount = 2
    shell.GetToolbarButtonId = lambda i: ("X", "OFF")[i]
    shell.GetToolbarButtonEnabled = lambda i: i == 0
    shell.GetCellValue = lambda row, column: (
        f"{column}-{row}" if shell._first <= row < shell._first + visible else f"{row:010}")
    return shell, moves


def table(rows=50, position=20, visible=10):
    def cell(shown, column):
        if not 0 <= shown < visible:
            raise RuntimeError("not on the screen")
        name = ("VBELN", "DONE")[column]
        if name == "DONE":
            return SimpleNamespace(Name=name, Type="GuiCheckBox", Selected=True,
                                   Changeable=False)
        return SimpleNamespace(Name=name, Type="GuiTextField",
                               Text=f"{name}-{bar.Position + shown}")

    bar = SimpleNamespace(Position=position)
    control = Element("GuiTableControl", "tblT", RowCount=rows, VisibleRowCount=visible,
                      VerticalScrollbar=bar, Columns=SimpleNamespace(Count=2))
    control.GetCell = cell
    control.GetAbsoluteRow = lambda row: SimpleNamespace(Selected=False, Selectable=row != 29)
    return control, bar


def tree(*keys):
    def level(key):
        if key not in keys:
            raise RuntimeError("Exception occurred.")
        return 1

    shell = Element("GuiShell", "shell", SubType="Tree")
    shell.GetHierarchyLevel = level
    return shell


def problem(element, step):
    """What the check of *step* says on a screen with *element*."""
    call, = calls_of([step])
    return controller(Session(main_window(element))).target_problem(call.target, **call.check)


class TestWhatHasToBeThere:
    @pytest.mark.parametrize("step", [
        {"cell": SHELL, "row": 99, "column": "MENGE", "value": "1"},
        {"cell": SHELL, "row": 0, "column": "MENGE", "do": "click"},
        {"cell": SHELL, "do": "enter"}, {"rows": SHELL, "select": [0, 99]},
        {"rows": SHELL, "select": []}, {"rows": SHELL, "select": "all"},
        {"columns": SHELL, "select": ["VBELN"]}, {"toolbar": SHELL, "button": "X"}])
    def test_a_step_that_fits_a_grid(self, step):
        assert problem(grid()[0], step) is None

    @pytest.mark.parametrize("step", [
        {"cell": TBL, "row": 20, "column": "VBELN", "value": "1"},
        {"cell": TBL, "row": 29, "column": "0", "do": "double_click"},
        {"rows": TBL, "select": [20, 28]}, {"columns": TBL, "select": "all"},
        {"scroll": TBL, "to": 0}])
    def test_a_step_that_fits_a_table_control(self, step):
        assert problem(table()[0], step) is None

    @pytest.mark.parametrize("step, code, words", [
        ({"cell": SHELL, "row": 100, "column": "MENGE", "value": "1"}, "no_such_row",
         "the rows are 0 to 99"),
        ({"rows": SHELL, "select": [1, 100]}, "no_such_row", "Row 100"),
        ({"cell": SHELL, "row": 1, "column": "Menge", "value": "1"}, "no_such_column",
         "no column 'Menge'. Its columns: VBELN, MENGE"),
        ({"columns": SHELL, "select": ["VBELN", "X"]}, "no_such_column", "'X'"),
        ({"cell": SHELL, "row": 1, "column": "VBELN", "value": "1"}, "cell_not_changeable",
         "does not take input"),
        ({"cell": SHELL, "row": 60, "column": "VBELN", "value": True}, "cell_not_changeable", ""),
        ({"toolbar": SHELL, "button": "OFF"}, "button_not_active", "OFF is not active"),
        ({"toolbar": SHELL, "button": "OFF", "item": "X"}, "button_not_active", ""),
        ({"scroll": SHELL, "to": 1}, "wrong_control", "This is an ALV grid, and the step is for "
                                                      "a table control"),
        ({"node": SHELL, "node_key": "1", "do": "expand"}, "wrong_control", "for a tree")])
    def test_a_grid_it_does_not_fit(self, step, code, words):
        shell, _ = grid()
        found = problem(shell, step)
        assert found["error_code"] == code and words in found["error"]
        assert shell.FirstVisibleRow == 0  # a check leaves it where it was

    @pytest.mark.parametrize("step, code, words", [
        # The tools would scroll there, and txtT-A[0,3] be another record.
        ({"rows": TBL, "select": [21, 30]}, "row_not_shown", "rows 20 to 29 are"),
        ({"cell": TBL, "row": 5, "column": "VBELN", "value": "1"}, "row_not_shown", "'scroll'"),
        ({"cell": TBL, "row": 50, "column": "VBELN", "value": "1"}, "no_such_row", "0 to 49"),
        ({"cell": TBL, "row": 21, "column": "X", "value": "1"}, "no_such_column", "'X'"),
        ({"cell": TBL, "row": 21, "column": "DONE", "value": True}, "wrong_control",
         "'set', 'focus' and 'press' take its ID"),
        ({"rows": TBL, "select": [28, 29]}, "row_not_selectable", "Row 29"),
        ({"cell": TBL, "row": 21, "column": "DONE", "value": "X"}, "cell_not_changeable", ""),
        ({"rows": TBL, "select": []}, "wrong_control", "for an ALV grid"),
        ({"toolbar": TBL, "button": "X"}, "wrong_control", "for an ALV grid")])
    def test_a_table_control_it_does_not_fit(self, step, code, words):
        found = problem(table()[0], step)
        assert found["error_code"] == code and words in found["error"]

    def test_a_node_that_is_not_in_the_tree(self):
        shell = tree("          5")
        step = {"node": SHELL, "node_key": "          5", "do": "expand"}
        assert problem(shell, step) is None
        found = problem(shell, {**step, "node_key": "5"})
        assert found["error_code"] == "no_such_node" and "leading blanks" in found["error"]

    def test_an_element_that_is_neither(self):
        field = Element("GuiTextField", "txtX")
        found = problem(field, {"rows": "wnd[0]/usr/txtX", "select": [0]})
        assert "neither a grid, a table nor a tree" in found["error"]

    def test_an_element_that_is_not_there(self):
        assert problem(grid()[0], {"toolbar": "wnd[0]/usr/x", "button": "X"})["error_code"] \
            == "element_not_found"


class TestExpect:
    @staticmethod
    def _cell(row, **expect):
        return {"cell": SHELL, "row": row, "column": "MENGE", "value": "1", "expect": expect}

    def test_the_row_the_caller_read(self):
        shell, moves = grid()
        assert problem(shell, self._cell(5, VBELN="VBELN-5 ", MENGE="MENGE-5")) is None
        assert moves == []

    def test_another_row(self):
        found = problem(grid()[0], self._cell(5, VBELN="VBELN-6"))
        assert found["error_code"] == "row_not_as_expected"
        assert "VBELN is not 'VBELN-6'" in found["error"]
        # Beside the error, which the audit log keeps: a cell can hold a name.
        assert found["found"] == {"VBELN": "VBELN-5"} and "VBELN-5" not in found["error"]

    def test_a_row_off_the_screen_is_read_there_and_the_grid_put_back(self):
        # Unscrolled it reads '0000000062', which no caller has seen.
        shell, moves = grid(first=3)
        assert problem(shell, self._cell(62, VBELN="VBELN-62")) is None
        assert moves == [62, 3] and shell.FirstVisibleRow == 3
        assert "row_not_as_expected" in str(problem(shell, self._cell(62, VBELN="0000000062")))
        assert shell.FirstVisibleRow == 3

    def test_a_table_control_and_its_checkbox(self):
        step = {"rows": TBL, "select": [21]}
        assert problem(table()[0], {**step, "expect": {"VBELN": "VBELN-21", "DONE": True}}) is None
        assert problem(table()[0], {**step, "expect": {"DONE": False}}) is not None

    def test_a_cell_that_cannot_be_read_is_not_as_expected(self):
        shell, _ = grid(first=0, visible=10)
        real = shell.GetCellValue

        def value(row, column):
            if shell._first == 40:
                raise RuntimeError("Exception occurred.")
            return real(row, column)

        shell.GetCellValue = value
        assert "could not be read" in problem(shell, self._cell(40, VBELN="x"))["error"]

    def test_a_password_is_not_quoted(self):
        found = problem(grid()[0], self._cell(5, PASSWORD="s3cret"))
        assert "s3cret" not in found["error"] and "PASSWORD-5" not in found["error"]


class TestTheFrame:
    def test_a_table_that_moved_is_another_screen_for_the_next_step(self):
        control, bar = table()
        ctrl = controller(Session(main_window(control)))
        before = ctrl.step_frame(elements=True)
        assert ctrl.step_frame(elements=True) == before
        bar.Position = 21
        assert ctrl.step_frame(elements=True) != before

    def test_so_is_a_grid_with_another_number_of_rows(self):
        shell, _ = grid()
        ctrl = controller(Session(main_window(shell)))
        before = ctrl.step_frame(elements=True)
        shell.RowCount = 99
        assert ctrl.step_frame(elements=True)["tables"] != before["tables"]

    @pytest.mark.parametrize("one_call", [True, False])
    def test_a_table_control_that_was_sorted(self, one_call):
        """As many rows as before, in the same place, and every cell ID is
        another record."""
        cells = [Element("GuiTextField", f"txtT-{name}[{column},{row}]", Text=f"{name}{row}")
                 for row in range(2) for column, name in enumerate(("DOC", "QTY"))]
        control = Element("GuiTableControl", "tblT", *cells, RowCount=2, VisibleRowCount=2,
                          VerticalScrollbar=SimpleNamespace(Position=0))
        ctrl = controller(Session(main_window(control)))
        if not one_call:
            ctrl._object_tree = lambda *a, **k: None
        name = "wnd[0]/usr/tblT"
        before = ctrl.step_frame(True, [name])
        assert before["cells"] == {f"{name}[0,0]": "DOC0", f"{name}[0,1]": "QTY0",
                                   f"{name}[1,0]": "DOC1", f"{name}[1,1]": "QTY1"}
        assert ctrl.step_frame(True, [name]) == before
        cells[0].Text = cells[0].props["Text"] = "DOC1"
        after = ctrl.step_frame(True, [name])
        assert "something else in its cells" in what_changed(before, after)
        assert what_changed(before, after, {f"{name}[0,0]"}) == ""
        assert "cells" not in ctrl.step_frame(False, [name])

    def test_a_grid_that_was_sorted(self):
        shell, _ = grid()
        ctrl = controller(Session(main_window(shell)))
        before = ctrl.step_frame(True, [SHELL])
        row, column = next(iter(before["cells"]))[len(SHELL) + 1:-1].split(",")
        assert before["cells"][f"{SHELL}[{row},{column}]"] == shell.GetCellValue(int(row), column)
        read = shell.GetCellValue
        shell.GetCellValue = lambda r, c: f"other {read(r, c)}"
        assert "something else" in what_changed(before, ctrl.step_frame(True, [SHELL]))

    async def test_the_list_stops_there(self):
        fake = Fake(frames={1: {"tables": {"x": {"rows": 2}}}})
        fake_frame = fake.frame

        async def frame(elements):
            return {"tables": {"x": {"rows": 1}}, **await fake_frame(elements)}

        fake.frame = frame
        result = await fake.go({"cell": GRID, "row": 0, "column": "A", "value": "1"},
                               {"set": FIELD, "value": "1"})
        assert result["outcome"] == "stopped" and result["steps"] == ["ok", "not_run"]
        assert "the rows of a table moved" in result["error"]


class Grids(Sap):
    """The answers of target_problem, one per call."""

    def __init__(self, *answers, **kwargs):
        super().__init__(**kwargs)
        self.answers, self.checked = list(answers), []

    def target_problem(self, target, **check):
        self.checked.append((target, check))
        return self.answers.pop(0) if self.answers else None


CELL = {"cell": GRID, "row": 3, "column": "A", "value": "1"}


class TestThroughTheServer:
    async def test_the_whole_list_is_checked_before_its_first_step(self):
        for floor in ([], ["all_writes"]):
            sap = Grids(None, {"error": "Row 9 is not there", "error_code": "no_such_row"})
            result, text, asked = await act(CELL, {**CELL, "row": 9}, ENTER, controller=sap,
                                            confirmation_floor=floor)
            found = json.loads(text)
            assert result.is_error and asked == [] and sap.sent() == []
            assert (found["outcome"], found["step"]) == ("refused", 2)
            assert found["error_code"] == "no_such_row"
            assert found["error"] == (
                f"Step 2 (cell {GRID}[9].A): Row 9 is not there. Nothing was done.")

    async def test_and_a_later_step_again_when_its_turn_comes(self):
        """The step before it can have moved the rows."""
        sap = Grids(None, None, None, {
            "error": "Another row", "error_code": "row_not_as_expected",
            "found": {"A": "z"}})
        _, text, _ = await act(CELL, {**CELL, "row": 4, "expect": {"A": "x"}}, ENTER,
                               controller=sap)
        found = json.loads(text)
        assert found["outcome"] == "stopped" and found["steps"] == ["ok", "failed", "not_run"]
        assert found["error_code"] == "row_not_as_expected"
        assert sap.checked[-1][1]["expect"] == {"A": "x"} and found["found"] == {"A": "z"}

    async def test_the_first_one_also_when_the_window_could_not_be_checked(self, monkeypatch):
        """The check of the list breaks off there, and leaves it to the steps."""
        async def unchecked(*_):
            return server._NOT_CHECKED
        monkeypatch.setattr(server, "_window_at_gate", unchecked)
        sap = Grids({"error": "Another row", "error_code": "row_not_as_expected"})
        _, text, _ = await act({**CELL, "expect": {"A": "x"}}, controller=sap)
        assert json.loads(text)["error_code"] == "row_not_as_expected"
        assert not sap._session.elements[GRID].method_calls

    async def test_what_stands_in_the_row_is_not_in_the_audit_log(self, caplog):
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
        sap = Grids({"error": "Another row", "found": {"A": "Miller"},
                     "error_code": "row_not_as_expected"})
        _, text, _ = await act({**CELL, "expect": {"A": "x"}}, controller=sap)
        assert json.loads(text)["found"] == {"A": "Miller"}
        assert "Another row" in caplog.text and "Miller" not in caplog.text

    async def test_so_is_the_first_one_after_the_question(self):
        """The rows can have changed while the user was reading it."""
        sap = Grids(None, {"error": "Another row", "error_code": "row_not_as_expected"})
        _, text, asked = await act(CELL, controller=sap, confirmation_floor=["all_writes"])
        found = json.loads(text)
        assert len(asked) == 1 and sap.sent() == []
        assert found["error_code"] == "row_not_as_expected" and found["outcome"] == "refused"

    async def test_written_cells_say_that_sap_has_not_checked_them(self):
        result, _, _ = await act(CELL, controller=Grids())
        assert "SAP checks it with the next key" in result.structured_content["note"]

    async def test_two_cells_are_a_batch(self):
        _, _, one = await act(CELL, confirmation_floor=["batch_fields"])
        _, _, two = await act(CELL, {**CELL, "row": 4}, confirmation_floor=["batch_fields"])
        assert (len(one), len(two)) == (0, 1)

    async def test_an_opened_menu_is_told_with_its_entries(self):
        sap = Grids()
        items = [{"text": "Set Filter...", "function_code": "&FILTER"}]
        sap.press_alv_toolbar_button = lambda grid_id, button_id: {
            "status": "menu_opened", "menu_items": items}
        result, _, _ = await act({"toolbar": GRID, "button": "&MB_FILTER"}, controller=sap)
        assert result.structured_content["menu_items"] == items
        assert "A menu is open" in result.structured_content["note"]


def test_the_question_shows_what_each_step_does():
    prompt = build_steps_prompt({"steps": [
        {"cell": GRID, "row": 3, "column": "MENGE", "value": "5"},
        {"cell": GRID, "row": 3, "column": "DONE", "value": True},
        {"cell": GRID, "row": 3, "column": "PASSWORD", "value": "s3cret"},
        {"rows": TABLE, "select": [4, 1, 2, 3, 9]}, {"rows": GRID, "select": []},
        {"columns": GRID, "select": ["A", "B"]},
        {"node": TREE, "node_key": " 5", "do": "select"},
        {"toolbar": GRID, "button": "&MB", "item": "&DELETE"}]}, ["all_writes"])
    assert prompt.splitlines()[3:11] == [
        f"  1. cell {GRID}[3].MENGE = 5", f"  2. cell {GRID}[3].DONE = True",
        f"  3. cell {GRID}[3].PASSWORD = ***", f"  4. rows {TABLE} select 1-4,9",
        f"  5. rows {GRID} select none", f"  6. columns {GRID} select A, B",
        f"  7. node {TREE} select node ' 5'", f"  8. toolbar {GRID} &MB > &DELETE"]
