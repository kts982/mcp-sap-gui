"""What SAP GUI takes without an error and without doing it: a value for a
grid cell that takes no input, the selection of a row that has no marker, a
press on a button that is not active, a menu entry that is not in the menu,
a mark for a checkbox that is only shown, all columns of a table that takes one.
Each seen live (SAP GUI 8.10). Fakes only."""

from types import SimpleNamespace

import pytest

from mcp_sap_gui.sap_controller import SAPGUIController

GRID = "wnd[0]/usr/shell"
TABLE = "wnd[0]/usr/tblT"


def controller(element):
    # No __init__: it imports pywin32, which these tests do not need.
    ctrl = SAPGUIController.__new__(SAPGUIController)
    ctrl._session = SimpleNamespace(findById=lambda *_: element)
    ctrl._check_still_on_top = lambda *_: None
    ctrl._top_window_id = lambda: "wnd[0]"
    return ctrl


class Grid:
    """10 rows of 100 shown; *loaded* are the ones it can answer for."""

    Type, SubType = "GuiShell", "GridView"
    RowCount, VisibleRowCount = 100, 10

    def __init__(self, open_rows, loaded=range(100)):
        self.open_rows, self.loaded = open_rows, loaded
        self.FirstVisibleRow, self.written = 0, []

    def GetCellChangeable(self, row, column):  # noqa: N802 - COM name
        shown = self.FirstVisibleRow <= row < self.FirstVisibleRow + 10
        return row in self.open_rows and (shown or row in self.loaded)

    def ModifyCell(self, row, column, value):  # noqa: N802 - COM name
        if row in self.open_rows:  # and not a word when it is not
            self.written.append((row, column, value))


class Choice:
    """A checkbox or a radio button; a closed one keeps its state."""

    Type = "GuiCheckBox"

    def __init__(self, open_):
        self.Changeable, self.marked = open_, False

    @property
    def selected(self):
        return self.marked

    @selected.setter
    def selected(self, value):
        self.marked = value if self.Changeable else self.marked

    def Select(self):  # noqa: N802 - COM name
        self.selected = True


class TestChoices:
    @pytest.mark.parametrize("method, element_id", [
        ("select_checkbox", "wnd[0]/usr/chkA"), ("select_radio_button", "wnd[0]/usr/radA")])
    def test_one_that_is_only_shown(self, method, element_id):
        choice = Choice(open_=False)
        result = getattr(controller(choice), method)(element_id)
        assert (result["status"], result["error_code"]) == ("rejected", "not_changeable")
        assert "selected" not in result and not choice.marked
        choice = Choice(open_=True)
        assert getattr(controller(choice), method)(element_id)["status"] == "success"
        assert choice.marked


class TestAllColumns:
    @pytest.mark.parametrize("mode, select, status", [
        (0, True, "rejected"), (1, True, "rejected"), (2, True, "all_selected"),
        (0, False, "all_deselected"), (1, False, "rejected"), (2, False, "all_deselected")])
    def test_only_where_the_table_takes_several(self, mode, select, status):
        done = []
        table = SimpleNamespace(Type="GuiTableControl", ColSelectMode=mode,
                                SelectAllColumns=lambda: done.append(True),
                                DeselectAllColumns=lambda: done.append(False))
        result = controller(table).select_all_table_control_columns(TABLE, select)
        assert result["status"] == status
        assert done == ([] if status == "rejected" else [select])
        assert result.get("error_code") == (
            "columns_not_selectable" if status == "rejected" else None)


class TestGrid:
    def test_a_closed_cell_is_said_to_be_closed(self):
        grid = Grid(open_rows=())
        result = controller(grid).modify_cell(GRID, 3, "MENGE", "5")
        assert result["status"] == "rejected"
        assert result["error_code"] == "cell_not_changeable"
        assert "value" not in result and grid.written == []

    def test_an_open_one_is_written(self):
        grid = Grid(open_rows={3})
        assert controller(grid).modify_cell(GRID, 3, "MENGE", "5")["status"] == "success"
        assert grid.written == [(3, "MENGE", "5")] and grid.FirstVisibleRow == 0

    def test_a_row_that_is_not_loaded_is_asked_again_on_the_screen(self):
        grid = Grid(open_rows={60}, loaded=range(10))
        assert controller(grid).modify_cell(GRID, 60, "MENGE", "5")["status"] == "success"
        assert grid.written == [(60, "MENGE", "5")]

    def test_a_closed_row_off_the_screen(self):
        grid = Grid(open_rows=())
        assert controller(grid).modify_cell(GRID, 60, "MENGE", "5")["status"] == "rejected"

    def test_what_cannot_be_asked_is_left_to_sap(self):
        grid = Grid(open_rows={3})
        grid.GetCellChangeable = None
        assert controller(grid).modify_cell(GRID, 3, "MENGE", "5")["status"] == "success"


def table(selectable=lambda row: True, changeable=True):
    rows = {}

    def row(number):
        return rows.setdefault(number, SimpleNamespace(
            Selected=False, Selectable=selectable(number)))

    cell = SimpleNamespace(Name="MENGE", Type="GuiTextField", Text="1", Changeable=changeable)
    return SimpleNamespace(
        Type="GuiTableControl", Id=TABLE, RowCount=50, VisibleRowCount=10, cell=cell, rows=rows,
        VerticalScrollbar=SimpleNamespace(Position=0, Minimum=0, Maximum=40),
        GetAbsoluteRow=row, GetCell=lambda *_: cell)


class TestTableControl:
    def test_a_closed_cell(self):
        control = table(changeable=False)
        result = controller(control).modify_cell(TABLE, 1, "0", "5")
        assert (result["status"], result["error_code"]) == ("rejected", "cell_not_changeable")
        assert control.cell.Text == "1"

    @pytest.mark.parametrize("select", [
        lambda ctrl: ctrl.select_table_row(TABLE, 1),
        lambda ctrl: ctrl.select_multiple_rows(TABLE, [1, 2])])
    def test_a_row_without_a_marker(self, select):
        control = table(selectable=lambda row: False)
        result = select(controller(control))
        assert (result["status"], result["row"]) == ("rejected", 1)
        assert result["error_code"] == "row_not_selectable"
        assert not any(row.Selected for row in control.rows.values())

    def test_rows_with_one(self):
        control = table()
        assert controller(control).select_multiple_rows(TABLE, [1, 2])["status"] == "success"
        assert control.rows[1].Selected and control.rows[2].Selected


class Toolbar:
    """A grid with a button that is off, one that is on and a menu. An entry
    or a function code it does not know is taken without a word."""

    Type, SubType = "GuiShell", "GridView"
    BUTTONS = [("&FIND_MORE", 0, False), ("&FIND", 0, True),
               ("&MB", 1, True), ("&MB_OFF", 1, False)]
    ToolbarButtonCount = len(BUTTONS)

    def __init__(self):
        self.done, self.CurrentContextMenu = [], None

    def GetToolbarButtonId(self, i):  # noqa: N802 - COM name
        return self.BUTTONS[i][0]

    def GetToolbarButtonType(self, i):  # noqa: N802
        return ("Button", "Menu")[self.BUTTONS[i][1]]

    def GetToolbarButtonEnabled(self, i):  # noqa: N802
        return self.BUTTONS[i][2]

    def PressToolbarButton(self, button):  # noqa: N802
        self.done.append(button)

    def PressToolbarContextButton(self, button):  # noqa: N802
        self.done.append(button)
        deep = entry("Deep", "&DEEP")
        self.CurrentContextMenu = entry(
            "", "", entry("Set Filter...", "&FILTER"), entry("", ""),
            entry("Spreadsheet", "&XXL"), entry("More", "&MORE", entry("Even more", "&M2", deep)))

    def SelectToolbarMenuItem(self, code):  # noqa: N802
        self.done.append(("code", code))

    SelectContextMenuItem = SelectToolbarMenuItem

    def SelectContextMenuItemByText(self, text):  # noqa: N802
        self.done.append(("text", text))


def entry(text, code, *children):
    found = lambda i: children[i]  # noqa: E731 - a COM collection
    found.Count = len(children)
    return SimpleNamespace(Text=text, Name=code, Children=found)


class TestToolbar:
    @staticmethod
    def _controller(grid):
        ctrl = controller(grid)
        ctrl.get_screen_info = lambda: {"active_window": "wnd[0]"}
        return ctrl

    def test_a_button_that_is_not_active(self):
        grid = Toolbar()
        ctrl = self._controller(grid)
        for result in (ctrl.press_alv_toolbar_button(GRID, "&FIND_MORE"),
                       ctrl.press_alv_toolbar_button(GRID, "&MB_OFF"),
                       ctrl.select_alv_context_menu_item(GRID, "&FILTER", "&MB_OFF")):
            assert (result["status"], result["error_code"]) == ("rejected", "button_not_active")
        assert grid.done == []
        assert ctrl.press_alv_toolbar_button(GRID, "&FIND")["status"] == "pressed"

    @pytest.mark.parametrize("by", ["auto", "id"])
    def test_an_entry_the_open_menu_does_not_have(self, by):
        grid = Toolbar()
        result = self._controller(grid).select_alv_context_menu_item(GRID, "&NOPE", "&MB", by)
        assert (result["status"], result["error_code"]) == ("rejected", "no_such_menu_item")
        assert result["menu_items"][0] == {"text": "Set Filter...", "function_code": "&FILTER"}
        assert grid.done == ["&MB"]

    @pytest.mark.parametrize("wanted, by, sent", [
        ("&FILTER", "auto", ("code", "&FILTER")), ("&DEEP", "id", ("code", "&DEEP")),
        ("Set Filter...", "auto", ("text", "Set Filter...")),
        # Taken for a function code before, and nothing happened.
        ("Spreadsheet", "auto", ("text", "Spreadsheet"))])
    def test_one_it_has(self, wanted, by, sent):
        grid = Toolbar()
        result = self._controller(grid).select_alv_context_menu_item(GRID, wanted, "&MB", by)
        assert result["status"] == "selected" and "note" not in result
        assert grid.done[-1] == sent

    def test_without_an_open_menu_it_says_what_it_does_not_know(self):
        grid = Toolbar()
        result = self._controller(grid).select_alv_context_menu_item(GRID, "&FILTER")
        assert result["status"] == "selected" and "check the screen" in result["note"]
        assert grid.done == [("code", "&FILTER")]
