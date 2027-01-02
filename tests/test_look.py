"""sap_look: the whole screen in one read.

The fake screen answers both ways SAP GUI does: GetObjectTree (JSON, every
value a string) and element by element over COM.
"""

import asyncio
import json
from types import SimpleNamespace
from unittest.mock import patch

import pytest
from fastmcp import Client

from mcp_sap_gui import server
from mcp_sap_gui.sap_controller import SAPGUIController

SESSION = "/app/con[0]/ses[0]/"
USR = "wnd[0]/usr"


class NotFoundError(Exception):
    """SAP GUI's "control could not be found by id" (619)."""

    def __init__(self):
        super().__init__(-2147352567, "Exception occurred.",
                         (619, "saplogon", "not found", "", 0, 0), None)
        self.hresult = -2147352567


class Children(list):
    @property
    def Count(self):  # noqa: N802 - COM name
        return len(self)

    def __call__(self, index):
        return self[index]


class Element:
    """One element: *path* below its parent, COM properties as keywords."""

    def __init__(self, type_, path, *children, **props):
        self.Type, self.path = type_, path
        self.Children = Children(children)
        self.reads = 0
        self._selected = props.pop("Selected", None)
        self.props = {"Text": "", "Name": "", "Changeable": False, **props}
        for name, value in self.props.items():
            setattr(self, name, value)

    @property
    def Selected(self):  # noqa: N802 - COM name
        self.reads += 1
        if self._selected is None:
            raise AttributeError("Selected")
        return self._selected

    def IsVKeyAllowed(self, vkey):  # noqa: N802 - COM name
        return vkey in self.props.get("keys", ())

    def place(self, parent_id):
        self.Id = f"{parent_id}{self.path}"
        for child in self.Children:
            child.place(f"{self.Id}/")

    def walk(self):
        yield self
        for child in self.Children:
            yield from child.walk()

    def node(self, props):
        def text(name):
            value = {"Id": self.Id, "Type": self.Type, **self.props}.get(name, "")
            return str(value).lower() if isinstance(value, bool) else str(value)
        return {"properties": {name: text(name) for name in props},
                "children": [child.node(props) for child in self.Children]}


class Session:
    def __init__(self, *windows, active=None, tree=True):
        self.windows = windows
        for window in windows:
            window.place(SESSION)
        self.ActiveWindow = active or windows[-1]
        self.Info = SimpleNamespace(Transaction="MM03", Program="SAPLTEST",
                                    ScreenNumber=100, SystemName="DEV", Client="100",
                                    User="TESTUSER", SystemSessionId="S1")
        self.Id = SESSION.rstrip("/")
        self.tree, self.asked = tree, []

    def findById(self, element_id, *_):  # noqa: N802 - COM name
        for window in self.windows:
            for element in window.walk():
                if element.Id in (element_id, SESSION + element_id):
                    return element
        raise NotFoundError()

    def GetObjectTree(self, root_id, props):  # noqa: N802 - COM name
        if not self.tree:
            raise AttributeError("GetObjectTree")
        self.asked.append(list(props))
        return json.dumps({"children": [self.findById(root_id).node(props)]})


def at(left, top, **props):
    return {"Left": left, "Top": top, "Height": 30, **props}


def label(text, name="", **props):
    return Element("GuiLabel", f"lbl{name or text}", Text=text, Name=name, **props)


def button(path, text="", tooltip="", enabled=True):
    return Element("GuiButton", path, Text=text, Tooltip=tooltip, Changeable=enabled)


def main_window(*children, toolbar=(), system=(), extra=(), **props):
    return Element(
        "GuiMainWindow", "wnd[0]",
        Element("GuiMenubar", "mbar", Element("GuiMenu", "menu[0]", Text="Material")),
        Element("GuiToolbar", "tbar[0]",
                Element("GuiOkCodeField", "okcd", Changeable=True), *system),
        Element("GuiTitlebar", "titl", Text="Display Material"),
        *extra,
        Element("GuiToolbar", "tbar[1]", *toolbar),
        Element("GuiUserArea", "usr", *children),
        **{"Text": "Display Material", "keys": (0, 3, 12), **props})


def popup(*children, buttons=()):
    return Element(
        "GuiModalWindow", "wnd[1]",
        Element("GuiToolbar", "tbar[0]", *buttons),
        Element("GuiUserArea", "usr", *children),
        Text="Information", keys=(0, 12))


def controller(session):
    # No __init__: it imports pywin32, which these tests do not need.
    ctrl = SAPGUIController.__new__(SAPGUIController)
    ctrl._session = session
    ctrl._take_new_sessions = lambda: []
    return ctrl


def look(*windows, **kwargs):
    session = Session(*windows, **kwargs)
    return controller(session).look()


class TestFields:
    def test_an_input_has_the_label_left_of_it_and_its_value(self):
        result = look(main_window(
            label("Material", "RMMG1-MATNR", **at(5, 40)),
            Element("GuiCTextField", "ctxtRMMG1-MATNR", Name="RMMG1-MATNR",
                    Text="M-01", Changeable=True, Required=True, **at(200, 40))))
        assert result["fields"] == {USR: {"ctxtRMMG1-MATNR": {
            "label": "Material", "value": "M-01", "required": True}}}
        assert "texts" not in result  # the label is said once

    def test_the_label_is_the_nearest_one_on_the_same_line(self):
        result = look(main_window(
            label("Date", **at(5, 40)), label("From", **at(100, 40)),
            label("Above", **at(150, 5)),
            Element("GuiCTextField", "ctxtLOW", Changeable=True, **at(200, 42)),
            label("To", **at(300, 40)),
            Element("GuiCTextField", "ctxtHIGH", Changeable=True, **at(400, 40))))
        assert result["fields"][USR] == {
            "ctxtLOW": {"label": "From"}, "ctxtHIGH": {"label": "To"}}
        assert result["texts"] == ["Date", "Above"]

    def test_a_selection_screen_names_its_fields_in_display_only_text(self):
        result = look(main_window(
            Element("GuiTextField", "txtTEXT", Text="Plant", **at(5, 40)),
            Element("GuiCTextField", "ctxtLOW", Changeable=True, **at(200, 40))))
        assert result["fields"][USR] == {"ctxtLOW": {"label": "Plant"}}
        assert "display" not in result

    def test_a_display_only_value_is_shown_and_never_names_a_display_field(self):
        result = look(main_window(
            label("Status", **at(5, 40)),
            Element("GuiTextField", "txtCODE", Text="A", **at(100, 40)),
            Element("GuiTextField", "txtTEXT", Text="Active", **at(150, 40)),
            Element("GuiTextField", "txtEMPTY", Text="  ", **at(300, 40)),
            Element("GuiTextField", "txtFROM", Text="1", **at(5, 80)),
            Element("GuiTextField", "txtOF", Text="14", **at(100, 80))))
        assert result["display"][USR] == {
            "txtCODE": {"label": "Status", "value": "A"},
            "txtTEXT": {"label": "Status", "value": "Active"},
            "txtFROM": {"value": "1"}, "txtOF": {"value": "14"}}

    def test_a_label_in_another_container_does_not_count(self):
        result = look(main_window(
            label("Outside", **at(5, 40)),
            Element("GuiSimpleContainer", "subS",
                    Element("GuiTextField", "txtX", Changeable=True, **at(200, 40)))))
        assert result["fields"] == {f"{USR}/subS": {"txtX": {}}}

    @pytest.mark.parametrize("type_, path", [
        ("GuiPasswordField", "pwdANY"), ("GuiPasswordField", "txtANY"),
        ("GuiTextField", "txtNEW_PASSWORD")])
    @pytest.mark.parametrize("tree", [True, False])
    def test_a_password_is_masked(self, type_, path, tree):
        result = look(main_window(
            Element(type_, path, Text="secret", Changeable=True, **at(5, 40))), tree=tree)
        assert result["fields"][USR][path] == {"value": "***"}
        assert "secret" not in json.dumps(result)

    def test_a_dropdown_has_key_and_text(self):
        result = look(main_window(Element(
            "GuiComboBox", "cmbLANGU", Text="EN English" + " " * 200, Key="EN",
            Value="English", Changeable=True, **at(5, 40))))
        assert result["fields"][USR]["cmbLANGU"] == {"key": "EN", "value": "English"}

    def test_a_long_value_is_whole(self):
        result = look(main_window(Element(
            "GuiTextField", "txtX", Text="x" * 255, Changeable=True, **at(5, 40))))
        assert result["fields"][USR]["txtX"]["value"] == "x" * 255


class TestChoicesTabsButtons:
    def test_a_choice_says_whether_it_is_selected(self):
        result = look(main_window(
            Element("GuiRadioButton", "radA", Text="All", Selected=True,
                    Changeable=True, **at(5, 40)),
            Element("GuiCheckBox", "chkB", Selected=False, **at(5, 80)),
            label("Locked", **at(1, 80))))
        assert result["choices"][USR] == {
            "radA": {"label": "All", "selected": True},
            "chkB": {"label": "Locked", "selected": False, "changeable": False}}

    def test_selected_is_never_asked_for_in_the_object_tree(self):
        # It ends SAP Logon on SAP GUI 8.00 (issue #22).
        session = Session(main_window(
            Element("GuiCheckBox", "chkB", Selected=True, Changeable=True, **at(5, 80))))
        result = controller(session).look()
        assert result["choices"][USR]["chkB"]["selected"] is True
        assert session.asked and all("Selected" not in props for props in session.asked)

    def test_the_open_tab_is_marked(self):
        open_tab = Element("GuiTab", "tabpB", Text="Sales", Changeable=True)
        strip = Element("GuiTabStrip", "tabsT",
                        Element("GuiTab", "tabpA", Text="Basic", Changeable=True), open_tab)
        strip.SelectedTab = open_tab
        result = look(main_window(strip))
        assert result["tabs"] == {f"{USR}/tabsT": {
            "tabpA": {"label": "Basic"}, "tabpB": {"label": "Sales", "selected": True}}}

    def test_buttons_are_the_enabled_ones_with_text_and_key(self):
        result = look(main_window(
            button("btnGO", "Go"),
            toolbar=[button("tbar", enabled=False),
                     button("btn[8]", "", "Execute   (F8)"),
                     button("btn[5]", "Create", "Create (F5)"),
                     button("btn[6]", "Log", "Display protocol (F6)")],
            system=[button("btn[11]", "", "Save (Ctrl+S)"),
                    button("btn[82]", "", "Next Page (Page down)")]))
        assert result["buttons"] == {
            "wnd[0]/tbar[0]": {"btn[82]": "Next Page (Page down)"},
            "wnd[0]/tbar[1]": {"btn[8]": "Execute (F8)", "btn[5]": "Create (F5)",
                               "btn[6]": "Log"},
            USR: {"btnGO": "Go"}}

    def test_the_keys_are_those_the_screen_takes(self):
        assert look(main_window())["keys"] == ["Enter", "F3", "F12"]

    def test_menus_and_the_command_field_are_left_out(self):
        text = json.dumps(look(main_window()))
        assert "mbar" not in text and "okcd" not in text


class TestControls:
    def test_a_grid_has_its_rows_and_columns(self):
        grid = Element("GuiShell", "shell", SubType="GridView", Title="Stock",
                       RowCount=94, ColumnCount=2, ColumnOrder=Children(["MATNR", "WERKS"]),
                       SelectedRows="")
        result = look(main_window(Element("GuiCustomControl", "cntlG", grid)))
        assert result["controls"] == [{
            "id": f"{USR}/cntlG/shell", "kind": "GridView", "title": "Stock",
            "rows": 94, "columns": ["MATNR", "WERKS"]}]

    def test_the_selection_is_shown_when_there_is_one(self):
        grid = Element("GuiShell", "shell", SubType="GridView", FirstVisibleRow=20,
                       SelectedRows="21-22")
        tree = Element("GuiShell", "shell[1]", SubType="Tree", SelectedNode="  12")
        assert look(main_window(grid, tree))["controls"] == [
            {"id": f"{USR}/shell", "kind": "GridView", "first_visible_row": 20,
             "selected_rows": "21-22"},
            {"id": f"{USR}/shell[1]", "kind": "Tree", "selected_node": "  12"}]

    @pytest.mark.parametrize("nodes, hint", [(59, False), (60, True), (502, True)])
    def test_a_big_tree_names_the_tool_that_finds_a_node(self, nodes, hint):
        tree = Element("GuiShell", "shell[1]", SubType="Tree", SelectedNode="",
                       GetAllNodeKeys=lambda: SimpleNamespace(Count=nodes))
        entry, = look(main_window(tree))["controls"]
        assert entry["nodes"] == nodes and "selected_node" not in entry
        assert ("sap_search_tree_nodes" in entry.get("hint", "")) is hint

    def test_a_grid_with_many_columns_says_how_many(self):
        names = Children([f"C{i}" for i in range(60)])
        grid = Element("GuiShell", "shell", SubType="GridView", RowCount=1,
                       ColumnCount=60, ColumnOrder=names)
        entry = look(main_window(grid))["controls"][0]
        assert entry["column_count"] == 60
        assert entry["columns"] == names[:40]

    def test_a_table_control_is_one_entry_without_its_cells(self):
        table = Element(
            "GuiTableControl", "tblT",
            Element("GuiTextField", "txtT-A[0,0]", Text="cell", Changeable=True),
            RowCount=50, VisibleRowCount=10, VerticalScrollbar=SimpleNamespace(Position=20))
        table.GetAbsoluteRow = lambda row: SimpleNamespace(Selected=False)
        result = look(main_window(table))
        assert result["controls"] == [{
            "id": f"{USR}/tblT", "kind": "TableControl",
            "rows": 50, "visible_rows": 10, "first_visible_row": 20}]
        assert "fields" not in result

    @pytest.mark.parametrize("tree", [True, False])
    def test_a_classic_list_is_one_entry_without_its_words(self, tree):
        result = look(main_window(
            label("User", **at(1, 1)), *[
                Element("GuiLabel", f"lbl[{col},{row}]", Text="word")
                for row in range(3) for col in (0, 10)]), tree=tree)
        assert result["controls"] == [{"id": USR, "kind": "List", "visible_rows": 3}]
        assert result["texts"] == ["User"]

    def test_a_docked_tree_is_found_beside_the_user_area(self):
        docked = Element("GuiContainerShell", "shellcont", Element(
            "GuiShell", "shell", SubType="Splitter"), Element(
            "GuiShell", "shell[1]", SubType="Tree"))
        result = look(main_window(extra=[docked]))
        assert result["controls"] == [{"id": "wnd[0]/shellcont/shell[1]", "kind": "Tree"}]

    def test_a_control_that_cannot_be_read_is_still_listed(self):
        result = look(main_window(Element("GuiShell", "shell", SubType="GridView")))
        assert result["controls"] == [{"id": f"{USR}/shell", "kind": "GridView"}]


class TestWindows:
    BACK = (label("Material", **at(5, 40)),
            Element("GuiTextField", "txtBEHIND", Changeable=True, **at(200, 40)))

    def test_with_a_popup_only_the_popup_is_shown(self):
        result = look(main_window(*self.BACK), popup(
            label("Number of entries", **at(5, 5)),
            Element("GuiTextField", "txtN", Text="94", **at(200, 5)),
            label("as selected", **at(5, 45)),
            buttons=[button("btn[0]", "", "Close (Enter)")]))
        assert result["active_window"] == "wnd[1]"
        assert result["popup"]["texts"] == ["Number of entries", "94", "as selected"]
        assert "buttons" not in result["popup"]
        assert result["buttons"] == {"wnd[1]/tbar[0]": {"btn[0]": "Close (Enter)"}}
        assert result["keys"] == ["Enter", "F12"]
        assert "texts" not in result and "display" not in result
        assert "txtBEHIND" not in json.dumps(result)

    def test_the_inputs_of_a_popup_are_fields(self):
        result = look(main_window(), popup(
            label("Request", **at(5, 5)),
            Element("GuiCTextField", "ctxtREQ", Text="REQ1", Changeable=True, **at(200, 5))))
        assert result["fields"] == {
            "wnd[1]/usr": {"ctxtREQ": {"label": "Request", "value": "REQ1"}}}
        # Said once, with the ID; the warning about what is filled stays.
        assert "prefilled_inputs" not in result["popup"]
        assert "texts" not in result["popup"]
        assert result["popup"]["notice"]

    def test_what_the_fields_do_not_show_stays_in_the_popup(self, monkeypatch):
        monkeypatch.setitem(SAPGUIController._LOOK_LIMITS, "fields", 1)
        result = look(main_window(), popup(
            label("Delete the order?", **at(5, 5)),
            label("Plant", **at(5, 25)),
            Element("GuiCTextField", "ctxtA", Changeable=True, **at(200, 25)),
            label("Order", **at(5, 45)),
            Element("GuiCTextField", "ctxtB", Text="4711", Changeable=True, **at(200, 45))))
        assert list(result["fields"]["wnd[1]/usr"]) == ["ctxtA"]
        assert result["popup"]["texts"] == ["Delete the order?", "Order"]
        assert [e["value"] for e in result["popup"]["prefilled_inputs"]] == ["4711"]

    def test_the_window_on_top_counts_and_not_the_one_with_the_focus(self):
        main = main_window(*self.BACK)
        result = look(main, popup(label("Hint", **at(5, 5))), active=main)
        assert result["window_on_top"] == "wnd[1]"
        assert result["popup"]["texts"] == ["Hint"]
        assert "fields" not in result

    def test_no_message_means_no_message_keys(self):
        result = look(main_window())
        assert not [key for key in result if key.startswith("message")]


class TestLimits:
    def test_more_than_the_limit_is_counted(self):
        result = look(main_window(*[
            Element("GuiTextField", f"txtF{i}", Changeable=True, **at(5, 40 * i))
            for i in range(130)]))
        assert len(result["fields"][USR]) == 100
        assert result["left_out"] == {"fields": 30}
        assert "sap_get_screen_elements" in result["note"]

    def test_a_choice_that_is_not_shown_counts_for_the_screen_id_only(self):
        boxes = [Element("GuiCheckBox", f"chk{i}", Selected=True, Changeable=True,
                         **at(5, 40 * i)) for i in range(70)]
        result = look(main_window(*boxes))
        assert result["left_out"] == {"choices": 10}
        assert "chk65" not in result["choices"][USR]
        assert [box.reads for box in boxes] == [1] * 70

    def test_the_marks_of_a_long_list_are_read_up_to_a_limit(self, monkeypatch):
        monkeypatch.setattr(SAPGUIController, "_LOOK_ID_BOXES", 5)
        boxes = [Element("GuiCheckBox", f"chk[1,{i}]", Selected=False, Changeable=True)
                 for i in range(8)]
        look(main_window(*boxes))
        assert [box.reads for box in boxes] == [1] * 5 + [0] * 3


class TestSelectedRows:
    """Which rows a button of the table would act on."""

    @staticmethod
    def _table(selected, position=20, rows=50, visible=10, **props):
        asked = []

        def row(number):
            asked.append(number)
            if number >= rows:
                raise RuntimeError("no such row")
            return SimpleNamespace(Selected=number in selected)

        table = Element("GuiTableControl", "tblT", RowCount=rows, VisibleRowCount=visible,
                        VerticalScrollbar=SimpleNamespace(Position=position), **props)
        table.GetAbsoluteRow = row
        return table, asked

    def test_a_table_control_gives_them_by_their_number_in_the_table(self):
        table, asked = self._table({3, 21, 24})
        control, = look(main_window(table))["controls"]
        assert control["selected_rows"] == "21,24"  # 3 is out of sight
        assert asked == list(range(20, 30))

    def test_the_lines_below_the_last_row_are_not_asked_for(self):
        table, asked = self._table({1}, position=0, rows=3)
        assert look(main_window(table))["controls"][0]["selected_rows"] == "1"
        assert asked == [0, 1, 2]

    def test_none_selected_is_no_key(self):
        table, _ = self._table(set())
        grid = Element("GuiShell", "shell", SubType="GridView", RowCount=5, SelectedRows="")
        for control in look(main_window(table, grid))["controls"]:
            assert "selected_rows" not in control

    def test_a_selection_that_cannot_be_read_is_not_called_none(self):
        table, _ = self._table({1})
        table.GetAbsoluteRow = None
        grid = Element("GuiShell", "shell", SubType="GridView", RowCount=5)
        for control in look(main_window(table, grid))["controls"]:
            assert control["selected_rows"] is None

    def test_a_selected_row_changes_the_screen_id(self):
        selected = set()
        table, _ = self._table(selected)
        ctrl = controller(Session(main_window(table)))
        first = ctrl.look()["screen_id"]
        selected.add(22)
        assert ctrl.look()["screen_id"] != first


class TestScreenId:
    """The same screen gives the same screen_id, any other one another."""

    @staticmethod
    def _parts():
        """A screen with one of everything, as named elements."""
        rows = [["A1", "B1"], ["A2", "B2"], ["A3", "B3"]]
        grid = Element("GuiShell", "shell", SubType="GridView", RowCount=3, ColumnCount=2,
                       ColumnOrder=Children(["A", "B"]), FirstVisibleRow=0, SelectedRows="",
                       CurrentCellRow=0, CurrentCellColumn="A")
        grid.rows = rows
        grid.GetCellValue = lambda row, column: grid.rows[row]["AB".index(column)]
        tree = Element("GuiShell", "shell[1]", SubType="Tree", TopNode="1", SelectedNode="")
        tree.texts = {"1": "Root"}
        tree.GetNodeTextByKey = lambda key: tree.texts[key]
        cell = Element("GuiTextField", "txtT-A[0,0]", Text="cell")
        return SimpleNamespace(
            field=Element("GuiTextField", "txtX", Text="old", Changeable=True, **at(5, 40)),
            box=Element("GuiCheckBox", "chkB", Selected=False, Changeable=True, **at(5, 80)),
            cell=cell, grid=grid, tree=tree,
            table=Element("GuiTableControl", "tblT", cell, RowCount=5, VisibleRowCount=1,
                          VerticalScrollbar=SimpleNamespace(Position=0)),
            word=Element("GuiLabel", "lbl[1,3]", Text="word"),
            editor=Element("GuiShell", "shell[2]", SubType="TextEdit", Text="note"),
        )

    def _screen(self, **kwargs):
        parts = self._parts()
        on_screen = [part for name, part in vars(parts).items() if name != "cell"]
        session = Session(main_window(*on_screen), **kwargs)
        return parts, session, controller(session)

    @staticmethod
    def _text(element, value):
        element.Text = element.props["Text"] = value

    def test_the_same_screen_gives_the_same_one(self):
        _, _, ctrl = self._screen()
        first = ctrl.look()["screen_id"]
        assert len(first) == 16
        assert ctrl.look()["screen_id"] == first
        assert self._screen()[2].look()["screen_id"] == first  # no state in the server

    CHANGES = {
        "a value": lambda t, p, s: t._text(p.field, "new"),
        "a field that is locked": lambda t, p, s: p.field.props.update(Changeable=False),
        "a checkbox": lambda t, p, s: setattr(p.box, "_selected", True),
        "a table cell": lambda t, p, s: t._text(p.cell, "other"),
        "a scrolled table": lambda t, p, s: setattr(p.table.VerticalScrollbar, "Position", 1),
        "a word of a list": lambda t, p, s: t._text(p.word, "other"),
        "a sorted grid": lambda t, p, s: p.grid.rows.reverse(),
        "a selected row": lambda t, p, s: setattr(p.grid, "SelectedRows", "1"),
        "the current cell": lambda t, p, s: setattr(p.grid, "CurrentCellRow", 1),
        "a selected node": lambda t, p, s: setattr(p.tree, "SelectedNode", "1"),
        "another tree": lambda t, p, s: p.tree.texts.update({"1": "Other"}),
        # The object tree gives an editor's class as its text, not the content.
        "the text of an editor": lambda t, p, s: setattr(p.editor, "Text", "other"),
        "a table cell that opens": lambda t, p, s: p.cell.props.update(Changeable=True),
        "the title": lambda t, p, s: t._text(s.windows[0], "Change Material"),
        "the screen number": lambda t, p, s: setattr(s.Info, "ScreenNumber", 200),
        "another logon": lambda t, p, s: setattr(s.Info, "SystemSessionId", "S2"),
        "another client": lambda t, p, s: setattr(s.Info, "Client", "200"),
        "another session": lambda t, p, s: setattr(s, "Id", "/app/con[0]/ses[1]"),
        "the cursor": lambda t, p, s: setattr(s.windows[0], "SystemFocus", p.field),
        "a command that waits": lambda t, p, s: t._text(
            s.findById("wnd[0]/tbar[0]/okcd"), "/nSE38"),
    }

    @pytest.mark.parametrize("change", CHANGES)
    def test_a_change_gives_another_one(self, change):
        parts, session, ctrl = self._screen()
        first = ctrl.look()["screen_id"]
        self.CHANGES[change](self, parts, session)
        same, now = ctrl.same_screen(first)
        assert not same
        assert now["screen_id"] != first
        assert ctrl.same_screen(now["screen_id"])[0]

    @staticmethod
    def _scrolls(grid):
        """Every move of the grid from now on."""
        moves = []

        class Moving(type(grid)):
            def __setattr__(self, name, value):
                if name == "FirstVisibleRow":
                    moves.append(value)
                super().__setattr__(name, value)

        grid.__class__ = Moving
        return moves

    @pytest.mark.parametrize("then, now", [(0, 2), (1, 0), (2, 1)])
    def test_a_grid_that_was_read_since_is_the_same_screen(self, then, now):
        """sap_read_table scrolls it, and the next step names a row it found."""
        parts, _, ctrl = self._screen()
        parts.grid.FirstVisibleRow = then
        seen = ctrl.look()["screen_id"]
        assert seen[16:] == (f"-{then}" if then else "")
        moves = self._scrolls(parts.grid)
        parts.grid.FirstVisibleRow = now
        assert ctrl.same_screen(seen)[0]
        assert moves == [now, then]  # there, so the next comparison is one look
        assert ctrl.same_screen(seen)[0] and moves == [now, then]

    def test_but_not_with_other_rows_in_it(self):
        parts, _, ctrl = self._screen()
        seen = ctrl.look()["screen_id"]
        parts.grid.rows.reverse()
        parts.grid.FirstVisibleRow = 1
        same, now = ctrl.same_screen(seen)
        assert not same and now["screen_id"].endswith("-1")
        assert parts.grid.FirstVisibleRow == 1  # as the user left it

    def test_nor_when_a_table_control_moved_too(self):
        """Its cells are elements: the same ID is another record there."""
        parts, _, ctrl = self._screen()
        seen = ctrl.look()["screen_id"]
        parts.grid.FirstVisibleRow = parts.table.VerticalScrollbar.Position = 1
        assert not ctrl.same_screen(seen)[0]

    @pytest.mark.parametrize("seen", ["x", "0" * 16, "0" * 16 + "-1", "0" * 16 + "-1-2",
                                      "0" * 16 + "-" + "9" * 30, 5, "-1"])
    def test_an_id_of_another_screen_leaves_the_grid_where_it_was(self, seen):
        parts, _, ctrl = self._screen()
        parts.grid.FirstVisibleRow = 2
        assert not ctrl.same_screen(seen)[0]
        assert parts.grid.FirstVisibleRow == 2

    @pytest.mark.parametrize("row", [["A1", "B1"], ["A9", "B9"]])  # the same one, another
    def test_a_new_session_is_not_lost_while_it_scrolls(self, row):
        parts, _, ctrl = self._screen()
        seen = ctrl.look()["screen_id"]
        info, ctrl._pending_new_sessions = ctrl.get_screen_info, []
        opening = [{"session_id": "s2"}, {"session_id": "s3"}]  # one at each look

        def with_sessions(**kwargs):
            found, ctrl._pending_new_sessions = ctrl._pending_new_sessions, []
            found = [*found, *opening[:1]]
            del opening[:1]
            return {**info(**kwargs), **({"new_sessions": found} if found else {})}

        ctrl.get_screen_info = with_sessions
        parts.grid.rows[0], parts.grid.FirstVisibleRow = row, 1
        same, now = ctrl.same_screen(seen)
        told = [*ctrl._pending_new_sessions, *(() if same else now["new_sessions"])]
        assert sorted(entry["session_id"] for entry in told) == ["s2", "s3"]

    def test_a_popup_gives_another_one(self):
        main = main_window(label("Material"))
        first = look(main)["screen_id"]
        assert look(main, popup(label("Hint")))["screen_id"] != first

    def test_a_message_and_a_new_session_do_not_count(self):
        _, _, ctrl = self._screen()
        first = ctrl.look()["screen_id"]
        info = ctrl.get_screen_info
        ctrl.get_screen_info = lambda **kwargs: {
            **info(**kwargs), "message": "Saved", "message_type": "S",
            "message_id": "MM", "message_number": "001", "message_has_long_text": True,
            "message_as_popup": True, "new_sessions": [{"n": 1}], "new_sessions_note": "x"}
        now = ctrl.look()
        assert now["message"] == "Saved" and now["new_sessions"]
        assert now["screen_id"] == first

    def test_the_comparison_keeps_the_notice_of_a_new_session(self):
        # It is given once: a comparison nobody reads must not use it up.
        _, _, ctrl = self._screen()
        first = ctrl.look()["screen_id"]
        entry = {"session_id": "/app/con[0]/ses[1]"}
        ctrl._check_sessions = lambda: None
        del ctrl._take_new_sessions  # the fake reports none
        ctrl._known_sessions = {entry["session_id"]}
        ctrl._pending_new_sessions = [entry]
        for _ in range(2):
            assert ctrl.same_screen(first)[0]
        assert ctrl.look()["new_sessions"] == [entry]
        assert "new_sessions" not in ctrl.look()

    def test_a_moved_element_does_not_count(self):
        parts, _, ctrl = self._screen()
        first = ctrl.look()["screen_id"]
        parts.field.props["Top"] += 1
        assert ctrl.look()["screen_id"] == first

    @pytest.mark.parametrize("type_, path", [
        ("GuiPasswordField", "txtANY"), ("GuiTextField", "txtNEW_PASSWORD")])
    @pytest.mark.parametrize("tree", [True, False])
    def test_a_password_does_not_go_into_it(self, tree, type_, path):
        # A hash of a short secret could be tried out.
        secret = Element(type_, path, Text="one", Changeable=True, **at(5, 40))
        ctrl = controller(Session(main_window(secret), tree=tree))
        first = ctrl.look()["screen_id"]
        self._text(secret, "two")
        assert ctrl.look()["screen_id"] == first
        self._text(secret, "")
        assert ctrl.look()["screen_id"] != first

    def test_nothing_is_the_same_as_no_id(self):
        _, _, ctrl = self._screen()
        assert ctrl.same_screen("")[0] is False
        ctrl.get_screen_info = lambda include_popup: {"error": "Could not read"}
        assert ctrl.same_screen(None) == (False, {"error": "Could not read"})

    def test_without_the_object_tree_what_is_shown_counts(self):
        parts, _, ctrl = self._screen(tree=False)
        first = ctrl.look()["screen_id"]
        assert ctrl.look()["screen_id"] == first
        self._text(parts.field, "new")
        assert ctrl.look()["screen_id"] != first


class TestStepFrame:
    """What a list of steps compares between two of them."""

    @staticmethod
    def _screen(**kwargs):
        field = Element("GuiTextField", "txtX", Text="old", Changeable=True, **at(5, 40))
        session = Session(main_window(field), **kwargs)
        return field, session, controller(session)

    @pytest.mark.parametrize("tree", [True, False])
    def test_a_value_is_no_change_and_a_locked_field_is_one(self, tree):
        field, _, ctrl = self._screen(tree=tree)
        first = ctrl.step_frame(elements=True)
        field.Text = field.props["Text"] = "new"
        assert ctrl.step_frame(elements=True) == first
        field.Changeable = field.props["Changeable"] = False
        assert ctrl.step_frame(elements=True) != first

    def test_window_screen_and_error(self):
        _, session, ctrl = self._screen()
        frame = ctrl.step_frame()
        assert frame["window"] == "wnd[0]" and frame["error"] == "" and "elements" not in frame
        session.Info.ScreenNumber = 200
        assert ctrl.step_frame()["screen"] != frame["screen"]

    @pytest.mark.parametrize("kind, error", [
        ("E", "No"), ("A", "No"), ("W", ""), ("S", ""), ("I", ""), ("", "")])
    def test_only_an_error_or_abort_message_counts(self, kind, error):
        _, _, ctrl = self._screen()
        ctrl._get_status_bar_info = lambda window: {"text": "No", "message_type": kind}
        assert ctrl.step_frame()["error"] == error


class TestWithoutTheObjectTree:
    def test_the_same_sections_come_over_com(self):
        table = Element("GuiTableControl", "tblT", Element(
            "GuiTextField", "txtT-A[0,0]", Text="cell", Changeable=True),
            RowCount=5, VisibleRowCount=5, VerticalScrollbar=SimpleNamespace(Position=0))
        box = Element("GuiCheckBox", "chkB", Text="Locked", Selected=True, Changeable=True)
        result = look(main_window(
            label("Material", "MATNR"),
            Element("GuiCTextField", "ctxtMATNR", Name="MATNR", Text="M-01", Changeable=True),
            Element("GuiComboBox", "cmbL", Key="EN", Value="English", Text="English  ",
                    Changeable=True),
            box, table,
            toolbar=[button("btn[8]", "", "Execute (F8)")]), tree=False)
        assert result["fields"][USR] == {
            "ctxtMATNR": {"label": "Material", "value": "M-01"},
            "cmbL": {"key": "EN", "value": "English"}}
        assert result["choices"][USR] == {"chkB": {"label": "Locked", "selected": True}}
        assert box.reads == 1
        assert [c["kind"] for c in result["controls"]] == ["TableControl"]
        assert result["buttons"] == {"wnd[0]/tbar[1]": {"btn[8]": "Execute (F8)"}}

    def test_the_site_look_switches_it_off(self, monkeypatch):
        monkeypatch.setenv("MCP_SAP_GUI_DISABLE_OBJECT_TREE", "look,subscreens,popup")
        session = Session(main_window(label("Material")))
        assert controller(session).look()["texts"] == ["Material"]
        assert session.asked == []


class TestTool:
    def test_it_is_a_read_tool(self):
        tool = asyncio.run(server.mcp.get_tool("sap_look"))
        assert tool.annotations.read_only_hint is True
        assert "read" in tool.tags and "write" not in tool.tags

    def test_a_client_gets_the_look(self):
        ctrl = controller(Session(main_window(label("Material"))))

        async def com(fn, *args, **kwargs):
            return fn(*args, **kwargs)

        async def call():
            async with Client(server.mcp) as client:
                return await client.call_tool("sap_look", {})

        with patch.object(server, "_ctrl", return_value=ctrl), \
                patch.object(server, "_com", side_effect=com):
            result = asyncio.run(call())
        assert result.structured_content["texts"] == ["Material"]

    def test_the_error_of_the_screen_read_is_passed_on(self):
        ctrl = controller(Session(main_window()))
        ctrl.get_screen_info = lambda include_popup: {"error": "Could not read"}
        assert ctrl.look() == {"error": "Could not read"}


class TestWhatTheScreenIdMissed:
    """Marks a button acts on: with another one the list is made for another
    screen, and sap_act must not go on."""

    @staticmethod
    def _id(*children, **kwargs):
        ctrl = controller(Session(main_window(*children), **kwargs))
        return lambda: ctrl.look()["screen_id"]

    def test_a_checkbox_in_a_table_control(self):
        box = Element("GuiCheckBox", "chkT-DEL[0,0]", Selected=False, Changeable=True)
        table = Element("GuiTableControl", "tblT", box, RowCount=1, VisibleRowCount=1,
                        VerticalScrollbar=SimpleNamespace(Position=0))
        table.GetAbsoluteRow = lambda row: SimpleNamespace(Selected=False)
        now = self._id(table)
        before = now()
        assert now() == before
        box._selected = True
        assert now() != before

    @pytest.mark.parametrize("kind", ["GuiCheckBox", "GuiRadioButton"])
    def test_a_mark_in_a_list(self, kind):
        box = Element(kind, "chk[1,3]", Selected=False, Changeable=True)
        now = self._id(box, Element("GuiLabel", "lbl[3,3]", Text="Order 1"))
        before = now()
        box._selected = True
        assert now() != before

    def test_a_field_that_is_not_shown_without_the_object_tree(self):
        fields = [Element("GuiTextField", f"txtA{i}", Changeable=True, **at(5, 40 * i))
                  for i in range(110)]
        now = self._id(*fields, tree=False)
        before = now()
        fields[105].Text = "new"
        assert now() != before

    def test_a_selected_column(self):
        grid = Element("GuiShell", "shell", SubType="GridView", RowCount=5, ColumnCount=2,
                       ColumnOrder=lambda i: "AB"[i], FirstVisibleRow=0, SelectedRows="",
                       SelectedColumns=Children(), CurrentCellRow=0, CurrentCellColumn="A",
                       GetCellValue=lambda row, column: f"{row}{column}")
        columns = Children(SimpleNamespace(Selected=False) for _ in range(3))
        table = Element("GuiTableControl", "tblT", RowCount=0, VisibleRowCount=1,
                        VerticalScrollbar=SimpleNamespace(Position=0), Columns=columns)
        ctrl = controller(Session(main_window(grid, table)))
        first = ctrl.look()
        assert all("selected_columns" not in entry for entry in first["controls"])
        grid.SelectedColumns = Children(["B"])
        second = ctrl.look()
        assert second["controls"][0]["selected_columns"] == ["B"]
        columns[1].Selected = True
        third = ctrl.look()
        assert third["controls"][1]["selected_columns"] == [1]
        assert len({look["screen_id"] for look in (first, second, third)}) == 3


@pytest.mark.parametrize("tree", [True, False])
class TestAPopupShowsAllOfIt:
    """popup.texts has the labels and the text fields near the top."""

    def _look(self, tree, *children):
        return look(main_window(), popup(*children), tree=tree)

    def test_a_display_only_dropdown(self, tree):
        result = self._look(tree, label("Order type", "KIND", **at(5, 40)), Element(
            "GuiComboBox", "cmbKIND", Name="KIND", Key="ZA", Value="Rush", Text="Rush",
            **at(200, 40)))
        assert result["popup"]["texts"] == ["Order type"] and "texts" not in result
        assert result["display"]["wnd[1]/usr"]["cmbKIND"]["key"] == "ZA"

    def test_a_value_deep_in_a_tab(self, tree):
        deep = Element("GuiTextField", "txtSTATUS", Text="Blocked", **at(200, 40))
        page = Element("GuiScrollContainer", "ssubS:SAPLX:0100",
                       Element("GuiSimpleContainer", "subT:SAPLX:0200", deep))
        result = self._look(tree, Element(
            "GuiTabStrip", "tabsT", Element("GuiTab", "tabpA", page, Text="General")))
        assert "Blocked" in json.dumps(result)

    def test_the_title_of_a_frame(self, tree):
        assert "Delivery 1" in json.dumps(
            self._look(tree, Element("GuiBox", "boxF", Text="Delivery 1")))

    def test_what_the_popup_said_is_not_said_again(self, tree):
        result = self._look(tree, label("Entries", **at(5, 40)),
                            Element("GuiTextField", "txtN", Text="94", **at(200, 40)))
        assert result["popup"]["texts"] == ["Entries", "94"]
        assert "texts" not in result and "display" not in result


class TestTheFrameOfAList:
    def test_the_session_and_who_is_logged_on(self):
        session = Session(main_window())
        ctrl = controller(session)
        before = ctrl.step_frame()
        assert ctrl.step_frame() == before
        for name in ("SystemName", "Client", "User", "SystemSessionId"):
            was, value = getattr(session.Info, name), "other"
            setattr(session.Info, name, value)
            assert ctrl.step_frame()["session"] != before["session"], name
            setattr(session.Info, name, was)
        ctrl._session = Session(main_window())
        ctrl._session.Id = "/app/con[1]/ses[0]"
        assert ctrl.step_frame()["session"] != before["session"]

    def test_where_the_tables_stand_that_the_steps_name(self):
        table = Element("GuiTableControl", "tblT", RowCount=50,
                        VerticalScrollbar=SimpleNamespace(Position=0))
        ctrl = controller(Session(main_window(table)))
        for name in ("wnd[0]/usr/tblT", SESSION + "wnd[0]/usr/tblT"):
            table.VerticalScrollbar.Position = 0
            before = ctrl.step_frame(tables=[name])
            assert before["named"] == {name: {"first": 0, "rows": 50}}
            table.VerticalScrollbar.Position = 10
            assert ctrl.step_frame(tables=[name])["named"] != before["named"]


def test_an_id_that_names_nothing():
    ctrl = controller(Session(main_window(button("btnGO", "Go"))))
    assert ctrl.missing_element("wnd[0]/usr/btnGO") is None
    assert ctrl.missing_element("wnd[0]/usr/btnNO")["error_code"] == "element_not_found"
    assert "Invalid SAP element ID" in ctrl.missing_element("usr/btnGO")["error"]
