"""A focus call is read back: SetFocus() can return and leave the focus where it was.

Issue #79: SAP Business Client ignores SetFocus() on a field while another
application is the active window, and raises no error. set_focus and the two
table control functions that focus a cell ask the active window where the
focus is (GuiFocus, SystemFocus) and return an error when it is elsewhere.
"""

from unittest.mock import MagicMock

import pytest

PREFIX = "/app/con[0]/ses[0]/"
FIELD = "wnd[0]/usr/txtTARGET"
OTHER = "wnd[0]/usr/ctxtOTHER"
TABLE = "wnd[0]/usr/tblT"
F2 = 2


class _Window:
    """The active window: GuiFocus and SystemFocus as SetFocus() leaves them."""

    def __init__(self):
        self.GuiFocus = None
        self.SystemFocus = None
        self.focus_calls = []
        self.keys = []

    def sendVKey(self, key):  # noqa: N802 - COM name
        self.keys.append(int(key))


class _UnreadableWindow:
    """A window whose focus properties cannot be read."""

    def __init__(self):
        self.focus_calls = []

    def __getattr__(self, name):
        raise RuntimeError(f"cannot read {name}")


class _Element:
    """An element and what a SetFocus() on it does to the window's focus.

    takes: "both" (GuiFocus and SystemFocus name it), "gui", "system", or
    "ignored" (the call returns and nothing changes). With *child* the
    focus goes to that element instead, as a table control passes it on.
    """

    def __init__(self, window, short_id, type_="GuiTextField", takes="both", child=None):
        self._window = window
        self.Id = PREFIX + short_id
        self.Type = type_
        self.Name = short_id.rsplit("/", 1)[-1]
        self._takes = takes
        self._child = child

    def SetFocus(self):  # noqa: N802 - COM name
        self._window.focus_calls.append(self.Id)
        holder = self._child or self
        if self._takes in ("both", "gui"):
            self._window.GuiFocus = holder
        if self._takes in ("both", "system"):
            self._window.SystemFocus = holder


def _controller(window, *elements, extra=None):
    from mcp_sap_gui.sap_controller import SAPGUIController

    controller = SAPGUIController()
    session = MagicMock(Busy=False)
    by_id = {e.Id[len(PREFIX):]: e for e in elements}
    by_id["wnd[0]"] = window
    by_id.update(extra or {})
    session.findById.side_effect = lambda element_id: by_id[element_id]
    session.ActiveWindow = window
    controller._session = session
    return controller


def _focus_on(window, short_id=OTHER, type_="GuiCTextField"):
    """Put the focus on another element, as the screen had it before the call."""
    other = _Element(window, short_id, type_)
    window.GuiFocus = other
    window.SystemFocus = other
    return other


class TestSetFocus:
    def test_a_field_that_takes_the_focus_is_a_plain_success(self):
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, FIELD))

        result = controller.set_focus(FIELD)

        assert result == {"element_id": FIELD, "status": "success"}
        assert window.focus_calls == [PREFIX + FIELD]

    def test_a_focus_that_stayed_on_another_field_is_an_error(self):
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))

        result = controller.set_focus(FIELD)

        assert "status" not in result
        assert result["element_id"] == FIELD
        assert result["error_code"] == "focus_not_set"
        assert result["focus"] == OTHER
        assert result["error"] == (
            "SAP GUI did not set the focus on this element: "
            f"the focus is on {OTHER}"
        )
        assert "would act where the cursor is" in result["hint"]
        assert "sap_get_screen_info" in result["hint"]
        assert "Business Client" not in result["hint"]

    def test_no_element_with_the_focus_is_an_error_too(self):
        window = _Window()  # GuiFocus and SystemFocus are None
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))

        result = controller.set_focus(FIELD)

        assert result["error_code"] == "focus_not_set"
        assert result["focus"] is None
        assert result["error"].endswith("no element has the focus")

    def test_the_frontend_focus_stays_none_when_the_server_focus_is_elsewhere(self):
        """What Business Client showed with another application in front."""
        window = _Window()
        window.SystemFocus = _Element(window, OTHER, "GuiCTextField")
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))

        result = controller.set_focus(FIELD)

        assert result["error_code"] == "focus_not_set"
        assert result["focus"] == OTHER

    def test_in_business_client_the_hint_names_the_status_bar_call_then_the_click(self):
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))
        engine = object()
        controller._application = engine
        controller._rot_engines = {"SAPGUI": object(), "SAPGUISERVER-1A2B": engine}

        result = controller.set_focus(FIELD)

        assert result["error_code"] == "focus_not_set"
        hint = result["hint"]
        assert "SAP Business Client does not set the focus" in hint
        assert "sap_set_focus on the status bar (wnd[0]/sbar)" in hint
        assert "can bring Business Client to the front" in hint
        assert "click into the SAP screen" in hint
        # The call the agent can make itself comes before the user's click.
        assert hint.index("wnd[0]/sbar") < hint.index("click into the SAP screen")
        assert "sap_get_screen_info" not in hint

    def test_a_session_of_sap_logon_gets_the_general_hint(self):
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))
        engine = object()
        controller._application = engine
        controller._rot_engines = {"SAPGUI": engine, "SAPGUISERVER-1A2B": object()}

        result = controller.set_focus(FIELD)

        assert "Business Client" not in result["hint"]
        assert "sbar" not in result["hint"]

    @pytest.mark.parametrize("takes", ["system", "gui"])
    def test_either_property_naming_the_element_counts(self, takes):
        """A button is named by GuiFocus only; once only SystemFocus named a field."""
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, FIELD, takes=takes))

        result = controller.set_focus(FIELD)

        assert result == {"element_id": FIELD, "status": "success"}

    @pytest.mark.parametrize("type_", [
        "GuiTextField", "GuiCTextField", "GuiCheckBox", "GuiRadioButton",
        "GuiComboBox", "GuiLabel", "GuiBox", "GuiButton",
    ])
    def test_the_types_that_name_themselves_are_judged(self, type_):
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, FIELD, type_, takes="ignored"))

        assert controller.set_focus(FIELD)["error_code"] == "focus_not_set"

    @pytest.mark.parametrize("short_id, type_", [
        ("wnd[0]/sbar", "GuiStatusbar"),
        ("wnd[0]/usr/tabsSTRIP/tabpONE", "GuiTab"),
        ("wnd[0]/usr", "GuiUserArea"),
        ("wnd[0]/tbar[0]/okcd", "GuiOkCodeField"),
        ("wnd[0]/usr/cntlGRID/shellcont/shell", "GuiShell"),
        ("wnd[0]/usr/pwdSECRET", "GuiPasswordField"),
    ])
    def test_other_types_are_not_judged_and_say_where_the_focus_is(self, short_id, type_):
        """A status bar or a tab leaves the focus where it was although nothing is wrong."""
        window = _Window()
        _focus_on(window)
        controller = _controller(window, _Element(window, short_id, type_, takes="ignored"))

        result = controller.set_focus(short_id)

        assert result == {"element_id": short_id, "status": "success", "focus": OTHER}

    def test_a_container_that_passes_the_focus_to_a_child_is_a_success(self):
        window = _Window()
        _focus_on(window)
        cell = _Element(window, f"{TABLE}/txtCOL[0,0]")
        table = _Element(window, TABLE, "GuiTableControl", child=cell)
        controller = _controller(window, table)

        result = controller.set_focus(TABLE)

        assert result == {
            "element_id": TABLE, "status": "success", "focus": f"{TABLE}/txtCOL[0,0]",
        }

    def test_an_element_whose_id_only_starts_alike_is_not_a_child(self):
        window = _Window()
        _focus_on(window, FIELD + "2", "GuiTextField")
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))

        result = controller.set_focus(FIELD)

        assert result["error_code"] == "focus_not_set"
        assert result["focus"] == FIELD + "2"

    def test_a_focus_that_cannot_be_read_is_not_judged(self):
        window = _UnreadableWindow()
        controller = _controller(window, _Element(window, FIELD, takes="ignored"))

        result = controller.set_focus(FIELD)

        assert result == {"element_id": FIELD, "status": "success"}

    def test_a_field_that_already_has_the_focus_is_a_success(self):
        window = _Window()
        field = _Element(window, FIELD, takes="ignored")
        window.SystemFocus = field
        controller = _controller(window, field)

        assert controller.set_focus(FIELD) == {"element_id": FIELD, "status": "success"}


class TestTableControlCell:
    """double_click_table_cell and set_current_cell focus a table control cell."""

    def _table(self, cell):
        table = MagicMock()
        table.Type = "GuiTableControl"
        table.Id = PREFIX + TABLE
        table.VisibleRowCount = 5
        table.VerticalScrollbar.Position = 0
        table.GetCell.side_effect = lambda row, col: cell
        return table

    def _controller(self, takes):
        window = _Window()
        _focus_on(window)
        cell = _Element(window, f"{TABLE}/ctxtCOL[1,2]", "GuiCTextField", takes=takes)
        controller = _controller(window, extra={TABLE: self._table(cell)})
        controller.get_screen_info = MagicMock(return_value={"transaction": "SM30"})
        return controller, window

    def test_double_click_sends_f2_when_the_cell_has_the_focus(self):
        controller, window = self._controller("both")

        result = controller.double_click_table_cell(TABLE, 2, "1")

        assert result["status"] == "double_clicked"
        assert window.keys == [F2]

    def test_double_click_sends_nothing_when_the_focus_is_elsewhere(self):
        controller, window = self._controller("ignored")

        result = controller.double_click_table_cell(TABLE, 2, "1")

        assert window.keys == []
        assert "status" not in result
        assert result["error_code"] == "focus_not_set"
        assert result["focus"] == OTHER
        assert result["error"].endswith("The double-click (F2) was not sent.")
        assert (result["table_id"], result["row"], result["column"]) == (TABLE, 2, "1")
        controller.get_screen_info.assert_not_called()

    def test_set_current_cell_succeeds_when_the_cell_has_the_focus(self):
        controller, _window = self._controller("both")

        result = controller.set_current_cell(TABLE, 2, "1")

        assert result == {"grid_id": TABLE, "row": 2, "column": "1", "status": "success"}

    def test_set_current_cell_is_an_error_when_the_focus_is_elsewhere(self):
        controller, _window = self._controller("ignored")

        result = controller.set_current_cell(TABLE, 2, "1")

        assert "status" not in result
        assert result["error_code"] == "focus_not_set"
        assert result["focus"] == OTHER
        assert result["grid_id"] == TABLE
