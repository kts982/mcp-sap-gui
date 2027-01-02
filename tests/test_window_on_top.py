"""Nothing is done to a window below the popup on top.

SAP GUI hands an action on a window below a popup to the popup on top,
without an error: a key or a toolbar button runs as the popup's own key, a
pushbutton, tab, radio button or grid event goes to the popup's program, a
menu entry is refused, and a value written into a field there is lost when
the popup closes (seen on SAP GUI 8.10). So every tool that acts on the
screen refuses a target below the window on top (``acts_on``), a key goes to
the window on top and is judged by it, and the Save button below a popup is
refused before anybody is asked. Fakes only: no SAP GUI, no COM.
"""

from __future__ import annotations

import asyncio
import inspect
import re
from types import SimpleNamespace
from typing import Any, Dict, List, Optional
from unittest.mock import MagicMock, patch

import pytest

from mcp_sap_gui import server
from mcp_sap_gui.sap_controller import SAPGUIController

PREFIX = "/app/con[0]/ses[0]/"


class Session:
    """A session with *windows* windows (wnd[0] .. wnd[windows-1]).

    Every element is a MagicMock that reports its own ID as SAP GUI does;
    an element in a window that is not open is not found.
    """

    Busy = False
    Id = PREFIX.rstrip("/")

    def __init__(self, windows: int) -> None:
        self.windows = windows
        self.asked: List[str] = []
        self.elements: Dict[str, MagicMock] = {}
        self.Info = SimpleNamespace(
            Transaction="SU3", Program="SAPLSUID_MAINTENANCE", ScreenNumber=1100,
            SystemName="DEV", Client="100", User="TESTUSER",
        )

    def findById(self, element_id: str) -> MagicMock:  # noqa: N802 - COM name
        self.asked.append(element_id)
        short = element_id.split("/ses[0]/")[-1]
        match = re.match(r"wnd\[([0-9]+)\]", short)
        if not match or int(match.group(1)) >= self.windows:
            raise Exception(f"The control could not be found by id. {element_id}")
        if short not in self.elements:
            element = MagicMock(name=short)
            element.Id = PREFIX + short
            element.Text = ""
            element.Tooltip = ""
            self.elements[short] = element
        return self.elements[short]


class Controller(SAPGUIController):
    """SAPGUIController on a Session; popup reads come from *popup*."""

    def __init__(self, windows: int = 1,
                 popup: Optional[Dict[str, Any]] = None) -> None:
        self._session = Session(windows)
        self.popup = popup
        self.scripting_read_only = False

    def _require_session(self) -> None:
        return None

    def _object_tree(self, root_id: str, props: List[str], **_: Any):
        return None

    def get_popup_window(self) -> Dict[str, Any]:
        if self.popup is None:
            return {"popup_exists": False}
        popup = dict(self.popup)
        popup.setdefault("popup_exists", True)
        return self._classify_popup(popup)

    def get_screen_info(self, include_popup: bool = True) -> Dict[str, Any]:
        return {"active_window": f"wnd[{self._session.windows - 1}]"}

    def acted_on(self) -> List[str]:
        """The elements that were touched: any call, or an element below
        the window on top that was looked up at all."""
        return [short for short, element in self._session.elements.items()
                if element.mock_calls or not re.fullmatch(r"wnd\[[0-9]+\]", short)]


G = "{W}/usr/cntlGRID/shellcont/shell"
T = "{W}/usr/cntlTREE/shellcont/shell"

# Every controller method that carries the check, with arguments whose
# targets lie in window {W}.
CALLS: Dict[str, Dict[str, Any]] = {
    "set_field": dict(field_id="{W}/usr/txtF", value="X"),
    "press_button": dict(button_id="{W}/tbar[0]/btn[0]"),
    "select_menu": dict(menu_id="{W}/mbar/menu[0]/menu[0]"),
    "select_checkbox": dict(checkbox_id="{W}/usr/chkC", selected=True),
    "select_radio_button": dict(radio_id="{W}/usr/radR"),
    "select_combobox_entry": dict(combobox_id="{W}/usr/cmbC", key_or_value="A"),
    "select_tab": dict(tab_id="{W}/usr/tabsT/tabpA"),
    "set_batch_fields": dict(fields={"{W}/usr/txtF": "secret", "{W}/usr/txtG": "Y"}),
    "set_textedit": dict(textedit_id="{W}/usr/cntlEDIT/shellcont/shell", text="t"),
    "set_focus": dict(element_id="{W}/usr/txtF"),
    "press_alv_toolbar_button": dict(grid_id=G, button_id="&SORT_ASC"),
    "select_alv_context_menu_item": dict(grid_id=G, menu_item_id="&ALL"),
    "select_table_row": dict(table_id="{W}/usr/tblT", row=0),
    "double_click_table_cell": dict(table_id="{W}/usr/tblT", row=0, column="C"),
    "modify_cell": dict(grid_id=G, row=0, column="C", value="v"),
    "set_current_cell": dict(grid_id=G, row=0, column="C"),
    "scroll_table_control": dict(table_id="{W}/usr/tblT", position=1),
    "select_all_table_control_columns": dict(table_id="{W}/usr/tblT"),
    "alv_cell_action": dict(grid_id=G, action="enter", row=0, column="C"),
    "select_alv_columns": dict(grid_id=G, columns=["C"]),
    "press_column_header": dict(grid_id=G, column="C"),
    "select_all_rows": dict(grid_id=G),
    "select_multiple_rows": dict(table_id=G, rows=[0, 1]),
    "expand_tree_node": dict(tree_id=T, node_key="1"),
    "collapse_tree_node": dict(tree_id=T, node_key="1"),
    "select_tree_node": dict(tree_id=T, node_key="1"),
    "double_click_tree_node": dict(tree_id=T, node_key="1"),
    "double_click_tree_item": dict(tree_id=T, node_key="1", item_name="I"),
    "click_tree_link": dict(tree_id=T, node_key="1", item_name="I"),
    "get_tree_node_children": dict(tree_id=T, node_key="1", expand=True),
    # A read, but its scroll is a round trip that the popup would take.
    "read_list": dict(window_id="{W}", scroll_to=2),
}


def fill(value: Any, window: str) -> Any:
    """*value* with every {W} replaced by *window* (dict keys too)."""
    if isinstance(value, str):
        return value.replace("{W}", window)
    if isinstance(value, dict):
        return {fill(k, window): fill(v, window) for k, v in value.items()}
    if isinstance(value, list):
        return [fill(v, window) for v in value]
    return value


def call(controller: Controller, method: str, window: str) -> Any:
    kwargs = {k: fill(v, window) for k, v in CALLS[method].items()}
    try:
        return getattr(controller, method)(**kwargs)
    except Exception as exc:  # noqa: BLE001 - the fake cannot model every body
        return {"raised": repr(exc)}


def marked_methods() -> List[str]:
    return sorted(name for name in dir(SAPGUIController)
                  if hasattr(getattr(SAPGUIController, name), "acts_on"))


# --- Every write tool goes through the check -------------------------------

# A write tool's controller call that does not carry the check, and why.
NOT_MARKED = {
    # Leaves the transaction, popup and all (StartTransaction and /n were
    # seen to do that live): a session-level action, not one on a window.
    "execute_transaction": "session",
    # Sent to and judged by the window on top (_key_target).
    "send_vkey": "window on top",
    "check_vkey": "window on top",
    # Act on the popup on top by construction, or only read.
    "plan_popup_action": "popup on top",
    "apply_popup_plan": "popup on top",
    "plan_popup_button": "reads",
    "get_popup_window": "reads",
    "popup_changed": "reads",
    "covered_refusal": "the check itself",
    "save_target": "reads",
    "session_system": "reads",
    # sap_act: its steps reach the screen through the tools they stand for.
    "step_frame": "reads",
    "missing_element": "reads",
    "target_problem": "reads",
    "same_screen": "reads",
    "look": "reads",
    "run_checks": "reads",
}


def write_tools() -> List[Any]:
    return [tool for tool in asyncio.run(server.mcp.list_tools())
            if "write" in tool.tags]


def controller_methods_used(function: Any, depth: int = 2) -> set:
    """The controller methods *function* uses as ``c.name``, called or
    passed on (``_com(c.press_enter)``), and those of the server helpers it
    calls, *depth* levels down."""
    source = inspect.getsource(function)
    names = {name for name in re.findall(r"\bc\.(\w+)", source)
             if inspect.isfunction(getattr(SAPGUIController, name, None))}
    if depth > 1:
        for helper in set(re.findall(r"\b(_\w+)\(", source)):
            target = getattr(server, helper, None)
            if inspect.isfunction(target) and target.__module__ == server.__name__:
                names |= controller_methods_used(target, depth - 1)
    return names


def test_every_write_tool_reaches_the_screen_through_the_check():
    tools = write_tools()
    assert len(tools) >= 33
    for tool in tools:
        calls = controller_methods_used(getattr(server, tool.name))
        assert calls, f"{tool.name} reaches the controller another way"
        for name in calls:
            method = getattr(SAPGUIController, name)
            assert hasattr(method, "acts_on") or name in NOT_MARKED, (
                f"{tool.name} calls {name}, which does not check the window on top")


def test_the_scan_sees_a_method_passed_without_a_call():
    async def tool(ctx):
        c = server._ctrl(ctx)
        return await server._com(c.press_enter)

    assert "press_enter" in controller_methods_used(tool)


def test_the_table_here_covers_every_marked_method():
    assert sorted(CALLS) == marked_methods()


# --- The check on each method -----------------------------------------------

@pytest.mark.parametrize("method", sorted(CALLS))
def test_a_target_below_the_popup_is_refused_and_nothing_is_done(method):
    controller = Controller(windows=2)
    result = call(controller, method, "wnd[0]")
    assert result.get("error_code") == "window_covered", result
    assert result["window_on_top"] == "wnd[1]"
    assert "Nothing was done" in result["error"]
    assert "sap_handle_popup" in result["error"]
    assert controller.acted_on() == []
    assert all(re.fullmatch(r"wnd\[[0-9]+\]", asked) for asked in controller._session.asked)


@pytest.mark.parametrize("method", sorted(CALLS))
def test_a_popup_below_another_popup_is_refused(method):
    controller = Controller(windows=3)
    result = call(controller, method, "wnd[1]")
    assert result.get("error_code") == "window_covered", result
    assert result["window_on_top"] == "wnd[2]"
    assert controller.acted_on() == []


@pytest.mark.parametrize("method", sorted(CALLS))
def test_with_no_popup_the_method_runs(method):
    controller = Controller(windows=1)
    result = call(controller, method, "wnd[0]")
    assert result.get("error_code") != "window_covered", result
    assert any(not re.fullmatch(r"wnd\[[0-9]+\]", a) for a in controller._session.asked)


@pytest.mark.parametrize("method", sorted(CALLS))
def test_a_target_in_the_popup_on_top_runs(method):
    controller = Controller(windows=2)
    result = call(controller, method, "wnd[1]")
    assert result.get("error_code") != "window_covered", result


def test_a_full_path_is_judged_by_its_window():
    controller = Controller(windows=2)
    result = controller.press_button(PREFIX + "wnd[0]/tbar[0]/btn[0]")
    assert result.get("error_code") == "window_covered"
    assert controller.acted_on() == []


def test_a_batch_names_its_fields_but_never_their_values():
    controller = Controller(windows=2)
    result = call(controller, "set_batch_fields", "wnd[0]")
    assert result["fields"] == ["wnd[0]/usr/txtF", "wnd[0]/usr/txtG"]
    assert "secret" not in repr(result)


def test_a_batch_with_one_field_below_the_popup_writes_nothing():
    controller = Controller(windows=2)
    result = controller.set_batch_fields(
        {"wnd[1]/usr/txtA": "1", "wnd[0]/usr/txtB": "2"})
    assert result.get("error_code") == "window_covered"
    assert controller.acted_on() == []


def test_reading_tree_children_without_expanding_is_no_action():
    controller = Controller(windows=2)
    result = controller.get_tree_node_children(
        "wnd[0]/usr/cntlTREE/shellcont/shell", "1", expand=False)
    assert result.get("error_code") != "window_covered"


def test_a_window_that_does_not_report_its_own_id_is_no_popup():
    """A fake that returns one element for every ID; also what SAP GUI
    would need to do for a window to be missed."""
    controller = Controller(windows=2)
    controller._session.findById("wnd[1]").Id = PREFIX + "wnd[0]"
    assert controller._top_window_id() == "wnd[0]"


class CallRejectedError(Exception):
    """A COM error as pywintypes raises it: RPC_E_CALL_REJECTED."""

    def __init__(self) -> None:
        super().__init__(-2147418111, "Call was rejected by callee.", None, None)


class NotFoundError(Exception):
    """SAP GUI's "not found" as pywintypes raises it (619, seen live)."""

    def __init__(self) -> None:
        super().__init__(-2147352567, "Exception occurred.", (
            619, "SAP Frontend Server", "The control could not be found by id.",
            None, 0, 0), None)


def test_a_com_error_on_the_window_lookup_is_raised_not_taken_for_no_popup():
    """Busy or rejected says nothing about the popup: the call fails (and
    the server retries a rejected call), it never acts as if none were open."""
    controller = Controller(windows=1)

    def find(element_id):
        if element_id == "wnd[1]":
            raise CallRejectedError()
        return Session.findById(controller._session, element_id)

    controller._session.findById = find
    with pytest.raises(CallRejectedError):
        controller.press_button("wnd[0]/tbar[0]/btn[0]")
    assert controller.acted_on() == []


def test_sap_guis_not_found_means_no_such_window():
    controller = Controller(windows=1)

    def find(element_id):
        if element_id == "wnd[1]":
            raise NotFoundError()
        return Session.findById(controller._session, element_id)

    controller._session.findById = find
    assert controller._top_window_id() == "wnd[0]"


# --- A popup that opens in the middle of a call -----------------------------

def open_popup_on_write(controller: Controller):
    """A dropdown with a function code whose screen logic opens a popup."""
    def choose(element, value):
        element.Key = value
        controller._session.windows = 2
        return (value, value)
    controller._choose_combobox_entry = choose


@pytest.mark.parametrize("validate", [False, True])
def test_a_dropdown_that_opens_a_popup_stops_the_batch(validate):
    controller = Controller(windows=1)
    open_popup_on_write(controller)
    with patch.object(Controller, "press_enter") as enter:
        result = controller.set_batch_fields(
            {"wnd[0]/usr/cmbTYPE": "NB", "wnd[0]/usr/txtVENDOR": "1000"},
            validate=validate, verbose=True)
    assert result["error_code"] == "window_covered"
    assert result["window_on_top"] == "wnd[1]"
    assert result["results"]["wnd[0]/usr/cmbTYPE"] == "success"
    assert result["results"]["wnd[0]/usr/txtVENDOR"].startswith("error: not set")
    assert result["succeeded"] == 1 and result["failed"] == 1
    assert "wnd[0]/usr/txtVENDOR" not in controller._session.elements
    enter.assert_not_called()
    if validate:
        assert result["validation"]["performed"] is False


def test_a_popup_opened_by_the_last_dropdown_stops_validation():
    controller = Controller(windows=1)
    open_popup_on_write(controller)
    with patch.object(Controller, "press_enter") as enter:
        result = controller.set_batch_fields(
            {"wnd[0]/usr/txtVENDOR": "1000", "wnd[0]/usr/cmbTYPE": "NB"},
            validate=True)
    assert result["error_code"] == "window_covered"
    assert result["succeeded"] == 2
    assert result["validation"]["performed"] is False
    enter.assert_not_called()


def test_a_refused_enter_after_a_batch_says_why():
    controller = Controller(windows=2, popup=UNREAD)
    result = controller.set_batch_fields({"wnd[1]/usr/txtA": "1"}, validate=True)
    assert result["validation"]["performed"] is False
    assert result["validation"]["error_code"] == "popup_needs_an_answer"


def test_a_batch_without_a_dropdown_does_not_look_again():
    controller = Controller(windows=1)
    controller.set_batch_fields({"wnd[0]/usr/txtA": "1", "wnd[0]/usr/txtB": "2"})
    assert controller._session.asked.count("wnd[1]") == 1  # the check before


class Scrollbar:
    def __init__(self, on_scroll) -> None:
        self._position, self.Minimum, self.Maximum = 0, 0, 90
        self._on_scroll = on_scroll

    @property
    def Position(self) -> int:  # noqa: N802 - COM name
        return self._position

    @Position.setter
    def Position(self, value: int) -> None:  # noqa: N802 - COM name
        self._position = value
        self._on_scroll()


def table_control(controller: Controller, opens_popup: bool) -> MagicMock:
    table = MagicMock(name="tblT")
    table.Id = PREFIX + "wnd[0]/usr/tblT"
    table.Type = "GuiTableControl"
    table.RowCount, table.VisibleRowCount = 100, 10

    def scrolled() -> None:
        if opens_popup:
            controller._session.windows = 2

    table.VerticalScrollbar = Scrollbar(scrolled)
    controller._session.elements["wnd[0]/usr/tblT"] = table
    return table


def test_a_scroll_that_opens_a_popup_stops_the_rows_after_it():
    controller = Controller(windows=1)
    table = table_control(controller, opens_popup=True)
    result = controller.select_multiple_rows("wnd[0]/usr/tblT", [0, 50])
    assert result["error_code"] == "window_covered"
    assert result["window_on_top"] == "wnd[1]"
    selected = [c.args[0] for c in table.GetAbsoluteRow.call_args_list]
    assert selected == [0]


def test_a_read_that_would_scroll_below_a_popup_is_refused():
    """Live: a scroll below SAP's Status popup closed the popup and did not
    scroll. Reading in place stays allowed."""
    controller = Controller(windows=2)
    table = table_control(controller, opens_popup=False)
    columns = [{"name": "C", "title": "C"}]
    with patch.object(Controller, "_get_table_control_columns", return_value=columns):
        refused = controller._read_table_control(table, "wnd[0]/usr/tblT", 10, start_row=40)
        in_place = controller._read_table_control(table, "wnd[0]/usr/tblT", 10)
    assert refused["error_code"] == "window_covered"
    assert table.VerticalScrollbar.Position == 0
    assert in_place.get("error_code") != "window_covered"


def test_reading_a_list_in_place_below_a_popup_passes():
    controller = Controller(windows=2)
    result = controller.read_list("wnd[0]")
    assert result.get("error_code") != "window_covered"


# --- Keys go to the window on top and are judged by it ----------------------

UNREAD = {  # SAP's "Data may be lost." (SAPLSPO1 500): text in an HTML viewer
    "window_id": "wnd[1]",
    "title": "DEV(1)/100 Data may be lost.",
    "question_readable": False,
    "buttons": [
        {"id": "wnd[1]/usr/btnBUTTON_1", "text": "Yes", "tooltip": "Yes"},
        {"id": "wnd[1]/usr/btnBUTTON_2", "text": "No", "tooltip": "No"},
        {"id": "wnd[1]/usr/btnBUTTON_3", "text": "Cancel", "tooltip": "Cancel"},
    ],
}
SAVE_FIRST = {
    "window_id": "wnd[1]",
    "title": "Exit Editing",
    "texts": ["Save the changes first?"],
    "buttons": [
        {"id": "wnd[1]/usr/btnSPOP-OPTION1", "text": "Yes", "tooltip": ""},
        {"id": "wnd[1]/usr/btnSPOP-OPTION2", "text": "No", "tooltip": ""},
    ],
}
HIT_LIST = {
    "window_id": "wnd[1]",
    "title": "Airline Code 18 Entries",
    "list": {"cells": 36, "rows": 18},
    "buttons": [
        {"id": "wnd[1]/tbar[0]/btn[0]", "text": "", "tooltip": "Apply   (Enter)"},
        {"id": "wnd[1]/tbar[0]/btn[12]", "text": "", "tooltip": "Cancel   (F12)"},
    ],
}


def sent(controller: Controller) -> List[str]:
    return [f"{short} {c}" for short, element in controller._session.elements.items()
            for c in element.method_calls if c[0] == "sendVKey"]


def test_with_no_popup_a_key_goes_to_the_main_window():
    controller = Controller(windows=1)
    result = controller.send_vkey(0)
    assert "error" not in result
    assert controller._session.elements["wnd[0]"].sendVKey.call_args_list == [((0,),)]


def test_a_key_goes_to_the_popup_on_top():
    controller = Controller(windows=2, popup=HIT_LIST)
    result = controller.send_vkey(0)  # Enter picks the focused hit-list line
    assert "error" not in result
    assert controller._session.elements["wnd[1]"].sendVKey.call_args_list == [((0,),)]
    assert "wnd[0]" not in controller._session.elements  # not even looked up


@pytest.mark.parametrize("popup", [UNREAD, SAVE_FIRST], ids=["unread", "save prompt"])
@pytest.mark.parametrize("vkey", [0, 2, 3, 5, 8, 11, 13, 17])
def test_a_key_that_could_answer_the_popup_unseen_is_not_sent(popup, vkey):
    controller = Controller(windows=2, popup=popup)
    result = controller.send_vkey(vkey)
    assert result.get("error_code") == "popup_needs_an_answer", result
    assert "Nothing was sent" in result["error"]
    assert "sap_handle_popup" in result["error"]
    assert sent(controller) == []
    assert controller.check_vkey(vkey) == result


@pytest.mark.parametrize("popup", [UNREAD, SAVE_FIRST], ids=["unread", "save prompt"])
@pytest.mark.parametrize("vkey", [12, 1, 4])
def test_cancel_help_and_value_help_still_go_to_the_popup(popup, vkey):
    controller = Controller(windows=2, popup=popup)
    result = controller.send_vkey(vkey)
    assert "error" not in result, result
    assert controller._session.elements["wnd[1]"].sendVKey.call_args_list == [((vkey,),)]


def test_a_key_named_for_a_window_below_the_popup_is_refused():
    controller = Controller(windows=2, popup=HIT_LIST)
    result = controller.send_vkey(0, window="wnd[0]")
    assert result.get("error_code") == "window_covered"
    assert sent(controller) == []


def test_a_one_button_notice_takes_enter():
    notice = {"window_id": "wnd[1]", "title": "Information",
              "texts": ["Data was saved"],
              "buttons": [{"id": "wnd[1]/tbar[0]/btn[0]", "text": "",
                           "tooltip": "Continue (Enter)"}]}
    controller = Controller(windows=2, popup=notice)
    assert "error" not in controller.send_vkey(0)


def test_a_key_is_judged_by_the_popups_own_button_for_it():
    """Key N runs the popup's toolbar button btn[N]: a Continue on a popup
    about saving that offers a choice is refused like that button's press."""
    prompt = {"window_id": "wnd[1]", "title": "Exit",
              "texts": ["Save the changes first?"],
              "buttons": [{"id": "wnd[1]/tbar[0]/btn[0]", "text": "",
                           "tooltip": "Continue (Enter)"},
                          {"id": "wnd[1]/tbar[0]/btn[12]", "text": "",
                           "tooltip": "Cancel (F12)"}]}
    controller = Controller(windows=2, popup=prompt)
    assert controller.send_vkey(0)["error_code"] == "popup_needs_an_answer"
    assert controller.plan_popup_button("wnd[1]/tbar[0]/btn[0]") is not None
    assert sent(controller) == []


def test_a_readable_question_that_is_not_about_saving_takes_enter():
    question = {"window_id": "wnd[1]", "title": "Delete",
                "texts": ["Delete the selected line?"],
                "buttons": [{"id": "wnd[1]/usr/btnBUTTON_1", "text": "Yes", "tooltip": ""},
                            {"id": "wnd[1]/usr/btnBUTTON_2", "text": "No", "tooltip": ""}]}
    controller = Controller(windows=2, popup=question)
    assert "error" not in controller.send_vkey(0)


def test_a_key_whose_own_button_is_cancel_goes_through():
    """F3 as Back on a save prompt that has its own Back button for it."""
    prompt = dict(SAVE_FIRST, buttons=SAVE_FIRST["buttons"] + [
        {"id": "wnd[1]/tbar[0]/btn[3]", "text": "", "tooltip": "Back (F3)"}])
    controller = Controller(windows=2, popup=prompt)
    assert "error" not in controller.send_vkey(3)
    assert controller.send_vkey(0)["error_code"] == "popup_needs_an_answer"


SAVE_AND_CLOSE = {
    "window_id": "wnd[1]", "title": "Changes", "texts": ["The data was changed."],
    "buttons": [{"id": "wnd[1]/tbar[0]/btn[0]", "text": "Save and Close", "tooltip": ""},
                {"id": "wnd[1]/tbar[0]/btn[12]", "text": "", "tooltip": "Cancel (F12)"}],
}


@pytest.mark.parametrize("text", ["Save and Close", "Save now", "Sichern und Zurück"])
def test_a_button_that_names_a_save_is_never_a_cancel(text):
    """"close", "back" and "no" inside its text made it read as a cancel."""
    buttons = [dict(SAVE_AND_CLOSE["buttons"][0], text=text), SAVE_AND_CLOSE["buttons"][1]]
    controller = Controller(windows=2, popup=dict(SAVE_AND_CLOSE, buttons=buttons))
    assert controller.send_vkey(0)["error_code"] == "popup_needs_an_answer"
    assert controller.plan_popup_button("wnd[1]/tbar[0]/btn[0]") is not None
    assert controller.plan_popup_action("press", text)["save_risk"] is True
    cancel = controller.plan_popup_action("cancel")
    assert cancel["button"]["tooltip"] == "Cancel (F12)"
    assert sent(controller) == []


def test_cancel_without_a_cancel_button_does_not_take_the_save():
    buttons = [SAVE_AND_CLOSE["buttons"][0],
               {"id": "wnd[1]/usr/btnNO", "text": "No", "tooltip": ""}]
    controller = Controller(windows=2, popup=dict(SAVE_AND_CLOSE, buttons=buttons))
    cancel = controller.plan_popup_action("cancel")
    assert cancel["button"] is None and cancel["fallback_vkey"] == 12


# --- A popup button the popup read does not list -----------------------------

def test_an_unlisted_button_of_the_popup_on_top_is_judged_by_its_text():
    controller = Controller(windows=2, popup=UNREAD)
    controller._session.findById("wnd[1]/usr/sub/btnEXTRA").Text = "Yes, continue"
    plan = controller.plan_popup_button("wnd[1]/usr/sub/btnEXTRA")
    assert plan is not None and plan["save_risk"] and plan["unread_question"]
    assert plan["button"]["text"] == "Yes, continue"


def test_an_unlisted_cancel_button_needs_nobody():
    controller = Controller(windows=2, popup=UNREAD)
    controller._session.findById("wnd[1]/usr/sub/btnEXTRA").Tooltip = "Cancel"
    assert controller.plan_popup_button("wnd[1]/usr/sub/btnEXTRA") is None


def test_a_button_below_the_popup_gets_no_plan_and_is_refused_by_the_press():
    controller = Controller(windows=2, popup=UNREAD)
    assert controller.plan_popup_button("wnd[0]/tbar[0]/btn[0]") is None
    assert controller.press_button("wnd[0]/tbar[0]/btn[0]")["error_code"] == "window_covered"


# --- Through the server ----------------------------------------------------

async def _com(fn):
    return fn()


def _run(coro):
    return asyncio.run(coro)


@pytest.fixture
def on_screen():
    """server tools on a Controller; yields a setter for the screen."""
    holder: Dict[str, Controller] = {}

    def use(controller: Controller) -> Controller:
        holder["c"] = controller
        return controller

    with patch.multiple(server, _ctrl=lambda ctx: holder["c"], _com=_com,
                        _check_write=lambda ctx: None):
        yield use


def test_the_save_button_below_a_popup_is_refused_before_anybody_is_asked(on_screen):
    controller = on_screen(Controller(windows=2, popup=UNREAD))
    with patch.object(server, "_gated_save") as gated:
        result = _run(server.sap_press_button("wnd[0]/tbar[0]/btn[11]", MagicMock()))
    assert result["error_code"] == "window_covered"
    gated.assert_not_called()
    assert controller.acted_on() == []


def test_the_save_key_on_an_unread_popup_is_refused_before_anybody_is_asked(on_screen):
    controller = on_screen(Controller(windows=2, popup=UNREAD))
    with patch.object(server, "_gated_save") as gated:
        result = _run(server.sap_send_key("F11", MagicMock()))
    assert result["error_code"] == "popup_needs_an_answer"
    gated.assert_not_called()
    assert sent(controller) == []


def test_enter_on_an_unread_popup_is_refused(on_screen):
    controller = on_screen(Controller(windows=2, popup=UNREAD))
    result = _run(server.sap_send_key("Enter", MagicMock()))
    assert result["error_code"] == "popup_needs_an_answer"
    assert sent(controller) == []


def test_a_field_below_a_popup_is_not_written(on_screen):
    controller = on_screen(Controller(windows=2, popup=HIT_LIST))
    result = _run(server.sap_set_field("wnd[0]/usr/txtF", "LH", MagicMock()))
    assert result["error_code"] == "window_covered"
    assert controller.acted_on() == []


def test_a_main_window_button_below_a_popup_is_not_pressed(on_screen):
    controller = on_screen(Controller(windows=2, popup=UNREAD))
    result = _run(server.sap_press_button("wnd[0]/tbar[0]/btn[0]", MagicMock()))
    assert result["error_code"] == "window_covered"
    assert controller.acted_on() == []


def test_the_instructions_say_it():
    assert "window_covered" in server.mcp.instructions
