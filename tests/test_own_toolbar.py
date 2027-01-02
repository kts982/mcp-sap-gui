"""A toolbar that is a control of its own (GuiToolbarControl). It has the
methods of a grid's toolbar under other names: GetButtonId, PressButton."""

# ruff: noqa: N802 - the names are those of the SAP GUI Scripting API

from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from mcp_sap_gui.act import calls_of
from mcp_sap_gui.models import NothingSentError
from tests.test_look import Element, Session, controller, look, main_window

BAR = "wnd[0]/usr/shell[2]"
BUTTONS = [  # ID, text, tooltip, type, active
    ("TOGGLE", "", "Form view->List view", 0, True),
    ("", "", "", 3, True),
    ("NEXT", "", "Next Object", 0, False),
    ("HOTSPOTS", "", "Navigate to...", 2, True),
    ("POST", "Post", "", 0, True),
]


@pytest.fixture
def bar():
    def column(i):
        return lambda row: BUTTONS[row][i]

    entries = [SimpleNamespace(Name="&SHOW", Text="Show product", Children=None),
               SimpleNamespace(Name="&X1", Text="Post goods issue", Children=None)]
    listed = MagicMock(side_effect=lambda i: entries[i])
    listed.Count = len(entries)
    return Element(
        "GuiShell", "shell[2]", SubType="Toolbar", ButtonCount=len(BUTTONS),
        GetButtonId=column(0), GetButtonText=column(1), GetButtonTooltip=column(2),
        GetButtonType=column(3), GetButtonEnabled=column(4),
        PressButton=MagicMock(), PressContextButton=MagicMock(), SelectMenuItem=MagicMock(),
        SelectMenuItemByText=MagicMock(), CurrentContextMenu=SimpleNamespace(Children=listed))


@pytest.fixture
def sap(bar):
    return controller(Session(main_window(bar)))


def test_look_lists_its_active_buttons(bar):
    entry, = look(main_window(bar))["controls"]
    assert entry == {"id": BAR, "kind": "Toolbar", "toolbar_buttons": {
        "TOGGLE": "Form view->List view", "HOTSPOTS": "Navigate to...", "POST": "Post"}}


def test_its_buttons_are_read(sap):
    result = sap.get_alv_toolbar(BAR)
    assert result["button_count"] == 5
    assert result["buttons"][0] == {"index": 0, "id": "TOGGLE", "text": "", "type": "Button",
                                    "tooltip": "Form view->List view", "enabled": True}
    assert result["buttons"][2]["enabled"] is False
    assert result["buttons"][3]["type"] == "Menu"


def test_a_button_is_pressed(sap, bar):
    assert sap.press_alv_toolbar_button(BAR, "TOGGLE")["status"] == "pressed"
    bar.PressButton.assert_called_once_with("TOGGLE")
    bar.PressContextButton.assert_not_called()


def test_a_button_that_is_not_active_is_refused(sap, bar):
    assert sap.press_alv_toolbar_button(BAR, "NEXT")["status"] == "rejected"
    bar.PressButton.assert_not_called()


def test_a_menu_button_opens_its_menu(sap, bar):
    result = sap.press_alv_toolbar_button(BAR, "HOTSPOTS")
    assert result["status"] == "menu_opened"
    assert result["menu_items"][0] == {"text": "Show product", "function_code": "&SHOW"}
    bar.PressContextButton.assert_called_once_with("HOTSPOTS")


def test_an_entry_of_the_menu_is_chosen(sap, bar):
    result = sap.select_alv_context_menu_item(BAR, "&SHOW", toolbar_button_id="HOTSPOTS")
    assert result["status"] == "selected"
    bar.SelectMenuItem.assert_called_once_with("&SHOW")
    result = sap.select_alv_context_menu_item(BAR, "Show product", select_by="text")
    assert result["status"] == "selected"
    bar.SelectMenuItemByText.assert_called_once_with("Show product")


def test_an_entry_the_menu_does_not_have_is_refused(sap, bar):
    result = sap.select_alv_context_menu_item(BAR, "&NOPE", toolbar_button_id="HOTSPOTS")
    assert result["error_code"] == "no_such_menu_item"
    bar.SelectMenuItem.assert_not_called()


def test_where_saves_are_denied_a_post_is_refused(sap, bar):
    """The same words count as on a grid's toolbar and in its menus."""
    def guard(_, name, reason):
        if reason():
            raise NothingSentError(reason())

    sap.commit_guard = guard
    with pytest.raises(NothingSentError, match="'Post'"):
        sap.press_alv_toolbar_button(BAR, "POST")
    bar.PressButton.assert_not_called()
    with pytest.raises(NothingSentError, match="the menu entry"):
        sap.select_alv_context_menu_item(BAR, "&X1", toolbar_button_id="HOTSPOTS")
    bar.SelectMenuItem.assert_not_called()
    assert sap.press_alv_toolbar_button(BAR, "TOGGLE")["status"] == "pressed"


@pytest.mark.parametrize("step, code", [
    ({"button": "TOGGLE"}, None), ({"button": "HOTSPOTS", "item": "&SHOW"}, None),
    ({"item": "&SHOW"}, None), ({"button": "NEXT"}, "button_not_active")])
def test_a_toolbar_step_of_sap_act_takes_it(sap, step, code):
    call, = calls_of([{"toolbar": BAR, **step}])
    problem = sap.target_problem(call.target, **call.check)
    assert (problem or {}).get("error_code") == code


def test_a_step_for_a_grid_does_not(sap):
    call, = calls_of([{"rows": BAR, "select": [1]}])
    problem = sap.target_problem(call.target, **call.check)
    assert problem["error_code"] == "wrong_control" and "This is a toolbar" in problem["error"]
