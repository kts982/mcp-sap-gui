"""``sap_act``: each step is a call of an existing tool, and a list is
refused, asked about, run and logged as those calls. Fakes only: no SAP GUI,
no COM.
"""

from __future__ import annotations

import json
import logging
from contextlib import contextmanager
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult

from mcp_sap_gui import server
from mcp_sap_gui.act import MAX_STEPS, StepError, calls_of
from mcp_sap_gui.confirmation import (
    SAVE_POINT,
    SETTABLE_POINTS,
    _ApprovedSteps,
    build_steps_prompt,
)
from mcp_sap_gui.session_manager import SessionManager
from mcp_sap_gui.systems import USER, parse_systems_file
from tests.conftest import MCP_TEST_ERA
from tests.test_look import NotFoundError
from tests.test_window_on_top import (
    NOT_MARKED,
    UNREAD,
    Controller,
    controller_methods_used,
    write_tools,
)

FIELD = "wnd[0]/usr/ctxtMATNR"
PWD = "wnd[0]/usr/pwdNEW"
OKCD = "wnd[0]/tbar[0]/okcd"
EDITOR = "wnd[0]/usr/cntlNOTE/shellcont/shell"
SAVE = "wnd[0]/tbar[0]/btn[11]"
GRID = "wnd[0]/usr/cntlGRID/shellcont/shell"
TABLE = "wnd[0]/usr/tblT"
TREE = "wnd[0]/shellcont/shell"
AT = {"grid_id": GRID, "row": 3, "column": "A"}

# Each step beside the call it stands for.
PAIRS = {
    "set a field": ({"set": FIELD, "value": "M-01"},
                    "sap_set_field", {"field_id": FIELD, "value": "M-01"}),
    "clear a field": ({"set": FIELD, "value": ""},
                      "sap_set_field", {"field_id": FIELD, "value": ""}),
    "set a dropdown": ({"set": "wnd[0]/usr/cmbLANGU", "value": "EN"},
                       "sap_set_field", {"field_id": "wnd[0]/usr/cmbLANGU", "value": "EN"}),
    "set a table cell": ({"set": "wnd[0]/usr/tblT/txtT-A[0,3]", "value": "1"}, "sap_set_field",
                         {"field_id": "wnd[0]/usr/tblT/txtT-A[0,3]", "value": "1"}),
    "set the command field": ({"set": OKCD, "value": "/nMM03"},
                              "sap_set_field", {"field_id": OKCD, "value": "/nMM03"}),
    "tick a checkbox": ({"set": "wnd[0]/usr/chkX", "value": True}, "sap_select_checkbox",
                        {"checkbox_id": "wnd[0]/usr/chkX", "selected": True}),
    "clear a checkbox": ({"set": "wnd[0]/usr/chkX", "value": False}, "sap_select_checkbox",
                         {"checkbox_id": "wnd[0]/usr/chkX", "selected": False}),
    "choose a radio button": ({"set": "wnd[0]/usr/radR", "value": True},
                              "sap_select_radio_button", {"radio_id": "wnd[0]/usr/radR"}),
    "write into an editor": ({"set": EDITOR, "value": "a\nb"},
                             "sap_set_textedit", {"textedit_id": EDITOR, "text": "a\nb"}),
    "focus": ({"focus": FIELD}, "sap_set_focus", {"element_id": FIELD}),
    "press a button": ({"press": "wnd[0]/tbar[1]/btn[8]"},
                       "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"}),
    "press a tab": ({"press": "wnd[0]/usr/tabsT/tabpA"},
                    "sap_select_tab", {"tab_id": "wnd[0]/usr/tabsT/tabpA"}),
    "press Save": ({"press": SAVE}, "sap_press_button", {"button_id": SAVE}),
    "send a key": ({"key": "F8"}, "sap_send_key", {"key": "F8"}),
    "send F11": ({"key": "F11"}, "sap_send_key", {"key": "F11"}),
    "choose a menu entry": ({"menu": "wnd[0]/mbar/menu[0]/menu[1]"},
                            "sap_select_menu", {"menu_id": "wnd[0]/mbar/menu[0]/menu[1]"}),
    "start": ({"start": "MM03"}, "sap_execute_transaction", {"tcode": "MM03"}),
    "confirm a popup": ({"answer": "confirm"}, "sap_handle_popup", {"action": "confirm"}),
    "cancel a popup": ({"answer": "cancel"}, "sap_handle_popup", {"action": "cancel"}),
    "press a popup button": ({"answer": "Yes"}, "sap_handle_popup",
                             {"action": "press", "button_text": "Yes"}),
    "write a cell": ({"cell": GRID, "row": 3, "column": "A", "value": "5"},
                     "sap_modify_cell", {**AT, "value": "5"}),
    "tick a cell": ({"cell": GRID, "row": 3, "column": "A", "value": False}, "sap_alv_cell_action",
                    {**AT, "action": "set_checkbox", "checked": False}),
    "go to a cell": ({"cell": GRID, "row": 3, "column": "A", "do": "focus"},
                     "sap_set_current_cell", AT),
    "double-click a cell": ({"cell": GRID, "row": 3, "column": "A", "do": "double_click"},
                            "sap_double_click_cell", {"table_id": GRID, "row": 3, "column": "A"}),
    "press a cell": ({"cell": GRID, "row": 3, "column": "A", "do": "press"},
                     "sap_alv_cell_action", {**AT, "action": "press_button"}),
    "open a subtotal": ({"cell": GRID, "row": 3, "do": "toggle_total"}, "sap_alv_cell_action",
                        {"grid_id": GRID, "action": "toggle_total", "row": 3}),
    "enter in a grid": ({"cell": GRID, "do": "enter"},
                        "sap_alv_cell_action", {"grid_id": GRID, "action": "enter"}),
    "select rows": ({"rows": GRID, "select": [1, 4]},
                    "sap_select_multiple_rows", {"table_id": GRID, "rows": [1, 4]}),
    "select all rows": ({"rows": GRID, "select": "all"}, "sap_select_all_rows", {"grid_id": GRID}),
    "select columns": ({"columns": GRID, "select": ["A", "B"]},
                       "sap_select_alv_columns", {"grid_id": GRID, "columns": "A,B"}),
    "select all columns": ({"columns": TABLE, "select": "all"},
                           "sap_select_all_table_control_columns", {"table_id": TABLE}),
    "press a grid button": ({"toolbar": GRID, "button": "&SORT"}, "sap_press_alv_toolbar_button",
                            {"grid_id": GRID, "button_id": "&SORT"}),
    "choose in a grid menu": ({"toolbar": GRID, "button": "&MB", "item": "&F"},
                              "sap_select_alv_context_menu_item",
                              {"grid_id": GRID, "menu_item_id": "&F", "toolbar_button_id": "&MB"}),
    "choose in the open menu": ({"toolbar": GRID, "item": "&F"},
                                "sap_select_alv_context_menu_item",
                                {"grid_id": GRID, "menu_item_id": "&F"}),
    "scroll": ({"scroll": TABLE, "to": 40}, "sap_scroll_table_control",
               {"table_id": TABLE, "position": 40}),
    "expand a node": ({"node": TREE, "node_key": " 5", "do": "expand"},
                      "sap_expand_tree_node", {"tree_id": TREE, "node_key": " 5"}),
    "collapse a node": ({"node": TREE, "node_key": " 5", "do": "collapse"},
                        "sap_collapse_tree_node", {"tree_id": TREE, "node_key": " 5"}),
    "select a node": ({"node": TREE, "node_key": " 5", "do": "select"},
                      "sap_select_tree_node", {"tree_id": TREE, "node_key": " 5"}),
    "double-click a node": ({"node": TREE, "node_key": " 5", "do": "double_click"},
                            "sap_double_click_tree_node", {"tree_id": TREE, "node_key": " 5"}),
    "double-click an item": ({"node": TREE, "node_key": " 5", "do": "double_click", "item": "C"},
                             "sap_double_click_tree_item",
                             {"tree_id": TREE, "node_key": " 5", "item_name": "C"}),
    "click a link": ({"node": TREE, "node_key": " 5", "do": "click", "item": "2"},
                     "sap_click_tree_link",
                     {"tree_id": TREE, "node_key": " 5", "item_name": "2"}),
}

# Write tools no step stands for yet, and why.
NOT_A_STEP = {
    "sap_set_batch_fields": "several set steps",
    "sap_select_combobox_entry": "set: sap_set_field takes a dropdown, too",
    "sap_select_table_row": "rows: one row in the list",
    "sap_press_column_header": "does nothing in most grids: its own tool",
    "sap_get_tree_node_children": "a read",
}


class TestReadingTheList:
    @pytest.mark.parametrize("name", PAIRS)
    def test_a_step_is_a_call_of_an_existing_tool(self, name):
        step, tool, arguments = PAIRS[name]
        call, = calls_of([step])
        assert (call.tool, call.arguments) == (tool, arguments)

    def test_every_write_tool_has_a_step_or_a_reason(self):
        covered = {tool for _, tool, _ in PAIRS.values()}
        assert not covered & set(NOT_A_STEP)
        assert covered | set(NOT_A_STEP) == {tool.name for tool in write_tools()} - {"sap_act"}

    def test_the_tool_itself_only_reads(self):
        # What acts on SAP is a call of the step's own tool.
        used = controller_methods_used(server.sap_act)
        assert {"look", "step_frame", "same_screen"} <= used
        # plan_popup_action (NOT_MARKED: "popup on top") presses nothing.
        assert {name: NOT_MARKED.get(name) for name in used - {"plan_popup_action"}} \
            == dict.fromkeys(used - {"plan_popup_action"}, "reads")

    @pytest.mark.parametrize("steps, number, words", [
        (None, 0, "at least one"), ([], 0, "at least one"), ({"key": "F8"}, 0, "a list"),
        ('[{"key": "F8"}]', 0, "a list"), (({"key": "F8"},), 0, "a list"),
        ([{"focus": FIELD}] * (MAX_STEPS + 1), 0, "at most 20"),
        (["F8"], 1, "an object"),
        ([{}], 1, "exactly one"), ([{"click": FIELD}], 1, "exactly one"),
        ([{"focus": FIELD}, {"set": FIELD, "press": SAVE}], 2, "not set and press"),
        ([{"set": FIELD}], 1, "'set' and 'value'"),
        ([{"key": "F8", "value": "x"}], 1, "'key' and nothing else"),
        ([{"set": FIELD, "value": "x", "expect": 1}], 1, "nothing else"),
        ([{"key": ""}], 1, "not empty"), ([{"key": 8}], 1, "not empty"),
        ([{"set": ["a"], "value": "x"}], 1, "not empty"),
        ([{"set": FIELD, "value": 1.5}], 1, "has to be text"),
        ([{"set": FIELD, "value": None}], 1, "has to be text"),
        ([{"set": FIELD, "value": True}], 1, "has to be text"),
        ([{"set": "wnd[0]/usr/chkX", "value": "X"}], 1, "true or false"),
        ([{"set": "wnd[0]/usr/chkX", "value": 1}], 1, "true or false"),
        ([{"set": "wnd[0]/usr/radR", "value": False}], 1, "another one of its group"),
        ([{"focus": FIELD}, {"press": FIELD}], 2, "takes a button or a tab"),
        ([{"set": EDITOR, "value": 1}], 1, "has to be text"),
        ([{"cell": GRID, "row": 1, "column": "A"}], 1, "either 'value', to write it, or 'do'"),
        ([{"cell": GRID, "row": 1, "column": "A", "value": "1", "do": "click"}], 1, "either"),
        ([{"cell": GRID, "row": 1, "column": "A", "do": "delete"}], 1, "one of focus, double_c"),
        ([{"cell": GRID, "row": "1", "column": "A", "value": "1"}], 1, "'row' is a row number"),
        ([{"cell": GRID, "row": -1, "column": "A", "value": "1"}], 1, "'row' is a row number"),
        ([{"cell": GRID, "row": True, "column": "A", "value": "1"}], 1, "'row' is a row number"),
        ([{"cell": GRID, "column": "A", "do": "enter"}], 1, "'row' is a row number"),
        ([{"cell": GRID, "row": 1, "value": "1"}], 1, "'column' is the name"),
        ([{"cell": GRID, "row": 1, "column": "A", "value": 5}], 1, "has to be text"),
        ([{"cell": GRID, "do": "enter", "expect": {"A": "1"}}], 1, "needs a row"),
        ([{"cell": GRID, "row": 1, "column": "A", "do": "click", "expect": {}}], 1, "'expect'"),
        ([{"cell": GRID, "row": 1, "column": "A", "do": "click", "expect": {"B": 5}}], 1,
         "'expect' names columns"),
        ([{"cell": GRID, "row": 1, "columns": ["A"], "value": "1"}], 1, "not cell and columns"),
        ([{"rows": GRID}], 1, "'rows' and 'select', can have 'expect'"),
        ([{"rows": GRID, "select": 3}], 1, "a list of row numbers"),
        ([{"rows": GRID, "select": [1, "2"]}], 1, "a list of row numbers"),
        ([{"rows": GRID, "select": [1, 2], "expect": {"A": "1"}}], 1, "one selected row"),
        ([{"rows": GRID, "select": "all", "expect": {"A": "1"}}], 1, "one selected row"),
        ([{"columns": GRID, "select": "A"}], 1, "a list of column names"),
        ([{"columns": GRID, "select": ["A,B"]}], 1, "a list of column names"),
        ([{"toolbar": GRID}], 1, "'button', 'item'"),
        ([{"toolbar": GRID, "button": "X", "item": ""}], 1, "'button', 'item'"),
        ([{"scroll": TABLE, "to": "5"}], 1, "the row to put at the top"),
        ([{"node": TREE, "node_key": "5"}], 1, "'node' and 'node_key' and 'do'"),
        ([{"node": TREE, "node_key": "5", "do": "open"}], 1, "one of expand"),
        ([{"node": TREE, "node_key": 5, "do": "expand"}], 1, "with its blanks"),
        ([{"node": TREE, "node_key": "5", "do": "click"}], 1, "the column with the link"),
        ([{"node": TREE, "node_key": "5", "do": "expand", "item": "2"}], 1, "for double_click and"),
    ])
    def test_a_list_that_cannot_be_read(self, steps, number, words):
        with pytest.raises(StepError, match=words) as raised:
            calls_of(steps)
        assert raised.value.number == number
        assert str(raised.value).startswith(f"Step {number}: " if number else "")

    @pytest.mark.parametrize("step", [
        {"press": SAVE}, {"press": "wnd[0]/usr/tabsT/tabpA"}, {"key": "Enter"},
        {"menu": "wnd[0]/mbar/menu[0]"}, {"start": "MM03"}, {"answer": "cancel"},
        *({"cell": GRID, "row": 1, "column": "A", "do": do} for do in (
            "double_click", "click", "press", "f4", "context_menu", "toggle_total", "enter")),
        {"toolbar": GRID, "button": "X"}, {"toolbar": GRID, "item": "X"},
        {"scroll": TABLE, "to": 1},
        *({"node": TREE, "node_key": "1", "do": do} for do in (
            "expand", "collapse", "double_click"))])
    def test_what_reaches_sap_can_only_be_the_last_step(self, step):
        before = [{"set": FIELD, "value": "1"}, {"focus": FIELD}]
        assert len(calls_of([*before, step])) == 3
        with pytest.raises(StepError, match="only be the last step") as raised:
            calls_of([*before, step, {"focus": FIELD}])
        assert raised.value.number == 3

    @pytest.mark.parametrize("steps", [
        [{"set": PWD, "value": 12345}], [{"set": PWD, "value": ["s3cret"]}],
        [{"set": PWD, "value": "s3cret", "more": 1}], [{"set": PWD, "text": "s3cret"}]])
    def test_no_error_and_no_name_of_a_step_holds_the_value(self, steps):
        with pytest.raises(StepError) as raised:
            calls_of(steps)
        assert "s3cret" not in str(raised.value) and "12345" not in str(raised.value)
        assert str(calls_of([{"set": PWD, "value": "s3cret"}])[0]) == f"set {PWD}"


# ---------------------------------------------------------------------------
# Through the server
# ---------------------------------------------------------------------------

class Sap(Controller):
    """The fake session of the window tests, with a screen_id."""

    screen_id = "one"

    def target_problem(self, target, **check):
        """What is there is for tests/test_act_grids.py."""

    def missing_element(self, element_id):
        """Everything is there; TestTheWholeListFirst has the real check."""

    def same_screen(self, screen_id):
        now = self.look()
        return screen_id == now["screen_id"], now

    def look(self):
        return {"screen_id": self.screen_id, "title": "Now"}

    def session_system(self):
        return "DEV", "100"

    def sent(self):
        """What was looked up to act on, and the windows a key went to."""
        return [short for short, element in self._session.elements.items()
                if short.count("/") and not short.endswith("/sbar")
                or element.sendVKey.called]

    def save_target(self):
        return {"system": "DEV", "client": "100", "user": "TESTUSER", "title": "T"}


async def _inline(fn):
    return fn()


@contextmanager
def serving(controller, **settings):
    """The server with *controller* as its bound session."""
    text = settings.pop("rules", None)
    if text is not None:
        settings["user_rules"] = parse_systems_file(
            text.encode(), "systems.json", server._normalize_transaction_code, kind=USER)
    original = (server._session_mgr, server.config)
    server._session_mgr = SessionManager()
    server.config = server.ServerConfig(**settings)
    try:
        with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline), \
                patch.object(SessionManager, "get_existing",
                             lambda self, key: SimpleNamespace(controller=controller)):
            yield
    finally:
        server._session_mgr, server.config = original


class User:
    def __init__(self, action="accept", on_ask=None):
        self.action, self.on_ask, self.asked = action, on_ask, []

    async def __call__(self, message, response_type, params, context):
        self.asked.append(message)
        if self.on_ask:
            self.on_ask()
        if self.action != "accept":
            return ElicitResult(action=self.action)
        return ElicitResult(action="accept", content=response_type(value=True))


async def call(tool, args, *, controller=None, user=None, **settings):
    """(the result, its text, what the user was asked)"""
    user = user or User()
    with serving(controller or Sap(), **settings):
        async with Client(server.mcp, elicitation_handler=user) as client:
            result = await client.call_tool(tool, args, raise_on_error=False)
    return result, " ".join(getattr(c, "text", "") for c in result.content), user.asked


async def act(*steps, screen_id="one", checks=None, **kwargs):
    more = {} if checks is None else {"checks": checks}
    return await call("sap_act", {"screen_id": screen_id, "steps": list(steps), **more}, **kwargs)


def why(tool, result, text):
    """The reason a single call was refused with, or None."""
    if result.is_error:
        if not text.startswith("{"):  # raised, not returned
            return text.removeprefix(f"Error calling tool '{tool}': ").rstrip(".")
    return (json.loads(text).get("error") or "").rstrip(".") or None


# Situations in which today's tools refuse a call.
DENY = '{"default": {"save": "deny"}}'
SITUATIONS = {
    "nothing special": {},
    "read-only mode": dict(settings=dict(read_only=True)),
    "a popup on top": dict(windows=2),
    "a popup that asks something unread": dict(windows=2, popup=UNREAD),
    "saves denied for the system": dict(settings=dict(rules=DENY)),
    "a policy per system": dict(settings=dict(
        rules='{"systems": {"DEV/100": {"transactions": {"allow": ["SU3"]}}}}')),
    "a blocked code": dict(only="start", settings=dict(blocked_transactions=["MM03"])),
}
#: A save asks in its tool's body, too.
SAVES = {"press Save", "send F11"}
#: A list with an answer and no popup is refused; the tool says so in its result.
ANSWERS = {name for name, (step, _, _) in PAIRS.items() if "answer" in step}


class TestTheSameAnswerAsTheTool:
    @pytest.mark.parametrize("situation", SITUATIONS)
    @pytest.mark.parametrize("name", PAIRS)
    async def test_refused_for_the_same_reason(self, name, situation):
        step, tool, arguments = PAIRS[name]
        facts = SITUATIONS[situation]
        settings = facts.get("settings", {})

        def sap():
            return Sap(windows=facts.get("windows", 1), popup=facts.get("popup"))

        # Asked about everything, so that the gate refuses, and not the body.
        gate = dict(confirmation_floor=["all_writes"], **settings)
        single, text, asked = await call(tool, arguments, controller=sap(), **gate)
        reason = why(tool, single, text)
        ours = sap()
        listed, listed_text, listed_asked = await act(step, controller=ours, **gate)
        if asked and name in ANSWERS and ours.popup is None:
            assert listed_asked == []
            assert json.loads(listed_text)["error_code"] == "no_popup"
            return
        if asked:  # it passed the gate
            assert len(listed_asked) == len(asked)
            # The point's question names the step, the save's is the same.
            assert listed_asked[1:] == asked[1:]
            return
        assert reason, (name, situation)
        assert listed_asked == []
        assert listed.is_error
        found = json.loads(listed_text)
        assert found["outcome"] == "refused" and found["step"] == 1
        assert reason in found["error"]
        assert found["error"].endswith("Nothing was done.")
        assert ours.sent() == []
        # The same without a question: then the body refuses.
        _, body_text, _ = await act(step, controller=sap(), **settings)
        assert json.loads(body_text) == found

    @pytest.mark.parametrize("point", sorted(set(SETTABLE_POINTS) - {SAVE_POINT}))
    @pytest.mark.parametrize("name", [n for n in PAIRS if n not in SAVES | ANSWERS])
    async def test_asked_about_at_the_same_points(self, name, point):
        step, tool, arguments = PAIRS[name]
        _, _, single = await call(tool, arguments, confirmation_floor=[point])
        _, _, listed = await act(step, confirmation_floor=[point])
        assert len(listed) == len(single)
        assert all(point in message for message in listed)


class TestTheWholeListFirst:
    @pytest.mark.parametrize("last, words", [
        ({"start": "SU01"}, "SU01"), ({"set": OKCD, "value": "/nSU01"}, "SU01"),
        ({"key": "F13"}, "'F13' is not one of"),
        ({"key": "F8", "x": 1}, "nothing else")])
    async def test_a_step_that_is_refused_stops_the_ones_before_it(self, last, words):
        sap = Sap()
        result, text, _ = await act({"set": FIELD, "value": "1"}, {"focus": FIELD}, last,
                                    controller=sap)
        found = json.loads(text)
        assert result.is_error
        assert found["outcome"] == "refused" and found["step"] == 3
        assert words in found["error"]
        assert sap.sent() == []

    @pytest.mark.parametrize("last, code", [
        ({"press": "usr/btnX"}, None), ({"press": "wnd[0]/usr/btnX"}, "element_not_found"),
        ({"set": "wnd[0]/usr/txtX", "value": "2"}, "element_not_found"),
        ({"focus": "wnd[0]/usr/txtX"}, "element_not_found"),
        ({"menu": "wnd[0]/mbar/menu[7]"}, "element_not_found")])
    async def test_an_id_that_names_nothing_stops_the_ones_before_it(self, last, code):
        """It ran them, and called the outcome unknown."""
        class Real(Sap):
            missing_element = Controller.missing_element

        sap = Real()
        there = sap._session.findById

        def find(element_id, *args):
            if element_id.endswith(("X", "menu[7]")):
                raise NotFoundError()
            return there(element_id, *args)

        sap._session.findById = find
        for floor in ([], ["all_writes"]):
            result, text, asked = await act({"set": FIELD, "value": "1"}, last, controller=sap,
                                            confirmation_floor=floor)
            found = json.loads(text)
            assert result.is_error and asked == []
            assert (found["outcome"], found["step"]) == ("refused", 2)
            assert found.get("error_code") == code
            assert not sap._session.elements[FIELD].method_calls
            assert sap._session.elements[FIELD].Text != "1"

    async def test_another_screen_gives_the_new_look_and_does_nothing(self):
        for settings in ({}, {"confirmation_floor": ["all_writes"]}):
            sap = Sap()
            result, text, asked = await act({"set": FIELD, "value": "1"}, screen_id="old",
                                            controller=sap, **settings)
            found = json.loads(text)
            assert result.is_error and asked == [] and sap.sent() == []
            assert found["error_code"] == "screen_changed"
            assert found["look"] == {"screen_id": "one", "title": "Now"}

    async def test_the_screen_is_compared_again_after_the_answer(self):
        sap = Sap()
        user = User(on_ask=lambda: setattr(sap, "screen_id", "two"))
        result, text, asked = await act({"set": FIELD, "value": "1"}, controller=sap, user=user,
                                        confirmation_floor=["field_writes"])
        assert len(asked) == 1 and result.is_error
        assert json.loads(text)["error_code"] == "screen_changed"
        assert sap.sent() == []

    async def test_a_screen_that_cannot_be_read_is_not_called_changed(self):
        sap = Sap()
        sap.same_screen = lambda screen_id: (False, {"error": "Busy"})
        _, text, _ = await act({"focus": FIELD}, controller=sap)
        found = json.loads(text)
        assert "could not be read: Busy" in found["error"] and "error_code" not in found

    async def test_a_tool_the_profile_hides_is_no_step(self):
        real = server.mcp.get_tool

        async def hidden(name, *args, **kwargs):
            return None if name == "sap_select_menu" else await real(name, *args, **kwargs)

        with patch.object(server.mcp, "get_tool", hidden):
            _, text, _ = await act({"menu": "wnd[0]/mbar/menu[0]"})
        assert "sap_select_menu is not available" in json.loads(text)["error"]

    @pytest.mark.parametrize("steps", ['[{"set": "x", "value": "1"}]', [], [{"no": 1}]])
    async def test_a_list_the_gate_cannot_read_never_passes_it(self, steps):
        user = User()
        sap = Sap()
        with serving(sap, confirmation_floor=["transactions"]):
            async with Client(server.mcp, elicitation_handler=user) as client:
                result = await client.call_tool(
                    "sap_act", {"screen_id": "one", "steps": steps}, raise_on_error=False)
        assert json.loads(result.content[0].text)["outcome"] == "refused"
        assert result.is_error and user.asked == [] and sap.sent() == []


class TestTheQuestion:
    TWO = ({"set": FIELD, "value": "M-01"}, {"set": "wnd[0]/usr/txtB", "value": "2"})

    async def test_two_fields_are_a_batch(self):
        floor = dict(confirmation_floor=["batch_fields"])
        _, _, one = await act(self.TWO[0], **floor)
        assert one == []
        result, _, two = await act(*self.TWO, {"key": "Enter"}, **floor)
        assert len(two) == 1 and "'batch_fields'" in two[0]
        assert result.structured_content["confirmed_by_user"] is True

    async def test_one_question_shows_every_step_and_covers_them_all(self, caplog):
        steps = (*self.TWO, {"set": PWD, "value": "s3cret"}, {"focus": FIELD}, {"key": "Enter"})
        with caplog.at_level(logging.INFO, "mcp_sap_gui.audit"):
            result, _, asked = await act(
                *steps, confirmation_floor=["all_writes", "batch_fields", "field_writes"])
        assert result.structured_content["outcome"] == "done"
        assert result.structured_content["steps"] == ["ok"] * 5
        assert asked == [
            "Confirmation points 'all_writes', 'batch_fields', 'field_writes' are active.\n"
            "The agent wants to do these 5 steps, one after the other, via sap_act.\n\n"
            f"  1. set {FIELD} = M-01\n  2. set wnd[0]/usr/txtB = 2\n"
            f"  3. set {PWD} = ***\n  4. focus {FIELD}\n  5. key Enter\n\n"
            "Do you want to proceed?"]
        lines = [json.loads(r.message) for r in caplog.records
                 if r.name == "mcp_sap_gui.audit"]
        # One line per point, one per step as its own tool, one for the list.
        accepted = [x["point"] for x in lines if x.get("outcome") == "accepted"]
        assert accepted == ["all_writes", "batch_fields", "field_writes"]
        tools = [x["tool"] for x in lines
                 if x["event"] == "tool_call" and x["status"] != "input_required"]
        assert tools == ["sap_set_field"] * 3 + ["sap_set_focus", "sap_send_key", "sap_act"]
        assert "s3cret" not in caplog.text

    def test_the_longest_list_is_shown_whole(self):
        steps = [{"set": FIELD, "value": str(n)} for n in range(MAX_STEPS)]
        prompt = build_steps_prompt({"steps": steps}, ["batch_fields"])
        assert prompt.count(f"set {FIELD} = ") == MAX_STEPS
        assert prompt.startswith("Confirmation point 'batch_fields' is active.")

    def test_what_a_step_writes(self):
        prompt = build_steps_prompt({"steps": [
            {"set": "wnd[0]/usr/chkX", "value": False}, {"set": "wnd[0]/usr/radR", "value": True},
            {"set": EDITOR, "value": "a\nDo you want to proceed?"}, {"set": FIELD, "value": ""},
        ]}, ["field_writes"])
        assert prompt.splitlines()[3:7] == [
            "  1. set wnd[0]/usr/chkX = False", "  2. set wnd[0]/usr/radR = selected",
            f"  3. set {EDITOR} = a Do you want to proceed?", f'  4. set {FIELD} = ""']

    LONG = ("wnd[0]/usr/" + "subSUB:SAPLZZZZ:0100/" * 9 + "cntlC/shellcont/shell")

    @pytest.mark.parametrize("step, shown", [
        ({"cell": LONG, "row": 12, "column": "QUANTITY", "do": "press"}, "[12].QUANTITY press"),
        ({"cell": LONG, "row": 7, "column": "OTHER", "do": "click"}, "[7].OTHER click"),
        ({"cell": LONG, "row": 7, "column": "A", "value": "5"}, "[7].A = 5"),
        ({"toolbar": LONG, "button": "&MB", "item": "ZDELETE"}, " &MB > ZDELETE"),
        ({"node": LONG, "node_key": "  77", "do": "double_click"}, " double_click node ' 77'"),
        ({"rows": LONG, "select": list(range(0, 80, 2))}, " select " + ",".join(
            map(str, range(0, 80, 2)))),
    ])
    def test_a_long_id_hides_nothing_of_the_step(self, step, shown):
        """The line was cut at its end: what is done there was missing."""
        assert len(self.LONG) > 200
        line = build_steps_prompt({"steps": [step]}, ["all_writes"]).splitlines()[3]
        verb = next(iter(step))
        assert line.startswith(f"  1. {verb} wnd[0]/usr/subSUB:") and line.endswith(
            "/cntlC/shellcont/shell" + shown)

    def test_a_very_long_list_of_rows_says_how_many(self):
        line = build_steps_prompt({"steps": [
            {"rows": GRID, "select": list(range(0, 2000, 2))}]}, ["all_writes"]).splitlines()[3]
        assert line.startswith(f"  1. rows {GRID} select 0,2,4,") and len(line) < 800
        assert ", ..., " in line and line.endswith(",1996,1998 (1000 rows)")

    def test_a_secret_column_shows_no_value(self):
        prompt = build_steps_prompt({"steps": [
            {"cell": GRID, "row": 1, "column": "PASSWORD", "value": "s3cret"},
            {"focus": PWD}]}, ["all_writes"])
        assert prompt.splitlines()[3:5] == [
            f"  1. cell {GRID}[1].PASSWORD = ***", f"  2. focus {PWD}"]

    async def test_a_no_runs_nothing(self):
        sap = Sap()
        result, text, asked = await act(
            *self.TWO, controller=sap, user=User("decline"),
            confirmation_floor=["batch_fields", "field_writes"])
        assert len(asked) == 1 and result.is_error and sap.sent() == []
        assert text.startswith("sap_act declined by user at confirmation points "
                               "'batch_fields', 'field_writes' (decline).")

    async def test_the_yes_covers_only_the_steps_that_were_shown(self):
        """A body that ran something else than the list would be asked again,
        or refused where a call inside a call cannot ask."""
        sap, user = Sap(), User()
        with running(lambda calls: calls_of([{"set": FIELD, "value": "other"}])):
            result, _, asked = await act({"set": FIELD, "value": "shown"}, controller=sap,
                                         user=user, confirmation_floor=["field_writes"])
        if MCP_TEST_ERA == "legacy":
            assert len(asked) == 2 and "other" in asked[1]
        else:
            assert len(asked) == 1 and result.is_error
            assert sap.sent() == []

    def test_a_yes_counts_for_the_points_the_question_named(self):
        # A point that became active meanwhile was not in the question.
        approved = _ApprovedSteps(calls_of([{"start": "MM03"}]), ["all_writes"])
        call = "sap_execute_transaction", {"tcode": "MM03"}
        assert not approved.take(*call, ["transactions"])
        assert approved.take(*call, ["all_writes"])

    async def test_a_yes_covers_a_step_once(self):
        with running(lambda calls: calls * 2):
            result, _, asked = await act({"set": FIELD, "value": "1"},
                                         confirmation_floor=["field_writes"])
        assert len(asked) == 2 if MCP_TEST_ERA == "legacy" else result.is_error


@contextmanager
def running(other):
    """The body runs *other* calls than those of the list."""
    real = server.run_steps
    with patch.object(server, "run_steps", lambda calls, **how: real(other(calls), **how)):
        yield
