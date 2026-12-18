"""A call the tool body refuses because of the window on top is refused at
the confirmation gate, before anybody is asked.

With a confirmation point active (``all_writes``, ``field_writes``, ...) the
gate used to ask first, and the body then refused a target below an open
popup: a question about a call that could not run, and a refusal that carried
``confirmed_by_user``. The gate now returns the body's own refusal, converted
as the tool converts it, so a gated and an ungated call cannot be told apart.
Fakes only: no SAP GUI, no COM.
"""

from __future__ import annotations

import inspect
import json
from contextlib import contextmanager
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult

from mcp_sap_gui import server
from mcp_sap_gui.sap_controller import SAPGUIController
from mcp_sap_gui.session_manager import SessionManager
from tests.test_window_on_top import (
    CALLS,
    UNREAD,
    Controller,
    controller_methods_used,
    fill,
    write_tools,
)


class Elicitor:
    def __init__(self) -> None:
        self.messages: list[str] = []

    async def handler(self, message, response_type, params, context):
        self.messages.append(message)
        return ElicitResult(action="accept", content=response_type(value=True))


async def _inline(fn):
    return fn()


@contextmanager
def bound(controller):
    """*controller* is the SAP session bound to every chat (the server's
    lifespan makes its own SessionManager: patched on the class)."""
    original = (server._session_mgr, server.config)
    server._session_mgr, server.config = SessionManager(), server.ServerConfig()
    try:
        with patch.multiple(server, _ctrl=MagicMock(return_value=controller),
                            _com=_inline), \
             patch.object(SessionManager, "get_existing",
                          lambda self, key: SimpleNamespace(controller=controller)):
            yield
    finally:
        server._session_mgr, server.config = original


# Where a tool takes an argument in another form than its controller method.
TOOL_FORMS = {"sap_select_alv_columns": {"columns": "C"}}


def tool_args(tool: str, window: str) -> dict:
    method = server._GATE_METHODS[tool]
    names = set(inspect.signature(getattr(server, tool)).parameters)
    args = {k: fill(v, window) for k, v in CALLS[method].items() if k in names}
    return {**args, **TOOL_FORMS.get(tool, {})}


async def run(tool: str, args: dict, *, points=(), windows=2, popup=None,
              controller=None):
    controller = controller or Controller(windows=windows, popup=popup)
    elicitor = Elicitor()
    with bound(controller):
        async with Client(server.mcp, elicitation_handler=elicitor.handler) as client:
            if points:
                await client.call_tool("sap_set_confirmation_points",
                                       {"points": list(points)})
            result = await client.call_tool(tool, args, raise_on_error=False)
    return result, elicitor, controller


def text(result) -> str:
    return " ".join(getattr(c, "text", "") for c in result.content)


# --- The table of tools and methods -----------------------------------------

def test_the_table_names_each_write_tools_checking_method():
    for tool in write_tools():
        marked = {name for name in controller_methods_used(getattr(server, tool.name))
                  if hasattr(getattr(SAPGUIController, name), "acts_on")}
        if not marked:
            assert tool.name not in server._GATE_METHODS
            continue
        assert len(marked) == 1, (tool.name, marked)
        assert server._GATE_METHODS[tool.name] == marked.pop(), tool.name


def test_the_methods_id_parameters_are_the_tools_arguments():
    for tool, method in server._GATE_METHODS.items():
        names = set(inspect.signature(getattr(server, tool)).parameters)
        assert set(getattr(SAPGUIController, method).acts_on) <= names, tool


# --- Refused before the question ----------------------------------------------

@pytest.mark.parametrize("tool", sorted(server._GATE_METHODS))
async def test_a_target_below_a_popup_is_refused_before_anybody_is_asked(tool):
    args = tool_args(tool, "wnd[0]")
    ungated, _, _ = await run(tool, args)
    gated, elicitor, controller = await run(tool, args, points=["all_writes"])
    assert json.loads(text(ungated))["error_code"] == "window_covered"
    assert text(gated) == text(ungated)
    assert gated.structured_content == ungated.structured_content
    assert elicitor.messages == []
    assert "confirmed_by_user" not in text(gated)
    assert controller.acted_on() == []


async def test_the_point_of_the_tool_refuses_before_asking_too():
    args = {"field_id": "wnd[0]/usr/txtF", "value": "X"}
    ungated, _, _ = await run("sap_set_field", args)
    gated, elicitor, _ = await run("sap_set_field", args, points=["field_writes"])
    assert text(gated) == text(ungated)
    assert elicitor.messages == []


@pytest.mark.parametrize("key", ["Enter", "F11"])
async def test_a_key_the_popup_would_take_unseen_is_refused_before_asking(key):
    ungated, _, _ = await run("sap_send_key", {"key": key}, popup=UNREAD)
    gated, elicitor, controller = await run(
        "sap_send_key", {"key": key}, points=["all_writes"], popup=UNREAD)
    assert json.loads(text(ungated))["error_code"] == "popup_needs_an_answer"
    assert text(gated) == text(ungated)
    assert elicitor.messages == []
    assert controller._session.elements["wnd[1]"].sendVKey.call_count == 0


async def test_the_save_button_below_a_popup_is_refused_before_any_question():
    args = {"button_id": "wnd[0]/tbar[0]/btn[11]"}
    ungated, _, _ = await run("sap_press_button", args)
    gated, elicitor, _ = await run("sap_press_button", args, points=["all_writes"])
    assert json.loads(text(ungated))["error_code"] == "window_covered"
    assert text(gated) == text(ungated)
    assert elicitor.messages == []


async def test_arguments_the_tool_rejects_get_its_error_with_a_gate_too():
    """Not a window_covered that only the gate would give."""
    args = {"grid_id": "wnd[0]/usr/cntlGRID/shellcont/shell", "columns": ["C"]}
    ungated, _, _ = await run("sap_select_alv_columns", args)
    gated, _, _ = await run("sap_select_alv_columns", args, points=["all_writes"])
    assert ungated.is_error and gated.is_error
    assert "window_covered" not in text(gated)
    assert text(gated) == text(ungated)


# --- Still asked -------------------------------------------------------------

async def test_a_target_in_the_popup_on_top_is_still_asked_about():
    _, elicitor, _ = await run(
        "sap_set_field", {"field_id": "wnd[1]/usr/txtF", "value": "X"},
        points=["field_writes"])
    assert len(elicitor.messages) == 1


async def test_with_no_popup_the_question_is_asked():
    _, elicitor, _ = await run(
        "sap_select_tab", {"tab_id": "wnd[0]/usr/tabsT/tabpA"},
        points=["all_writes"], windows=1)
    assert len(elicitor.messages) == 1


async def test_a_failed_check_at_the_gate_asks_and_leaves_it_to_the_body():
    controller = Controller(windows=2)
    controller.covered_refusal_for = MagicMock(side_effect=RuntimeError("busy"))
    result, elicitor, _ = await run(
        "sap_set_field", {"field_id": "wnd[0]/usr/txtF", "value": "X"},
        points=["field_writes"], controller=controller)
    assert len(elicitor.messages) == 1
    assert json.loads(text(result))["error_code"] == "window_covered"


async def test_without_a_bound_session_the_gate_does_not_look():
    with bound(Controller(windows=2)), \
         patch.object(SessionManager, "get_existing", lambda self, key: None):
        assert await server._refusal_at_gate(
            "sap_set_field", {"field_id": "wnd[0]/usr/txtF"}, MagicMock()) is None


async def test_reading_tree_children_without_expanding_is_not_gated():
    args = {"tree_id": "wnd[0]/usr/cntlTREE/shellcont/shell", "node_key": "1",
            "expand": False}
    result, elicitor, _ = await run("sap_get_tree_node_children", args,
                                    points=["all_writes"])
    assert elicitor.messages == []
    assert "window_covered" not in text(result)


def test_the_check_without_the_method_keeps_its_condition():
    controller = Controller(windows=2)
    tree = "wnd[0]/usr/cntlTREE/shellcont/shell"
    assert controller.covered_refusal_for(
        "get_tree_node_children", {"tree_id": tree, "expand": False}) is None
    refused = controller.covered_refusal_for(
        "get_tree_node_children", {"tree_id": tree, "expand": True})
    assert refused["error_code"] == "window_covered"
    assert refused["tree_id"] == tree
