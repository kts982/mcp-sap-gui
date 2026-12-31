"""Questions asked in a tool body, on MCP 2026-07-28.

There the body runs again when the answer arrives, so it reads SAP again
before acting. An answer counts only if what the question showed still
holds: the screen for F11, the popup and its button for a popup answer, the
session list for the attach picker, the points for a removal. These tests
change SAP between the question round and the answer round.
"""

import json
import logging
import time
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult
from mcp_types import ElicitResult as WireElicitResult
from mcp_types import InputRequiredResult

from mcp_sap_gui import confirmation, server
from mcp_sap_gui.systems import USER, parse_systems_file
from tests.conftest import MCP_TEST_ERA
from tests.test_attach import DEV_1, DEV_2, FakeController, _connections

pytestmark = pytest.mark.skipif(
    MCP_TEST_ERA == "legacy", reason="MCP 2026-07-28 only",
)

YES = WireElicitResult(action="accept", content={"value": True})
NO = WireElicitResult(action="decline")


async def _accept(message, response_type, params, context):
    return ElicitResult(action="accept", content=response_type(value=True))


async def _inline(fn):
    return fn()


@pytest.fixture
def default_config(monkeypatch):
    monkeypatch.setattr(server, "config", server.ServerConfig())


async def _rounds(session, tool, args, answer, between=lambda: None):
    """Ask, run *between* (SAP changes), answer; return both results."""
    first = await session.call_tool(tool, args, allow_input_required=True)
    assert isinstance(first, InputRequiredResult)
    [gate] = list(first.input_requests)
    between()
    second = await session.call_tool(
        tool, args, input_responses={gate: answer},
        request_state=first.request_state, allow_input_required=True,
    )
    return first, second


# ---------------------------------------------------------------------------
# F11 / Save
# ---------------------------------------------------------------------------


def _save_controller(titles):
    """save_target reads *titles* in turn, then the last one from there on.
    A save reads it for the question, again in the answer round and once
    more just before the save is sent."""
    controller = MagicMock(Busy=False)
    controller.check_vkey.return_value = None
    controller.send_vkey.return_value = {"status": "ok"}
    controller.press_button.return_value = {"status": "ok"}
    controller.covered_refusal.return_value = None  # no popup is open
    reads = list(titles)

    def save_target():
        title = reads.pop(0) if len(reads) > 1 else reads[0]
        return {
            "active_window": "wnd[0]", "transaction": "SU3", "program": "SAPLSUU5",
            "screen_number": "100", "title": title, "system": "DEV",
            "client": "100", "user": "TESTUSER", "session": "/app/con[0]/ses[0]",
        }

    controller.save_target.side_effect = save_target
    return controller


async def test_save_is_sent_on_the_screen_it_was_asked_on(default_config):
    controller = _save_controller(["Maintain User Profile"] * 2)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            first, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, YES)
    assert list(first.input_requests) == ["save"]
    assert done.structured_content["confirmed_by_user"] is True
    controller.send_vkey.assert_called_once()


async def test_save_is_not_sent_after_the_screen_changed(default_config):
    controller = _save_controller(["Maintain User Profile", "Change Material"])
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, YES)
    assert done.structured_content["status"] == "cancelled"
    assert done.structured_content["action"] == "changed"
    assert "changed before the answer arrived" in done.structured_content["error"]
    # The person said yes: the refusal must not read as their decline.
    assert "declined" not in done.structured_content["error"]
    controller.send_vkey.assert_not_called()


async def test_save_is_not_sent_when_the_screen_changes_after_the_answer(default_config):
    # Question and answer round on the same screen; it changes just before
    # the save would go out (read again in the same COM job as the save).
    controller = _save_controller(["Maintain User Profile"] * 2 + ["Change Material"])
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, YES)
    sc = done.structured_content
    assert (sc["status"], sc["action"]) == ("cancelled", "changed")
    assert sc["changed"] == ["title"]
    assert sc["error"].startswith("Save not sent")
    assert "confirmed_by_user" not in sc
    controller.send_vkey.assert_not_called()


async def test_save_button_is_pressed_on_the_screen_it_was_asked_on(default_config):
    controller = _save_controller(["Maintain User Profile"] * 3)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            first, done = await _rounds(
                client.session, "sap_press_button",
                {"button_id": "wnd[0]/tbar[0]/btn[11]"}, YES,
            )
    assert list(first.input_requests) == ["save"]
    assert "Maintain User Profile" in first.input_requests["save"].params.message
    assert done.structured_content["confirmed_by_user"] is True
    controller.press_button.assert_called_once_with("wnd[0]/tbar[0]/btn[11]")


async def test_save_button_is_not_pressed_after_the_screen_changed(default_config):
    controller = _save_controller(["Maintain User Profile", "Change Material"])
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(
                client.session, "sap_press_button",
                {"button_id": "wnd[0]/tbar[0]/btn[11]"}, YES,
            )
    assert done.structured_content["status"] == "cancelled"
    controller.press_button.assert_not_called()


def _slow_answer_round(controller, clock):
    """check_vkey takes 300 ms when the answer round reads SAP again."""
    calls = []

    def check_vkey(*args, **kwargs):
        calls.append(1)
        if len(calls) > 1:
            clock.advance(0.3)

    controller.check_vkey.side_effect = check_vkey


async def test_a_yes_is_timed_without_the_servers_own_work(
        default_config, monkeypatch, frozen_clock):
    # The client answers at once; only the server's SAP reads in the answer
    # round take time. That must not make the yes look like a person's. The
    # clock stands still but for those 300 ms, so the test does not depend on
    # how fast the answer travels on this machine.
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", 250.0)
    controller = _save_controller(["Maintain User Profile"] * 2)
    _slow_answer_round(controller, frozen_clock)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, YES)
    assert done.structured_content["status"] == "cancelled"
    assert "answered yes in" in done.structured_content["error"]
    controller.send_vkey.assert_not_called()


async def test_a_person_who_takes_their_time_still_saves(default_config, monkeypatch):
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", 250.0)
    controller = _save_controller(["Maintain User Profile"] * 2)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, YES,
                                    between=lambda: time.sleep(0.3))
    assert done.structured_content["confirmed_by_user"] is True
    controller.send_vkey.assert_called_once()


async def test_declined_save_over_mrtr(default_config):
    controller = _save_controller(["Maintain User Profile"] * 2)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, NO)
    assert done.structured_content["status"] == "cancelled"
    assert done.structured_content["action"] == "decline"
    controller.send_vkey.assert_not_called()


# ---------------------------------------------------------------------------
# A popup answer that may save
# ---------------------------------------------------------------------------


def _popup_plan(texts):
    return {
        "save_risk": True,
        "popup": {"window_id": "wnd[1]", "title": "Exit Editor", "texts": texts},
        "button": {"id": "wnd[1]/usr/btnSPOP-OPTION1", "text": "Yes", "tooltip": ""},
    }


async def test_popup_answer_counts_only_for_the_popup_shown(default_config):
    controller = MagicMock(Busy=False)
    plans = iter([_popup_plan(["Save changes?"]), _popup_plan(["Delete the object?"])])
    controller.plan_popup_action.side_effect = lambda action, button_text: next(plans)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(
                client.session, "sap_handle_popup", {"action": "confirm"}, YES,
            )
    sc = done.structured_content
    assert (sc["status"], sc["action"]) == ("cancelled", "changed")
    assert "changed before the answer arrived" in sc["error"]
    # The person said yes: the refusal must not read as their decline, which
    # the server instructions tell an agent not to retry.
    assert "declined" not in sc["error"]
    assert "did not confirm" not in sc["reason"]
    # The read is of the popup that is open now.
    assert sc["texts"] == ["Delete the object?"]
    controller.apply_popup_plan.assert_not_called()


async def test_popup_button_press_counts_only_for_the_popup_shown(default_config):
    controller = MagicMock(Busy=False)
    plans = iter([_popup_plan(["Save changes?"]), _popup_plan(["Delete the object?"])])
    controller.plan_popup_button.side_effect = lambda button_id: next(plans)
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(
                client.session, "sap_press_button",
                {"button_id": "wnd[1]/usr/btnSPOP-OPTION1"}, YES,
            )
    sc = done.structured_content
    assert (sc["status"], sc["action"]) == ("cancelled", "changed")
    assert sc["error"].startswith("Popup button not pressed.")
    assert "declined" not in sc["error"]
    controller.press_button.assert_not_called()


# The popup the user was asked about is closed in SAP GUI, and the program asks
# the next thing: not about saving, so no question is due for it.
SAVE_POPUP = {**_popup_plan(["Save changes?"])["popup"], "popup_exists": True}
NEXT_POPUP = {"window_id": "wnd[1]", "title": "Delete", "texts": ["Delete order 4711?"],
              "popup_exists": True}
BY_TEXT = ("sap_handle_popup", {"action": "press", "button_text": "Yes"})
BY_ID = ("sap_press_button", {"button_id": "wnd[1]/usr/btnSPOP-OPTION1"})


def _next_popup_controller(after):
    controller = MagicMock(Busy=False)
    first = _popup_plan(["Save changes?"])
    controller.plan_popup_action.side_effect = [
        first, {"save_risk": False, "popup": dict(after), "button": first["button"]}]
    controller.plan_popup_button.side_effect = [first, None]
    controller.get_popup_window.return_value = dict(after)
    controller.session_system.return_value = ("DEV", "100")
    controller.press_button.return_value = {"status": "pressed"}
    controller.apply_popup_plan.return_value = {"action": "pressed"}
    return controller


@pytest.mark.parametrize("rules", [None, '{"systems": {"DEV/100": {"save": "allow"}}}'],
                         ids=["asks", "rule turned to allow"])
@pytest.mark.parametrize("answer", [YES, NO], ids=["yes", "no"])
@pytest.mark.parametrize("after", [NEXT_POPUP, {"popup_exists": False}], ids=["next", "none"])
@pytest.mark.parametrize("tool, args", [BY_TEXT, BY_ID], ids=["by text", "by ID"])
async def test_an_answer_presses_nothing_on_the_popup_that_came_next(
        monkeypatch, caplog, tool, args, after, answer, rules):
    monkeypatch.setattr(server, "config", server.ServerConfig())
    controller = _next_popup_controller(after)

    def between():
        if rules:
            user_rules = parse_systems_file(
                rules.encode(), "systems.json", server._normalize_transaction_code, kind=USER)
            monkeypatch.setattr(server, "config", server.ServerConfig(user_rules=user_rules))

    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args, answer, between)

    controller.press_button.assert_not_called()
    controller.apply_popup_plan.assert_not_called()
    sc = done.structured_content
    assert (sc["status"], sc["action"]) == ("cancelled", "changed")
    assert sc["error"].startswith("Popup button not pressed.")
    assert "confirmed_by_user" not in sc
    outcomes = [json.loads(r.message).get("outcome") for r in caplog.records
                if r.name == "mcp_sap_gui.audit"]
    assert [o for o in outcomes if o] == ["asked", "changed"]


async def test_a_no_to_a_save_holds_when_a_rule_would_not_ask_any_more(monkeypatch):
    monkeypatch.setattr(server, "config", server.ServerConfig())
    controller = _save_controller(["Maintain User Profile"])

    def between():
        monkeypatch.setattr(server, "_needs_no_question", lambda rule: True)

    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_send_key", {"key": "F11"}, NO, between)
    assert "declined by user" in done.structured_content["error"]
    controller.send_vkey.assert_not_called()


async def test_a_no_at_a_point_holds_when_the_point_is_off_by_then(monkeypatch):
    monkeypatch.setattr(server, "config", server.ServerConfig(confirmation_floor=["field_writes"]))
    controller = MagicMock(Busy=False)

    def between():
        monkeypatch.setattr(server, "config", server.ServerConfig())

    args = {"field_id": "wnd[0]/usr/txtA", "value": "1"}
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_set_field", args, NO, between)
    assert done.is_error
    assert "declined by user at confirmation point 'field_writes'" in done.content[0].text
    controller.set_field.assert_not_called()


async def test_declined_popup_answer_over_mrtr_still_reads_as_declined(default_config):
    controller = MagicMock(Busy=False)
    controller.plan_popup_action.side_effect = (
        lambda action, button_text: _popup_plan(["Save changes?"]))
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(
                client.session, "sap_handle_popup", {"action": "confirm"}, NO,
            )
    sc = done.structured_content
    assert (sc["status"], sc["action"]) == ("cancelled", "none")
    assert sc["error"].startswith("Popup answer declined by user (decline).")
    controller.apply_popup_plan.assert_not_called()


async def test_popup_answer_for_the_same_popup_is_pressed(default_config):
    controller = MagicMock(Busy=False)
    controller.plan_popup_action.side_effect = (
        lambda action, button_text: _popup_plan(["Save changes?"]))
    controller.apply_popup_plan.return_value = {"action": "pressed"}
    controller.popup_changed.return_value = None  # the same popup at the press
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(
                client.session, "sap_handle_popup", {"action": "confirm"}, YES,
            )
    assert done.structured_content["confirmed_by_user"] is True
    controller.apply_popup_plan.assert_called_once()


async def test_an_approval_from_an_earlier_round_counts_once(monkeypatch):
    # all_writes asks first, then the body asks about the save. Sending the
    # second round's sealed state again must not press another popup.
    monkeypatch.setattr(server, "config", server.ServerConfig(confirmation_floor=["all_writes"]))
    controller = MagicMock(Busy=False)
    plans = iter([_popup_plan(["Save changes?"])] * 2
                 + [dict(_popup_plan(["Continue?"]), save_risk=False)])
    controller.plan_popup_action.side_effect = lambda action, button_text: next(plans)
    controller.apply_popup_plan.return_value = {"action": "pressed"}
    controller.popup_changed.return_value = None  # the same popup at the press
    args = {"action": "confirm"}
    with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            session = client.session
            first = await session.call_tool("sap_handle_popup", args,
                                            allow_input_required=True)
            assert list(first.input_requests) == ["point:all_writes"]
            second = await session.call_tool(
                "sap_handle_popup", args, input_responses={"point:all_writes": YES},
                request_state=first.request_state, allow_input_required=True)
            assert list(second.input_requests) == ["save"]
            done = await session.call_tool(
                "sap_handle_popup", args, input_responses={"save": YES},
                request_state=second.request_state, allow_input_required=True)
            assert done.structured_content["confirmed_by_user"] is True

            replay = await session.call_tool(
                "sap_handle_popup", args, request_state=second.request_state,
                allow_input_required=True)
    assert replay.is_error
    assert "already used" in replay.content[0].text
    controller.apply_popup_plan.assert_called_once()


# ---------------------------------------------------------------------------
# The attach picker
# ---------------------------------------------------------------------------


async def test_picker_answer_counts_only_for_the_sessions_shown(monkeypatch):
    monkeypatch.setattr(server, "config", server.ServerConfig(confirmation_floor=["attach"]))
    fake = FakeController([_connections(DEV_1, DEV_2)])
    with patch.object(server, "_ctrl", return_value=fake), \
            patch.object(server, "_com", _inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            pick = WireElicitResult(action="accept", content={"value": "0/1"})

            def another_session_opened():
                third = dict(DEV_2, index=2, id="/app/con[0]/ses[2]", session_number=3,
                             title="DEV(3)/100 SAP Easy Access")
                fake._connections = [_connections(DEV_1, DEV_2, third)]

            _, done = await _rounds(client.session, "sap_connect_existing", {},
                                    pick, another_session_opened)
    assert done.is_error
    assert "Nothing was attached" in done.content[0].text
    assert fake.attached == []


async def test_picker_attaches_the_session_picked(monkeypatch):
    monkeypatch.setattr(server, "config", server.ServerConfig(confirmation_floor=["attach"]))
    fake = FakeController([_connections(DEV_1, DEV_2)])
    with patch.object(server, "_ctrl", return_value=fake), \
            patch.object(server, "_com", _inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            pick = WireElicitResult(action="accept", content={"value": "0/1"})
            _, done = await _rounds(client.session, "sap_connect_existing", {}, pick)
    assert not done.is_error
    assert done.structured_content["chosen_by"] == "dialog"
    assert fake.attached == [(0, 1)]


@pytest.mark.parametrize("answer", [
    NO, WireElicitResult(action="accept", content={"value": "0/0"})], ids=["no", "yes"])
async def test_the_one_session_left_is_not_attached_after_the_question(monkeypatch, answer):
    # Two sessions on DEV were shown; one is closed before the answer. The one
    # that is left would be attached without a question in a new call.
    monkeypatch.setattr(server, "config", server.ServerConfig(confirmation_floor=["attach"]))
    fake = FakeController([_connections(DEV_1, DEV_2)])

    def between():
        fake._connections = [_connections(DEV_1)]

    with patch.multiple(server, _ctrl=MagicMock(return_value=fake), _com=_inline):
        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, "sap_connect_existing",
                                    {"system": "DEV"}, answer, between)
    assert done.is_error and "Nothing was attached" in done.content[0].text
    assert fake.attached == []


# ---------------------------------------------------------------------------
# Removing a confirmation point
# ---------------------------------------------------------------------------


async def test_removal_over_mrtr(default_config):
    async with Client(server.mcp, elicitation_handler=_accept) as client:
        await client.call_tool("sap_set_confirmation_points", {"points": ["field_writes"]})
        _, declined = await _rounds(client.session, "sap_set_confirmation_points",
                                    {"points": []}, NO)
        assert declined.structured_content["removal_declined"] == ["field_writes"]
        _, accepted = await _rounds(client.session, "sap_set_confirmation_points",
                                    {"points": []}, YES)
        assert accepted.structured_content["active"] == ["save"]


async def test_save_from_a_script_is_refused(default_config):
    pytest.importorskip("pydantic_monty", reason="code-mode extra not installed")
    controller = _save_controller(["Maintain User Profile"] * 2)
    transform = server._build_code_mode_transform()
    server.mcp.add_transform(transform)
    try:
        with patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline):
            async with Client(server.mcp, elicitation_handler=_accept) as client:
                result = await client.call_tool(
                    "execute", {"code": 'return await call_tool("sap_send_key", {"key": "F11"})'},
                    raise_on_error=False,
                )
    finally:
        server.mcp._transforms.remove(transform)
    text = " ".join(getattr(c, "text", "") for c in result.content)
    assert "called from a script" in text
    controller.send_vkey.assert_not_called()


def test_fixture_session_ids_are_distinct():
    # Guard for the picker tests: the third session must not reuse an Id.
    assert SimpleNamespace(**DEV_1).id != SimpleNamespace(**DEV_2).id
