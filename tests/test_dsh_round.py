"""DSH compat: the two-round, tool-argument confirmation for clients that
cannot take part in the elicitation exchange (``--dsh-compat``).

Round 1: a gated call returns the question as ordinary tool content (a JSON
payload with ``gate``, ``message`` and the sealed ``_request_state``); the
tool body never runs. Round 2: the same call with ``_input_responses`` and
the sealed state echoed back runs (accept) or is refused (decline).

With the switch off the behaviour is unchanged: the call fails closed.
"""

import json
from unittest.mock import patch

import pytest
from fastmcp import Client

import mcp_sap_gui.confirmation as _confirm_mod
import mcp_sap_gui.server as _server_mod
from mcp_sap_gui.session_manager import SessionManager
from tests.test_confirmation import _patched_controller

POINT = "point:field_writes"


@pytest.fixture
def srv():
    """Configure the server module with a fresh SessionManager and config
    (the same hermetic setup test_confirmation.py uses)."""
    original = _server_mod.config
    _server_mod._session_mgr = SessionManager()
    _server_mod.config = _server_mod.ServerConfig()
    yield _server_mod
    _server_mod.config = original


@pytest.fixture
def dsh_compat():
    """Turn the compat switch on for the test and restore it afterwards."""
    _confirm_mod.set_dsh_compat(True)
    yield
    _confirm_mod.set_dsh_compat(False)


@pytest.fixture
def handshake_era():
    """Force the branch of a handshake-era (non-modern) client."""
    with patch.object(_confirm_mod, "is_modern", lambda ctx: False):
        yield


def _find_state(result) -> str | None:
    """The sealed token in the round-1 result (ordinary tool content)."""
    sc = getattr(result, "structured_content", None)
    if isinstance(sc, dict) and sc.get("_request_state"):
        return sc["_request_state"]
    for block in getattr(result, "content", None) or []:
        try:
            data = json.loads(getattr(block, "text", ""))
        except (TypeError, ValueError):
            continue
        if isinstance(data, dict) and data.get("_request_state"):
            return data["_request_state"]
    return None


def _text_of(result) -> str:
    return " ".join(
        getattr(block, "text", "") for block in getattr(result, "content", None) or []
    )


async def _first_round(client, controller):
    # arm the session confirmation point first (adding a point is silent)
    await client.call_tool(
        "sap_set_confirmation_points", {"points": ["field_writes"]}
    )
    result = await client.call_tool(
        "sap_set_field",
        {"field_id": "wnd[0]/usr/txtMATNR", "value": "MAT-001"},
        raise_on_error=False,
    )
    controller.set_field.assert_not_called()  # the body never runs on round 1
    return result, _find_state(result)


class TestSealedState:
    """The compat token is sealed like the SDK's requestState: opaque, bound
    to the tool, expiring; editing it opens nothing."""

    def test_roundtrip_is_bound_to_the_tool(self):
        state = json.dumps({"nonce": "abc", "asked": {}, "approved": []})
        token = _confirm_mod._seal_compat_state(state, tool="sap_set_field")
        assert token and "nonce" not in token and "abc" not in token
        assert _confirm_mod._open_compat_state(
            token, tool="sap_set_field") == state
        assert _confirm_mod._open_compat_state(token, tool="sap_set_batch_fields") is None

    def test_edited_token_opens_nothing(self):
        state = json.dumps({"nonce": "abc", "asked": {}, "approved": []})
        token = _confirm_mod._seal_compat_state(state, tool="sap_set_field")
        for edited in (token[:-1] + ("A" if token[-1] != "A" else "B"),
                       token + "x", "not-a-token", "", None, 42):
            assert _confirm_mod._open_compat_state(
                edited, tool="sap_set_field") is None

    def test_expired_token_opens_nothing(self, monkeypatch):
        state = json.dumps({"nonce": "abc", "asked": {}, "approved": []})
        monkeypatch.setattr(_confirm_mod, "_COMPAT_TTL", -1.0)
        token = _confirm_mod._seal_compat_state(state, tool="sap_set_field")
        assert _confirm_mod._open_compat_state(token, tool="sap_set_field") is None


class TestDshTwoRound:
    """A handshake-era client with the switch on asks by ordinary content."""

    async def test_round1_asks_without_running_the_tool(
        self, srv, dsh_compat, handshake_era
    ):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:  # no elicitation handler
                result, state = await _first_round(client, controller)
        assert not result.is_error
        payload = result.structured_content
        assert payload["_input_required"] is True
        assert payload["gate"] == POINT
        assert "field_writes" in payload["message"]
        assert state and "nonce" not in state  # sealed, not plain JSON
        assert "_input_responses" in payload["instructions"]

    async def test_round2_accept_runs_the_tool(self, srv, dsh_compat, handshake_era):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:
                _, state = await _first_round(client, controller)
                assert state, "no sealed state from round 1"
                result = await client.call_tool(
                    "sap_set_field",
                    {
                        "field_id": "wnd[0]/usr/txtMATNR",
                        "value": "MAT-001",
                        "_input_responses": {
                            POINT: {"action": "accept", "content": None},
                        },
                        "_request_state": state,
                    },
                    raise_on_error=False,
                )
        assert not result.is_error, _text_of(result)
        controller.set_field.assert_called_once()

    async def test_round2_decline_blocks(self, srv, dsh_compat, handshake_era):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:
                _, state = await _first_round(client, controller)
                assert state, "no sealed state from round 1"
                result = await client.call_tool(
                    "sap_set_field",
                    {
                        "field_id": "wnd[0]/usr/txtMATNR",
                        "value": "MAT-001",
                        "_input_responses": {POINT: {"action": "decline"}},
                        "_request_state": state,
                    },
                    raise_on_error=False,
                )
        assert result.is_error
        assert "declined by user at confirmation point 'field_writes'" in _text_of(result)
        controller.set_field.assert_not_called()

    async def test_round2_state_is_one_shot(self, srv, dsh_compat, handshake_era):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        args = {
            "field_id": "wnd[0]/usr/txtMATNR",
            "value": "MAT-001",
            "_input_responses": {POINT: {"action": "accept", "content": None}},
        }
        with patcher:
            async with Client(srv.mcp) as client:
                _, state = await _first_round(client, controller)
                assert state, "no sealed state from round 1"
                first = await client.call_tool(
                    "sap_set_field", {**args, "_request_state": state},
                    raise_on_error=False,
                )
                assert not first.is_error, _text_of(first)
                replay = await client.call_tool(
                    "sap_set_field", {**args, "_request_state": state},
                    raise_on_error=False,
                )
        assert replay.is_error  # the same sealed state cannot run it again
        assert "already used" in _text_of(replay)
        assert controller.set_field.call_count == 1

    async def test_tampered_state_is_refused(self, srv, dsh_compat, handshake_era):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:
                _, state = await _first_round(client, controller)
                assert state, "no sealed state from round 1"
                edited = state[:-1] + ("A" if state[-1] != "A" else "B")
                result = await client.call_tool(
                    "sap_set_field",
                    {
                        "field_id": "wnd[0]/usr/txtMATNR",
                        "value": "MAT-001",
                        "_input_responses": {POINT: {"action": "accept"}},
                        "_request_state": edited,
                    },
                    raise_on_error=False,
                )
        controller.set_field.assert_not_called()
        # the edited token opened nothing: the server asks again
        assert result.structured_content["_input_required"] is True

    async def test_state_of_another_tool_is_refused(
        self, srv, dsh_compat, handshake_era
    ):
        controller, patcher = _patched_controller(
            set_field={"status": "ok"}, set_textedit={"status": "ok"}
        )
        with patcher:
            async with Client(srv.mcp) as client:
                _, state = await _first_round(client, controller)
                assert state, "no sealed state from round 1"
                result = await client.call_tool(
                    "sap_set_textedit",
                    {
                        "textedit_id": "wnd[0]/usr/txtEDIT",
                        "text": "hello",
                        "_input_responses": {POINT: {"action": "accept"}},
                        "_request_state": state,
                    },
                    raise_on_error=False,
                )
        controller.set_textedit.assert_not_called()
        assert result.structured_content["_input_required"] is True


class TestDshSaveGate:
    """The always-on save gate, driven the way DSH runs: a modern-protocol
    client that declares no elicitation support. The question comes back as
    ordinary tool content; the answer travels in the arguments."""

    async def test_save_button_round1_asks_round2_presses(self, srv, dsh_compat):
        controller, patcher = _patched_controller(press_button={"status": "ok"})
        args = {"button_id": "wnd[0]/tbar[0]/btn[11]"}
        with patcher:
            async with Client(srv.mcp) as client:
                first = await client.call_tool(
                    "sap_press_button", args, raise_on_error=False
                )
                assert not first.is_error, _text_of(first)
                assert not first.structured_content.get("status")
                payload = first.structured_content
                state = _find_state(first)
                assert state
                assert payload["gate"] == "save"
                assert "triggers Save" in payload["message"]
                controller.press_button.assert_not_called()
                second = await client.call_tool(
                    "sap_press_button",
                    {
                        **args,
                        "_input_responses": {
                            "save": {"action": "accept", "content": None},
                        },
                        "_request_state": state,
                    },
                    raise_on_error=False,
                )
        assert not second.is_error, _text_of(second)
        assert second.structured_content.get("confirmed_by_user") is True
        controller.press_button.assert_called_once()

    async def test_save_button_round2_decline_does_not_press(self, srv, dsh_compat):
        controller, patcher = _patched_controller(press_button={"status": "ok"})
        args = {"button_id": "wnd[0]/tbar[0]/btn[11]"}
        with patcher:
            async with Client(srv.mcp) as client:
                first = await client.call_tool(
                    "sap_press_button", args, raise_on_error=False
                )
                state = _find_state(first)
                assert state
                second = await client.call_tool(
                    "sap_press_button",
                    {
                        **args,
                        "_input_responses": {"save": {"action": "decline"}},
                        "_request_state": state,
                    },
                    raise_on_error=False,
                )
        assert second.structured_content.get("status") == "cancelled"
        controller.press_button.assert_not_called()


class TestDshCompatOff:
    """With the switch off a client without elicitation fails closed, as
    before: the question is refused, the tool body never runs."""

    async def test_handshake_era_client_refused(self, srv, handshake_era):
        assert not _confirm_mod._DSH_COMPAT
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:  # no elicitation handler
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_field",
                    {"field_id": "wnd[0]/usr/txtMATNR", "value": "MAT-001"},
                    raise_on_error=False,
                )
        assert result.is_error
        controller.set_field.assert_not_called()

    async def test_modern_client_without_elicitation_refused(self, srv):
        assert not _confirm_mod._DSH_COMPAT
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:  # no elicitation handler
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_field",
                    {"field_id": "wnd[0]/usr/txtMATNR", "value": "MAT-001"},
                    raise_on_error=False,
                )
        assert result.is_error
        controller.set_field.assert_not_called()
