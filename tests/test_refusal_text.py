"""What a refusal says when no person answered the server's question.

Three cases: the client cannot show the question, it answered no without
showing it, or it answered yes without showing it. Each refusal says which,
then what can be done instead (the gate's remedy: for a save, "the user can
press Save in SAP GUI"), then the docs section. One place words them
(``confirmation.ask_user``); a gate adds only what it did not do. A tool that
a code-mode script called on MCP 2026-07-28 is a fourth case with its own
sentence, which does not blame the client. The result of an attach says at
the start whether the client declared that it can show questions.
"""

from __future__ import annotations

import asyncio
import json
import logging
import re
from pathlib import Path
from types import SimpleNamespace
from typing import Any
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult

from mcp_sap_gui import confirmation, server
from mcp_sap_gui.confirmation import (
    NO_DIALOG_DOCS,
    REMEDY_ATTACH,
    REMEDY_POINT,
    REMEDY_POPUP,
    REMEDY_RELAX,
    REMEDY_SAVE,
)
from tests.conftest import MCP_TEST_ERA
from tests.fakes import mcp_error
from tests.test_attach import DEV_1, _connections
from tests.test_attach import FakeController as AttachController
from tests.test_popup_save_gate import SAVE_FIRST, _open
from tests.test_popup_save_gate import FakeController as PopupController

REPO = Path(__file__).resolve().parents[1]
# The rule for a save where no rule depends on the system: asked about.
NO_RULE = server._SaveRule()
REMEDIES = [REMEDY_SAVE, REMEDY_POPUP, REMEDY_POINT, REMEDY_RELAX, REMEDY_ATTACH]
CANNOT_SHOW = " This client cannot show the server's question."
MORE = f" More: {NO_DIALOG_DOCS}"
modern_only = pytest.mark.skipif(MCP_TEST_ERA == "legacy", reason="MCP 2026-07-28 only")


@pytest.fixture
def real_threshold(monkeypatch, frozen_clock):
    """The real threshold, and a clock that stands still: an answer given at
    once takes 0 ms however slow the machine is."""
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", 250.0)


@pytest.fixture
def default_config(monkeypatch):
    monkeypatch.setattr(server, "config", server.ServerConfig())


async def _inline(fn):
    return fn()


def _patched(controller):
    return patch.multiple(server, _ctrl=MagicMock(return_value=controller), _com=_inline)


def _save_controller():
    controller = MagicMock(Busy=False)
    controller.check_vkey.return_value = None
    controller.send_vkey.return_value = {"status": "ok"}
    controller.save_target.return_value = {
        "active_window": "wnd[0]", "transaction": "SU3", "program": "SAPLSUU5",
        "screen_number": "100", "title": "Maintain User Profile", "system": "DEV",
        "client": "100", "user": "TESTUSER", "session": "/app/con[0]/ses[0]",
    }
    return controller


def _confirmations(caplog):
    lines = []
    for record in caplog.records:
        if record.name != "mcp_sap_gui.audit":
            continue
        line = json.loads(record.getMessage())
        if line.get("event") == "confirmation" and line["outcome"] != "asked":
            lines.append(line)
    return lines


class _NoDialogs:
    """A handshake-era context whose client has no elicitation: the request
    comes back as a protocol error, in the client's own words."""

    session = None

    async def elicit(self, message: str, response_type: Any = None, **_: Any):
        raise mcp_error(-32601, "Method not found")


class _AtOnce:
    """A context whose client answers at once, without showing anything."""

    def __init__(self, action: str, data: Any = None) -> None:
        self.action = action
        self.data = data

    async def elicit(self, message: str, response_type: Any = None, **_: Any):
        return SimpleNamespace(action=self.action, data=self.data)


# ---------------------------------------------------------------------------
# The docs section the refusals point to
# ---------------------------------------------------------------------------


def _github_anchor(heading: str) -> str:
    return re.sub(r"[^\w\- ]", "", heading.strip().lower()).replace(" ", "-")


def test_the_docs_section_of_the_refusals_exists():
    prefix = "https://github.com/kts982/mcp-sap-gui/blob/master/"
    assert NO_DIALOG_DOCS.startswith(prefix)
    path, _, anchor = NO_DIALOG_DOCS[len(prefix):].partition("#")
    page = REPO / path
    assert page.is_file(), path
    headings = re.findall(r"^#{1,6} (.+)$", page.read_text(encoding="utf-8"), re.M)
    assert anchor in {_github_anchor(h) for h in headings}, anchor


def test_the_docs_section_says_what_the_user_can_do():
    # The refusal sends the user there, so the remedy has to be there too.
    page = (REPO / "docs" / "CONFIRMATIONS.md").read_text(encoding="utf-8")
    section = page.split("## Clients that cannot show the questions", 1)[1]
    section = section.split("\n## ", 1)[0]
    assert "press Save" in section
    # It is read by chat users: it must not send them to the launch option.
    assert "client-approves" not in section


@pytest.mark.parametrize("remedy", REMEDIES)
def test_a_refusal_names_a_docs_section_and_never_a_flag(real_threshold, remedy):
    notes = [confirmation.cannot_show_note(remedy),
             confirmation.no_dialog_note(5.0, remedy),
             confirmation.fast_yes_note(5.0, remedy)]
    for note in notes:
        assert note.endswith(remedy + MORE)
        assert "--" not in note
        assert "MCP_SAP_GUI" not in note
        # The user's words, not the protocol's.
        assert "elicitation" not in note


# ---------------------------------------------------------------------------
# A client that cannot show the question: one sentence at every gate
# ---------------------------------------------------------------------------


async def test_save_on_a_client_that_cannot_show_the_question(default_config, caplog):
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    controller = _save_controller()
    with _patched(controller):
        async with Client(server.mcp) as client:  # no elicitation handler
            result = await client.call_tool("sap_send_key", {"key": "F11"},
                                            raise_on_error=False)
    text = result.content[0].text
    assert result.is_error
    assert text.endswith(
        "Save not sent: the user could not be asked. Nothing was sent to SAP."
        + CANNOT_SHOW
        + " The entries are on the screen: the user can press Save in SAP GUI."
        " Tell the user." + MORE)
    assert "elicitation" not in text
    controller.send_vkey.assert_not_called()
    assert [(line["point"], line["tool"], line["outcome"])
            for line in _confirmations(caplog)] == [
        ("save", "sap_send_key", "unsupported_client")]


async def test_confirmation_point_on_a_client_that_cannot_show_the_question(
        monkeypatch, caplog):
    monkeypatch.setattr(server, "config", server.ServerConfig(
        confirmation_floor=["field_writes"]))
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    controller = MagicMock(Busy=False)
    with _patched(controller):
        async with Client(server.mcp) as client:
            result = await client.call_tool(
                "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                raise_on_error=False)
    text = result.content[0].text
    assert result.is_error
    assert text.endswith(
        "sap_set_field is gated by confirmation point 'field_writes', and the "
        "user could not be asked. Nothing was executed." + CANNOT_SHOW
        + REMEDY_POINT + MORE)
    controller.set_field.assert_not_called()
    assert [(line["point"], line["outcome"]) for line in _confirmations(caplog)] == [
        ("field_writes", "unsupported_client")]


def test_popup_answer_on_a_client_that_cannot_show_the_question(monkeypatch, caplog):
    controller = PopupController()
    monkeypatch.setattr(server, "_com", _inline)
    monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
    monkeypatch.setattr(server, "_session_mgr", None)
    monkeypatch.setattr(server, "config", server.ServerConfig())
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    _open(controller, SAVE_FIRST)

    with pytest.raises(ValueError) as exc:
        asyncio.run(server.sap_handle_popup(_NoDialogs(), action="confirm"))

    assert str(exc.value) == (
        "Popup button not pressed: the user could not be asked. Nothing was "
        "pressed." + CANNOT_SHOW
        + " The popup is on the screen: the user can answer it in SAP GUI."
        " Tell the user." + MORE)
    # The client's own words go to the server log, not to the agent.
    assert "Method not found" not in str(exc.value)
    assert controller.session.log == []
    assert [(line["point"], line["outcome"]) for line in _confirmations(caplog)] == [
        ("save", "unsupported_client")]


def test_attach_picker_on_a_client_that_cannot_show_the_question(caplog):
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    candidates = [{**DEV_1, "connection_index": 0}]

    with pytest.raises(ValueError) as exc:
        asyncio.run(server._pick_session(_NoDialogs(), candidates, "Which?"))

    assert str(exc.value) == (
        "Nothing was attached: the 'attach' confirmation point is on and the "
        "user could not be asked." + CANNOT_SHOW + REMEDY_ATTACH + MORE)
    assert [(line["point"], line["outcome"]) for line in _confirmations(caplog)] == [
        ("attach", "unsupported_client")]


def test_turning_points_off_on_a_client_that_cannot_show_the_question(
        monkeypatch, caplog):
    from mcp_sap_gui.session_manager import SessionManager

    mgr = SessionManager()
    monkeypatch.setattr(server, "_session_mgr", mgr)
    monkeypatch.setattr(server, "config", server.ServerConfig())
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    mgr.set_confirmation_points("chat-1", {"field_writes", "transactions"})
    ctx = SimpleNamespace(session_id="chat-1", session=object(),
                          elicit=_NoDialogs().elicit)

    with pytest.raises(ValueError) as exc:
        asyncio.run(server.sap_set_confirmation_points([], ctx))

    assert str(exc.value) == (
        "Turning a confirmation point off asks the user, who could not be "
        "asked. The points stay on: field_writes, transactions."
        + CANNOT_SHOW + REMEDY_RELAX + MORE)
    assert mgr.get_confirmation_points("chat-1") == {"field_writes", "transactions"}
    # One line per point, written in one place.
    assert sorted((line["point"], line["outcome"]) for line in _confirmations(caplog)) == [
        ("field_writes", "unsupported_client"), ("transactions", "unsupported_client")]


# ---------------------------------------------------------------------------
# A client that answered without showing the question
# ---------------------------------------------------------------------------


def test_a_fast_no_to_a_save_names_the_remedy(real_threshold):
    declined = asyncio.run(server._confirm_save(_AtOnce("decline"), "F11", rule=NO_RULE))
    assert declined["action"] == "decline"
    assert declined["error"].endswith(
        "so no person saw this request." + REMEDY_SAVE + MORE)


def test_a_fast_yes_to_a_save_names_the_remedy(real_threshold):
    declined = asyncio.run(server._confirm_save(_AtOnce("accept", True), "F11", rule=NO_RULE))
    assert declined["status"] == "cancelled"
    assert declined["error"].endswith(
        "so no person approved this, and it counts as declined."
        + REMEDY_SAVE + MORE)


def test_a_fast_no_to_a_popup_answer_names_its_remedy(real_threshold):
    plan = {"popup": {"title": "Exit Editor", "texts": ["Save changes?"]},
            "button": {"text": "Yes"}}
    declined = asyncio.run(server._confirm_popup_save(_AtOnce("decline"), plan, rule=NO_RULE))
    assert declined["error"].endswith(
        "so no person saw this request." + REMEDY_POPUP + MORE)


def test_a_fast_no_to_the_attach_picker_says_to_ask_in_the_chat(real_threshold):
    candidates = [{**DEV_1, "connection_index": 0}]
    with pytest.raises(ValueError) as exc:
        asyncio.run(server._pick_session(_AtOnce("decline"), candidates, "Which?"))
    assert str(exc.value).endswith(
        "so no person saw this request." + REMEDY_ATTACH + MORE)


def test_a_persons_no_names_no_remedy(monkeypatch):
    # A person who takes their time said no: nothing to add, and no hint
    # that the save could be done another way.
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", 30.0)

    class Slow(_AtOnce):
        async def elicit(self, message, response_type=None, **_):
            await asyncio.sleep(0.05)
            return await super().elicit(message, response_type)

    declined = asyncio.run(server._confirm_save(Slow("decline"), "F11", rule=NO_RULE))
    assert declined["error"] == "Save declined by user (decline). Nothing was sent."


# ---------------------------------------------------------------------------
# A tool called from a code-mode script on MCP 2026-07-28
# ---------------------------------------------------------------------------


@modern_only
async def test_a_save_from_a_script_does_not_blame_the_client(default_config, caplog):
    pytest.importorskip("pydantic_monty", reason="code-mode extra not installed")
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")
    controller = _save_controller()
    shown = []

    async def handler(message, response_type, params, context):
        shown.append(message)
        return ElicitResult(action="accept", content=response_type(value=True))

    transform = server._build_code_mode_transform()
    server.mcp.add_transform(transform)
    try:
        with _patched(controller):
            async with Client(server.mcp, elicitation_handler=handler) as client:
                script = 'return await call_tool("sap_send_key", {"key": "F11"})'
                result = await client.call_tool("execute", {"code": script},
                                                raise_on_error=False)
    finally:
        server.mcp._transforms.remove(transform)  # do not leak into other tests

    text = " ".join(getattr(c, "text", "") for c in result.content)
    assert shown == []
    controller.send_vkey.assert_not_called()
    assert "Save not sent: the user could not be asked" in text
    assert "call sap_send_key directly" in text
    # This client can show questions: neither the text nor the audit line
    # may say otherwise, and there is nothing for the user to do.
    assert "cannot show" not in text
    assert "press Save" not in text
    assert NO_DIALOG_DOCS not in text
    assert [(line["point"], line["outcome"]) for line in _confirmations(caplog)] == [
        ("save", "script_call")]


# ---------------------------------------------------------------------------
# The early notice in the result of an attach
# ---------------------------------------------------------------------------


async def _attach(handler=None) -> dict:
    controller = AttachController([_connections(DEV_1)])
    with _patched(controller):
        async with Client(server.mcp, elicitation_handler=handler) as client:
            result = await client.call_tool("sap_connect_existing", {})
    return result.structured_content


async def test_attach_says_at_once_that_the_client_declared_no_dialogs(default_config):
    info = await _attach()
    assert info["client_declared_dialogs"] is False
    note = info["client_dialogs_note"]
    assert "A save" in note and "will be refused here" in note
    assert "the user can press Save in SAP GUI" in note
    assert "Tell the user now." in note
    assert note.endswith(MORE.strip())
    assert "--" not in note


async def test_attach_reports_a_declared_capability_without_a_promise(default_config):
    async def handler(message, response_type, params, context):
        return ElicitResult(action="decline")

    info = await _attach(handler)
    assert info["client_declared_dialogs"] is True
    assert "client_dialogs_note" not in info


def test_attach_says_nothing_when_the_connection_does_not_tell(monkeypatch):
    controller = AttachController([_connections(DEV_1)])
    monkeypatch.setattr(server, "_com", _inline)
    monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
    monkeypatch.setattr(server, "_session_mgr", None)
    monkeypatch.setattr(server, "config", server.ServerConfig())

    info = asyncio.run(server.sap_connect_existing(
        SimpleNamespace(session_id="chat-1", session=object())))

    assert info["chosen_by"] == "index"
    assert "client_declared_dialogs" not in info
    assert "client_dialogs_note" not in info


async def test_a_new_logon_carries_the_notice_too(default_config, monkeypatch):
    for name in ("SAP_USER", "SAP_PASSWORD", "SAP_CLIENT", "SAP_LANGUAGE"):
        monkeypatch.delenv(name, raising=False)
    controller = MagicMock(Busy=False)
    controller.connect.return_value = {"system_name": "DEV", "client": "100"}
    with _patched(controller):
        async with Client(server.mcp) as client:
            result = await client.call_tool(
                "sap_connect", {"system_description": "DEV"})
    info = result.structured_content
    assert info["client_declared_dialogs"] is False
    assert "press Save in SAP GUI" in info["client_dialogs_note"]
