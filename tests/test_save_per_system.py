"""What happens at a save, by SAP system (``systems.json``, key ``save``).

From the accepted format:

- ``deny``: a save is refused on that system: F11, the Save button and a
  popup answer that may save. The save question is not asked.
- ``ask-user``: asked, and only a person's yes counts. The launch option
  that lets the launching program answer a save does not answer there.
- ``ask``: as without rules per system.
- The rule is looked up by the system ID and the client the session reports
  in the call that saves: ``PRD/200``, then ``PRD``, then ``default``.
- A session that reports no system ID and client is refused, never read as
  "no entry matches", once a rule depends on the system.
- Without such a rule nothing is read and nothing changes.

The server asks about, and so refuses, what it can recognise as a save: the
key, the toolbar button and popup answers. The tables of expected verdicts
are written out by hand.
"""

from __future__ import annotations

import asyncio
import json
import logging
from types import SimpleNamespace
from typing import Any
from unittest.mock import MagicMock

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult
from mcp_types import ElicitResult as WireElicitResult
from mcp_types import InputRequiredResult

from mcp_sap_gui import confirmation, server
from mcp_sap_gui.session_manager import SessionManager
from mcp_sap_gui.systems import USER, parse_systems_file
from tests.conftest import MCP_TEST_ERA
from tests.test_popup_save_gate import (
    CONTINUE,
    SAVE_BUTTON,
    SAVE_FIRST,
    FakeController,
    _open,
)

RULES = """{
  "default": {"save": "ask-user"},
  "systems": {
    "PRD":     {"save": "deny"},
    "PRD/200": {"save": "ask-user"},
    "DEV/100": {"save": "ask"}
  }
}"""

# The same systems without "default": a system the file does not name is
# asked about as without rules.
NO_DEFAULT = """{
  "systems": {
    "PRD":     {"save": "deny"},
    "PRD/200": {"save": "ask-user"},
    "DEV/100": {"save": "ask"}
  }
}"""

# system, client -> the rule, the system it was looked up as, the entry
BY_SYSTEM = [
    (("PRD", "100"), ("deny", "PRD/100", "PRD")),
    (("PRD", "000"), ("deny", "PRD/000", "PRD")),
    (("PRD", "200"), ("ask-user", "PRD/200", "PRD/200")),
    (("prd", "100"), ("deny", "PRD/100", "PRD")),
    (("DEV", "100"), ("ask", "DEV/100", "DEV/100")),
    (("DEV", "200"), ("ask-user", "DEV/200", "default")),
    (("QAS", "100"), ("ask-user", "QAS/100", "default")),
]

YES_BUTTON = "wnd[1]/usr/btnSPOP-OPTION1"
REAL_THRESHOLD = 250.0

DENIED = (
    'Save not sent: a save is refused on PRD/100 (rules per system: '
    '"save": "deny" in the entry "PRD" of systems.json). Nothing was sent. '
    "Only the user can change this, in that file, with a restart of the "
    "server. It cannot be changed from inside the session - tell the user "
    "instead of looking for another way in. The entries are on the screen: "
    "leave every save on PRD/100 to the user, who can press Save in SAP GUI."
)
POPUP_DENIED = (
    "Popup button not pressed: this press may save, and a save is refused "
    'on PRD/100 (rules per system: "save": "deny" in the entry "PRD" of '
    "systems.json). Nothing was pressed. Only the user can change this, in "
    "that file, with a restart of the server. It cannot be changed from "
    "inside the session - tell the user instead of looking for another way "
    "in. The popup is on the screen: leave every save on PRD/100 to the "
    "user, who can answer it in SAP GUI."
)
PERSON_ONLY = (
    " On PRD/200 only a person's yes counts for a save (rules per system: "
    '"save": "ask-user" in the entry "PRD/200" of systems.json).'
)
NO_SYSTEM = "What happens at a save depends on the SAP system here"


def _rules(text):
    return parse_systems_file(
        text.encode("utf-8"), "systems.json",
        server._normalize_transaction_code, kind=USER)


@pytest.fixture
def use(monkeypatch):
    """Put a configuration in force: the rules *text* (None: no file)."""
    def _use(text=RULES, **settings):
        cfg = server.ServerConfig(
            user_rules=None if text is None else _rules(text), **settings)
        monkeypatch.setattr(server, "config", cfg)
        return cfg
    return _use


@pytest.fixture
def real_threshold(monkeypatch, frozen_clock):
    """An answer given at once takes 0 ms: too fast for a person."""
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", REAL_THRESHOLD)


async def _inline(fn):
    return fn()


@pytest.fixture
def tools(monkeypatch):
    def _tools(controller):
        monkeypatch.setattr(server, "_com", _inline)
        monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
        monkeypatch.setattr(server, "_session_mgr", None)
        return controller
    return _tools


def _target(system="PRD", client="100", user="TESTUSER"):
    return {
        "active_window": "wnd[0]", "transaction": "SU3", "program": "SAPLSUU5",
        "screen_number": "100", "title": "Maintain User Profile",
        "system": system, "client": client, "user": user,
        "session": "/app/con[0]/ses[0]",
    }


def _save_controller(system="PRD", client="100", user="TESTUSER"):
    """A controller whose screen stays the same: a save that is let
    through goes out."""
    controller = MagicMock(Busy=False)
    controller.scripting_read_only = False
    controller.check_vkey.return_value = None
    controller.send_vkey.return_value = {"status": "ok"}
    controller.press_button.return_value = {"status": "ok"}
    controller.plan_popup_button.return_value = None  # no popup is open
    controller.covered_refusal.return_value = None
    controller.save_target.return_value = _target(system, client, user)
    return controller


class _Ctx:
    """A context whose client answers at once; *on_ask* runs while the
    question is open."""

    def __init__(self, action: str = "accept", on_ask=None) -> None:
        self.action = action
        self.on_ask = on_ask
        self.prompts: list[str] = []

    async def elicit(self, message: str, response_type: Any = None, **_: Any):
        self.prompts.append(message)
        if self.on_ask is not None:
            self.on_ask()
        if self.action == "accept":
            return SimpleNamespace(action="accept", data=True)
        return SimpleNamespace(action=self.action, data=None)


def _confirmations(caplog):
    lines = []
    for record in caplog.records:
        if record.name != "mcp_sap_gui.audit":
            continue
        line = json.loads(record.getMessage())
        if line.get("event") == "confirmation" and line["outcome"] != "asked":
            lines.append((line["point"], line["tool"], line["outcome"]))
    return lines


SAVES = [
    ("sap_send_key", lambda ctx: server.sap_send_key("F11", ctx)),
    ("sap_send_key", lambda ctx: server.sap_send_key("Save", ctx)),
    ("sap_press_button", lambda ctx: server.sap_press_button(SAVE_BUTTON, ctx)),
]
SAVE_IDS = ["F11", "Save", "the Save button"]


def _sent(controller) -> bool:
    return controller.send_vkey.called or controller.press_button.called


# ===========================================================================
# The rule
# ===========================================================================

class TestTheRule:
    @pytest.mark.parametrize("system,expected", BY_SYSTEM)
    def test_the_entry_that_counts(self, use, system, expected):
        use()

        rule = server._save_rule(system)

        assert (rule.mode, rule.system, rule.entry) == expected

    @pytest.mark.parametrize("system", [("DEV", "200"), ("QAS", "100")])
    def test_without_default_a_system_that_is_not_named_is_asked_about(
            self, use, system):
        use(NO_DEFAULT)

        rule = server._save_rule(system)

        assert (rule.mode, rule.entry) == ("ask", "")
        assert rule.system == f"{system[0]}/{system[1]}"

    def test_the_three_values_from_strict_to_loose(self):
        assert (server.SAVE_DENY, server.SAVE_ASK_USER, server.SAVE_ASK) == (
            "deny", "ask-user", "ask")

    @pytest.mark.parametrize("system", [
        None, (), ("", ""), ("PRD", None), ("PRD", ""), (None, "100"),
        ("PRD", 100), ("PR", "100"), ("PRD", "1000"), ("PRD",),
        ("PRD", "100", "x"), "PRD/100", "ab", 7, ("PRD/100", "100"),
        ("*", "100"), ("PRD", "1 0"),
    ])
    def test_without_a_system_and_a_client_there_is_no_rule(self, use, system):
        """Not "no entry matches": the entry that matches may say deny."""
        use()

        with pytest.raises(ValueError, match=NO_SYSTEM) as refused:
            server._save_rule(system)

        assert "Nothing was sent" in str(refused.value)
        assert "log" in str(refused.value)  # a session not logged on

    def test_a_long_value_is_cut_in_the_text(self, use):
        use()

        with pytest.raises(ValueError) as refused:
            server._save_rule(("X" * 500, "100"))

        assert len(str(refused.value)) < 400

    @pytest.mark.parametrize("text", [
        None,
        '{"default": {"save": "ask"}}',
        '{"default": {"save": "ask"}, "systems": {"PRD": {"save": "ask"}}}',
        '{"systems": {"DEV/100": {"transactions": "open"}}}',
        '{}',
    ])
    def test_a_file_that_says_ask_alone_changes_nothing(self, use, text):
        cfg = use(text)

        assert cfg.save_by_system is False
        # No system is looked at: not even one that is no system.
        assert server._save_rule(None) == server._SaveRule()
        assert server._save_rule(("PRD", "100")).mode == "ask"

    @pytest.mark.parametrize("text", [
        '{"default": {"save": "deny"}}',
        '{"default": {"save": "ask-user"}}',
        '{"default": {"save": "ask"}, "systems": {"PRD/100": {"save": "deny"}}}',
        '{"systems": {"PRD": {"save": "ask-user"}}}',
    ])
    def test_one_other_value_makes_every_save_go_by_the_system(self, use, text):
        assert use(text).save_by_system is True


# ===========================================================================
# deny
# ===========================================================================

class TestDeny:
    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_nothing_is_sent_and_nobody_is_asked(
            self, use, tools, caplog, tool, call):
        use()
        controller = tools(_save_controller("PRD", "100"))
        ctx = _Ctx()
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        with pytest.raises(ValueError) as refused:
            asyncio.run(call(ctx))

        assert str(refused.value) == DENIED
        assert ctx.prompts == []
        assert not _sent(controller)
        assert _confirmations(caplog) == [("save", tool, "denied_by_rule")]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_the_launch_approval_changes_nothing(self, use, tools, tool, call):
        use(client_approves=["save"])
        controller = tools(_save_controller("PRD", "100"))
        ctx = _Ctx()

        with pytest.raises(ValueError) as refused:
            asyncio.run(call(ctx))

        assert str(refused.value) == DENIED
        assert ctx.prompts == [] and not _sent(controller)

    def test_the_refusal_names_no_launch_option(self):
        for text in (DENIED, POPUP_DENIED, PERSON_ONLY):
            assert "--" not in text and "approves" not in text

    def test_the_refusal_does_not_say_that_nothing_can_be_saved(self):
        """The server refuses the saves it recognises. A menu entry or a
        button of the application that saves is not among them, so the
        text states the rule and no guarantee."""
        for text in (DENIED, POPUP_DENIED):
            assert "saves nothing" not in text
            assert "leave every save on PRD/100 to the user" in text

    def test_the_save_button_of_a_popup_is_refused_too(self, use, tools):
        """The Save button of a window that is not the main one."""
        use()
        controller = tools(_save_controller("PRD", "100"))
        controller.save_target.return_value = {
            **_target("PRD", "100"), "active_window": "wnd[1]"}
        ctx = _Ctx()

        with pytest.raises(ValueError) as refused:
            asyncio.run(server.sap_press_button("wnd[1]/tbar[0]/btn[11]", ctx))

        assert str(refused.value) == DENIED
        assert ctx.prompts == [] and not _sent(controller)

    async def test_through_a_client_it_is_an_error(self, use, tools):
        use()
        controller = tools(_save_controller("PRD", "100"))
        asked = []

        async def handler(message, response_type, params, context):
            asked.append(message)
            return ElicitResult(action="accept", content=response_type(value=True))

        async with Client(server.mcp, elicitation_handler=handler) as client:
            result = await client.call_tool(
                "sap_send_key", {"key": "F11"}, raise_on_error=False)

        assert result.is_error
        assert DENIED in result.content[0].text
        assert asked == [] and not _sent(controller)

    def test_another_client_of_the_system_follows_its_own_entry(self, use, tools):
        """PRD says deny, PRD/200 says ask-user: client 200 is asked."""
        use()
        controller = tools(_save_controller("PRD", "200"))
        ctx = _Ctx()

        result = asyncio.run(server.sap_send_key("F11", ctx))

        assert result["confirmed_by_user"] is True
        assert len(ctx.prompts) == 1
        controller.send_vkey.assert_called_once()

    def test_a_key_that_is_no_save_is_sent(self, use, tools):
        use()
        controller = tools(_save_controller("PRD", "100"))

        asyncio.run(server.sap_send_key("Enter", _Ctx()))
        asyncio.run(server.sap_press_button("wnd[0]/tbar[1]/btn[8]", _Ctx()))

        controller.send_vkey.assert_called_once()
        controller.press_button.assert_called_once_with("wnd[0]/tbar[1]/btn[8]")
        controller.session_system.assert_not_called()
        controller.save_target.assert_not_called()

    def test_a_key_the_screen_does_not_take_is_said_first(self, use, tools):
        """As without rules: the screen's own refusal, before any rule."""
        use()
        controller = tools(_save_controller("PRD", "100"))
        controller.check_vkey.return_value = {"error": "F11 is not active"}

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result == {"error": "F11 is not active"}
        controller.save_target.assert_not_called()

    def test_read_only_mode_is_said_first(self, use, tools):
        use(read_only=True)
        controller = tools(_save_controller("PRD", "100"))

        with pytest.raises(ValueError, match="read-only mode"):
            asyncio.run(server.sap_send_key("F11", _Ctx()))

        controller.save_target.assert_not_called()


# ===========================================================================
# ask-user
# ===========================================================================

class TestAskUser:
    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_a_persons_yes_sends_it(self, use, tools, caplog, tool, call):
        use()
        controller = tools(_save_controller("PRD", "200"))
        ctx = _Ctx()
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result = asyncio.run(call(ctx))

        assert result["confirmed_by_user"] is True
        assert "confirmed_by_launch" not in result
        assert len(ctx.prompts) == 1 and _sent(controller)
        assert _confirmations(caplog) == [("save", tool, "accepted")]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_a_no_sends_nothing(self, use, tools, tool, call):
        use()
        controller = tools(_save_controller("PRD", "200"))

        result = asyncio.run(call(_Ctx("decline")))

        assert (result["status"], result["action"]) == ("cancelled", "decline")
        assert not _sent(controller)

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_the_launch_approval_does_not_answer_here(
            self, use, tools, real_threshold, caplog, tool, call):
        """With the launch option a yes given at once is the launching
        program's where the rule says ask. Here it is what it is without
        the option: nobody's."""
        use(client_approves=["save"])
        controller = tools(_save_controller("PRD", "200"))
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result = asyncio.run(call(_Ctx()))

        assert result["status"] == "cancelled"
        assert "confirmed_by_launch" not in result
        assert "no person approved this" in result["error"]
        assert result["error"].endswith(PERSON_ONLY)
        assert not _sent(controller)
        assert [line[2] for line in _confirmations(caplog)] != ["accepted"]

    def test_the_same_answer_where_the_rule_says_ask(
            self, use, tools, real_threshold):
        """The control for the test above: DEV/100 says ask."""
        use(client_approves=["save"])
        controller = tools(_save_controller("DEV", "100"))

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result["confirmed_by_launch"] is True
        assert "confirmed_by_user" not in result
        controller.send_vkey.assert_called_once()

    def test_without_the_launch_option_the_text_is_as_before(
            self, use, tools, real_threshold):
        use()
        tools(_save_controller("PRD", "200"))

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result["status"] == "cancelled"
        assert "only a person's yes" not in result["error"]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_a_yes_that_is_not_a_persons_sends_nothing(
            self, use, tools, monkeypatch, caplog, tool, call):
        """Behind the question: were a yes to arrive as the launching
        program's all the same, it is not let through."""
        async def by_launch(*args, **kwargs):
            return confirmation.APPROVED_BY_LAUNCH

        monkeypatch.setattr(server, "_confirm_save", by_launch)
        use(client_approves=["save"])
        controller = tools(_save_controller("PRD", "200"))
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result = asyncio.run(call(_Ctx()))

        assert (result["status"], result["action"]) == ("cancelled", "not_a_person")
        assert result["error"] == (
            "Save not sent: the approval was not a person's." + PERSON_ONLY
            + " Nothing was sent.")
        assert not _sent(controller)
        assert _confirmations(caplog) == [("save", tool, "not_a_person")]

    def test_the_same_yes_where_the_rule_says_ask(self, use, tools, monkeypatch):
        async def by_launch(*args, **kwargs):
            return confirmation.APPROVED_BY_LAUNCH

        monkeypatch.setattr(server, "_confirm_save", by_launch)
        use(client_approves=["save"])
        controller = tools(_save_controller("DEV", "100"))

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result["confirmed_by_launch"] is True
        controller.send_vkey.assert_called_once()

    @pytest.mark.parametrize("action,note,said", [
        # The answer round found another screen: a person may have said yes.
        ("changed", confirmation.CHANGED_NOTE, False),
        (confirmation.CANNOT_ASK, " The client cannot show questions.", True),
        ("decline", " The client answered yes in 0 ms.", True),
        ("decline", "", False),   # a person's no
    ])
    def test_the_sentence_stands_only_where_no_person_answered(
            self, use, monkeypatch, action, note, said):
        async def answer(*args, **kwargs):
            return confirmation.Answer(False, action, None, 10.0, note)

        monkeypatch.setattr(server, "ask_user", answer)
        use(client_approves=["save"])
        rule = server._save_rule(("PRD", "200"))

        got = asyncio.run(server._elicit_save(_Ctx(), "message", rule=rule))

        assert got == (action, note + (PERSON_ONLY if said else ""))

    @pytest.mark.parametrize("system", [("DEV", "100"), ("PRD", "100")])
    def test_and_only_where_the_rule_says_ask_user(self, use, monkeypatch, system):
        async def answer(*args, **kwargs):
            return confirmation.Answer(False, "decline", None, 10.0, " A note.")

        monkeypatch.setattr(server, "ask_user", answer)
        use(client_approves=["save"])

        got = asyncio.run(server._elicit_save(
            _Ctx(), "message", rule=server._save_rule(system)))

        assert got == ("decline", " A note.")

    def test_the_question_is_asked_without_the_launch_points(
            self, use, monkeypatch):
        """What _elicit_save hands to ask_user, by the rule."""
        seen = []

        async def answer(*args, **kwargs):
            seen.append(tuple(kwargs["launch_points"]))
            return confirmation.Answer(False, "decline", None, 500.0, "")

        monkeypatch.setattr(server, "ask_user", answer)
        use(client_approves=["save"])

        for system in (("DEV", "100"), ("PRD", "200")):
            asyncio.run(server._elicit_save(
                _Ctx(), "message", rule=server._save_rule(system)))

        assert seen == [("save",), ()]

    def test_no_save_question_is_asked_without_a_rule(self, use):
        """The rule has no default: a caller that forgot it would ask as
        if no rule stood, and let the launch option answer."""
        use(client_approves=["save"])
        plan = {"popup": {"window_id": "wnd[1]"}, "button": {"text": "Yes"}}

        for call in (lambda: server._elicit_save(_Ctx(), "message"),
                     lambda: server._confirm_save(_Ctx(), "F11"),
                     lambda: server._confirm_popup_save(_Ctx(), plan)):
            with pytest.raises(TypeError, match="rule"):
                asyncio.run(call())


# ===========================================================================
# ask, and a system the file does not name
# ===========================================================================

class TestAsk:
    @pytest.mark.parametrize("text,system", [
        (RULES, ("DEV", "100")),          # the entry says ask
        (NO_DEFAULT, ("QAS", "100")),     # no entry, no default
    ])
    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_it_is_asked_about_as_without_rules(
            self, use, tools, text, system, tool, call):
        use(text)
        controller = tools(_save_controller(*system))
        ctx = _Ctx()

        result = asyncio.run(call(ctx))

        assert result["confirmed_by_user"] is True
        assert len(ctx.prompts) == 1 and _sent(controller)

    def test_default_counts_for_a_system_that_is_not_named(self, use, tools):
        """With "default": deny, a system without an entry saves nothing."""
        use('{"default": {"save": "deny"}, "systems": {"DEV/100": {"save": "ask"}}}')
        controller = tools(_save_controller("QAS", "100"))

        with pytest.raises(ValueError, match='in the entry "default"'):
            asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert not _sent(controller)


# ===========================================================================
# A session without a system
# ===========================================================================

class TestWithoutASystem:
    @pytest.mark.parametrize("target", [
        _target("PRD", "000", ""),       # a logon screen: no user, client 000
        _target("", "", ""),             # nothing could be read
        _target("PRD", "", "TESTUSER"),
        None, "PRD/100",
    ])
    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_no_save_goes_out(self, use, tools, target, tool, call):
        use()
        controller = tools(_save_controller())
        controller.save_target.return_value = target
        ctx = _Ctx()

        with pytest.raises(ValueError, match=NO_SYSTEM):
            asyncio.run(call(ctx))

        assert ctx.prompts == [] and not _sent(controller)

    def test_the_client_of_a_logon_screen_is_not_used(self, use, tools):
        """A logon screen reports client 000 whatever its field shows. With
        "PRD/000": ask and "PRD": deny it must not read as PRD/000."""
        use('{"systems": {"PRD/000": {"save": "ask"}, "PRD": {"save": "deny"}}}')
        controller = tools(_save_controller("PRD", "000", ""))

        with pytest.raises(ValueError, match=NO_SYSTEM):
            asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert not _sent(controller)

    @pytest.mark.parametrize("system,client,user", [
        ("PRD", "100", "TESTUSER"),
        ("PRD", "000", ""),      # a logon screen
        ("PRD", "000", None),    # a user SAP gives as no value
        ("PRD", None, "TESTUSER"),
        (None, None, None),
    ])
    def test_the_two_reads_of_the_system_agree(
            self, use, system, client, user):
        """A save takes the system from the read the question shows, a
        popup answer from the session. Both follow one rule: without a
        user there is no client, and no value is no value. So both find
        the same rule, or both find none to look up."""
        use()
        controller = _Popups(system, client, user)
        controller.session.add("wnd[0]", text="SAP")
        controller.session.ActiveWindow = SimpleNamespace(
            Id="/app/con[0]/ses[0]/wnd[0]")

        def rule(read):
            try:
                return server._save_rule(read)
            except ValueError:
                return "refused"

        by_target = rule(server._system_of_target(controller.save_target()))
        by_session = rule(controller.session_system())

        assert by_target == by_session
        assert (by_target == "refused") == (not (system and client and user))

    def test_a_user_that_is_no_value_is_no_user(self, use):
        """With "PRD/000": ask and "PRD": deny, a session whose user reads
        as None must not be looked up as PRD/000."""
        use('{"systems": {"PRD/000": {"save": "ask"}, "PRD": {"save": "deny"}}}')
        controller = _Popups("PRD", "000", None)
        controller.session.add("wnd[0]", text="SAP")
        controller.session.ActiveWindow = SimpleNamespace(
            Id="/app/con[0]/ses[0]/wnd[0]")

        with pytest.raises(ValueError, match=NO_SYSTEM):
            server._save_rule(server._system_of_target(controller.save_target()))

    def test_without_rules_such_a_session_is_asked_about_as_before(
            self, use, tools):
        use(None)
        controller = tools(_save_controller("", "", ""))

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result["confirmed_by_user"] is True
        controller.send_vkey.assert_called_once()


# ===========================================================================
# The system the save goes to
# ===========================================================================

class TestTheSystemOfTheSave:
    def test_the_rule_goes_by_the_read_the_question_shows(self, use, tools):
        """One read gives the screen of the question and the system of the
        rule; the session is not asked a second time for it."""
        use()
        controller = tools(_save_controller("PRD", "200"))

        asyncio.run(server.sap_send_key("F11", _Ctx()))

        controller.session_system.assert_not_called()

    def test_a_session_that_moved_to_another_system_gets_no_save(
            self, use, tools, caplog):
        """Asked on DEV/100, where the rule says ask. When the yes arrives
        the session is on PRD/100, where it says deny."""
        use()
        controller = tools(_save_controller("DEV", "100"))
        controller.save_target.side_effect = [
            _target("DEV", "100"), _target("PRD", "100")]
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert (result["status"], result["action"]) == ("cancelled", "changed")
        controller.send_vkey.assert_not_called()
        assert ("save", "sap_send_key", "changed") in _confirmations(caplog)

    def test_every_save_reads_it_again(self, use, tools):
        use()
        controller = tools(_save_controller("DEV", "100"))
        controller.save_target.side_effect = [
            _target("DEV", "100"), _target("DEV", "100"),   # asked, then sent
            _target("PRD", "100"),                          # the next save
        ]

        first = asyncio.run(server.sap_send_key("F11", _Ctx()))
        with pytest.raises(ValueError, match="a save is refused on PRD/100"):
            asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert first["confirmed_by_user"] is True
        controller.send_vkey.assert_called_once()

    def test_without_rules_nothing_more_is_read(self, use, tools):
        use(None)
        controller = tools(_save_controller("PRD", "100"))

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result["confirmed_by_user"] is True
        controller.session_system.assert_not_called()
        assert controller.save_target.call_count == 2  # asked, then sent


# ===========================================================================
# A popup answer that may save
# ===========================================================================

class _Popups(FakeController):
    """The popup fake, on a system of the test's choice, counting how often
    the system is read."""

    def __init__(self, system="PRD", client="100", user="TESTUSER") -> None:
        super().__init__()
        self.session.Info.SystemName = system
        self.session.Info.Client = client
        self.session.Info.User = user
        self.system_reads = 0

    def session_system(self):
        self.system_reads += 1
        return super().session_system()


POPUP_SAVES = [
    ("sap_handle_popup", lambda ctx: server.sap_handle_popup(ctx, action="confirm")),
    ("sap_handle_popup",
     lambda ctx: server.sap_handle_popup(ctx, action="press", button_text="Yes")),
    ("sap_press_button", lambda ctx: server.sap_press_button(YES_BUTTON, ctx)),
]
POPUP_IDS = ["confirm", "press Yes", "the button by its ID"]
PRESSED = [f"press {YES_BUTTON}"]


class TestAPopupAnswer:
    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_deny_presses_nothing_and_asks_nobody(
            self, use, tools, caplog, tool, call):
        use()
        controller = tools(_Popups("PRD", "100"))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        with pytest.raises(ValueError) as refused:
            asyncio.run(call(ctx))

        assert str(refused.value) == POPUP_DENIED
        assert ctx.prompts == [] and controller.session.log == []
        assert _confirmations(caplog) == [("save", tool, "denied_by_rule")]

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_deny_with_the_launch_approval(self, use, tools, tool, call):
        use(client_approves=["save"])
        controller = tools(_Popups("PRD", "100"))
        _open(controller, SAVE_FIRST)

        with pytest.raises(ValueError, match="a save is refused on PRD/100"):
            asyncio.run(call(_Ctx()))

        assert controller.session.log == []

    @pytest.mark.parametrize("call,pressed", [
        (lambda ctx: server.sap_handle_popup(ctx, action="press", button_text="No"),
         "press wnd[1]/usr/btnSPOP-OPTION2"),
        (lambda ctx: server.sap_handle_popup(ctx, action="cancel"),
         "press wnd[1]/usr/btnSPOP-OPTION_CAN"),
        (lambda ctx: server.sap_press_button("wnd[1]/usr/btnSPOP-OPTION2", ctx),
         "press wnd[1]/usr/btnSPOP-OPTION2"),
    ], ids=["No", "cancel", "No by its ID"])
    def test_deny_leaves_an_answer_that_saves_nothing(
            self, use, tools, call, pressed):
        """What is refused is what is asked about without rules, no more."""
        use()
        controller = tools(_Popups("PRD", "100"))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()

        asyncio.run(call(ctx))

        assert controller.session.log == [pressed]
        assert ctx.prompts == [] and controller.system_reads == 0

    def test_deny_leaves_a_popup_that_is_no_question(self, use, tools):
        use()
        controller = tools(_Popups("PRD", "100"))
        _open(controller, CONTINUE)

        asyncio.run(server.sap_handle_popup(_Ctx(), action="confirm"))

        assert controller.session.log == ["press wnd[1]/tbar[0]/btn[0]"]
        assert controller.system_reads == 0

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_ask_user_a_persons_yes_presses(self, use, tools, tool, call):
        use()
        controller = tools(_Popups("PRD", "200"))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()

        result = asyncio.run(call(ctx))

        assert result["confirmed_by_user"] is True
        assert "confirmed_by_launch" not in result
        assert len(ctx.prompts) == 1 and controller.session.log == PRESSED

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_ask_user_the_launch_approval_does_not_answer(
            self, use, tools, real_threshold, tool, call):
        use(client_approves=["save"])
        controller = tools(_Popups("PRD", "200"))
        _open(controller, SAVE_FIRST)

        result = asyncio.run(call(_Ctx()))

        assert result["status"] == "cancelled"
        assert "confirmed_by_launch" not in result
        assert result["error"].endswith(PERSON_ONLY)
        assert controller.session.log == []

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_ask_the_launch_approval_answers(
            self, use, tools, real_threshold, tool, call):
        """The control: on DEV/100 the same answer presses."""
        use(client_approves=["save"])
        controller = tools(_Popups("DEV", "100"))
        _open(controller, SAVE_FIRST)

        result = asyncio.run(call(_Ctx()))

        assert result["confirmed_by_launch"] is True
        assert controller.session.log == PRESSED

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_a_yes_that_is_not_a_persons_presses_nothing(
            self, use, tools, monkeypatch, caplog, tool, call):
        async def by_launch(*args, **kwargs):
            return confirmation.APPROVED_BY_LAUNCH

        monkeypatch.setattr(server, "_confirm_popup_save", by_launch)
        use(client_approves=["save"])
        controller = tools(_Popups("PRD", "200"))
        _open(controller, SAVE_FIRST)
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result = asyncio.run(call(_Ctx()))

        assert (result["status"], result["action"]) == ("cancelled", "not_a_person")
        assert result["error"] == (
            "Popup button not pressed: the approval was not a person's."
            + PERSON_ONLY + " Nothing was pressed.")
        assert controller.session.log == []
        assert _confirmations(caplog) == [("save", tool, "not_a_person")]

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    @pytest.mark.parametrize("now", [
        ("PRD", "100", "TESTUSER"),   # to a system that says deny
        ("DEV", "100", "TESTUSER"),   # to one that says ask
        ("PRD", "200", ""),           # logged off
    ])
    def test_a_session_that_moved_while_the_question_was_open(
            self, use, tools, caplog, tool, call, now):
        """The rule was looked up for PRD/200. The press must not go to a
        session that reports anything else by then. The yes is in the
        audit log as accepted, so a line says what became of it."""
        use()
        controller = tools(_Popups("PRD", "200"))
        _open(controller, SAVE_FIRST)
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        def move():
            info = controller.session.Info
            info.SystemName, info.Client, info.User = now

        result = asyncio.run(call(_Ctx(on_ask=move)))

        assert "another SAP system now" in result["error"]
        assert "confirmed_by_user" not in result
        assert controller.session.log == []
        assert _confirmations(caplog) == [
            ("save", tool, "accepted"), ("save", tool, "changed")]

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_a_session_without_a_system(self, use, tools, tool, call):
        use()
        controller = tools(_Popups("PRD", "000", ""))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()

        with pytest.raises(ValueError, match=NO_SYSTEM):
            asyncio.run(call(ctx))

        assert ctx.prompts == [] and controller.session.log == []

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_the_system_is_read_with_the_popup_and_again_at_the_press(
            self, use, tools, tool, call):
        use()
        controller = tools(_Popups("PRD", "200"))
        _open(controller, SAVE_FIRST)

        asyncio.run(call(_Ctx()))

        assert controller.system_reads == 2

    @pytest.mark.parametrize("text", [None, '{"default": {"save": "ask"}}'])
    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_without_such_a_rule_the_question_names_the_system(
            self, use, tools, text, tool, call):
        """As the Save question does: the user sees where the answer goes,
        with rules per system or without. Read with the popup and again
        at the press."""
        use(text)
        controller = tools(_Popups("PRD", "100"))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()

        result = asyncio.run(call(ctx))

        assert result["confirmed_by_user"] is True
        assert len(ctx.prompts) == 1 and "on system PRD/100," in ctx.prompts[0]
        assert controller.system_reads == 2
        assert controller.session.log == PRESSED

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_without_a_rule_a_session_that_moved_gets_no_press(
            self, use, tools, caplog, tool, call):
        """The question named PRD/100; the press does not go to a session
        that reports another system by then, rules or none."""
        use(None)
        controller = tools(_Popups("PRD", "100"))
        _open(controller, SAVE_FIRST)
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        def move():
            controller.session.Info.SystemName = "QAS"

        result = asyncio.run(call(_Ctx(on_ask=move)))

        assert "another SAP system now" in result["error"]
        assert controller.session.log == []
        assert _confirmations(caplog) == [
            ("save", tool, "accepted"), ("save", tool, "changed")]

    def test_a_session_that_is_not_logged_on_is_named_without_a_client(
            self, use, tools):
        use(None)
        controller = tools(_Popups("PRD", "000", ""))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()

        asyncio.run(server.sap_handle_popup(ctx, action="confirm"))

        assert "on system PRD," in ctx.prompts[0]


# ===========================================================================
# Through a client, and in the two rounds of MCP 2026-07-28
# ===========================================================================
#
# On MCP 2026-07-28 the tool body runs twice: once to ask, and again when
# the answer arrives. Each round reads the screen, the popup and the system
# anew, so the answer round must hold what it finds against what the
# question was asked about. The tests above call the tools with a context
# that answers inside the call; these go through the real client.

modern_only = pytest.mark.skipif(
    MCP_TEST_ERA == "legacy", reason="MCP 2026-07-28 only")
WIRE_YES = WireElicitResult(action="accept", content={"value": True})

POPUP_CALLS = [
    ("sap_handle_popup", {"action": "confirm"}),
    ("sap_handle_popup", {"action": "press", "button_text": "Yes"}),
    ("sap_press_button", {"button_id": YES_BUTTON}),
]
SAVE_CALLS = [
    ("sap_send_key", {"key": "F11"}),
    ("sap_send_key", {"key": "Save"}),
    ("sap_press_button", {"button_id": SAVE_BUTTON}),
]


async def _accept(message, response_type, params, context):
    return ElicitResult(action="accept", content=response_type(value=True))


async def _rounds(session, tool, args, between=lambda: None):
    """Ask, run *between* (SAP changes), answer yes; both results."""
    first = await session.call_tool(tool, args, allow_input_required=True)
    assert isinstance(first, InputRequiredResult), first
    [gate] = list(first.input_requests)
    between()
    second = await session.call_tool(
        tool, args, input_responses={gate: WIRE_YES},
        request_state=first.request_state, allow_input_required=True)
    return first, second


def _popup_open(controller, reads=3):
    """The save question on a popup, for *reads* reads of it: one for each
    round and one before the press."""
    for _ in range(reads):
        _open(controller, SAVE_FIRST)
    return controller


def _text(result) -> str:
    return " ".join(getattr(part, "text", "") for part in result.content)


class TestThroughAClient:
    """In the era the run is in: what a rule refuses, a client gets as an
    error, and no question reaches it."""

    @pytest.mark.parametrize("tool,args", POPUP_CALLS, ids=POPUP_IDS)
    async def test_deny_on_a_popup_answer(self, use, tools, tool, args):
        use()
        controller = tools(_popup_open(_Popups("PRD", "100")))
        asked = []

        async def handler(message, response_type, params, context):
            asked.append(message)
            return ElicitResult(action="accept", content=response_type(value=True))

        async with Client(server.mcp, elicitation_handler=handler) as client:
            result = await client.call_tool(tool, args, raise_on_error=False)

        assert result.is_error and POPUP_DENIED in _text(result)
        assert asked == [] and controller.session.log == []

    @pytest.mark.parametrize("tool,args", SAVE_CALLS, ids=SAVE_IDS)
    async def test_deny_on_a_save(self, use, tools, tool, args):
        use()
        controller = tools(_save_controller("PRD", "100"))
        asked = []

        async def handler(message, response_type, params, context):
            asked.append(message)
            return ElicitResult(action="accept", content=response_type(value=True))

        async with Client(server.mcp, elicitation_handler=handler) as client:
            result = await client.call_tool(tool, args, raise_on_error=False)

        assert result.is_error and DENIED in _text(result)
        assert asked == [] and not _sent(controller)



@pytest.fixture
def bound(monkeypatch):
    """*controller* is the session bound to the chat, as the confirmation
    gate finds it (the lifespan makes its own SessionManager: patched on
    the class)."""
    def _bound(controller):
        monkeypatch.setattr(SessionManager, "get_existing",
                            lambda self, key: SimpleNamespace(controller=controller))
        return controller
    return _bound


def _controller_for(tool, args, system="PRD", client="100", user="TESTUSER"):
    if (tool, args) in POPUP_CALLS:
        return _popup_open(_Popups(system, client, user))
    return _save_controller(system, client, user)


class TestBeforeTheQuestionOfAPoint:
    """With a confirmation point that covers every write (all_writes), a
    save the rule refuses is refused before that question too: nobody is
    asked about a save that cannot happen. Same order as a target below a
    popup (window_covered) and an attach the rules deny."""

    async def _call(self, tool, args, points=("all_writes",)):
        asked = []

        async def handler(message, response_type, params, context):
            asked.append(message)
            return ElicitResult(action="accept", content=response_type(value=True))

        async with Client(server.mcp, elicitation_handler=handler) as client:
            if points:
                await client.call_tool("sap_set_confirmation_points",
                                       {"points": list(points)})
            result = await client.call_tool(tool, args, raise_on_error=False)
        return result, asked

    @pytest.mark.parametrize("tool,args", SAVE_CALLS + POPUP_CALLS,
                             ids=SAVE_IDS + POPUP_IDS)
    async def test_deny_is_refused_before_asking(
            self, use, tools, bound, caplog, tool, args):
        use()
        controller = bound(tools(_controller_for(tool, args)))
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result, asked = await self._call(tool, args)

        assert result.is_error
        assert (POPUP_DENIED if (tool, args) in POPUP_CALLS else DENIED) in _text(result)
        assert asked == []
        if (tool, args) in POPUP_CALLS:
            assert controller.session.log == []
        else:
            assert not _sent(controller)
        # One audit line for the refusal, from the gate; the body never ran.
        assert [o for _, _, o in _confirmations(caplog)] == ["denied_by_rule"]

    @pytest.mark.parametrize("tool,args", SAVE_CALLS + POPUP_CALLS,
                             ids=SAVE_IDS + POPUP_IDS)
    async def test_the_refusal_reads_as_without_the_point(
            self, use, tools, bound, tool, args):
        use()
        bound(tools(_controller_for(tool, args)))
        gated, _ = await self._call(tool, args)
        bound(tools(_controller_for(tool, args)))
        ungated, _ = await self._call(tool, args, points=())

        assert _text(gated) == _text(ungated)

    @pytest.mark.parametrize("tool,args", SAVE_CALLS + POPUP_CALLS,
                             ids=SAVE_IDS + POPUP_IDS)
    async def test_ask_user_is_still_asked(self, use, tools, bound, tool, args):
        use()
        bound(tools(_controller_for(tool, args, client="200")))

        result, asked = await self._call(tool, args)

        assert asked and "all_writes" in asked[0]
        assert "is refused on" not in _text(result)

    @pytest.mark.parametrize("tool,args", SAVE_CALLS, ids=SAVE_IDS)
    async def test_no_system_is_refused_before_asking(
            self, use, tools, bound, tool, args):
        """A logon screen: no user, so no client to look the rule up by. The
        body refuses that before its question; so does the gate."""
        use()
        bound(tools(_save_controller("PRD", "000", "")))

        result, asked = await self._call(tool, args)

        assert result.is_error and "this session reports no" in _text(result)
        assert asked == []

    async def test_a_target_below_a_popup_comes_first(self, use, tools, bound,
                                                      caplog):
        """The body's order: the window on top, then the rule."""
        use()
        controller = bound(tools(_save_controller("PRD", "100")))
        controller.covered_refusal_for.return_value = {
            "button_id": SAVE_BUTTON, "error": "covered",
            "error_code": "window_covered", "window_on_top": "wnd[1]"}
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result, asked = await self._call("sap_press_button",
                                         {"button_id": SAVE_BUTTON})

        assert "window_covered" in _text(result)
        assert asked == []
        assert _confirmations(caplog) == []

    async def test_a_failed_window_read_keeps_the_bodys_order(
            self, use, tools, bound, caplog):
        """The gate could not read the window on top: it does not put the
        rule's refusal before it. Asked, and the body refuses in its own
        order, the window first."""
        use()
        controller = bound(tools(_save_controller("PRD", "100")))
        controller.covered_refusal_for.side_effect = RuntimeError("COM")
        controller.covered_refusal.return_value = {
            "button_id": SAVE_BUTTON, "error": "covered",
            "error_code": "window_covered", "window_on_top": "wnd[1]"}
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result, asked = await self._call("sap_press_button",
                                         {"button_id": SAVE_BUTTON})

        assert len(asked) == 1 and "all_writes" in asked[0]
        assert "window_covered" in _text(result)
        assert "denied_by_rule" not in [o for _, _, o in _confirmations(caplog)]
        assert not _sent(controller)

    @pytest.mark.parametrize("text", [RULES, None], ids=["rules", "no rules"])
    @pytest.mark.parametrize("key", [["F11"], {"k": "F11"}, 11])
    async def test_a_key_that_is_no_text_gets_the_tools_own_error(
            self, use, tools, bound, text, key):
        """Not an internal error of the gate: what the tool answers without
        a gate."""
        use(text)
        bound(tools(_save_controller("PRD", "100")))
        gated, _ = await self._call("sap_send_key", {"key": key})
        ungated, _ = await self._call("sap_send_key", {"key": key}, points=())

        assert gated.is_error and ungated.is_error
        assert "Internal server error" not in _text(gated)
        assert _text(gated) == _text(ungated)

    async def test_a_failed_read_at_the_gate_asks_and_the_body_refuses(
            self, use, tools, bound):
        use()
        controller = bound(tools(_save_controller("PRD", "100")))
        controller.save_target.side_effect = [RuntimeError("COM"),
                                              _target("PRD", "100")]

        result, asked = await self._call("sap_send_key", {"key": "F11"})

        assert len(asked) == 1 and "all_writes" in asked[0]
        assert result.is_error and DENIED in _text(result)
        assert not _sent(controller)

    async def test_no_rule_for_saves_reads_nothing_at_the_gate(
            self, use, tools, bound):
        use(text=None)
        reads = []
        for points in ((), ("all_writes",)):
            controller = bound(tools(_save_controller("PRD", "100")))
            await self._call("sap_send_key", {"key": "F11"}, points=points)
            reads.append(controller.save_target.call_count)

        # The body's own reads only: the gate adds none.
        assert reads[0] == reads[1] > 0


@modern_only
class TestTheTwoRounds:
    @pytest.mark.parametrize("tool,args", POPUP_CALLS + SAVE_CALLS,
                             ids=POPUP_IDS + SAVE_IDS)
    async def test_ask_user_the_launch_approval_does_not_answer(
            self, use, tools, real_threshold, tool, args):
        """A yes that comes at once, under the launch option, on a system
        whose rule says ask-user: in the rounds as in one call."""
        use(client_approves=["save"])
        popup = tool == "sap_handle_popup" or args.get("button_id") == YES_BUTTON
        controller = tools(_popup_open(_Popups("PRD", "200")) if popup
                           else _save_controller("PRD", "200"))

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args)

        result = done.structured_content
        assert result["status"] == "cancelled"
        assert "confirmed_by_launch" not in result
        assert "confirmed_by_user" not in result
        assert result["error"].endswith(PERSON_ONLY)
        assert controller.session.log == [] if popup else not _sent(controller)

    @pytest.mark.parametrize("tool,args", POPUP_CALLS + SAVE_CALLS,
                             ids=POPUP_IDS + SAVE_IDS)
    async def test_ask_the_launch_approval_answers(
            self, use, tools, real_threshold, tool, args):
        """The control: on DEV/100 the same answer goes through."""
        use(client_approves=["save"])
        popup = tool == "sap_handle_popup" or args.get("button_id") == YES_BUTTON
        controller = tools(_popup_open(_Popups("DEV", "100")) if popup
                           else _save_controller("DEV", "100"))

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args)

        assert done.structured_content["confirmed_by_launch"] is True
        assert controller.session.log == PRESSED if popup else _sent(controller)

    @pytest.mark.parametrize("tool,args", POPUP_CALLS, ids=POPUP_IDS)
    @pytest.mark.parametrize("text,now", [
        (RULES, ("PRD", "200", "TESTUSER")),       # to one that says ask-user
        (RULES, ("DEV", "200", "TESTUSER")),       # another client, by default
        (NO_DEFAULT, ("QAS", "100", "TESTUSER")),  # to one that says ask too
    ], ids=["to ask-user", "another client", "to ask"])
    async def test_a_yes_counts_for_the_system_it_was_given_on(
            self, use, tools, real_threshold, frozen_clock, caplog,
            tool, args, text, now):
        """Asked on DEV/100. When the yes arrives, two seconds later, the
        session reports another system, with the same popup open. The
        answer round looks the rule up for that system, and under it a
        person's yes would press: but the yes was not given for it."""
        use(text)
        controller = tools(_popup_open(_Popups("DEV", "100")))
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        def move():
            info = controller.session.Info
            info.SystemName, info.Client, info.User = now
            frozen_clock.advance(2.0)

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args, between=move)

        result = done.structured_content
        assert (result["status"], result["action"]) == ("cancelled", "changed")
        assert "confirmed_by_user" not in result
        assert controller.session.log == []
        assert _confirmations(caplog) == [("save", tool, "changed")]

    @pytest.mark.parametrize("tool,args", POPUP_CALLS, ids=POPUP_IDS)
    @pytest.mark.parametrize("now,said", [
        (("PRD", "100", "TESTUSER"), POPUP_DENIED),   # to one that says deny
        (("DEV", "100", ""), NO_SYSTEM),              # logged off
    ], ids=["to deny", "logged off"])
    async def test_and_the_rule_of_the_answer_round_is_applied_first(
            self, use, tools, real_threshold, frozen_clock, tool, args, now, said):
        use()
        controller = tools(_popup_open(_Popups("DEV", "100")))

        def move():
            info = controller.session.Info
            info.SystemName, info.Client, info.User = now
            frozen_clock.advance(2.0)

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args, between=move)

        assert done.is_error and said in _text(done)
        assert controller.session.log == []

    @pytest.mark.parametrize("tool,args", POPUP_CALLS, ids=POPUP_IDS)
    async def test_on_the_same_system_a_persons_yes_presses(
            self, use, tools, real_threshold, frozen_clock, tool, args):
        """The control: nothing moved, so the answer counts."""
        use()
        controller = tools(_popup_open(_Popups("PRD", "200")))

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args,
                                    between=lambda: frozen_clock.advance(2.0))

        assert done.structured_content["confirmed_by_user"] is True
        assert controller.session.log == PRESSED

    @pytest.mark.parametrize("tool,args", SAVE_CALLS, ids=SAVE_IDS)
    async def test_a_save_asked_on_one_system_is_not_sent_on_another(
            self, use, tools, real_threshold, frozen_clock, tool, args):
        use()
        controller = tools(_save_controller("DEV", "100"))

        def move():
            controller.save_target.return_value = _target("PRD", "200")
            frozen_clock.advance(2.0)

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args, between=move)

        result = done.structured_content
        assert (result["status"], result["action"]) == ("cancelled", "changed")
        assert not _sent(controller)

    @pytest.mark.parametrize("text", [None, '{"default": {"save": "ask"}}'])
    @pytest.mark.parametrize("tool,args", POPUP_CALLS, ids=POPUP_IDS)
    async def test_without_such_a_rule_a_yes_for_another_system_does_not_count(
            self, use, tools, real_threshold, frozen_clock, text, tool, args):
        """The question round named PRD/100; the answer round finds QAS. As
        for the Save key, the yes was not given for that one."""
        use(text)
        controller = tools(_popup_open(_Popups("PRD", "100")))

        def move():
            controller.session.Info.SystemName = "QAS"
            frozen_clock.advance(2.0)

        async with Client(server.mcp, elicitation_handler=_accept) as client:
            _, done = await _rounds(client.session, tool, args, between=move)

        result = done.structured_content
        assert (result["status"], result["action"]) == ("cancelled", "changed")
        assert "confirmed_by_user" not in result
        assert controller.session.log == []
