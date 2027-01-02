"""``"save": "allow"``: a SAP system on which a save is sent without the save
question.

What has to hold:

- Only the user's own ``systems.json`` can say it, in an entry with system and
  client. In the machine-wide file ``allow`` says that this file sets no limit
  there; it opens nothing.
- The stricter of the two files still counts, and over HTTP or with
  ``--code-mode`` it counts as ``ask``.
- Only the question is left out. What refuses a save for another reason still
  does, and the screen, the popup and the system are read again right before
  the save.
- Nothing reads as if a person, or a launching program, had approved the save:
  not the result, not the audit log.
- The assistant is told that nobody is asked, and never how to set it.

The tables of expected verdicts are written out by hand.
"""

from __future__ import annotations

import asyncio
import json
import logging
import sys
from types import SimpleNamespace

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult
from fastmcp.client.transports import StdioTransport

from mcp_sap_gui import confirmation, prompts, server
from mcp_sap_gui.policy import PolicyError
from mcp_sap_gui.session_manager import SessionManager
from mcp_sap_gui.systems import MACHINE, USER, parse_systems_file
from tests.stdio_launcher import server_args
from tests.test_popup_save_gate import SAVE_BUTTON, SAVE_FIRST, UNREAD, _open
from tests.test_save_per_system import (
    PRESSED,
    YES_BUTTON,
    _Ctx,
    _Popups,
    _save_controller,
    _sent,
    _target,
)

ALLOW = '{"systems": {"DEV/100": {"save": "allow"}}}'
# The save question of SAP GUI 8.10 as the server sees it: buttons, no text.
UNREAD_SAVE = {**UNREAD, "buttons": SAVE_FIRST["buttons"]}
MACHINE_PATH = r"C:\Program Files\corp\sap-rules.json"


def _parse(text, kind):
    return parse_systems_file(
        text.encode("utf-8"),
        "systems.json" if kind == USER else MACHINE_PATH,
        server._normalize_transaction_code, kind=kind)


@pytest.fixture
def use(monkeypatch):
    """Put a configuration in force, as a start over stdio makes it."""
    def _use(user=ALLOW, machine=None, **settings):
        settings.setdefault("save_allow_counts", True)
        cfg = server.ServerConfig(
            user_rules=None if user is None else _parse(user, USER),
            machine_rules=None if machine is None else _parse(machine, MACHINE),
            **settings)
        monkeypatch.setattr(server, "config", cfg)
        return cfg
    return _use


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


@pytest.fixture
def audit(caplog):
    """The confirmation lines of the audit log, without their time."""
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

    def lines():
        found = []
        for record in caplog.records:
            if record.name != "mcp_sap_gui.audit":
                continue
            line = json.loads(record.getMessage())
            if line.pop("event") == "confirmation":
                assert line.pop("ts")
                found.append(line)
        return found
    return lines


def _nobody_approved(result) -> bool:
    return (result.get("save_question") == "not_asked"
            and not any(key.startswith("confirmed_by") for key in result))


SAVES = [
    ("sap_send_key", lambda ctx: server.sap_send_key("F11", ctx)),
    ("sap_send_key", lambda ctx: server.sap_send_key("Save", ctx)),
    ("sap_press_button", lambda ctx: server.sap_press_button(SAVE_BUTTON, ctx)),
]
SAVE_IDS = ["F11", "Save", "the Save button"]
SAVE_CALLS = [
    ("sap_send_key", {"key": "F11"}),
    ("sap_press_button", {"button_id": SAVE_BUTTON}),
]
CONFIRM = {"action": "confirm"}
PRESS_YES = {"action": "press", "button_text": "Yes"}
POPUP_ANSWERS = [
    ("sap_handle_popup", lambda ctx: server.sap_handle_popup(ctx, **CONFIRM)),
    ("sap_handle_popup", lambda ctx: server.sap_handle_popup(ctx, **PRESS_YES)),
    ("sap_press_button", lambda ctx: server.sap_press_button(YES_BUTTON, ctx)),
]
POPUP_IDS = ["confirm", "press Yes", "the button by its ID"]


# ===========================================================================
# Where a file may say it
# ===========================================================================

class TestTheFile:
    @pytest.mark.parametrize("text,line,place", [
        ('{\n "default": {\n  "save": "allow"}}', 3, "default"),
        ('{"systems": {\n "DEV": {"save": "allow"}}}', 2, "DEV"),
    ])
    def test_the_users_file_has_to_name_the_client(self, text, line, place):
        with pytest.raises(PolicyError) as refused:
            _parse(text, USER)

        assert f"line {line}" in str(refused.value)
        assert ('"save": "allow" is accepted only in an entry for one client of '
                'one system, such as "DEV/100", not in '
                f'"{place}"') in str(refused.value)

    @pytest.mark.parametrize("text,values", [
        ('{"default": {"save": "always"}}', "deny, ask-user, ask"),
        ('{"systems": {"DEV": {"save": "always"}}}', "deny, ask-user, ask"),
        ('{"systems": {"DEV/100": {"save": "always"}}}',
         "deny, ask-user, ask, allow"),
    ])
    def test_a_wrong_value_gets_the_values_of_that_place(self, text, values):
        with pytest.raises(PolicyError) as refused:
            _parse(text, USER)

        assert str(refused.value).endswith(f"The values are: {values}")

    @pytest.mark.parametrize("text", [
        '{"default": {"save": "allow"}}',
        '{"systems": {"DEV": {"save": "allow"}}}',
        '{"systems": {"DEV/100": {"save": "allow"}}}',
    ])
    def test_the_machine_wide_file_takes_it_in_every_entry(self, text):
        assert _parse(text, MACHINE).rule_for("DEV", "100").save == "allow"


# ===========================================================================
# The rule
# ===========================================================================

def _entry(value):
    return (None if value is None
            else '{"systems": {"DEV/100": {"save": "%s"}}}' % value)


# The machine-wide value, the user's value -> the rule, whose it is.
# Without a question only where the user's file says allow and the
# machine-wide file sets no limit.
PAIRS = [
    (None, None, "ask", ""),
    (None, "allow", "allow", USER),
    (None, "ask", "ask", ""),
    (None, "ask-user", "ask-user", USER),
    (None, "deny", "deny", USER),
    ("allow", None, "ask", ""),
    ("allow", "allow", "allow", USER),
    ("allow", "ask", "ask", ""),
    ("allow", "ask-user", "ask-user", USER),
    ("allow", "deny", "deny", USER),
    ("ask", None, "ask", ""),
    ("ask", "allow", "ask", MACHINE),
    ("ask", "ask", "ask", ""),
    ("ask", "ask-user", "ask-user", USER),
    ("ask", "deny", "deny", USER),
    ("ask-user", None, "ask-user", MACHINE),
    ("ask-user", "allow", "ask-user", MACHINE),
    ("ask-user", "ask", "ask-user", MACHINE),
    ("ask-user", "ask-user", "ask-user", MACHINE),
    ("ask-user", "deny", "deny", USER),
    ("deny", None, "deny", MACHINE),
    ("deny", "allow", "deny", MACHINE),
    ("deny", "ask", "deny", MACHINE),
    ("deny", "ask-user", "deny", MACHINE),
    ("deny", "deny", "deny", MACHINE),
]


class TestTheRule:
    def test_the_table_has_every_pair(self):
        machine = [None, "allow", "ask", "ask-user", "deny"]
        user = [None, "allow", "ask", "ask-user", "deny"]
        assert [(m, u) for m, u, _, _ in PAIRS] == [
            (m, u) for m in machine for u in user]

    @pytest.mark.parametrize("machine,user,mode,layer", PAIRS)
    def test_the_two_files_together(self, use, machine, user, mode, layer):
        use(_entry(user), _entry(machine))

        rule = server._save_rule(("DEV", "100"))

        assert (rule.mode, rule.layer) == (mode, layer)
        assert server._needs_no_question(rule) is (mode == "allow")

    @pytest.mark.parametrize("machine,user,mode,layer", PAIRS)
    def test_where_it_does_not_count_it_is_an_ask(
            self, use, machine, user, mode, layer):
        """Over HTTP and with --code-mode. Every other rule is as it was."""
        use(_entry(user), _entry(machine), save_allow_counts=False)

        rule = server._save_rule(("DEV", "100"))

        assert rule.mode == ("ask" if mode == "allow" else mode)
        assert rule.allow_set_aside is (mode == "allow")
        assert server._needs_no_question(rule) is False

    def test_it_does_not_count_unless_the_start_says_so(self):
        cfg = server.ServerConfig(user_rules=_parse(ALLOW, USER))

        assert cfg.save_allow_counts is False

    @pytest.mark.parametrize("system", [
        ("DEV", "200"), ("QAS", "100"), ("PRD", "100")])
    def test_no_other_system_is_meant(self, use, system):
        use()

        assert server._save_rule(system).mode == "ask"

    def test_an_exception_to_the_machine_wide_default(self, use):
        """Why the machine-wide file needs the value: a key it leaves out
        falls through to its default."""
        use(ALLOW, '{"default": {"save": "deny"},'
                   ' "systems": {"DEV/100": {"save": "allow"}}}')

        assert server._save_rule(("DEV", "100")).mode == "allow"
        assert server._save_rule(("DEV", "200")).mode == "deny"

        use(None, '{"default": {"save": "deny"},'
                  ' "systems": {"DEV/100": {"save": "allow"}}}')
        assert server._save_rule(("DEV", "100")).mode == "ask"

    def test_the_most_specific_entry_of_the_users_file_counts(self, use):
        use('{"default": {"save": "deny"},'
            ' "systems": {"DEV": {"save": "ask-user"},'
            ' "DEV/100": {"save": "allow"}}}')

        assert server._save_rule(("DEV", "100")).mode == "allow"
        assert server._save_rule(("DEV", "200")).mode == "ask-user"
        assert server._save_rule(("QAS", "100")).mode == "deny"

    @pytest.mark.parametrize("user,machine,by_system", [
        (ALLOW, None, True),
        (None, ALLOW, False),
        (None, '{"default": {"save": "allow"}}', False),
        (_entry("ask"), '{"default": {"save": "allow"}}', False),
    ])
    def test_a_machine_wide_allow_alone_changes_nothing(
            self, use, user, machine, by_system):
        cfg = use(user, machine)

        assert cfg.save_by_system is by_system
        if not by_system:
            assert server._save_rule(None) == server._SaveRule()

    @pytest.mark.parametrize("mode,layer", [
        ("allow", ""), ("allow", MACHINE), ("ask", USER), ("ask-user", USER),
        ("deny", USER)])
    def test_the_check_wants_the_users_file(self, mode, layer):
        """The second line of defence: a rule that says allow and is not
        from the user's file sends nothing unasked."""
        rule = server._SaveRule(mode, "DEV/100", "DEV/100", layer)

        assert server._needs_no_question(rule) is False


# ===========================================================================
# F11 and the Save button
# ===========================================================================

class TestASave:
    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_it_is_sent_and_nobody_is_asked(self, use, tools, audit, tool, call):
        use()
        controller = tools(_save_controller("DEV", "100"))
        ctx = _Ctx("decline")

        result = asyncio.run(call(ctx))

        assert ctx.prompts == [] and _sent(controller)
        assert result["status"] == "ok" and _nobody_approved(result)
        assert audit() == [{
            "point": "save", "tool": tool, "outcome": "allowed_by_rule",
            "approved_by": "systems.json", "system": "DEV/100",
            "transaction": "SU3", "program": "SAPLSUU5", "screen_number": "100",
        }]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_the_log_line_comes_before_the_save(
            self, use, tools, audit, tool, call):
        """A crash while the save runs does not lose it."""
        use()
        controller = tools(_save_controller("DEV", "100"))
        seen = []

        def send(*args):
            seen.append([line["outcome"] for line in audit()])
            return {"status": "ok"}

        controller.send_vkey.side_effect = send
        controller.press_button.side_effect = send

        asyncio.run(call(_Ctx()))

        assert seen == [["allowed_by_rule"]]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    @pytest.mark.parametrize("settings", [
        dict(user=None),
        dict(user=ALLOW, save_allow_counts=False),
        dict(user=None, machine=ALLOW),
        dict(user=ALLOW, machine='{"default": {"save": "ask"}}'),
        dict(user=ALLOW, machine='{"default": {"save": "ask-user"}}'),
    ], ids=["no file", "over HTTP or in code mode", "the machine-wide file alone",
            "machine-wide ask", "machine-wide ask-user"])
    def test_everywhere_else_a_no_still_stops_it(
            self, use, tools, audit, settings, tool, call):
        use(**settings)
        controller = tools(_save_controller("DEV", "100"))
        ctx = _Ctx("decline")

        result = asyncio.run(call(ctx))

        assert len(ctx.prompts) == 1 and not _sent(controller)
        assert result["status"] == "cancelled"
        assert "save_question" not in result
        assert [line["outcome"] for line in audit()] == ["declined"]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_a_machine_wide_deny_refuses_it(self, use, tools, tool, call):
        use(ALLOW, '{"default": {"save": "deny"}}')
        controller = tools(_save_controller("DEV", "100"))

        with pytest.raises(ValueError, match="a save is refused on DEV/100"):
            asyncio.run(call(_Ctx()))

        assert not _sent(controller)

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    @pytest.mark.parametrize("now", [
        _target("PRD", "100"), _target("DEV", "200"),
        {**_target("DEV", "100"), "active_window": "wnd[1]"},
        {**_target("DEV", "100"), "transaction": "SM30"},
    ], ids=["another system", "another client", "a popup", "another screen"])
    def test_a_screen_that_changed_gets_no_save(
            self, use, tools, audit, now, tool, call):
        use()
        controller = tools(_save_controller("DEV", "100"))
        controller.save_target.side_effect = [_target("DEV", "100"), now]

        result = asyncio.run(call(_Ctx()))

        assert not _sent(controller)
        assert (result["status"], result["action"]) == ("cancelled", "changed")
        assert "save_question" not in result
        # Nobody approved it, so no text says so.
        assert "approved" not in json.dumps(result)
        assert result["reason"] == (
            "The SAP screen changed while it was being checked")
        assert [line["outcome"] for line in audit()] == [
            "allowed_by_rule", "changed"]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_a_session_that_is_not_logged_on_saves_nothing(
            self, use, tools, audit, tool, call):
        """It reports a client that the logon does not lead to."""
        use()
        controller = tools(_save_controller("DEV", "100", user=""))
        ctx = _Ctx()

        with pytest.raises(ValueError, match="this session reports no"):
            asyncio.run(call(ctx))

        assert ctx.prompts == [] and not _sent(controller) and audit() == []

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_read_only_mode_refuses_it(self, use, tools, audit, tool, call):
        use(read_only=True)
        controller = tools(_save_controller("DEV", "100"))

        with pytest.raises(Exception, match="read-only"):
            asyncio.run(call(_Ctx()))

        assert not _sent(controller) and audit() == []

    def test_a_key_the_screen_does_not_take_is_not_logged_as_a_save(
            self, use, tools, audit):
        use()
        controller = tools(_save_controller("DEV", "100"))
        controller.check_vkey.return_value = {"error": "not active"}

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result == {"error": "not active"} and audit() == []

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_the_launch_option_approves_nothing_there(
            self, use, tools, audit, tool, call):
        use(client_approves=["save"])
        controller = tools(_save_controller("DEV", "100"))
        ctx = _Ctx()

        result = asyncio.run(call(ctx))

        assert ctx.prompts == [] and _sent(controller)
        assert _nobody_approved(result)
        assert [line["approved_by"] for line in audit()] == ["systems.json"]


# ===========================================================================
# A popup answer that may save
# ===========================================================================

class TestAPopupAnswer:
    @pytest.mark.parametrize("tool,call", POPUP_ANSWERS, ids=POPUP_IDS)
    @pytest.mark.parametrize("popup,unread", [
        (SAVE_FIRST, False), (UNREAD_SAVE, True)],
        ids=["a save question", "a question the server cannot read"])
    def test_it_is_pressed_and_nobody_is_asked(
            self, use, tools, audit, popup, unread, tool, call):
        use()
        controller = tools(_Popups("DEV", "100"))
        _open(controller, popup)
        ctx = _Ctx("decline")

        result = asyncio.run(call(ctx))

        assert ctx.prompts == [] and controller.session.log == PRESSED
        assert _nobody_approved(result)
        [line] = audit()
        assert line.pop("unread_question", False) is unread
        assert line == {
            "point": "save", "tool": tool, "outcome": "allowed_by_rule",
            "approved_by": "systems.json", "system": "DEV/100",
            "transaction": "SU3", "program": "SAPLSUU5", "screen_number": "100",
        }

    @pytest.mark.parametrize("tool,call", POPUP_ANSWERS, ids=POPUP_IDS)
    @pytest.mark.parametrize("popup", [SAVE_FIRST, UNREAD_SAVE],
                             ids=["a save question", "unread"])
    def test_on_another_system_a_no_still_stops_it(
            self, use, tools, popup, tool, call):
        use()
        controller = tools(_Popups("DEV", "200"))
        _open(controller, popup)
        ctx = _Ctx("decline")

        result = asyncio.run(call(ctx))

        assert len(ctx.prompts) == 1 and controller.session.log == []
        assert result["status"] == "cancelled" and "save_question" not in result

    @pytest.mark.parametrize("tool,call", POPUP_ANSWERS, ids=POPUP_IDS)
    def test_a_session_that_moved_gets_no_press(
            self, use, tools, audit, tool, call):
        """The rule was looked up for DEV/100: the press goes nowhere else."""
        use()
        controller = tools(_Popups("DEV", "100"))
        _open(controller, SAVE_FIRST)
        read = controller.session_system

        def then_move():
            system = read()
            controller.session.Info.SystemName = "PRD"
            return system

        controller.session_system = then_move

        result = asyncio.run(call(_Ctx()))

        assert "another SAP system now" in result["error"]
        assert controller.session.log == [] and "save_question" not in result
        assert [line["outcome"] for line in audit()] == [
            "allowed_by_rule", "changed"]

    @pytest.mark.parametrize("tool,call", POPUP_ANSWERS, ids=POPUP_IDS)
    def test_a_popup_that_changed_gets_no_press(
            self, use, tools, audit, tool, call):
        use()
        controller = tools(_Popups("DEV", "100"))
        _open(controller, SAVE_FIRST)
        controller.popup_changed = lambda popup: "The popup changed."

        result = asyncio.run(call(_Ctx()))

        assert result["error"] == "The popup changed."
        assert controller.session.log == [] and "save_question" not in result
        assert [line["outcome"] for line in audit()] == [
            "allowed_by_rule", "changed"]

    def test_auto_still_only_reads_a_question_it_cannot_read(
            self, use, tools, audit):
        use()
        controller = tools(_Popups("DEV", "100"))
        _open(controller, UNREAD)

        asyncio.run(server.sap_handle_popup(_Ctx(), action="auto"))

        assert controller.session.log == [] and audit() == []

    def test_confirm_still_never_falls_back_to_enter(self, use, tools, audit):
        use()
        controller = tools(_Popups("DEV", "100"))
        _open(controller, {**UNREAD, "buttons": [
            {"id": "wnd[1]/usr/btnA", "text": "Left", "tooltip": ""},
            {"id": "wnd[1]/usr/btnB", "text": "Right", "tooltip": ""}]})

        asyncio.run(server.sap_handle_popup(_Ctx(), action="confirm"))

        assert controller.session.log == [] and audit() == []

    def test_an_answer_that_saves_nothing_is_no_save(self, use, tools, audit):
        use()
        controller = tools(_Popups("DEV", "100"))
        _open(controller, SAVE_FIRST)

        result = asyncio.run(server.sap_handle_popup(_Ctx(), action="cancel"))

        assert controller.session.log == ["press wnd[1]/usr/btnSPOP-OPTION_CAN"]
        assert "save_question" not in result and audit() == []


# ===========================================================================
# Through a client, with and without a confirmation point
# ===========================================================================

@pytest.fixture
def bound(monkeypatch):
    """*controller* is the session bound to the chat, as the gate finds it."""
    def _bound(controller):
        monkeypatch.setattr(SessionManager, "get_existing",
                            lambda self, key: SimpleNamespace(controller=controller))
        return controller
    return _bound


class TestThroughAClient:
    @pytest.mark.parametrize("tool,args", SAVE_CALLS)
    async def test_a_client_that_shows_no_questions_can_save(
            self, use, tools, tool, args):
        use()
        controller = tools(_save_controller("DEV", "100"))

        async with Client(server.mcp) as client:
            result = await client.call_tool(tool, args)

        assert _sent(controller) and _nobody_approved(result.structured_content)

    @pytest.mark.parametrize("tool,args", SAVE_CALLS)
    async def test_and_not_on_another_system(self, use, tools, tool, args):
        use()
        controller = tools(_save_controller("DEV", "200"))

        async with Client(server.mcp) as client:
            result = await client.call_tool(tool, args, raise_on_error=False)

        assert result.is_error and not _sent(controller)

    @pytest.mark.parametrize("answer", ["accept", "decline"])
    @pytest.mark.parametrize("tool,args", SAVE_CALLS)
    async def test_a_confirmation_point_still_asks(
            self, use, tools, bound, tool, args, answer):
        """The rule takes the save question away, not the point the user
        switched on. The yes was given to the point: the save does not read
        as approved by a person."""
        use()
        controller = bound(tools(_save_controller("DEV", "100")))
        controller.covered_refusal_for.return_value = None
        asked = []

        async def handler(message, response_type, params, context):
            asked.append(message)
            if answer == "decline":
                return ElicitResult(action="decline")
            return ElicitResult(action="accept", content=response_type(value=True))

        async with Client(server.mcp, elicitation_handler=handler) as client:
            await client.call_tool("sap_set_confirmation_points",
                                   {"points": ["all_writes"]})
            result = await client.call_tool(tool, args, raise_on_error=False)

        assert len(asked) == 1 and "all_writes" in asked[0]
        assert _sent(controller) is (answer == "accept")
        if answer == "accept":
            assert _nobody_approved(result.structured_content)
        else:
            assert result.is_error


# ===========================================================================
# What the assistant is told
# ===========================================================================

class TestWhatTheAssistantIsTold:
    def test_the_rule_in_a_result_says_that_nobody_is_asked(self, use):
        use()

        assert server._rules_in_force(("DEV", "100"))["save"] == {
            "rule": "allow", "set_by": "systems.json", "entry": "DEV/100",
            "note": (
                "A save (F11, the Save button, a popup answer that may save) "
                "is sent on DEV/100 without a question: the server asks "
                "nobody. Save only what the user asked for, and where that is "
                "not clear, ask in the chat first."),
        }
        assert server._rules_in_force(("DEV", "200"))["save"] == {
            "rule": "ask", "set_by": "built-in"}

    def test_where_it_does_not_count_it_says_ask_and_no_more(self, use):
        use(save_allow_counts=False)

        assert server._rules_in_force(("DEV", "100"))["save"] == {
            "rule": "ask", "set_by": "systems.json", "entry": "DEV/100"}

    @pytest.mark.parametrize("system,refused_here", [
        (("DEV", "100"), False), (("DEV", "200"), True)])
    def test_a_client_without_dialogs_is_not_told_that_a_save_is_refused(
            self, use, monkeypatch, system, refused_here):
        use()
        monkeypatch.setattr(server, "client_declared_dialogs", lambda ctx: False)

        note = server._dialog_notice(
            None, {"rules": server._rules_in_force(system)})["client_dialogs_note"]

        said = "popup answer that may save) will be refused here" in note
        assert said is refused_here
        assert ("A save on DEV/100 needs no question" in note) is not refused_here
        assert "at a confirmation point" in note and "Tell the user now." in note

    @pytest.mark.parametrize("rules", [{}, {"rules": {"system": None, "note": "x"}}])
    def test_without_a_rule_the_note_is_as_before(self, monkeypatch, rules):
        monkeypatch.setattr(server, "client_declared_dialogs", lambda ctx: False)

        note = server._dialog_notice(None, rules)["client_dialogs_note"]

        assert "A save (F11, the Save button, a popup answer that may save) " \
               "will be refused here" in note

    async def test_no_text_tells_how_to_set_it(self, use):
        """An assistant that hits a refused save must not suggest the entry,
        nor write it: no instruction, description, guide, refusal or note
        says how."""
        use()
        texts = [server.mcp.instructions or "", server._SAP_GUI_GUIDE,
                 json.dumps(server._rules_in_force(("DEV", "100"))),
                 server.SAVE_BY_RULE_NOTE,
                 prompts.render_transaction_guide("SM30")]
        for remedy in (confirmation.REMEDY_SAVE, confirmation.REMEDY_POPUP,
                       confirmation.REMEDY_POINT, confirmation.REMEDY_RELAX,
                       confirmation.REMEDY_ATTACH):
            texts += [confirmation.cannot_show_note(remedy),
                      confirmation.fast_yes_note(5.0, remedy),
                      confirmation.no_dialog_note(-1.0, remedy)]
        async with Client(server.mcp) as client:
            texts += [tool.description or "" for tool in await client.list_tools()]
        for text in texts:
            flat = " ".join(text.split())
            assert '"save": "allow"' not in flat
            assert "`allow`" not in flat and "--no-save" not in flat


# ===========================================================================
# --show-policy and the start
# ===========================================================================

class TestTheReport:
    @pytest.mark.parametrize("settings,said", [
        (dict(), 'On DEV/100, a save is sent without a question ("allow", set '
                 'by systems.json, entry "DEV/100").'),
        (dict(save_allow_counts=False),
         'On DEV/100, a save is asked about ("ask", set by systems.json, entry '
         '"DEV/100"; "allow" does not count over HTTP or with --code-mode).'),
        (dict(machine='{"default": {"save": "ask"}}'),
         'On DEV/100, a save is asked about ("ask", set by the machine-wide '
         'rules file, entry "default").'),
        (dict(user=None, machine=ALLOW),
         'On DEV/100, a save is asked about ("ask", no rule sets it).'),
    ])
    def test_what_counts_there(self, use, settings, said):
        use(**settings)

        assert said in server._policy_report("DEV/100").splitlines()


def _main(monkeypatch, tmp_path, *argv, audit_log=True):
    """Run main() without a transport; the events of its audit log."""
    path = tmp_path / "audit.jsonl"
    monkeypatch.setattr(server, "config", server.config)
    monkeypatch.setattr(server, "load_dotenv", lambda *a, **k: None)
    monkeypatch.setattr(server.mcp, "run", lambda *a, **k: None)
    monkeypatch.setattr(server.mcp, "add_transform", lambda *a, **k: None)
    monkeypatch.setattr(sys, "argv", [
        "mcp-sap-gui", *(["--audit-log", str(path)] if audit_log else []), *argv])
    audit_logger = logging.getLogger("mcp_sap_gui.audit")
    before = list(audit_logger.handlers)
    try:
        server.main()
    finally:
        for handler in audit_logger.handlers[:]:
            if handler not in before:
                audit_logger.removeHandler(handler)
                handler.close()
    if not audit_log:
        return []
    return [json.loads(line)
            for line in path.read_text(encoding="utf-8").splitlines()]


@pytest.fixture
def user_file(user_appdata):
    folder = user_appdata / "mcp-sap-gui"
    folder.mkdir()
    (folder / "systems.json").write_text(ALLOW, encoding="utf-8")


def _warnings(caplog):
    return [record.getMessage() for record in caplog.records
            if record.levelname == "WARNING"
            and record.name == "mcp_sap_gui.server"]


class TestTheStart:
    def test_it_says_where_no_question_is_asked(
            self, user_file, monkeypatch, tmp_path, caplog):
        events = _main(monkeypatch, tmp_path)

        assert server.config.save_allow_counts is True
        assert server._save_rule(("DEV", "100")).mode == "allow"
        [policy] = [e for e in events if e["event"] == "policy"]
        assert policy["save_without_question"] == ["DEV/100"]
        assert policy["systems_file"]["save_set_in"] == {"DEV/100": "allow"}
        assert _warnings(caplog) == [
            "Rules per system: a save on DEV/100 is sent WITHOUT a question, "
            "from every client that uses this server"]

    def test_without_an_audit_log_it_says_that_too(
            self, user_file, monkeypatch, tmp_path, caplog):
        _main(monkeypatch, tmp_path, audit_log=False)

        [said] = _warnings(caplog)
        assert said.endswith("Without --audit-log no file records these saves")

    @pytest.mark.parametrize("option", [
        ("--transport", "http"), ("--code-mode",)])
    def test_over_http_and_in_code_mode_it_does_not_count(
            self, user_file, monkeypatch, tmp_path, caplog, option):
        """The file is shared by every client of the user, so the start goes
        on; the save is asked about."""
        if option == ("--code-mode",):
            pytest.importorskip("pydantic_monty")
        events = _main(monkeypatch, tmp_path, *option)

        assert server.config.save_allow_counts is False
        assert server._save_rule(("DEV", "100")).mode == "ask"
        [policy] = [e for e in events if e["event"] == "policy"]
        assert policy["save_without_question"] == []
        assert _warnings(caplog) == [
            'Rules per system: "save": "allow" does not count in this run for '
            'DEV/100 ("allow" does not count over HTTP or with --code-mode)']

    @pytest.mark.parametrize("more", [(), ("--transport", "http")])
    def test_in_read_only_mode_it_promises_no_save(
            self, user_file, monkeypatch, tmp_path, caplog, more):
        """Read-only mode refuses the save, so the start must not say that
        one is sent."""
        events = _main(monkeypatch, tmp_path, "--read-only", *more)

        [policy] = [e for e in events if e["event"] == "policy"]
        assert policy["save_without_question"] == []
        assert _warnings(caplog) == [
            'Rules per system: "save": "allow" does not count in this run for '
            "DEV/100 (read-only mode refuses every save)"]

    def test_a_stricter_machine_wide_rule_is_said(
            self, user_file, machine_file, monkeypatch, tmp_path, caplog):
        machine_file('{"default": {"save": "ask"}}')
        events = _main(monkeypatch, tmp_path)

        [policy] = [e for e in events if e["event"] == "policy"]
        assert policy["save_without_question"] == []
        assert _warnings(caplog) == [
            'Rules per system: "save": "allow" does not count in this run for '
            "DEV/100 (the machine-wide rules are stricter there)"]

    def test_without_such_an_entry_nothing_is_said(
            self, user_appdata, machine_file, monkeypatch, tmp_path, caplog):
        machine_file(ALLOW)
        events = _main(monkeypatch, tmp_path)

        [policy] = [e for e in events if e["event"] == "policy"]
        assert "save_without_question" not in policy
        assert _warnings(caplog) == []

    async def test_in_a_running_server(self, tmp_path):
        """The process a client starts: there the server module is
        ``__main__`` (tests/test_stdio_gate.py)."""
        folder = tmp_path / "appdata" / "mcp-sap-gui"
        folder.mkdir(parents=True)
        (folder / "systems.json").write_text(ALLOW, encoding="utf-8")
        path = tmp_path / "audit.jsonl"
        transport = StdioTransport(
            command=sys.executable,
            args=server_args(tmp_path / "appdata", "--audit-log", str(path)),
            env={"MCP_SAP_GUI_POLICY_FILE": ""})

        async with Client(transport, init_timeout=30) as client:
            assert await client.list_tools()

        events = [json.loads(line)
                  for line in path.read_text(encoding="utf-8").splitlines()]
        [policy] = [e for e in events if e.get("event") == "policy"]
        assert policy["save_without_question"] == ["DEV/100"]
