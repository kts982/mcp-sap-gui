"""Which transactions may start, by SAP system (``systems.json``).

The user's own ``systems.json`` can set ``transactions`` for a system. What
is tested here, from the accepted format:

- The rule is looked up by the system ID and the client the session reports
  at the time of the call: ``DEV/100``, then ``DEV``, then ``default``.
- Without a launch option that names the general policy, a system's
  ``transactions`` stands in for the general policy on that system, as one
  unit. Where no entry sets it, the general policy counts as before.
- With ``--policy-preset``, ``--policy-file`` or ``MCP_SAP_GUI_POLICY_FILE``
  a transaction has to pass that policy on every system as well: a launch
  option is never loosened by a file.
- ``--allowed-transactions`` counts on every system.
- A session that reports no system ID and client is refused, never read as
  "no entry matches".
- The check and the action run in one call on the COM thread.
- A file that sets ``attach`` stops the start until that key is enforced,
  and so does ``default`` with ``transactions`` beside a per-user
  ``policy.json``. ``save`` is enforced: tests/test_save_per_system.py.

The tables of expected verdicts below are written out by hand; nothing in
them is computed by the server.
"""

import json
import subprocess
import sys
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult
from fastmcp.client.transports import StdioTransport
from fastmcp.exceptions import ToolError

import mcp_sap_gui.server as srv_mod
from mcp_sap_gui import policy
from mcp_sap_gui.models import SAPGUINotConnectedError
from mcp_sap_gui.policy import PolicyError, load_policy
from mcp_sap_gui.session_manager import SessionManager
from mcp_sap_gui.systems import (
    USER,
    load_user_systems_file,
    parse_systems_file,
)
from tests.stdio_launcher import server_args

OKCD = "wnd[0]/tbar[0]/okcd"

RULES = """{
  "systems": {
    "DEV/100": {"transactions": "open"},
    "DEV":     {"transactions": {"preset": "strict", "allow": ["MM03"]}},
    "QAS/200": {"transactions": {"block": ["MM0*"], "allow": ["SE38", "EX"]}}
  }
}"""

CODES = ["SE38", "MM03", "VA01", "SU01", "EX", "/SCWM/MON"]

# The built-in preset "default": development and basis codes and the session
# commands are blocked, the rest starts.
GENERAL = {"SE38": False, "MM03": True, "VA01": True, "SU01": False,
           "EX": False, "/SCWM/MON": True}

# What RULES says for the systems it names: the entry that counts, and what
# that entry permits on its own.
#   DEV/100  "open": every transaction, no session command.
#   DEV      "strict" with MM03: nothing but MM03. It counts for every other
#            client of DEV.
#   QAS/200  the preset "default" with MM0* blocked; SE38 and the session
#            command EX are named in its allow list, and allow wins.
BY_SYSTEM = {
    ("DEV", "100"): ("DEV/100", {"SE38": True, "MM03": True, "VA01": True,
                                 "SU01": True, "EX": False, "/SCWM/MON": True}),
    ("DEV", "200"): ("DEV", {"SE38": False, "MM03": True, "VA01": False,
                             "SU01": False, "EX": False, "/SCWM/MON": False}),
    ("DEV", "000"): ("DEV", {"SE38": False, "MM03": True, "VA01": False,
                             "SU01": False, "EX": False, "/SCWM/MON": False}),
    ("QAS", "200"): ("QAS/200", {"SE38": True, "MM03": False, "VA01": True,
                                 "SU01": False, "EX": True, "/SCWM/MON": True}),
}
# Systems RULES sets no "transactions" for: another client of QAS (there is
# no entry for QAS alone and no "default"), and a system it does not name.
NOT_NAMED = [("QAS", "100"), ("PRD", "100")]

# A general policy named by a launch option: "strict" with two codes allowed.
LAUNCH = {"SE38": True, "MM03": True, "VA01": False, "SU01": False,
          "EX": False, "/SCWM/MON": False}


def _rules(text=RULES):
    return parse_systems_file(
        text.encode("utf-8"), "systems.json",
        srv_mod._normalize_transaction_code, kind=USER)


def _config(text=RULES, **settings):
    return srv_mod.ServerConfig(user_rules=_rules(text), **settings)


def _launch_config(text=RULES, **settings):
    return _config(
        text, blocked_transactions=["*"], allowed_exceptions=["MM03", "SE38"],
        policy_preset="strict", policy_from_launch=True, **settings)


@pytest.fixture
def srv():
    original = srv_mod.config
    # A test with an in-memory client gets the manager of that client's
    # lifespan instead; this one is for the tests that call a tool directly.
    manager = srv_mod._session_mgr = SessionManager()
    srv_mod.config = _config()
    yield srv_mod
    manager.shutdown()
    srv_mod.config = original


def _layer(srv, code, system):
    refusal = srv._transaction_refusal(code, system)
    return None if refusal is None else refusal.layer


# ===========================================================================
# The verdict
# ===========================================================================

class TestWithoutALaunchOption:
    """The system's own "transactions" stands in for the general policy."""

    @pytest.mark.parametrize("system", list(BY_SYSTEM))
    @pytest.mark.parametrize("code", CODES)
    def test_a_named_system_follows_its_entry(self, srv, system, code):
        entry, permits = BY_SYSTEM[system]

        refusal = srv._transaction_refusal(code, system)

        if permits[code]:
            assert refusal is None
        else:
            assert refusal.layer == "system"
            assert refusal.rule.set_in["transactions"] == entry
        assert srv._is_transaction_allowed(code, system) == (permits[code], code)
        assert srv._is_transaction_blocked(code, system) is not permits[code]

    @pytest.mark.parametrize("system", NOT_NAMED)
    @pytest.mark.parametrize("code", CODES)
    def test_a_system_without_an_entry_follows_the_general_policy(
            self, srv, system, code):
        assert _layer(srv, code, system) == (None if GENERAL[code] else "general")

    def test_the_table_differs_from_the_general_policy(self):
        # Otherwise the tests above could pass with the general policy alone.
        for system, (_, permits) in BY_SYSTEM.items():
            assert permits != GENERAL, system

    def test_the_trial_system_is_open_and_the_rest_as_before(self, srv):
        """The case the format was made for."""
        srv.config = _config('{"systems": {"DEV/100": {"transactions": "open"}}}')

        assert _layer(srv, "SE38", ("DEV", "100")) is None
        assert _layer(srv, "SU01", ("DEV", "100")) is None
        # Client 000 of the same system is not client 100.
        assert _layer(srv, "SE38", ("DEV", "000")) == "general"
        assert _layer(srv, "SE38", ("PRD", "100")) == "general"
        assert _layer(srv, "MM03", ("PRD", "100")) is None

    def test_the_entry_replaces_the_general_policy_as_a_whole(self, srv):
        """A per-user policy.json that blocks ZHR* and allows SE38 does not
        reach into a system with its own "transactions", in either way."""
        srv.config = _config(
            blocked_transactions=[*policy.PRESETS["default"]["block"], "ZHR*"],
            allowed_exceptions=["SE38"])

        # QAS/200 has its own list: ZHR01 is not on it.
        assert _layer(srv, "ZHR01", ("QAS", "200")) is None
        # DEV (strict) does not get the SE38 of the general policy.
        assert _layer(srv, "SE38", ("DEV", "200")) == "system"
        # A system without an entry has both.
        assert _layer(srv, "ZHR01", ("PRD", "100")) == "general"
        assert _layer(srv, "SE38", ("PRD", "100")) is None

    def test_default_counts_for_every_system_that_is_not_named(self, srv):
        srv.config = _config("""{
          "default": {"transactions": {"preset": "strict", "allow": ["VA03"]}},
          "systems": {"DEV/100": {"transactions": "open"}}
        }""")

        assert _layer(srv, "VA03", ("PRD", "100")) is None
        refusal = srv._transaction_refusal("MM03", ("PRD", "100"))
        assert refusal.layer == "system"
        assert refusal.rule.set_in["transactions"] == "default"
        assert _layer(srv, "MM03", ("DEV", "100")) is None
        # Not merged: the VA03 of "default" is permitted on DEV/100 because
        # "open" permits it, and SE38 because "open" does, not "default".
        assert _layer(srv, "SE38", ("DEV", "100")) is None
        assert _layer(srv, "SE38", ("DEV", "200")) == "system"

    def test_a_session_command_needs_its_name_in_the_entry(self, srv):
        srv.config = _config("""{"systems": {
          "DEV/100": {"transactions": {"preset": "open", "allow": ["*"]}},
          "DEV/200": {"transactions": {"preset": "open", "allow": ["END"]}}
        }}""")

        assert _layer(srv, "EX", ("DEV", "100")) == "system"
        assert _layer(srv, "END", ("DEV", "100")) == "system"
        assert _layer(srv, "END", ("DEV", "200")) is None
        assert _layer(srv, "EX", ("DEV", "200")) == "system"

    def test_the_system_id_is_read_in_capitals(self, srv):
        assert _layer(srv, "SE38", ("dev", "100")) is None
        assert _layer(srv, "SE38", ("dev", "200")) == "system"


class TestWithALaunchOption:
    """A launch option is never loosened by a file: both have to permit."""

    @pytest.mark.parametrize("system", list(BY_SYSTEM))
    @pytest.mark.parametrize("code", CODES)
    def test_a_code_has_to_pass_both(self, srv, system, code):
        srv.config = _launch_config()
        _, permits = BY_SYSTEM[system]

        layer = _layer(srv, code, system)

        if not LAUNCH[code]:
            assert layer == "launch"
        elif not permits[code]:
            assert layer == "system"
        else:
            assert layer is None

    @pytest.mark.parametrize("system", NOT_NAMED)
    @pytest.mark.parametrize("code", CODES)
    def test_a_system_without_an_entry_follows_the_launch_policy(
            self, srv, system, code):
        srv.config = _launch_config()

        assert _layer(srv, code, system) == (None if LAUNCH[code] else "launch")

    def test_open_in_the_file_does_not_open_more_than_the_option(self, srv):
        """--policy-preset abap-dev on the server entry, "open" in the file."""
        abap_dev = load_policy(srv._normalize_transaction_code, preset="abap-dev")
        srv.config = _config(
            blocked_transactions=abap_dev.block,
            allowed_exceptions=abap_dev.allow,
            policy_preset="abap-dev", policy_from_launch=True)

        assert _layer(srv, "SE38", ("DEV", "100")) == "launch"
        assert _layer(srv, "SA38", ("DEV", "100")) is None
        assert _layer(srv, "SE80", ("DEV", "100")) is None
        # And the file still tightens: SA38 is not in the entry for DEV.
        assert _layer(srv, "SA38", ("DEV", "200")) == "system"

    def test_the_file_still_tightens_under_a_loose_option(self, srv):
        """A launch option that names the preset "default" changes nothing
        about a strict entry."""
        srv.config = _config(policy_from_launch=True)

        assert _layer(srv, "VA01", ("DEV", "200")) == "system"
        assert _layer(srv, "MM03", ("DEV", "200")) is None
        assert _layer(srv, "SE38", ("DEV", "100")) == "launch"


class TestTheAllowedTransactionsOption:
    """--allowed-transactions counts on every system, on top of the rest."""

    def test_it_restricts_an_open_system(self, srv):
        srv.config = _config(allowed_transactions=["MM03", "SE38"])

        assert _layer(srv, "SE38", ("DEV", "100")) is None
        assert _layer(srv, "MM03", ("DEV", "100")) is None
        assert _layer(srv, "VA01", ("DEV", "100")) == "allowlist"

    def test_it_does_not_open_what_an_entry_blocks(self, srv):
        srv.config = _config(allowed_transactions=["MM03", "SE38"])

        assert _layer(srv, "SE38", ("DEV", "200")) == "system"
        assert _layer(srv, "MM03", ("QAS", "200")) == "system"
        assert _layer(srv, "SE38", ("PRD", "100")) == "general"
        assert _layer(srv, "MM03", ("PRD", "100")) is None

    def test_an_empty_list_refuses_everything_everywhere(self, srv):
        srv.config = _config(allowed_transactions=[])

        for system in [*BY_SYSTEM, *NOT_NAMED]:
            for code in CODES:
                assert _layer(srv, code, system) is not None, (system, code)


# ===========================================================================
# The system of the session
# ===========================================================================

NOT_A_SYSTEM = [
    None,
    (),
    ("", ""),
    ("DEV", ""),
    ("", "100"),
    ("DEV", "1"),
    ("DEV", "1000"),
    ("DE", "100"),
    ("DEV1", "100"),
    ("1EV", "100"),
    ("DEV", "100", "X"),
    ("DEV",),
    "DEV/100",
    "DEV",
    ("DEV", 100),
    (None, None),
    ("DEV", None),
    ("DEV/100", "100"),
    ("DEV", "100\n"),
    ("DEV\n", "100"),
    (" DEV", "100"),
    ("DЕV", "100"),           # a Cyrillic letter in place of the E
    ("DEV", "١٠٠"),  # Arabic-Indic digits
    ("D*V", "100"),
    ("*", "*"),
    MagicMock(),
    ("default", "100"),
]


class TestASessionWithoutASystem:
    @pytest.mark.parametrize("system", NOT_A_SYSTEM, ids=repr)
    @pytest.mark.parametrize("code", ["MM03", "SE38"])
    def test_nothing_starts(self, srv, system, code):
        """Also MM03, which every entry of the file and the general policy
        permit: without a system there is no entry to go by."""
        with pytest.raises(ValueError, match="reports no system ID and client"):
            srv._transaction_refusal(code, system)
        with pytest.raises(ValueError, match="reports no system ID and client"):
            srv._enforce_transaction_policy(code, system=system)
        with pytest.raises(ValueError, match="reports no system ID and client"):
            srv._check_okcode_bypass(OKCD, f"/n{code}", system=system)
        with pytest.raises(ValueError, match="reports no system ID and client"):
            srv._is_transaction_blocked(code, system)

    def test_a_check_that_is_given_no_system_refuses(self, srv):
        """A call that forgets the system must not fall back to the general
        policy: on DEV the entry is stricter than that."""
        with pytest.raises(ValueError, match="reports no system ID and client"):
            srv._enforce_transaction_policy("MM03")
        with pytest.raises(ValueError, match="reports no system ID and client"):
            srv._check_okcode_bypass(OKCD, "MM03")
        with pytest.raises(ToolError, match="reports no system ID and client"):
            srv.precheck_before_confirmation(
                "sap_execute_transaction", {"tcode": "MM03"})

    def test_the_text(self, srv):
        with pytest.raises(ValueError) as refused:
            srv._enforce_transaction_policy("MM03", system=("", ""))

        assert str(refused.value) == (
            "The transaction policy depends on the SAP system here (rules "
            "per system in systems.json), and this session reports no system "
            "ID and client to look the rule up by (got ('', '')). Nothing "
            "was started. A session that is not logged on has no client yet, "
            "whatever its logon screen shows: log on first.")

    def test_a_long_value_is_cut_in_the_text(self, srv):
        with pytest.raises(ValueError) as refused:
            srv._enforce_transaction_policy("MM03", system=("X" * 500, "100"))

        assert len(str(refused.value)) < 400

    def test_leaving_a_transaction_needs_no_system(self, srv):
        """A bare /n starts nothing, so there is nothing to look up."""
        assert srv._enforce_transaction_policy("/n", system=None) == "/N"
        srv._check_okcode_bypass(OKCD, "/n", system=None)

    def test_a_field_that_is_not_the_command_field_needs_none(self, srv):
        srv._check_okcode_bypass("wnd[0]/usr/txtMATNR", "SE38", system=None)


class TestWithoutRulesPerSystem:
    """No systems.json, or one that sets no "transactions": every check is
    the one it was, and the system is not looked at."""

    @pytest.mark.parametrize("rules", [
        None, "{}", '{"systems": {}}', '{"systems": {"DEV/100": {}}}',
        '{"default": {}}',
    ])
    @pytest.mark.parametrize("system", [None, ("DEV", "100"), MagicMock()])
    def test_the_general_policy_alone(self, srv, rules, system):
        srv.config = (srv.ServerConfig() if rules is None else _config(rules))

        assert srv._rules_need_system() is False
        for code in CODES:
            refusal = srv._transaction_refusal(code, system)
            assert (refusal is None) is GENERAL[code], code
            if refusal is not None:
                assert refusal.layer == "general" and refusal.rule is None

    def test_the_refusal_reads_as_before(self, srv):
        srv.config = srv.ServerConfig()

        with pytest.raises(ValueError) as refused:
            srv._enforce_transaction_policy("SE38", system=("DEV", "100"))

        assert str(refused.value) == (
            "Transaction SE38 is blocked by security policy (transaction "
            "policy preset 'default'). Only the user can change this: allow "
            "SE38 in a policy file (--policy-file) or pick another "
            "--policy-preset, then restart the server. It cannot be changed "
            "from inside the session - tell the user instead of looking for "
            "another way in.")

    def test_the_allowlist_refusal_reads_as_before(self, srv):
        srv.config = srv.ServerConfig(allowed_transactions=["MM03"])

        with pytest.raises(ValueError) as refused:
            srv._enforce_transaction_policy("VA01")

        assert str(refused.value) == (
            "Transaction VA01 is not in the allowed transaction list")


# ===========================================================================
# What a refusal says
# ===========================================================================

NOT_FROM_INSIDE = (
    " It cannot be changed from inside the session - tell the user instead "
    "of looking for another way in.")


class TestTheRefusalNamesTheLayer:
    def _text(self, srv, code, system, **how):
        with pytest.raises(ValueError) as refused:
            srv._enforce_transaction_policy(code, system=system, **how)
        return str(refused.value)

    def test_the_entry_of_the_system(self, srv):
        assert self._text(srv, "SE38", ("DEV", "200")) == (
            'Transaction SE38 is blocked by security policy on DEV/200 '
            '(rules per system: "transactions" of the entry "DEV" in '
            "systems.json, preset 'strict'). Only the user can change this: "
            "allow SE38 in that entry, then restart the server."
            + NOT_FROM_INSIDE)

    def test_the_default_entry(self, srv):
        srv.config = _config(
            '{"default": {"transactions": {"block": ["VA*"]}}}')

        text = self._text(srv, "VA01", ("PRD", "100"))

        assert 'on PRD/100 (rules per system: "transactions" of the entry ' \
               '"default" in systems.json' in text

    def test_a_session_command_in_an_entry(self, srv):
        text = self._text(srv, "EX", ("DEV", "100"))

        assert text.startswith(
            "EX is a session command, not a transaction (/nex logs off and "
            "closes every session of the connection, without asking). It is "
            "blocked by security policy on DEV/100 (rules per system: ")
        assert ("name EX in the allow list of that entry (a wildcard does "
                "not open a session command), then restart the server.") in text

    def test_the_general_policy_names_the_system_it_was_asked_for(self, srv):
        """ "I wrote open and it is still blocked": the session is on another
        client than the entry names."""
        assert self._text(srv, "SE38", ("QAS", "100")) == (
            "Transaction SE38 is blocked by security policy (transaction "
            "policy preset 'default'; systems.json sets no \"transactions\" "
            "for QAS/100, the system of this session, so the general policy "
            "counts there). Only the user can change this: allow SE38 in "
            'the per-user policy.json, or set "transactions" for QAS/100 in '
            "systems.json, then restart the server." + NOT_FROM_INSIDE)

    def test_the_general_policy_names_no_launch_option_as_the_way(self, srv):
        """With rules per system a policy named at launch counts on every
        system, also on those with an entry of their own: naming one to
        open a code here would close codes there."""
        text = self._text(srv, "SE38", ("QAS", "100"))

        assert "--policy-file" not in text
        assert "--policy-preset" not in text

    def test_the_launch_option_over_an_open_entry(self, srv):
        """ "I wrote open and it is still blocked": a launch option counts."""
        srv.config = _launch_config()

        assert self._text(srv, "VA01", ("DEV", "100")) == (
            "Transaction VA01 is blocked by security policy (the "
            "transaction policy of the server's launch options, preset "
            "'strict'; it counts on every system. systems.json sets "
            '"transactions" for DEV/100, but a launch option is never '
            "loosened by systems.json: a transaction has to pass both). "
            "Only the user can change this: in the launch options of the "
            "server entry (--policy-preset, --policy-file or "
            "MCP_SAP_GUI_POLICY_FILE), then restart the server."
            + NOT_FROM_INSIDE)

    def test_the_launch_preset_with_the_lists_of_the_users_policy_file(self, srv):
        """--policy-preset alone takes the lists of the per-user policy.json,
        as it always did. The refusal then names that file as a way too."""
        srv.config = _launch_config(policy_lists_from_user_file=True)

        text = self._text(srv, "VA01", ("DEV", "100"))

        assert text.endswith(
            "Only the user can change this: in the launch options of the "
            "server entry (--policy-preset, --policy-file or "
            "MCP_SAP_GUI_POLICY_FILE), or in the per-user policy.json, whose "
            "lists are added to --policy-preset, then restart the server."
            + NOT_FROM_INSIDE)

    def test_the_launch_option_on_a_system_without_an_entry(self, srv):
        srv.config = _launch_config()

        text = self._text(srv, "VA01", ("PRD", "100"))

        assert "the transaction policy of the server's launch options, " \
               "preset 'strict'; it counts on every system). Only the user" \
               in text
        assert "PRD/100" not in text

    def test_the_allowlist_on_a_system_with_an_entry(self, srv):
        srv.config = _config(allowed_transactions=["MM03"])

        assert self._text(srv, "VA01", ("DEV", "100")) == (
            "Transaction VA01 is not in the allowed transaction list "
            "(--allowed-transactions, a launch option: it counts on every "
            'system, also on DEV/100, where systems.json sets "transactions")')
        assert self._text(srv, "VA01", ("PRD", "100")) == (
            "Transaction VA01 is not in the allowed transaction list")

    @pytest.mark.parametrize("config, system, reason", [
        # "/OPT/X" without a prefix is /o and PT/X for SAP. DEV with another
        # client than 100: the entry "DEV" is strict and has no PT/X.
        (lambda: _config(RULES.replace('"MM03"', '"MM03", "/OPT/X"')),
         ("DEV", "200"),
         'the rule for DEV/200 ("transactions" of the entry "DEV" in '
         "systems.json) does not permit PT/X"),
        # A launch option that has /OPT/X and not PT/X, over an open entry.
        (lambda: _config(blocked_transactions=["*"],
                         allowed_exceptions=["/OPT/X"], policy_preset="strict",
                         policy_from_launch=True),
         ("DEV", "100"),
         "the transaction policy of the server's launch options does not "
         "permit PT/X"),
        # No entry for the system: the general policy.
        (lambda: _config(blocked_transactions=["PT/*"]),
         ("PRD", "100"),
         "the general transaction policy, which counts on PRD/100, does "
         "not permit PT/X"),
        (lambda: _config(allowed_transactions=["/OPT/X"]),
         ("DEV", "100"),
         "the allowed transaction list does not have PT/X"),
    ])
    def test_the_second_reading_of_a_command_field_value(
            self, srv, config, system, reason):
        """A value SAP reads another way than the server (/OPT/X without a
        prefix) has to pass under both names. The refusal of the second
        name says which layer refused it, like every other refusal."""
        srv.config = config()

        with pytest.raises(ValueError) as refused:
            srv._check_okcode_bypass(OKCD, "/OPT/X", system=system)

        assert str(refused.value) == (
            "Command field value '/OPT/X' is blocked by security policy: "
            "SAP reads it as a prefix and the code PT/X, not as /OPT/X, and "
            f"{reason}. Write /n/OPT/X to start /OPT/X.")

    def test_the_command_field_is_named_as_the_way(self, srv):
        with pytest.raises(ValueError) as refused:
            srv._check_okcode_bypass(OKCD, "/nSE38", system=("DEV", "200"))

        assert str(refused.value).startswith(
            "Transaction SE38 is blocked by security policy (attempted via "
            "command field) on DEV/200 (rules per system: ")

    def test_no_text_names_the_folder_of_the_file(self, srv, tmp_path):
        """The refusal goes to the assistant: it names the file, not where
        the file is."""
        srv.config = srv.ServerConfig(user_rules=parse_systems_file(
            RULES.encode("utf-8"), str(tmp_path / "systems.json"),
            srv._normalize_transaction_code, kind=USER))

        for system in [*BY_SYSTEM, *NOT_NAMED, ("", "")]:
            for code in CODES:
                try:
                    srv._enforce_transaction_policy(code, system=system)
                except ValueError as refused:
                    assert str(tmp_path) not in str(refused)


# ===========================================================================
# The tools
# ===========================================================================

def _ctx():
    return MagicMock()


def _controller(system=("DEV", "100")):
    controller = MagicMock(Busy=False)
    controller.scripting_read_only = False
    controller.plan_popup_button.return_value = None
    controller.covered_refusal.return_value = None
    if isinstance(system, BaseException) or isinstance(system, list):
        controller.session_system.side_effect = system
    else:
        controller.session_system.return_value = system
    return controller


class _Com:
    """server._com for a test: runs the call where it is, and counts."""

    def __init__(self):
        self.calls = 0

    async def __call__(self, fn):
        self.calls += 1
        return fn()


def _names(controller):
    return [call[0] for call in controller.mock_calls]


class TestTheLogonScreen:
    """A session on the logon screen reports the system ID, the client 000
    and no user (seen on SAP GUI 8.10; the client field showed another
    number, and what was typed into it changed nothing). The command field
    is there and can be written.

    PRD/100 is strict here and PRD/000 has no entry. Looked up by what the
    logon screen reports, VA01 would pass under the general policy, be
    written into the command field, and belong to client 100 after the
    logon. A session without a user has no client, so nothing is written.
    """

    RULES = ('{"systems": {"PRD/100": {"transactions": '
             '{"preset": "strict", "allow": ["MM03"]}}}}')

    def _on_the_logon_screen(self):
        from mcp_sap_gui.sap_controller import SAPGUIController

        controller = SAPGUIController()
        controller._session = MagicMock(Busy=False)
        controller._session.Info.SystemName = "PRD"
        controller._session.Info.Client = "000"
        controller._session.Info.User = ""
        for name in ("execute_transaction", "set_field", "set_batch_fields",
                     "set_textedit"):
            setattr(controller, name, MagicMock(return_value={"status": "ok"}))
        return controller

    async def _refused(self, srv, call):
        srv.config = _config(self.RULES)
        controller = self._on_the_logon_screen()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller),
                            _com=_Com()):
            with pytest.raises(ValueError) as refused:
                await call(srv)
        assert "got ('PRD', None)" in str(refused.value)
        assert "A session that is not logged on has no client yet" in str(
            refused.value)
        return controller

    def test_what_the_logon_screen_would_have_been_looked_up_as(self, srv):
        """The premise: by the client the logon screen reports, VA01 passes;
        by the client the logon leads to, it does not."""
        srv.config = _config(self.RULES)

        assert srv._transaction_refusal("VA01", ("PRD", "000")) is None
        assert srv._transaction_refusal("VA01", ("PRD", "100")).layer == "system"

    async def test_a_code_in_a_batch_with_the_client_field(self, srv):
        controller = await self._refused(srv, lambda srv: srv.sap_set_batch_fields(
            {"wnd[0]/usr/txtRSYST-MANDT": "100", OKCD: "VA01"}, _ctx(),
            validate=True))

        controller.set_batch_fields.assert_not_called()

    async def test_a_code_written_into_the_command_field(self, srv):
        controller = await self._refused(
            srv, lambda srv: srv.sap_set_field(OKCD, "VA01", _ctx()))

        controller.set_field.assert_not_called()

    async def test_a_code_the_strict_entry_allows_waits_for_the_logon_too(self, srv):
        """Nothing is looked up, so nothing is permitted either."""
        controller = await self._refused(
            srv, lambda srv: srv.sap_set_field(OKCD, "MM03", _ctx()))

        controller.set_field.assert_not_called()

    async def test_a_transaction(self, srv):
        controller = await self._refused(
            srv, lambda srv: srv.sap_execute_transaction("VA01", _ctx()))

        controller.execute_transaction.assert_not_called()

    async def test_the_logon_fields_themselves_can_be_filled(self, srv):
        """A call that names no command field starts nothing: the system is
        not read for it, as on every other screen."""
        srv.config = _config(self.RULES)
        controller = self._on_the_logon_screen()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller),
                            _com=_Com()):
            await srv.sap_set_batch_fields(
                {"wnd[0]/usr/txtRSYST-MANDT": "100"}, _ctx())

        controller.set_batch_fields.assert_called_once()

    async def test_without_rules_per_system_the_logon_screen_is_as_before(self, srv):
        """The general policy does not depend on the system: SE38 is blocked
        and VA01 is written, logged on or not."""
        srv.config = srv_mod.ServerConfig()
        controller = self._on_the_logon_screen()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller),
                            _com=_Com()):
            await srv.sap_set_field(OKCD, "VA01", _ctx())
            with pytest.raises(ValueError, match="SE38 is blocked"):
                await srv.sap_set_field(OKCD, "SE38", _ctx())

        controller.set_field.assert_called_once()


class TestTheTools:
    async def test_a_transaction_starts_where_the_entry_permits_it(self, srv):
        controller, com = _controller(("DEV", "100")), _Com()
        controller.execute_transaction.return_value = {"transaction": "SE38"}
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            result = await srv.sap_execute_transaction("SE38", _ctx())

        assert result == {"transaction": "SE38"}
        controller.execute_transaction.assert_called_once_with("SE38")

    @pytest.mark.parametrize("system,layer_text", [
        (("DEV", "200"), "on DEV/200 (rules per system"),
        (("PRD", "100"), "sets no \"transactions\" for PRD/100"),
    ])
    async def test_and_not_where_it_does_not(self, srv, system, layer_text):
        controller, com = _controller(system), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(ValueError) as refused:
                await srv.sap_execute_transaction("SE38", _ctx())

        assert layer_text in str(refused.value)
        controller.execute_transaction.assert_not_called()

    async def test_the_system_is_read_in_the_call_that_starts(self, srv):
        """One call on the COM thread: the system, the check, the action.
        Between two calls another call of the same client could bind
        another session."""
        controller, com = _controller(("DEV", "100")), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            await srv.sap_execute_transaction("SE38", _ctx())

        assert com.calls == 1
        assert _names(controller) == ["session_system", "execute_transaction"]

    async def test_the_system_is_read_at_every_call(self, srv):
        """Not kept from the attach or from the call before."""
        controller, com = _controller([("DEV", "100"), ("PRD", "100")]), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            await srv.sap_execute_transaction("SE38", _ctx())
            with pytest.raises(ValueError, match="for PRD/100"):
                await srv.sap_execute_transaction("SE38", _ctx())

        controller.execute_transaction.assert_called_once_with("SE38")

    async def test_what_was_read_at_attach_is_not_used(self, srv):
        controller, com = _controller(("PRD", "100")), _Com()
        controller.sap_identity = {"system": "DEV", "client": "100"}
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(ValueError, match="for PRD/100"):
                await srv.sap_execute_transaction("SE38", _ctx())

    async def test_without_a_session_the_tool_says_so(self, srv):
        gone = SAPGUINotConnectedError("Not connected to SAP. Call connect() first.")
        controller, com = _controller(gone), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(SAPGUINotConnectedError):
                await srv.sap_execute_transaction("SE38", _ctx())

        controller.execute_transaction.assert_not_called()

    @pytest.mark.parametrize("system", [("", ""), None, ("DEV", "")])
    async def test_a_session_without_a_system_starts_nothing(self, srv, system):
        controller, com = _controller(system), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(ValueError, match="reports no system ID and client"):
                await srv.sap_execute_transaction("MM03", _ctx())
            with pytest.raises(ValueError, match="reports no system ID and client"):
                await srv.sap_set_field(OKCD, "/nMM03", _ctx())

        controller.execute_transaction.assert_not_called()
        controller.set_field.assert_not_called()

    async def test_leaving_a_transaction_works_on_any_session(self, srv):
        controller, com = _controller(("", "")), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            await srv.sap_execute_transaction("/n", _ctx())

        controller.execute_transaction.assert_called_once_with("/n")

    async def test_read_only_mode_comes_first(self, srv):
        srv.config = _config(read_only=True)
        controller, com = _controller(("DEV", "100")), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(ValueError, match="read-only mode"):
                await srv.sap_execute_transaction("SE38", _ctx())

        assert com.calls == 0

    @pytest.mark.parametrize("system,starts", [
        (("DEV", "100"), True), (("DEV", "200"), False), (("PRD", "100"), False),
    ])
    async def test_the_command_field_of_each_tool(self, srv, system, starts):
        for call, method in [
            (lambda: srv.sap_set_field(OKCD, "/nSE38", _ctx()), "set_field"),
            (lambda: srv.sap_set_batch_fields(
                {"wnd[0]/usr/txtX": "1", OKCD: "/nSE38"}, _ctx()),
             "set_batch_fields"),
            (lambda: srv.sap_set_textedit(OKCD, "/nSE38", _ctx()), "set_textedit"),
        ]:
            controller, com = _controller(system), _Com()
            with patch.multiple(
                    srv, _ctrl=MagicMock(return_value=controller), _com=com):
                if starts:
                    await call()
                else:
                    with pytest.raises(ValueError, match="SE38 is blocked"):
                        await call()

            assert getattr(controller, method).call_count == (1 if starts else 0)
            assert com.calls == 1
            assert _names(controller)[0] == "session_system"

    async def test_a_value_sap_reads_under_another_name(self, srv):
        """/OPT/X without a prefix is /o and PT/X in the command field: the
        entry of the system has to permit both names."""
        srv.config = _config("""{"systems": {
          "DEV/100": {"transactions": {"preset": "strict", "allow": ["/OPT/X"]}},
          "DEV/200": {"transactions": {"preset": "strict",
                                       "allow": ["/OPT/X", "PT/X"]}}
        }}""")
        for system, starts in [(("DEV", "100"), False), (("DEV", "200"), True)]:
            controller, com = _controller(system), _Com()
            with patch.multiple(
                    srv, _ctrl=MagicMock(return_value=controller), _com=com):
                if starts:
                    await srv.sap_set_field(OKCD, "/OPT/X", _ctx())
                else:
                    with pytest.raises(ValueError, match="does not permit PT/X"):
                        await srv.sap_set_field(OKCD, "/OPT/X", _ctx())

            assert controller.set_field.call_count == (1 if starts else 0)

    async def test_another_field_does_not_read_the_system(self, srv):
        controller, com = _controller(("", "")), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            await srv.sap_set_field("wnd[0]/usr/txtMATNR", "SE38", _ctx())
            await srv.sap_set_batch_fields(
                {"wnd[0]/usr/txtMATNR": "SE38", "wnd[0]/usr/txtWERKS": "1000"},
                _ctx())
            await srv.sap_set_textedit("wnd[0]/usr/cntlTEXT/shell", "SE38", _ctx())

        controller.session_system.assert_not_called()
        assert com.calls == 3

    async def test_without_rules_per_system_nothing_reads_it(self, srv):
        srv.config = srv.ServerConfig()
        controller, com = _controller(("DEV", "100")), _Com()
        with patch.multiple(srv, _ctrl=MagicMock(return_value=controller), _com=com):
            await srv.sap_execute_transaction("MM03", _ctx())
            await srv.sap_set_field(OKCD, "/nMM03", _ctx())
            with pytest.raises(ValueError, match="SE38 is blocked"):
                await srv.sap_execute_transaction("SE38", _ctx())

        controller.session_system.assert_not_called()
        # The refused call did not reach the COM thread, as before.
        assert com.calls == 2

    async def test_a_retry_reads_the_system_again(self, srv):
        """The COM retry runs the whole call again, the check included."""
        controller = _controller([("DEV", "100"), ("PRD", "100")])
        busy = Exception()
        busy.hresult = next(iter(srv._TRANSIENT_COM_HRESULTS))
        controller.execute_transaction.side_effect = [busy, {"status": "ok"}]

        with patch.object(srv, "_ctrl", return_value=controller), \
                patch.object(srv, "_COM_BASE_DELAY", 0):
            with pytest.raises(ValueError, match="for PRD/100"):
                await srv.sap_execute_transaction("SE38", _ctx())

        assert controller.execute_transaction.call_count == 1


class TestTheController:
    def _bound(self, system, client, user="TESTUSER"):
        from mcp_sap_gui.sap_controller import SAPGUIController

        controller = SAPGUIController()
        controller._session = MagicMock(Busy=False)
        controller._session.Info.SystemName = system
        controller._session.Info.Client = client
        controller._session.Info.User = user
        return controller

    def test_it_reports_what_the_session_reports(self):
        assert self._bound("DEV", "100").session_system() == ("DEV", "100")

    def test_at_every_call(self):
        controller = self._bound("DEV", "100")
        controller.sap_identity = {"system": "DEV", "client": "100"}
        controller._session.Info.SystemName = "PRD"

        assert controller.session_system() == ("PRD", "100")

    def test_the_audit_log_names_the_system_the_check_went_by(self):
        """The identity of the audit line was read at attach. A call that is
        checked by the system reads it again, and the line follows."""
        controller = self._bound("DEV", "100")
        controller.sap_identity = {"system": "DEV", "client": "000"}

        controller.session_system()

        assert controller.sap_identity == {
            "system": "DEV", "client": "100", "user": "TESTUSER"}

    @pytest.mark.parametrize("user", ["", None])
    def test_a_session_that_is_not_logged_on_has_no_client(self, user):
        """Seen on SAP GUI 8.10: the logon screen reports the system ID, the
        client 000 whatever its client field shows, and no user. 000 is not
        the client the logon leads to, so it is not what a rule is looked up
        by."""
        controller = self._bound("DEV", "000", user=user)

        assert controller.session_system() == ("DEV", None)
        assert controller.sap_identity == {"system": "DEV", "client": "000"}

    def test_as_sap_gives_it(self):
        assert self._bound("", "").session_system() == ("", "")
        assert self._bound(None, 100).session_system() == (None, 100)

    def test_without_a_session_it_raises(self):
        from mcp_sap_gui.sap_controller import SAPGUIController

        with pytest.raises(SAPGUINotConnectedError):
            SAPGUIController().session_system()


# ===========================================================================
# The confirmation gate
# ===========================================================================

class _Elicitor:
    def __init__(self, action="accept"):
        self.action = action
        self.messages: list[str] = []

    @property
    def handler(self):
        async def _handler(message, response_type, params, context):
            self.messages.append(message)
            if self.action == "accept":
                return ElicitResult(action="accept", content=response_type(value=True))
            return ElicitResult(action=self.action)

        return _handler


def _text(result):
    return " ".join(getattr(c, "text", "") for c in result.content)


class TestBeforeAConfirmation:
    """The gate checks the policy before it asks, for the system the session
    is on, and a refusal reads the same with and without a point."""

    async def _call(self, srv, controller, points, tool, args, *, bound=True):
        elicitor = _Elicitor("accept")
        managed = MagicMock(controller=controller) if bound else None
        with patch.multiple(
                srv, _ctrl=MagicMock(return_value=controller), _com=_Com()), \
                patch.object(SessionManager, "get_existing", return_value=managed):
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                if points:
                    await client.call_tool(
                        "sap_set_confirmation_points", {"points": points})
                result = await client.call_tool(tool, args, raise_on_error=False)
        return result, elicitor

    @pytest.mark.parametrize("points,tool,args", [
        (["transactions"], "sap_execute_transaction", {"tcode": "SE38"}),
        (["field_writes"], "sap_set_field", {"field_id": OKCD, "value": "/nSE38"}),
        (["batch_fields"], "sap_set_batch_fields", {"fields": {OKCD: "/nSE38"}}),
        (["all_writes"], "sap_set_textedit", {"textedit_id": OKCD, "text": "/nSE38"}),
    ])
    @pytest.mark.parametrize("system", [("DEV", "200"), ("PRD", "100"), ("", "")])
    async def test_a_refusal_comes_before_the_question(
            self, srv, points, tool, args, system):
        ungated, _ = await self._call(srv, _controller(system), [], tool, args)
        controller = _controller(system)
        gated, elicitor = await self._call(srv, controller, points, tool, args)

        assert ungated.is_error and gated.is_error
        assert elicitor.messages == []
        assert _text(gated) == _text(ungated)
        assert tool in _text(gated)
        for method in ("execute_transaction", "set_field", "set_batch_fields",
                       "set_textedit"):
            getattr(controller, method).assert_not_called()

    async def test_what_the_entry_permits_is_asked_about_and_runs(self, srv):
        controller = _controller(("DEV", "100"))
        controller.execute_transaction.return_value = {"transaction": "SE38"}

        result, elicitor = await self._call(
            srv, controller, ["transactions"],
            "sap_execute_transaction", {"tcode": "SE38"})

        assert not result.is_error
        assert len(elicitor.messages) == 1
        controller.execute_transaction.assert_called_once_with("SE38")

    async def test_the_body_decides_when_the_system_changed_meanwhile(self, srv):
        """Asked about on DEV/100; by the time of the yes the binding is on
        another system. The body reads it again and starts nothing."""
        controller = _controller([("DEV", "100"), ("PRD", "100")])

        result, elicitor = await self._call(
            srv, controller, ["transactions"],
            "sap_execute_transaction", {"tcode": "SE38"})

        assert len(elicitor.messages) == 1
        assert result.is_error and "for PRD/100" in _text(result)
        controller.execute_transaction.assert_not_called()

    async def test_without_a_binding_the_body_says_what_is_wrong(self, srv):
        gone = SAPGUINotConnectedError("Not connected to SAP. Call connect() first.")
        controller = _controller(gone)

        result, _ = await self._call(
            srv, controller, ["transactions"],
            "sap_execute_transaction", {"tcode": "SE38"}, bound=False)

        assert result.is_error and "Not connected to SAP" in _text(result)
        assert "blocked by security policy" not in _text(result)
        controller.execute_transaction.assert_not_called()

    async def test_a_system_that_cannot_be_read_at_the_gate(self, srv):
        """The gate does not guess: the body refuses in its own words."""
        controller = _controller([RuntimeError("COM"), ("DEV", "200")])

        result, _ = await self._call(
            srv, controller, ["transactions"],
            "sap_execute_transaction", {"tcode": "SE38"})

        assert result.is_error and "on DEV/200" in _text(result)
        controller.execute_transaction.assert_not_called()

    async def test_read_only_mode_is_said_first(self, srv):
        srv.config = _config(read_only=True)
        controller = _controller(("DEV", "200"))

        result, elicitor = await self._call(
            srv, controller, ["transactions"],
            "sap_execute_transaction", {"tcode": "SE38"})

        assert result.is_error and "read-only mode" in _text(result)
        assert elicitor.messages == []
        controller.session_system.assert_not_called()

    async def test_another_gated_tool_does_not_read_the_system(self, srv):
        controller = _controller(("DEV", "200"))
        controller.send_vkey.return_value = {"status": "ok"}

        result, elicitor = await self._call(
            srv, controller, ["all_writes"], "sap_send_key", {"key": "Enter"})

        assert not result.is_error and len(elicitor.messages) == 1
        controller.session_system.assert_not_called()

    def test_the_gate_of_the_server_is_the_one_that_reads_the_system(self, srv):
        gates = [m for m in srv.mcp.middleware
                 if type(m).__name__ == "ConfirmationMiddleware"]

        assert len(gates) == 1
        assert gates[0]._precheck is srv.precheck_at_gate


# ===========================================================================
# The file at start
# ===========================================================================

def _write_rules(user_appdata, content):
    folder = user_appdata / "mcp-sap-gui"
    folder.mkdir(exist_ok=True)
    path = folder / "systems.json"
    path.write_text(
        content if isinstance(content, str) else json.dumps(content),
        encoding="utf-8")
    return path


class TestTheUsersFile:
    def test_no_file_is_no_rules(self, user_appdata):
        assert load_user_systems_file(srv_mod._normalize_transaction_code) is None
        (user_appdata / "mcp-sap-gui").mkdir()
        assert load_user_systems_file(srv_mod._normalize_transaction_code) is None

    def test_the_file_in_the_users_folder_is_read(self, user_appdata):
        path = _write_rules(user_appdata, RULES)

        rules = load_user_systems_file(srv_mod._normalize_transaction_code)

        assert rules.path == str(path) and rules.kind == USER
        assert sorted(rules.systems) == ["DEV", "DEV/100", "QAS/200"]

    def test_it_is_read_as_the_users_file(self, user_appdata):
        """With the rule of the user's file: "open" needs system and client."""
        _write_rules(user_appdata, {"systems": {"DEV": {"transactions": "open"}}})

        with pytest.raises(PolicyError, match="only in an entry for one client"):
            load_user_systems_file(srv_mod._normalize_transaction_code)

    def test_a_variable_does_not_move_it(self, user_appdata, tmp_path, monkeypatch):
        decoy = tmp_path / "decoy"
        (decoy / "mcp-sap-gui").mkdir(parents=True)
        (decoy / "mcp-sap-gui" / "systems.json").write_text(
            '{"systems": {"PRD/100": {"transactions": "open"}}}', encoding="utf-8")
        for name in ("APPDATA", "LOCALAPPDATA", "USERPROFILE", "HOME"):
            monkeypatch.setenv(name, str(decoy))

        assert load_user_systems_file(srv_mod._normalize_transaction_code) is None

    def test_a_file_that_cannot_be_read_is_not_no_file(self, user_appdata):
        (user_appdata / "mcp-sap-gui" / "systems.json").mkdir(parents=True)

        with pytest.raises(PolicyError, match="Cannot read"):
            load_user_systems_file(srv_mod._normalize_transaction_code)

    def test_without_the_folder_there_is_no_answer(self, monkeypatch):
        def no_answer():
            raise PolicyError("Cannot find the user's folder: test")

        monkeypatch.setattr(policy, "_account_appdata", no_answer)

        with pytest.raises(PolicyError) as refused:
            load_user_systems_file(srv_mod._normalize_transaction_code)

        assert str(refused.value) == (
            "Cannot find the user's folder: test. The server reads the "
            "user's own rules from that folder (policy.json, systems.json) "
            "and does not start without it. Start it from an account whose "
            "AppData folder can be reached: log on to Windows again when it "
            "gave a temporary profile, or reconnect a redirected folder")

    def test_the_places_that_set_a_key(self):
        rules = _rules("""{
          "default": {"transactions": "strict"},
          "systems": {
            "DEV/100": {"transactions": "open"},
            "QAS": {"save": "deny"},
            "PRD": {"attach": "deny", "save": "ask-user"}
          }
        }""")

        assert rules.places_that_set("transactions") == [("default", 2), ("DEV/100", 4)]
        assert rules.places_that_set("save") == [("QAS", 5), ("PRD", 6)]
        assert rules.places_that_set("attach") == [("PRD", 6)]
        assert _rules("{}").places_that_set("transactions") == []
        with pytest.raises(ValueError):
            rules.places_that_set("line")


class TestWhatStopsTheStart:
    @pytest.mark.parametrize("content,key,name,line", [
        ('{"default": {"attach": "deny"}}', "attach", "default", 1),
        ('{"systems": {\n "DEV/100": {"transactions": "open"},\n'
         ' "PRD": {"attach": "deny"}}}', "attach", "PRD", 3),
        ('{"systems": {\n "DEV/100": {"save": "ask", "attach": "allow"}}}',
         "attach", "DEV/100", 2),
        ('{"systems": {"PRD": {"attach": "allow"}}}', "attach", "PRD", 1),
    ])
    def test_a_key_that_is_not_enforced_yet(
            self, user_appdata, content, key, name, line):
        """Also a value that changes nothing ("attach": "allow"): the file
        is refused by what it sets, not by what would follow from it."""
        path = _write_rules(user_appdata, content)

        with pytest.raises(PolicyError) as refused:
            srv_mod.user_rules_at_start()

        assert str(refused.value) == (
            f'{path}, line {line}: the entry "{name}" sets "{key}". This '
            'version of the server enforces only "transactions" and "save" '
            "from this file and does not start with a rule it would not "
            f'enforce. Remove "{key}" from the file.')

    @pytest.mark.parametrize("content", [
        '{"default": {"save": "deny"}}',
        '{"systems": {"DEV/100": {"save": "ask"}, "PRD": {"save": "ask-user"}}}',
        '{"default": {"save": "ask-user"},'
        ' "systems": {"DEV/100": {"transactions": "open", "save": "ask"}}}',
    ])
    def test_save_is_enforced_and_stops_nothing(self, user_appdata, content):
        _write_rules(user_appdata, content)

        rules = srv_mod.user_rules_at_start()

        assert rules is not None and rules.places_that_set("save")

    def test_default_with_transactions_beside_a_policy_file(self, user_appdata):
        path = _write_rules(
            user_appdata, '{\n "default": {"transactions": "strict"}}')
        general = user_appdata / "mcp-sap-gui" / "policy.json"
        general.write_text('{"block": ["ZHR*"]}', encoding="utf-8")

        with pytest.raises(PolicyError) as refused:
            srv_mod.user_rules_at_start()

        text = str(refused.value)
        assert text.startswith(
            f'{path}, line 2: "default" sets "transactions", and {general} '
            "exists as well.")
        assert "one of the two would be dropped without notice" in text

    def test_default_with_transactions_alone_starts(self, user_appdata):
        _write_rules(user_appdata, {"default": {"transactions": "strict"}})

        assert srv_mod.user_rules_at_start().default.transactions.preset == "strict"

    def test_a_named_system_beside_a_policy_file_starts(self, user_appdata):
        """The trial system open, the policy.json for everything else."""
        _write_rules(user_appdata, {"systems": {"DEV/100": {"transactions": "open"}}})
        (user_appdata / "mcp-sap-gui" / "policy.json").write_text(
            '{"preset": "abap-dev"}', encoding="utf-8")

        assert srv_mod.user_rules_at_start() is not None

    def test_no_file_is_no_stop(self, user_appdata):
        assert srv_mod.user_rules_at_start() is None


class TestTheServerStart:
    def _main(self, monkeypatch, tmp_path, *argv):
        """Run main() without a transport; return the lines of its audit log."""
        import logging

        audit = tmp_path / "audit.jsonl"
        monkeypatch.setattr(srv_mod, "config", srv_mod.config)
        monkeypatch.setattr(srv_mod, "load_dotenv", lambda *a, **k: None)
        monkeypatch.setattr(srv_mod.mcp, "run", lambda *a, **k: None)
        monkeypatch.setattr(
            sys, "argv", ["mcp-sap-gui", "--audit-log", str(audit), *argv])
        audit_logger = logging.getLogger("mcp_sap_gui.audit")
        before = list(audit_logger.handlers)
        try:
            srv_mod.main()
        finally:
            for handler in audit_logger.handlers[:]:
                if handler not in before:
                    audit_logger.removeHandler(handler)
                    handler.close()
        events = [json.loads(line)
                  for line in audit.read_text(encoding="utf-8").splitlines()]
        return next(event for event in events if event["event"] == "policy")

    def test_without_a_file_nothing_changes(self, user_appdata, monkeypatch, tmp_path):
        event = self._main(monkeypatch, tmp_path)

        assert srv_mod.config.user_rules is None
        assert srv_mod.config.transactions_by_system is False
        assert srv_mod.config.policy_from_launch is False
        assert "systems_file" not in event and "policy_from_launch" not in event

    def test_the_file_is_in_force_and_in_the_audit_log(
            self, user_appdata, monkeypatch, tmp_path):
        path = _write_rules(user_appdata, RULES)

        event = self._main(monkeypatch, tmp_path)

        assert srv_mod.config.transactions_by_system is True
        assert srv_mod._transaction_refusal("SE38", ("DEV", "100")) is None
        assert srv_mod._transaction_refusal("SE38", ("PRD", "100")).layer == "general"
        read = event["systems_file"].pop("rules")
        assert event["systems_file"] == {
            "path": str(path),
            "sha256": srv_mod.config.user_rules.sha256,
            "transactions_set_in": ["DEV/100", "DEV", "QAS/200"],
            "save_set_in": {},
        }
        # The rules as read, so that the log says what was in force
        # without the file: the preset's lists with the entry's own.
        assert list(read) == ["DEV/100", "DEV", "QAS/200"]
        assert read["DEV/100"] == {"transactions": {
            "preset": "open", "block": ["EX", "END", "/I"], "allow": []}}
        assert read["DEV"] == {"transactions": {
            "preset": "strict", "block": ["*"], "allow": ["MM03"]}}
        qas = read["QAS/200"]["transactions"]
        assert qas["preset"] == "default" and qas["allow"] == ["SE38", "EX"]
        assert qas["block"][:4] == ["EX", "END", "/I", "SU01"]
        assert qas["block"][-1] == "MM0*" and "SE38" in qas["block"]
        assert len(event["systems_file"]["sha256"]) == 64
        assert event["policy_from_launch"] is False
        assert srv_mod.config.save_by_system is False

    def test_the_rules_for_a_save_are_in_force_and_in_the_audit_log(
            self, user_appdata, monkeypatch, tmp_path, caplog):
        _write_rules(user_appdata, {
            "default": {"save": "ask-user"},
            "systems": {"PRD": {"save": "deny"}, "DEV/100": {"save": "ask"},
                        "QAS/200": {"transactions": "open"}},
        })

        with caplog.at_level("INFO", logger="mcp_sap_gui.server"):
            event = self._main(monkeypatch, tmp_path)

        assert srv_mod.config.save_by_system is True
        assert srv_mod._save_rule(("PRD", "100")).mode == "deny"
        assert srv_mod._save_rule(("DEV", "100")).mode == "ask"
        assert srv_mod._save_rule(("QAS", "200")).mode == "ask-user"
        assert event["systems_file"]["save_set_in"] == {
            "default": "ask-user", "PRD": "deny", "DEV/100": "ask"}
        assert event["systems_file"]["transactions_set_in"] == ["QAS/200"]
        read = event["systems_file"]["rules"]
        assert read["default"] == {"save": "ask-user"}
        assert read["PRD"] == {"save": "deny"}
        assert read["DEV/100"] == {"save": "ask"}
        assert set(read["QAS/200"]) == {"transactions"}
        said = " ".join(record.getMessage() for record in caplog.records)
        assert "sets save: default ask-user, PRD deny, DEV/100 ask" in said
        assert "--client-approves" not in said

    @pytest.mark.parametrize("rules", [
        {"systems": {"PRD": {"save": "deny"}}},
        {"systems": {"PRD": {"save": "ask-user"}}},
        {"default": {"save": "ask-user"}},
    ], ids=["deny", "ask-user", "ask-user by default"])
    def test_the_launch_approval_beside_such_rules_is_said_at_the_start(
            self, user_appdata, monkeypatch, tmp_path, caplog, rules):
        _write_rules(user_appdata, rules)

        with caplog.at_level("INFO", logger="mcp_sap_gui.server"):
            self._main(monkeypatch, tmp_path, "--client-approves", "save")

        warnings = [record.getMessage() for record in caplog.records
                    if record.levelname == "WARNING"]
        assert any(
            "--client-approves counts only where the rule for a save is "
            "'ask'" in message for message in warnings)

    def test_and_not_beside_a_file_that_says_ask_alone(
            self, user_appdata, monkeypatch, tmp_path, caplog):
        _write_rules(user_appdata, {"default": {"save": "ask"}})

        with caplog.at_level("INFO", logger="mcp_sap_gui.server"):
            self._main(monkeypatch, tmp_path, "--client-approves", "save")

        assert srv_mod.config.save_by_system is False
        assert not any("counts only where the rule" in record.getMessage()
                       for record in caplog.records)

    def test_a_per_user_policy_file_is_no_launch_option(
            self, user_appdata, monkeypatch, tmp_path):
        _write_rules(user_appdata, RULES)
        (user_appdata / "mcp-sap-gui" / "policy.json").write_text(
            '{"preset": "strict"}', encoding="utf-8")

        self._main(monkeypatch, tmp_path)

        assert srv_mod.config.policy_preset == "strict"
        assert srv_mod.config.policy_from_launch is False
        # So the open entry stands in for it on its system.
        assert srv_mod._transaction_refusal("SE38", ("DEV", "100")) is None
        assert srv_mod._transaction_refusal("MM03", ("PRD", "100")).layer == "general"

    @pytest.mark.parametrize("how", ["preset", "file", "variable"])
    def test_each_launch_option_counts_on_every_system(
            self, user_appdata, monkeypatch, tmp_path, how):
        _write_rules(user_appdata, RULES)
        named = tmp_path / "named.json"
        named.write_text('{"preset": "strict", "allow": ["MM03"]}', encoding="utf-8")
        argv = []
        if how == "preset":
            argv = ["--policy-preset", "strict"]
        elif how == "file":
            argv = ["--policy-file", str(named)]
        else:
            monkeypatch.setenv("MCP_SAP_GUI_POLICY_FILE", str(named))

        event = self._main(monkeypatch, tmp_path, *argv)

        assert srv_mod.config.policy_from_launch is True
        assert event["policy_from_launch"] is True
        assert srv_mod._transaction_refusal("SE38", ("DEV", "100")).layer == "launch"

    def test_a_launch_preset_still_takes_the_lists_of_the_users_policy_file(
            self, user_appdata, monkeypatch, tmp_path):
        """What "never loosened" does not cover, and never did: the lists of
        the per-user policy.json are added to a preset named at launch. An
        allow entry there opens a code under --policy-preset strict, on a
        system with an entry too. The refusal of another code names that
        file as a way."""
        _write_rules(user_appdata, RULES)
        (user_appdata / "mcp-sap-gui" / "policy.json").write_text(
            '{"allow": ["VA01"]}', encoding="utf-8")

        self._main(monkeypatch, tmp_path, "--policy-preset", "strict")

        assert srv_mod.config.policy_from_launch is True
        assert srv_mod.config.policy_lists_from_user_file is True
        assert srv_mod._transaction_refusal("VA01", ("DEV", "100")) is None
        with pytest.raises(ValueError, match="or in the per-user policy.json"):
            srv_mod._enforce_transaction_policy("VA02", system=("DEV", "100"))

    @pytest.mark.parametrize("how", ["file", "variable", "preset alone"])
    def test_and_only_then_is_that_file_named_as_a_way(
            self, user_appdata, monkeypatch, tmp_path, how):
        """A named policy file comes before the per-user one, which is then
        not read; without a per-user file there are no lists to add."""
        _write_rules(user_appdata, RULES)
        named = tmp_path / "named.json"
        named.write_text('{"preset": "strict"}', encoding="utf-8")
        argv = ["--policy-preset", "strict"]
        if how == "file":
            argv += ["--policy-file", str(named)]
        elif how == "variable":
            monkeypatch.setenv("MCP_SAP_GUI_POLICY_FILE", str(named))
        if how != "preset alone":
            (user_appdata / "mcp-sap-gui" / "policy.json").write_text(
                '{"allow": ["VA01"]}', encoding="utf-8")

        self._main(monkeypatch, tmp_path, *argv)

        assert srv_mod.config.policy_from_launch is True
        assert srv_mod.config.policy_lists_from_user_file is False
        assert srv_mod._transaction_refusal("VA01", ("DEV", "100")).layer == "launch"

    @pytest.mark.parametrize("content,said", [
        ('{"systems": {"DEV/100": {"transactions": "open"},}}', "systems.json, line 1"),
        ('{"systems": {"DEV": {"transactions": "open"}}}',
         "only in an entry for one client"),
        ('{"systems": {"PRD": {"attach": "deny"}}}', 'sets "attach"'),
        ('{"default": {"save": "deny", "attach": "deny"}}', 'sets "attach"'),
        ('{"default": {"save": "never"}}', '"save" is "never"'),
        ('{"sytems": {}}', "unknown key"),
    ])
    def test_a_file_that_cannot_be_used_stops_it(
            self, user_appdata, monkeypatch, tmp_path, capsys, content, said):
        _write_rules(user_appdata, content)

        with pytest.raises(SystemExit) as stopped:
            self._main(monkeypatch, tmp_path)

        assert stopped.value.code == 2
        message = capsys.readouterr().err
        assert "rules per system: " in message and said in message

    def test_default_beside_a_policy_file_stops_it_with_a_named_file_too(
            self, user_appdata, monkeypatch, tmp_path, capsys):
        """The per-user policy.json is then not the one in use, and still
        there: for a server entry without the option the two would clash."""
        _write_rules(user_appdata, {"default": {"transactions": "strict"}})
        (user_appdata / "mcp-sap-gui" / "policy.json").write_text(
            "{}", encoding="utf-8")
        named = tmp_path / "named.json"
        named.write_text("{}", encoding="utf-8")

        for argv in ([], ["--policy-file", str(named)]):
            with pytest.raises(SystemExit) as stopped:
                self._main(monkeypatch, tmp_path, *argv)

            assert stopped.value.code == 2
            assert "exists as well" in capsys.readouterr().err


# ===========================================================================
# A real server process
# ===========================================================================

def _appdata_with_rules(tmp_path, content):
    appdata = tmp_path / "appdata"
    (appdata / "mcp-sap-gui").mkdir(parents=True)
    (appdata / "mcp-sap-gui" / "systems.json").write_text(content, encoding="utf-8")
    return appdata


class TestARealServer:
    """Started as a client starts it, as ``__main__``: the module the tools
    live in has to be the one that holds the rules."""

    async def _refusal(self, appdata):
        transport = StdioTransport(
            command=sys.executable, args=server_args(appdata),
            env={"MCP_SAP_GUI_POLICY_FILE": ""})
        async with Client(transport, init_timeout=30) as client:
            result = await client.call_tool(
                "sap_execute_transaction", {"tcode": "SE38"}, raise_on_error=False)
        assert result.is_error
        return _text(result)

    async def test_the_running_server_goes_by_the_file(self, empty_appdata, tmp_path):
        """No SAP here, so no transaction starts either way. Without the
        file SE38 is refused by the general policy at once. With it the
        policy depends on the system, which the server asks the session
        for first: the call ends at the missing session, not at the
        policy."""
        with_rules = _appdata_with_rules(
            tmp_path, '{"systems": {"DEV/100": {"transactions": "open"}}}')

        assert "SE38 is blocked by security policy" in await self._refusal(empty_appdata)
        assert "blocked by security policy" not in await self._refusal(with_rules)

    def test_a_key_that_is_not_enforced_stops_the_process(self, tmp_path):
        appdata = _appdata_with_rules(tmp_path, '{"default": {"attach": "deny"}}')

        result = subprocess.run(
            [sys.executable, *server_args(appdata)],
            capture_output=True, text=True, timeout=60,
            env={**__import__("os").environ, "MCP_SAP_GUI_POLICY_FILE": ""})

        assert result.returncode == 2
        assert 'rules per system: ' in result.stderr
        assert 'sets "attach"' in result.stderr
