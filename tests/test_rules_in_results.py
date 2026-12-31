"""The rules in force, in the result of an attach and of
``sap_get_session_info``.

From the accepted format: the attach result and ``sap_get_session_info``
carry the rule in force for the system, and which layer set each part. It
is for the assistant, so that the user hears at the start of a task, not at
its last step, that a save is refused on this system.

What is tested:

- ``rules`` lists every layer a transaction has to pass, in the order the
  check asks them, and the rule for a save, each with the file that set it.
  The tables below are written out by hand.
- It says what the checks do: the layers are those of
  ``_transaction_layers`` (which tests/test_show_policy.py holds to the
  check), and the rule is the one ``_save_rule`` gives.
- Without rules that depend on the system no result changes, and the system
  is not read for it.
- A session without a system and client gets the note the checks refuse
  with, and the call still returns.
- It names files, never where a file is, and no launch option.
"""

from __future__ import annotations

import asyncio
import json
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest
from fastmcp import Client

from mcp_sap_gui import server
from mcp_sap_gui.models import SessionInfo
from mcp_sap_gui.systems import MACHINE, USER, parse_systems_file
from tests.test_attach import DEV_1, QAS_1, FakeCtx, _connections

MACHINE_PATH = r"C:\Program Files\corp\sap-rules.json"
USER_PATH = r"C:\Users\TESTUSER\AppData\Roaming\mcp-sap-gui\systems.json"
POLICY_PATH = r"C:\Users\TESTUSER\AppData\Roaming\mcp-sap-gui\policy.json"

MACHINE_RULES = """{
  "default": {"transactions": {"preset": "open", "block": ["F-*", "FB*"]}},
  "systems": {
    "PRD":     {"transactions": "strict"},
    "DEV/100": {"transactions": "open"},
    "QAS":     {"save": "deny"}
  }
}"""
USER_RULES = """{
  "default": {"save": "ask-user"},
  "systems": {
    "DEV/100": {"transactions": "open", "save": "ask"},
    "PRD/100": {"transactions": {"allow": ["SE38"]}}
  }
}"""

MACHINE_FILE = "machine-wide file"
USER_FILE = "systems.json"
BLOCKS = "preset 'open', also blocks F-*, FB*"


def _deny_note(system):
    return ("A save (F11, the Save button, a popup answer that may save) is "
            f"refused on {system}, and so is what looks like a save or a post "
            "(a menu entry, a button such as Post or Activate). Leave every "
            "save there to the user, who can save in SAP GUI. Tell the user now.")


# With both files and no launch option. The general policy is the built-in
# preset "default"; it is asked only where the user's file has no
# "transactions" for the system.
BOTH = {
    ("DEV", "100"): {
        "system": "DEV/100",
        "transactions": [
            {"set_by": MACHINE_FILE, "entry": "DEV/100", "policy": "preset 'open'"},
            {"set_by": USER_FILE, "entry": "DEV/100", "policy": "preset 'open'"},
        ],
        "save": {"rule": "ask", "set_by": USER_FILE, "entry": "DEV/100"},
    },
    ("DEV", "200"): {
        "system": "DEV/200",
        "transactions": [
            {"set_by": MACHINE_FILE, "entry": "default", "policy": BLOCKS},
            {"set_by": "built-in", "policy": "preset 'default'"},
        ],
        "save": {"rule": "ask-user", "set_by": USER_FILE, "entry": "default"},
    },
    ("PRD", "100"): {
        "system": "PRD/100",
        "transactions": [
            {"set_by": MACHINE_FILE, "entry": "PRD", "policy": "preset 'strict'"},
            {"set_by": USER_FILE, "entry": "PRD/100",
             "policy": "preset 'default', also allows SE38"},
        ],
        "save": {"rule": "ask-user", "set_by": USER_FILE, "entry": "default"},
    },
    ("QAS", "100"): {
        "system": "QAS/100",
        "transactions": [
            {"set_by": MACHINE_FILE, "entry": "default", "policy": BLOCKS},
            {"set_by": "built-in", "policy": "preset 'default'"},
        ],
        # Of two rules the stricter counts: the machine-wide deny.
        "save": {"rule": "deny", "set_by": MACHINE_FILE, "entry": "QAS",
                 "note": _deny_note("QAS/100")},
    },
}
# The session reports the system ID in small letters: the rule is the same.
BOTH[("dev", "100")] = BOTH[("DEV", "100")]

LAUNCH = dict(blocked_transactions=["*"], allowed_exceptions=["SE38", "VA01"],
              policy_preset="strict", policy_from_launch=True)
CONFIGS = {
    "the user's file": dict(user=USER_RULES),
    "the machine-wide file": dict(machine=MACHINE_RULES),
    "both files": dict(machine=MACHINE_RULES, user=USER_RULES),
    "both and a launch option": dict(
        machine=MACHINE_RULES, user=USER_RULES, **LAUNCH),
    "both and the allowlist": dict(
        machine=MACHINE_RULES, user=USER_RULES,
        allowed_transactions=["VA01", "FB01", "SE38"]),
    "both and the per-user policy file": dict(
        machine=MACHINE_RULES, user=USER_RULES, policy_source=POLICY_PATH),
    "a machine-wide file with save alone": dict(
        machine='{"default": {"save": "deny"}}'),
    "the user's file with save alone": dict(
        user='{"systems": {"PRD": {"save": "deny"}}}'),
}
SYSTEMS = [("DEV", "100"), ("DEV", "200"), ("PRD", "100"), ("PRD", "200"),
           ("QAS", "100"), ("XYZ", "000")]
NO_SYSTEM = [None, ("DEV", None), ("DEV", ""), (None, None), ("DEV", "abc"),
             ("", "100"), "DEV/100", ("DEV",)]


def _normalize(code):
    return server._normalize_transaction_code(code)


@pytest.fixture
def use(monkeypatch):
    def _use(machine=None, user=None, **settings):
        cfg = server.ServerConfig(
            machine_rules=None if machine is None else parse_systems_file(
                machine.encode("utf-8"), MACHINE_PATH, _normalize, kind=MACHINE),
            user_rules=None if user is None else parse_systems_file(
                user.encode("utf-8"), USER_PATH, _normalize, kind=USER),
            **settings)
        monkeypatch.setattr(server, "config", cfg)
        return cfg
    return _use


# ===========================================================================
# What it says
# ===========================================================================

class TestWhatItSays:
    @pytest.mark.parametrize("system", list(BOTH))
    def test_with_both_files(self, use, system):
        use(machine=MACHINE_RULES, user=USER_RULES)

        assert server._rules_in_force(system) == BOTH[system]

    def test_a_launch_option_is_a_layer_on_every_system(self, use):
        use(machine=MACHINE_RULES, user=USER_RULES, **LAUNCH)
        launch = {"set_by": "launch options",
                  "policy": "preset 'strict', also allows SE38, VA01"}

        # Where the user's file sets "transactions" it no longer stands in
        # for that policy: both are asked, the launch option first.
        assert server._rules_in_force(("DEV", "100"))["transactions"] == [
            BOTH[("DEV", "100")]["transactions"][0], launch,
            BOTH[("DEV", "100")]["transactions"][1]]
        assert server._rules_in_force(("DEV", "200"))["transactions"] == [
            BOTH[("DEV", "200")]["transactions"][0], launch]

    def test_the_allowlist_is_the_last_layer(self, use):
        use(machine=MACHINE_RULES, user=USER_RULES,
            allowed_transactions=["VA01", "FB01", "SE38"])

        assert server._rules_in_force(("DEV", "100"))["transactions"] == [
            *BOTH[("DEV", "100")]["transactions"],
            {"set_by": "launch options", "only": ["VA01", "FB01", "SE38"]}]

    def test_a_general_policy_from_the_users_policy_file(self, use):
        use(machine=MACHINE_RULES, user=USER_RULES, policy_source=POLICY_PATH)

        assert server._rules_in_force(("DEV", "200"))["transactions"][1] == {
            "set_by": "policy.json", "policy": "preset 'default'"}

    def test_a_file_that_sets_a_save_alone(self, use):
        use(machine='{"default": {"save": "deny"}}')

        assert server._rules_in_force(("DEV", "100")) == {
            "system": "DEV/100",
            "transactions": [
                {"set_by": "built-in", "policy": "preset 'default'"}],
            "save": {"rule": "deny", "set_by": MACHINE_FILE,
                     "entry": "default", "note": _deny_note("DEV/100")},
        }

    def test_where_no_entry_sets_a_save_it_is_asked_about(self, use):
        use(user='{"systems": {"PRD": {"save": "deny"}}}')

        assert server._rules_in_force(("DEV", "100"))["save"] == {
            "rule": "ask", "set_by": "built-in"}
        assert server._rules_in_force(("PRD", "100"))["save"] == {
            "rule": "deny", "set_by": USER_FILE, "entry": "PRD",
            "note": _deny_note("PRD/100")}

    def test_only_a_refused_save_has_a_note(self, use):
        for settings in CONFIGS.values():
            use(**settings)
            for system in SYSTEMS:
                save = server._rules_in_force(system)["save"]
                assert ("note" in save) == (save["rule"] == "deny")


# ===========================================================================
# It says what the checks do
# ===========================================================================

SET_BY = {"machine": MACHINE_FILE, "system": USER_FILE,
          "launch": "launch options", "allowlist": "launch options"}
CODES = ["SE38", "SU01", "VA01", "FB01", "F-02", "MM03", "EX", "/SCWM/MON"]


class TestItSaysWhatTheChecksDo:
    @pytest.mark.parametrize("name", list(CONFIGS))
    def test_one_entry_for_each_layer_of_the_check_in_its_order(self, use, name):
        cfg = use(**CONFIGS[name])
        general = "built-in" if cfg.policy.source == "preset" else "policy.json"

        for system in SYSTEMS:
            said = server._rules_in_force(system)["transactions"]
            layers = server._transaction_layers(system)

            assert [entry["set_by"] for entry in said] == [
                SET_BY.get(layer["layer"], general) for layer in layers]
            for entry, layer in zip(said, layers):
                assert entry.get("entry") == layer.get("entry")
                if "codes" in layer:
                    assert entry["only"] == layer["codes"]
                else:
                    assert entry["policy"] == server._policy_words(layer["policy"])

    @pytest.mark.parametrize("name", list(CONFIGS))
    def test_the_layer_that_refuses_a_code_is_in_the_list(self, use, name):
        cfg = use(**CONFIGS[name])
        general = "built-in" if cfg.policy.source == "preset" else "policy.json"
        refused = 0

        for system in SYSTEMS:
            said = server._rules_in_force(system)["transactions"]
            layers = [layer["layer"]
                      for layer in server._transaction_layers(system)]
            for code in CODES:
                refusal = server._transaction_refusal(code, system)
                if refusal is None:
                    continue
                refused += 1
                # The entry at the place of the layer that refuses names
                # the file the refusal is about.
                entry = said[layers.index(refusal.layer)]
                assert entry["set_by"] == SET_BY.get(refusal.layer, general), (
                    name, system, code)
        assert refused, "every configuration here refuses something"

    @pytest.mark.parametrize("name", list(CONFIGS))
    def test_the_rule_for_a_save_is_the_one_the_save_goes_by(self, use, name):
        use(**CONFIGS[name])

        for system in SYSTEMS:
            said = server._rules_in_force(system)["save"]
            rule = server._save_rule(system)

            assert said["rule"] == rule.mode
            assert said.get("entry", "") == rule.entry
            assert said["set_by"] == {
                MACHINE: MACHINE_FILE, USER: USER_FILE}.get(rule.layer, "built-in")

    @pytest.mark.parametrize("name", list(CONFIGS))
    def test_the_system_is_the_one_the_rules_were_looked_up_by(self, use, name):
        use(**CONFIGS[name])

        for sid, client in SYSTEMS:
            assert server._rules_in_force((sid, client))["system"] == (
                f"{sid}/{client}")


# ===========================================================================
# A session without a system and client
# ===========================================================================

NOT_LOGGED_ON = (
    "This session reports no system ID and client to look the rules per "
    "system up by: a session that is not logged on has no client yet. While "
    "that is so, ")


class TestNoSystem:
    @pytest.mark.parametrize("system", NO_SYSTEM)
    def test_it_says_what_is_refused_meanwhile(self, use, system):
        use(machine=MACHINE_RULES, user=USER_RULES)

        assert server._rules_in_force(system) == {
            "system": None,
            "note": NOT_LOGGED_ON
            + "no transaction is started and no save is sent.",
        }

    @pytest.mark.parametrize("system", NO_SYSTEM)
    def test_and_the_checks_do_refuse(self, use, system):
        use(machine=MACHINE_RULES, user=USER_RULES)

        with pytest.raises(ValueError, match="reports no system ID and client"):
            server._transaction_refusal("VA01", system)
        with pytest.raises(ValueError, match="reports no system ID and client"):
            server._save_rule(system)

    def test_only_what_depends_on_the_system_is_named(self, use):
        use(user='{"systems": {"PRD": {"save": "deny"}}}')
        assert server._rules_in_force(("DEV", None)) == {
            "system": None, "note": NOT_LOGGED_ON + "no save is sent."}
        # Nothing about transactions depends on the system there.
        assert server._transaction_refusal("VA01", ("DEV", None)) is None

        use(user='{"systems": {"DEV/100": {"transactions": "open"}}}')
        assert server._rules_in_force(("DEV", None)) == {
            "system": None,
            "note": NOT_LOGGED_ON + "no transaction is started."}
        assert server._save_rule(("DEV", None)).mode == "ask"


# ===========================================================================
# What it never says
# ===========================================================================

class TestWhatItNeverSays:
    @pytest.mark.parametrize("name", list(CONFIGS))
    def test_no_place_of_a_file_and_no_launch_option(self, use, name):
        use(**CONFIGS[name], client_approves=["save"])

        for system in [*SYSTEMS, *NO_SYSTEM]:
            text = json.dumps(server._rules_in_force(system))

            assert "\\\\" not in text and ":/" not in text, text
            for word in ("Program Files", "AppData", "corp", "TESTUSER",
                         "sap-rules", "--", "approves", "confirmed_by_launch",
                         "registry", "HKEY"):
                assert word not in text, (word, text)

    def test_a_refused_save_is_not_called_impossible(self, use):
        use(machine='{"default": {"save": "deny"}}')

        note = server._rules_in_force(("DEV", "100"))["save"]["note"]

        # The server refuses the saves it recognises; it is no lock.
        assert "refused on DEV/100" in note
        for word in ("cannot be saved", "nothing can", "saves nothing",
                     "impossible", "read-only"):
            assert word not in note


# ===========================================================================
# In the results of the tools
# ===========================================================================

class Sessions:
    """A controller as the tools use it: it attaches, logs on and reports,
    and counts how often the system of the session was read."""

    def __init__(self, connections=(), system=("DEV", "100")):
        self._connections = list(connections)
        self._system = system
        self.system_reads = 0
        self._session = None

    def list_connections(self):
        return self._connections

    def disconnect(self):
        self._session = None

    def _info(self, system, client, user="TESTUSER", number=1):
        return SessionInfo(
            system_name=system, system_number="00", client=client, user=user,
            language="EN", transaction="SESSION_MANAGER", program="SAPMSYST",
            screen_number=100, session_number=number)

    def connect_to_existing_session(self, connection_index=0, session_index=0):
        sess = self._connections[connection_index]["sessions"][session_index]
        self._session = SimpleNamespace(Id=sess["id"])
        self._system = (sess["system"], sess["client"])
        return self._info(sess["system"], sess["client"],
                          number=sess["session_number"])

    def connect(self, **_ignored):
        self._session = SimpleNamespace(Id="/app/con[0]/ses[0]")
        return self._info(*self._system)

    def get_session_info(self):
        return self._info(*self._system)

    def session_system(self):
        self.system_reads += 1
        if isinstance(self._system, Exception):
            raise self._system
        return self._system


@pytest.fixture
def tools(monkeypatch, use):
    def setup(controller, **settings):
        use(**settings)

        async def com(fn):
            return fn()

        monkeypatch.setattr(server, "_com", com)
        monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
        monkeypatch.setattr(server, "_session_mgr", None)
        return controller
    return setup


def _run(coro):
    return asyncio.run(coro)


OPEN = [_connections(DEV_1), _connections(QAS_1, index=1)]
BOTH_FILES = dict(machine=MACHINE_RULES, user=USER_RULES)
# The session QAS_1 is in client 200.
QAS_200 = {**BOTH[("QAS", "100")], "system": "QAS/200",
           "save": {**BOTH[("QAS", "100")]["save"],
                    "note": _deny_note("QAS/200")}}


class TestInTheResults:
    def test_sap_get_session_info(self, tools):
        controller = tools(Sessions(system=("DEV", "200")), **BOTH_FILES)

        result = _run(server.sap_get_session_info(FakeCtx()))

        assert result["system_name"] == "DEV" and result["client"] == "200"
        assert result["rules"] == BOTH[("DEV", "200")]
        assert controller.system_reads == 1

    def test_an_attach_by_index(self, tools):
        tools(Sessions(OPEN), **BOTH_FILES)

        result = _run(server.sap_connect_existing(
            FakeCtx(), connection_index=1, session_index=0))

        assert result["chosen_by"] == "index"
        assert result["rules"] == QAS_200

    def test_an_attach_by_name(self, tools):
        tools(Sessions(OPEN), **BOTH_FILES)

        result = _run(server.sap_connect_existing(FakeCtx(), system="DEV"))

        assert result["chosen_by"] == "named"
        assert result["rules"] == BOTH[("DEV", "100")]

    def test_an_attach_picked_in_the_dialog(self, tools, monkeypatch):
        tools(Sessions(OPEN), **BOTH_FILES)
        monkeypatch.setattr(server.config, "confirmation_floor", ["attach"])

        result = _run(server.sap_connect_existing(FakeCtx(pick=1)))

        assert result["chosen_by"] == "dialog"
        assert result["rules"] == QAS_200

    def test_a_logon(self, tools, monkeypatch):
        for name in ("SAP_USER", "SAP_PASSWORD", "SAP_CLIENT", "SAP_LANGUAGE"):
            monkeypatch.delenv(name, raising=False)
        tools(Sessions(system=("PRD", "100")), **BOTH_FILES)

        result = _run(server.sap_connect("DEV entry", FakeCtx()))

        assert result["system_name"] == "PRD"
        assert result["rules"] == BOTH[("PRD", "100")]

    def test_a_session_that_is_not_logged_on(self, tools):
        tools(Sessions(system=("DEV", None)), **BOTH_FILES)

        result = _run(server.sap_get_session_info(FakeCtx()))

        assert result["system_name"] == "DEV"
        assert result["rules"] == {
            "system": None,
            "note": NOT_LOGGED_ON
            + "no transaction is started and no save is sent."}

    def test_a_system_that_cannot_be_read_does_not_fail_the_call(self, tools):
        controller = tools(Sessions(OPEN), **BOTH_FILES)

        def gone():
            raise RuntimeError("The session is gone")

        controller.session_system = gone

        result = _run(server.sap_connect_existing(FakeCtx(), system="DEV"))

        assert result["system_name"] == "DEV" and result["chosen_by"] == "named"
        assert result["rules"]["system"] is None
        assert result["rules"]["note"].startswith(NOT_LOGGED_ON)

    def test_a_fault_in_the_report_does_not_fail_the_call(
            self, tools, monkeypatch, caplog):
        tools(Sessions(OPEN), **BOTH_FILES)

        def broken(system):
            raise KeyError("layer")

        monkeypatch.setattr(server, "_rules_in_force", broken)

        with caplog.at_level("WARNING", logger="mcp_sap_gui.server"):
            result = _run(server.sap_connect_existing(FakeCtx(), system="QAS"))

        assert result["system_name"] == "QAS" and result["chosen_by"] == "named"
        assert result["rules"] == {
            "system": None,
            "note": "The rules for this system could not be shown here. "
                    "They are in force all the same."}
        assert "could not be reported" in caplog.text
        # The check itself is untouched: the save is refused on QAS.
        assert server._save_rule(("QAS", "200")).mode == "deny"

    @pytest.mark.parametrize("settings", [
        dict(),
        # Files that set nothing a check depends on.
        dict(user="{}", machine="{}"),
        dict(user='{"default": {"save": "ask"}}'),
        dict(**LAUNCH, allowed_transactions=["VA01"]),
    ])
    def test_without_rules_per_system_no_result_changes(self, tools, settings):
        controller = tools(Sessions(OPEN), **settings)

        def never():
            raise AssertionError("the system was read for nothing")

        controller.session_system = never

        results = [
            _run(server.sap_get_session_info(FakeCtx())),
            _run(server.sap_connect_existing(FakeCtx())),
            _run(server.sap_connect_existing(FakeCtx(), system="QAS")),
            _run(server.sap_connect("DEV entry", FakeCtx())),
        ]

        for result in results:
            assert "rules" not in result

    @pytest.mark.parametrize("settings,system", [
        # Each of the two keys alone makes a check depend on the system.
        (dict(user='{"systems": {"PRD": {"save": "deny"}}}'), "PRD/100"),
        (dict(machine='{"default": {"save": "ask-user"}}'), "PRD/100"),
        (dict(user='{"systems": {"PRD/100": {"transactions": "open"}}}'),
         "PRD/100"),
        (dict(machine='{"systems": {"PRD": {"transactions": "strict"}}}'),
         "PRD/100"),
    ])
    def test_one_key_in_one_file_is_enough(self, tools, settings, system):
        controller = tools(Sessions(system=("PRD", "100")), **settings)

        result = _run(server.sap_get_session_info(FakeCtx()))

        assert result["rules"]["system"] == system
        assert controller.system_reads == 1

    def test_the_other_keys_of_a_result_stay(self, tools):
        tools(Sessions(OPEN))
        before = [_run(server.sap_get_session_info(FakeCtx())),
                  _run(server.sap_connect_existing(FakeCtx(), system="DEV"))]
        tools(Sessions(OPEN), **BOTH_FILES)
        after = [_run(server.sap_get_session_info(FakeCtx())),
                 _run(server.sap_connect_existing(FakeCtx(), system="DEV"))]

        for old, new in zip(before, after):
            assert list(new) == [*old, "rules"]
            assert {key: new[key] for key in old} == old


class TestTheConfirmationPoints:
    """sap_set_confirmation_points lists save as always on. Where a rule per
    system decides at a save, that alone was wrong (seen with a system whose
    saves need no question)."""

    @pytest.fixture
    def points(self, tools, monkeypatch):
        def _points(**settings):
            controller = tools(Sessions(OPEN), **settings)
            manager = MagicMock()
            manager.get_confirmation_points.return_value = set()
            monkeypatch.setattr(server, "_session_mgr", manager)
            monkeypatch.setattr(server, "_forget_when_session_ends", lambda *a: None)
            monkeypatch.setattr(server, "_session_key", lambda ctx: "one")
            result = _run(server.sap_set_confirmation_points(["field_writes"], FakeCtx()))
            assert controller.system_reads == 0
            return result
        return _points

    @pytest.mark.parametrize("settings", [
        dict(user='{"systems": {"DEV/100": {"save": "allow"}}}'),
        dict(user='{"systems": {"PRD": {"save": "deny"}}}'),
        dict(machine='{"default": {"save": "ask-user"}}'),
    ])
    def test_a_rule_for_saves_is_named(self, points, settings):
        result = points(**settings)
        assert result["always_on"] == ["save"]
        assert "rules.save" in result["save_note"]

    @pytest.mark.parametrize("settings", [
        {},
        dict(user='{"default": {"save": "ask"}}'),
        dict(user='{"systems": {"PRD": {"transactions": "strict"}}}'),
    ])
    def test_without_one_the_result_is_as_before(self, points, settings):
        assert "save_note" not in points(**settings)


# ===========================================================================
# Through a client, with the controller's own read of the system
# ===========================================================================

def _info(system="QAS", client="100", user="TESTUSER"):
    return SimpleNamespace(
        SystemName=system, SystemNumber="00", Client=client, User=user,
        Language="EN", Transaction="SESSION_MANAGER",
        Program="SAPLSMTR_NAVIGATION", ScreenNumber=100, SessionNumber=1,
        ScriptingModeReadOnly=False)


async def _session_info(info):
    async with Client(server.mcp) as client:
        await client.call_tool("sap_get_session_info", {}, raise_on_error=False)
        [managed] = server._session_mgr._sessions.values()
        managed.controller._session = SimpleNamespace(Info=info, Busy=False)
        result = await client.call_tool("sap_get_session_info", {})
        return result.data


class TestThroughAClient:
    async def test_the_rules_reach_the_client(self, use):
        use(**BOTH_FILES)

        data = await _session_info(_info())

        assert data["system_name"] == "QAS"
        assert data["rules"] == BOTH[("QAS", "100")]

    async def test_a_logon_screen_has_no_rules_to_show(self, use):
        # As seen on SAP GUI 8.10: a logon screen reports the system, the
        # client 000 and no user. The rule is never looked up by that client.
        use(**BOTH_FILES)

        data = await _session_info(_info(client="000", user=""))

        assert data["rules"]["system"] is None
        assert data["rules"]["note"].startswith(NOT_LOGGED_ON)

    async def test_without_rules_the_result_has_no_such_key(self, use):
        use()

        data = await _session_info(_info())

        assert data["system_name"] == "QAS" and "rules" not in data
