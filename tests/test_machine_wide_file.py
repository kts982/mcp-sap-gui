"""The machine-wide rules file: an administrator names it, it can only tighten.

From the accepted format:

- One registry value names the file:
  ``HKEY_LOCAL_MACHINE\\SOFTWARE\\Policies\\mcp-sap-gui``, value
  ``SystemsFile``. It has the format of the user's ``systems.json``, and
  every value is accepted on every entry: nothing in it can loosen.
- A transaction starts only when every layer permits it. Where the
  machine-wide rule sets ``transactions`` for the system, the code has to
  pass that too, whatever the user's files and the launch options say. A key
  the file does not set limits nothing.
- For a save the stricter of the machine's and the user's value counts:
  ``deny``, then ``ask-user``, then ``ask``.
- The registry value set and its file missing or unreadable stops the
  start. So do two registry views that name different files.

The tables of expected verdicts are written out by hand.
"""

from __future__ import annotations

import asyncio
import hashlib
import json
import logging
import os
import subprocess
import sys
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult

from mcp_sap_gui import confirmation, server, systems
from mcp_sap_gui.policy import PolicyError
from mcp_sap_gui.systems import (
    MACHINE,
    MACHINE_NO_START,
    USER,
    load_machine_systems_file,
    machine_file_path,
    parse_systems_file,
)
from tests.stdio_launcher import server_args
from tests.test_popup_save_gate import SAVE_FIRST, _open
from tests.test_save_per_system import (
    POPUP_IDS,
    POPUP_SAVES,
    REAL_THRESHOLD,
    SAVE_IDS,
    SAVES,
    YES_BUTTON,
    _confirmations,
    _Ctx,
    _Popups,
    _save_controller,
    _sent,
)

# The lookup itself, before conftest replaces it for every test.
REAL_MACHINE_VALUES = systems._machine_values

windows_only = pytest.mark.skipif(
    sys.platform != "win32", reason="Windows paths")

OKCD = "wnd[0]/tbar[0]/okcd"
REG_SZ, REG_EXPAND_SZ, REG_BINARY, REG_DWORD, REG_MULTI_SZ = 1, 2, 3, 4, 7

VALUE_SHOWN = (
    r"HKEY_LOCAL_MACHINE\SOFTWARE\Policies\mcp-sap-gui, value SystemsFile")
NO_START = (
    "The server does not start: the machine-wide rules can only tighten, so "
    "going on without them could be looser than they are. An administrator "
    "of this PC has to correct it.")

# Where the file is, in the tests that do not read one. No refusal may show
# it: a refusal goes to the assistant.
MACHINE_PATH = r"C:\ProgramData\corp\sap-rules.json"
WHO = (
    "Only an administrator of this PC can change this, in that file. The "
    "user's own files and the launch options cannot loosen it.")
NOT_FROM_INSIDE = (
    " It cannot be changed from inside the session - tell the user instead "
    "of looking for another way in.")


def _normalize(code):
    return server._normalize_transaction_code(code)


def _machine(text, path=MACHINE_PATH):
    return parse_systems_file(
        text.encode("utf-8"), path, _normalize, kind=MACHINE)


def _user(text):
    return parse_systems_file(
        text.encode("utf-8"), "systems.json", _normalize, kind=USER)


@pytest.fixture
def use(monkeypatch):
    """Put a configuration in force: the machine-wide rules and the user's,
    each as text or None for no file."""
    def _use(machine=None, user=None, **settings):
        cfg = server.ServerConfig(
            machine_rules=None if machine is None else _machine(machine),
            user_rules=None if user is None else _user(user),
            **settings)
        monkeypatch.setattr(server, "config", cfg)
        return cfg
    return _use


def _named(monkeypatch, *values):
    """Make the registry hold *values*: (view, data, type) for each view."""
    monkeypatch.setattr(systems, "_machine_values", lambda: list(values))


# ===========================================================================
# The registry value
# ===========================================================================

class TestTheRegistryValue:
    def test_its_name(self):
        assert systems.MACHINE_KEY == r"SOFTWARE\Policies\mcp-sap-gui"
        assert systems.MACHINE_VALUE == "SystemsFile"
        assert systems.MACHINE_VALUE_SHOWN == VALUE_SHOWN
        assert MACHINE_NO_START == NO_START

    def test_not_set_is_no_file(self):
        assert machine_file_path() is None
        assert load_machine_systems_file(_normalize) is None

    @pytest.mark.parametrize("views", [
        ("64-bit",), ("32-bit",), ("64-bit", "32-bit")])
    def test_set_in_one_view_or_in_both(self, monkeypatch, tmp_path, views):
        path = str(tmp_path / "rules.json")
        _named(monkeypatch, *[(view, path, REG_SZ) for view in views])

        assert machine_file_path() == path

    @windows_only
    def test_two_spellings_of_one_file_are_one_file(self, monkeypatch):
        _named(monkeypatch,
               ("64-bit", r"C:\Rules\systems.json", REG_SZ),
               ("32-bit", "c:/rules/sub/../SYSTEMS.JSON", REG_SZ))

        assert machine_file_path() == r"C:\Rules\systems.json"

    def test_two_files_stop_the_start(self, monkeypatch, tmp_path):
        first, second = str(tmp_path / "a.json"), str(tmp_path / "b.json")
        _named(monkeypatch,
               ("64-bit", first, REG_SZ), ("32-bit", second, REG_SZ))

        with pytest.raises(PolicyError) as refused:
            machine_file_path()

        assert str(refused.value) == (
            f"The registry value {VALUE_SHOWN} names two files: {first!r} in "
            f"the 64-bit view of the registry and {second!r} in the 32-bit "
            f"view. It has to name one machine-wide rules file. {NO_START}")

    @pytest.mark.parametrize("data,kind", [
        ("PATH", REG_EXPAND_SZ),
        (1, REG_DWORD),
        (["PATH"], REG_MULTI_SZ),
        (b"PATH", REG_BINARY),
        (None, REG_SZ),
        ("PATH", 0),
    ], ids=["with variables", "a number", "several texts", "bytes",
            "no text", "no type"])
    def test_a_value_that_is_no_plain_text(self, monkeypatch, tmp_path, data, kind):
        """Also a path that would be fine as plain text: REG_EXPAND_SZ takes
        its variables from the environment, which the starting program
        sets."""
        path = str(tmp_path / "rules.json")
        if data == "PATH":
            data = path
        elif data == ["PATH"]:
            data = [path]
        _named(monkeypatch, ("64-bit", data, kind))

        with pytest.raises(PolicyError) as refused:
            machine_file_path()

        assert str(refused.value) == (
            f"The registry value {VALUE_SHOWN} (64-bit view) is not a plain "
            "text value (REG_SZ). It has to name the machine-wide rules "
            f"file with its full path, without variables. {NO_START}")

    def test_each_view_is_checked(self, monkeypatch, tmp_path):
        path = str(tmp_path / "rules.json")
        _named(monkeypatch,
               ("64-bit", path, REG_SZ), ("32-bit", path, REG_EXPAND_SZ))

        with pytest.raises(PolicyError, match=r"\(32-bit view\) is not a plain"):
            machine_file_path()

    @pytest.mark.parametrize("data", [
        "",
        " ",
        "systems.json",
        r"rules\systems.json",
        r"..\rules\systems.json",
        r"\rules\systems.json",
        "C:systems.json",
        '"C:\\rules\\systems.json"',
        r"%ProgramData%\mcp-sap-gui\systems.json",
    ])
    def test_a_value_that_is_no_full_path(self, monkeypatch, data):
        """A path from the working directory, or from the drive the process
        is on, could be moved by the program that starts the server."""
        _named(monkeypatch, ("64-bit", data, REG_SZ))

        with pytest.raises(PolicyError) as refused:
            machine_file_path()

        assert str(refused.value) == (
            f"The registry value {VALUE_SHOWN} (64-bit view) holds {data!r}, "
            "which is not a full path. It has to name the machine-wide "
            "rules file from the drive or the share on, such as "
            rf"C:\Program Files\mcp-sap-gui\systems.json. {NO_START}")

    @windows_only
    @pytest.mark.parametrize("data", [
        r"C:\Program Files\mcp-sap-gui\systems.json",
        "C:/Program Files/mcp-sap-gui/systems.json",
        r"\\fileserver\policies\sap\systems.json",
    ])
    def test_a_drive_or_a_share_is_a_full_path(self, monkeypatch, data):
        _named(monkeypatch, ("64-bit", data, REG_SZ))

        assert machine_file_path() == data


class _Key:
    def __init__(self, answer):
        self.answer = answer

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False


class _Registry:
    """A stand-in for the ``winreg`` module. *views* gives, for the 64-bit
    and the 32-bit view: "no key", "no value", an exception to raise when
    the key is opened, ("at the value", exception), or (data, type)."""

    HKEY_LOCAL_MACHINE = "HKLM"
    KEY_QUERY_VALUE = 0x0001
    KEY_WOW64_64KEY = 0x0100
    KEY_WOW64_32KEY = 0x0200

    def __init__(self, sixty_four, thirty_two):
        self.views = {self.KEY_WOW64_64KEY: sixty_four,
                      self.KEY_WOW64_32KEY: thirty_two}
        self.opened = []
        self.asked = []

    def OpenKey(self, hive, key, reserved, access):  # noqa: N802
        self.opened.append((hive, key, reserved, access))
        answer = self.views[access & ~self.KEY_QUERY_VALUE]
        if answer == "no key":
            raise FileNotFoundError(2, "The system cannot find the file specified")
        if isinstance(answer, BaseException):
            raise answer
        return _Key(answer)

    def QueryValueEx(self, key, name):  # noqa: N802
        self.asked.append(name)
        answer = key.answer
        if answer == "no value":
            raise FileNotFoundError(2, "The system cannot find the file specified")
        if answer[0] == "at the value":
            raise answer[1]
        return answer


class TestReadingTheRegistry:
    """``systems._machine_values`` itself, against a stand-in for winreg."""

    def _read(self, monkeypatch, sixty_four, thirty_two):
        registry = _Registry(sixty_four, thirty_two)
        monkeypatch.setitem(sys.modules, "winreg", registry)
        return registry, REAL_MACHINE_VALUES

    @pytest.mark.parametrize("sixty_four,thirty_two,expected", [
        ("no key", "no key", []),
        ("no value", "no value", []),
        ("no key", "no value", []),
        (("C:\\a.json", 1), "no key", [("64-bit", "C:\\a.json", 1)]),
        ("no value", ("C:\\a.json", 1), [("32-bit", "C:\\a.json", 1)]),
        (("C:\\a.json", 1), ("C:\\b.json", 2),
         [("64-bit", "C:\\a.json", 1), ("32-bit", "C:\\b.json", 2)]),
        ((7, 4), "no key", [("64-bit", 7, 4)]),
    ])
    def test_what_each_view_holds(
            self, monkeypatch, sixty_four, thirty_two, expected):
        _, read = self._read(monkeypatch, sixty_four, thirty_two)

        assert read() == expected

    def test_what_is_asked_for(self, monkeypatch):
        """The key under HKEY_LOCAL_MACHINE, in both views, for reading."""
        registry, read = self._read(monkeypatch, "no value", "no value")

        read()

        key = r"SOFTWARE\Policies\mcp-sap-gui"
        assert registry.opened == [
            ("HKLM", key, 0, 0x0101), ("HKLM", key, 0, 0x0201)]
        assert registry.asked == ["SystemsFile", "SystemsFile"]

    @pytest.mark.parametrize("sixty_four,thirty_two,view", [
        (PermissionError(13, "Access is denied"), "no key", "64-bit"),
        ("no key", PermissionError(13, "Access is denied"), "32-bit"),
        (("at the value", OSError(5, "Input/output error")), "no key", "64-bit"),
        (("C:\\a.json", 1), ("at the value", OSError(5, "Input/output error")),
         "32-bit"),
    ])
    def test_an_answer_that_is_not_not_there_stops_the_start(
            self, monkeypatch, sixty_four, thirty_two, view):
        """A value that cannot be read may be set."""
        _, read = self._read(monkeypatch, sixty_four, thirty_two)

        with pytest.raises(PolicyError) as refused:
            read()

        text = str(refused.value)
        assert text.startswith(
            f"Cannot read the registry value {VALUE_SHOWN} ({view} view), "
            "which names the machine-wide rules file: ")
        assert text.endswith(f". {NO_START}")

    def test_without_a_registry_there_is_no_file(self, monkeypatch):
        """Not Windows. There is no SAP GUI to drive there either."""
        monkeypatch.setitem(sys.modules, "winreg", None)

        assert REAL_MACHINE_VALUES() == []


# ===========================================================================
# The file
# ===========================================================================

NAMED_BY = (
    " This is the machine-wide rules file, named by the registry value "
    f"{VALUE_SHOWN}. {NO_START}")


class TestTheFile:
    def test_it_is_read_as_the_machine_wide_file(self, machine_file):
        text = '{"default": {"save": "deny"}}'
        path = machine_file(text)

        rules = load_machine_systems_file(_normalize)

        assert (rules.path, rules.kind) == (path, MACHINE)
        assert rules.sha256 == hashlib.sha256(text.encode("utf-8")).hexdigest()
        assert rules.default.save == "deny"

    def test_every_value_is_accepted_on_every_entry(self, machine_file):
        """Nothing in it can loosen, so a loose value needs no named client.
        The user's file refuses the same text."""
        text = ('{"default": {"transactions": "open"},'
                ' "systems": {"PRD": {"transactions": {"allow": ["*"]}}}}')
        machine_file(text)

        rules = load_machine_systems_file(_normalize)

        assert rules.default.transactions.preset == "open"
        assert rules.systems["PRD"].transactions.permits("SE38")
        with pytest.raises(PolicyError, match="only in an entry for one client"):
            _user(text)

    def test_a_missing_file_stops_the_start(self, monkeypatch, tmp_path):
        path = str(tmp_path / "gone" / "rules.json")
        _named(monkeypatch, ("64-bit", path, REG_SZ))

        with pytest.raises(PolicyError) as refused:
            load_machine_systems_file(_normalize)

        text = str(refused.value)
        assert text.startswith(f"Cannot read {path!r}: ")
        assert text.endswith("." + NAMED_BY)

    def test_a_folder_of_that_name_stops_the_start(self, monkeypatch, tmp_path):
        _named(monkeypatch, ("64-bit", str(tmp_path), REG_SZ))

        with pytest.raises(PolicyError) as refused:
            load_machine_systems_file(_normalize)

        text = str(refused.value)
        assert text.startswith(f"Cannot read {str(tmp_path)!r}: ")
        assert text.endswith("." + NAMED_BY)

    @pytest.mark.parametrize("content,said", [
        ('{"default": {"save": "deny"},}', "line 1: not valid JSON"),
        ('{"sytems": {}}', 'line 1: unknown key "sytems"'),
        ('{"default": {"save": "never"}}', '"save" is "never"'),
        ('{"default": {\n "save": "deny", "save": "ask"}}',
         'line 2: the key "save" is set twice'),
        ("[]", "the file must hold one JSON object"),
        ("", "not valid JSON"),
    ])
    def test_a_file_that_is_no_rules_file_stops_the_start(
            self, machine_file, content, said):
        path = machine_file(content)

        with pytest.raises(PolicyError) as refused:
            load_machine_systems_file(_normalize)

        text = str(refused.value)
        assert text.startswith(path) and said in text
        assert text.endswith(NAMED_BY)
        assert ".." not in text.replace(path, "")

    def test_a_message_that_ends_with_a_full_stop_gets_no_second_one(
            self, monkeypatch, tmp_path):
        path = tmp_path / "rules.json"
        path.write_bytes(b'{"default": {"save": "den\xff"}}')
        _named(monkeypatch, ("64-bit", str(path), REG_SZ))

        with pytest.raises(PolicyError) as refused:
            load_machine_systems_file(_normalize)

        assert str(refused.value).endswith(
            "Save the file as UTF-8." + NAMED_BY)


# ===========================================================================
# Transactions: one more layer
# ===========================================================================

# "default" limits every system: everything but two groups of codes. Two
# systems have a rule of their own, and one entry sets another key only.
MACHINE_RULES = """{
  "default": {"transactions": {"preset": "open", "block": ["F-*", "FB*"]}},
  "systems": {
    "PRD":     {"transactions": "strict"},
    "DEV/100": {"transactions": "open"},
    "QAS":     {"save": "deny"}
  }
}"""
# The user opens the trial system and allows one code more on PRD/100.
USER_RULES = """{
  "systems": {
    "DEV/100": {"transactions": "open"},
    "PRD/100": {"transactions": {"allow": ["SE38"]}}
  }
}"""

CODES = ["SE38", "SU01", "VA01", "FB01", "F-02", "EX"]

# With both files and no launch option: the layer that refuses, or None.
# The general policy is the built-in preset "default": it blocks SE38, SU01
# and the session command EX.
#   DEV/100  machine "open", user "open": everything but a session command,
#            which no "open" permits. The machine-wide rule is asked first.
#   DEV/200  machine "default" entry; the user's file has no entry, so the
#            general policy counts.
#   PRD/100  machine "strict": nothing. The user's allow list changes
#            nothing there.
#   PRD/200  the same machine rule; no entry of the user's.
#   QAS/100  the machine entry "QAS" sets no "transactions": "default" does.
BOTH = {
    ("DEV", "100"): {"SE38": None, "SU01": None, "VA01": None, "FB01": None,
                     "F-02": None, "EX": "machine"},
    ("DEV", "200"): {"SE38": "general", "SU01": "general", "VA01": None,
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
    ("PRD", "100"): {"SE38": "machine", "SU01": "machine", "VA01": "machine",
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
    ("PRD", "200"): {"SE38": "machine", "SU01": "machine", "VA01": "machine",
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
    ("QAS", "100"): {"SE38": "general", "SU01": "general", "VA01": None,
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
}

# The machine-wide file alone: no entry of the user's stands in for the
# general policy anywhere.
MACHINE_ALONE = {
    ("DEV", "100"): {"SE38": "general", "SU01": "general", "VA01": None,
                     "FB01": None, "F-02": None, "EX": "machine"},
    ("DEV", "200"): {"SE38": "general", "SU01": "general", "VA01": None,
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
    ("PRD", "100"): {"SE38": "machine", "SU01": "machine", "VA01": "machine",
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
}

# A general policy named by a launch option: "strict" with SE38 and VA01.
# It counts on every system, beside both files.
LAUNCH = {
    ("DEV", "100"): {"SE38": None, "SU01": "launch", "VA01": None,
                     "FB01": "launch", "F-02": "launch", "EX": "machine"},
    ("DEV", "200"): {"SE38": None, "SU01": "launch", "VA01": None,
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
    ("PRD", "100"): {"SE38": "machine", "SU01": "machine", "VA01": "machine",
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
}

# --allowed-transactions VA01 FB01 SE38, beside both files.
ALLOWLIST = {
    ("DEV", "100"): {"SE38": None, "SU01": "allowlist", "VA01": None,
                     "FB01": None, "F-02": "allowlist", "EX": "machine"},
    ("DEV", "200"): {"SE38": "general", "SU01": "general", "VA01": None,
                     "FB01": "machine", "F-02": "machine", "EX": "machine"},
}


def _cases(table):
    return [(system, code, layer)
            for system, codes in table.items()
            for code, layer in codes.items()]


def _layer(code, system):
    refusal = server._transaction_refusal(code, system)
    return None if refusal is None else refusal.layer


class TestTheMachineLayer:
    def test_the_tables_name_every_code(self):
        for table in (BOTH, MACHINE_ALONE, LAUNCH, ALLOWLIST):
            for codes in table.values():
                assert list(codes) == CODES

    @pytest.mark.parametrize("system,code,layer", _cases(BOTH))
    def test_beside_the_users_file(self, use, system, code, layer):
        use(MACHINE_RULES, USER_RULES)

        assert _layer(code, system) == layer

    @pytest.mark.parametrize("system,code,layer", _cases(MACHINE_ALONE))
    def test_alone(self, use, system, code, layer):
        use(MACHINE_RULES)

        assert _layer(code, system) == layer

    @pytest.mark.parametrize("system,code,layer", _cases(LAUNCH))
    def test_beside_a_launch_option(self, use, system, code, layer):
        use(MACHINE_RULES, USER_RULES, blocked_transactions=["*"],
            allowed_exceptions=["SE38", "VA01"], policy_preset="strict",
            policy_from_launch=True)

        assert _layer(code, system) == layer

    @pytest.mark.parametrize("system,code,layer", _cases(ALLOWLIST))
    def test_beside_the_allowed_transactions_option(
            self, use, system, code, layer):
        use(MACHINE_RULES, USER_RULES,
            allowed_transactions=["VA01", "FB01", "SE38"])

        assert _layer(code, system) == layer

    def test_no_file_of_the_users_loosens_it(self, use):
        """Every loose thing the user's files can say, on a system the
        machine-wide rule closes."""
        use('{"systems": {"PRD": {"transactions": "strict"}}}',
            '{"systems": {"PRD/100": {"transactions": '
            '{"preset": "open", "allow": ["*", "EX"]}}}}',
            allowed_exceptions=["*"])

        for code in CODES:
            assert _layer(code, ("PRD", "100")) == "machine"

    def test_it_loosens_nothing(self, use):
        """ "open" in the machine-wide file opens no code the other layers
        refuse: it only says that this layer has no limit."""
        use('{"default": {"transactions": {"preset": "open", "allow": ["EX"]}}}',
            '{"systems": {"DEV/100": {"transactions": "strict"}}}')

        assert _layer("SE38", ("PRD", "100")) == "general"
        assert _layer("EX", ("PRD", "100")) == "general"
        assert _layer("VA01", ("DEV", "100")) == "system"
        assert _layer("VA01", ("PRD", "100")) is None

    def test_a_key_it_does_not_set_limits_nothing(self, use):
        """A file with "save" alone: the transaction policy does not depend
        on the system, and no system is asked for."""
        cfg = use('{"default": {"save": "deny"}}')

        assert cfg.transactions_by_system is False
        assert server._rules_need_system() is False
        assert _layer("VA01", None) is None
        assert _layer("SE38", None) == "general"

    def test_a_system_it_does_not_name_is_not_limited(self, use):
        use('{"systems": {"PRD": {"transactions": "strict"}}}')

        assert _layer("VA01", ("DEV", "100")) is None
        assert _layer("VA01", ("PRD", "100")) == "machine"

    @pytest.mark.parametrize("system", [
        None, ("DEV", None), ("DEV", ""), ("", "100"), ("", ""), ("DEV",),
        "DEV/100", ("DEVX", "100"), ("DEV", "1000"), (b"DEV", "100"),
    ])
    @pytest.mark.parametrize("user,files", [
        (None, "the machine-wide rules file"),
        (USER_RULES, "systems.json and the machine-wide rules file"),
    ])
    def test_without_a_system_nothing_starts(self, use, user, files, system):
        """Never read as "no entry matches": the entry that does match may
        be the strict one."""
        use(MACHINE_RULES, user)

        with pytest.raises(ValueError) as refused:
            server._transaction_refusal("VA01", system)

        assert str(refused.value).startswith(
            "The transaction policy depends on the SAP system here (rules "
            f"per system in {files}), and this session reports no system ID "
            "and client to look the rule up by (got ")

    def test_the_text_names_only_the_file_that_sets_transactions(self, use):
        use('{"default": {"save": "deny"}}', USER_RULES)

        with pytest.raises(ValueError, match=r"\(rules per system in "
                                             r"systems\.json\), and"):
            server._transaction_refusal("VA01", None)


class TestTheRefusalNamesTheMachineLayer:
    def _text(self, code, system, **how):
        with pytest.raises(ValueError) as refused:
            server._enforce_transaction_policy(code, system=system, **how)
        return str(refused.value)

    def test_a_transaction(self, use):
        use(MACHINE_RULES, USER_RULES)

        assert self._text("FB01", ("DEV", "200")) == (
            "Transaction FB01 is blocked by security policy on DEV/200 (the "
            'machine-wide rules file of this PC: "transactions" of its entry '
            f"\"default\", preset 'open'). {WHO}" + NOT_FROM_INSIDE)

    def test_the_entry_and_the_preset_that_count(self, use):
        use(MACHINE_RULES, USER_RULES)

        assert self._text("SE38", ("PRD", "100")) == (
            "Transaction SE38 is blocked by security policy on PRD/100 (the "
            'machine-wide rules file of this PC: "transactions" of its entry '
            f"\"PRD\", preset 'strict'). {WHO}" + NOT_FROM_INSIDE)

    def test_a_session_command(self, use):
        use(MACHINE_RULES, USER_RULES)

        assert self._text("EX", ("DEV", "100")) == (
            "EX is a session command, not a transaction (/nex logs off and "
            "closes every session of the connection, without asking). It is "
            "blocked by security policy on DEV/100 (the machine-wide rules "
            'file of this PC: "transactions" of its entry "DEV/100", preset '
            f"'open'). {WHO}" + NOT_FROM_INSIDE)

    def test_the_command_field_is_named_as_the_way(self, use):
        use(MACHINE_RULES, USER_RULES)

        with pytest.raises(ValueError) as refused:
            server._check_okcode_bypass(OKCD, "/nFB01", system=("DEV", "200"))

        assert str(refused.value).startswith(
            "Transaction FB01 is blocked by security policy (attempted via "
            "command field) on DEV/200 (the machine-wide rules file of this "
            "PC: ")

    def test_the_second_reading_of_a_command_field_value(self, use):
        """/OPT/X without a prefix is /o and PT/X for SAP: it has to pass
        under both names, in this layer as in the others."""
        use('{"default": {"transactions": {"preset": "open", "block": ["PT/*"]}}}')

        with pytest.raises(ValueError) as refused:
            server._check_okcode_bypass(OKCD, "/OPT/X", system=("DEV", "100"))

        assert str(refused.value) == (
            "Command field value '/OPT/X' is blocked by security policy: "
            "SAP reads it as a prefix and the code PT/X, not as /OPT/X, and "
            'the machine-wide rule for DEV/100 ("transactions" of the entry '
            '"default" in the machine-wide rules file of this PC) does not '
            "permit PT/X. Write /n/OPT/X to start /OPT/X.")

    def test_the_other_layers_say_what_they_said(self, use):
        """With the machine-wide file alone a refusal of the general policy
        is the text it is without any rules per system."""
        use()
        plain = self._text("SE38", None)
        use(MACHINE_RULES)

        assert self._text("SE38", ("DEV", "200")) == plain

    def test_and_beside_the_users_file_too(self, use):
        use(None, USER_RULES)
        # The general policy on DEV/200, the user's own entry on PRD/100.
        without = {
            (system, code): self._text(code, system)
            for system, code in [(("DEV", "200"), "SE38"),
                                 (("DEV", "200"), "SU01"),
                                 (("PRD", "100"), "SU01")]
        }
        assert "sets no" in without[("DEV", "200"), "SE38"]
        assert 'entry "PRD/100" in systems.json' in without[("PRD", "100"), "SU01"]
        use('{"default": {"transactions": "open"}}', USER_RULES)

        for (system, code), text in without.items():
            assert self._text(code, system) == text

    def test_no_text_says_where_the_file_is(self, use):
        """A refusal goes to the assistant: it names the file, not the
        place."""
        use(MACHINE_RULES.replace('"QAS":     {"save": "deny"}',
                                  '"QAS":     {"save": "deny"},'
                                  ' "ABC": {"save": "ask-user"}'),
            USER_RULES)
        texts = []
        for system in [*BOTH, ("", ""), None]:
            for code in CODES:
                try:
                    server._enforce_transaction_policy(code, system=system)
                except ValueError as refused:
                    texts.append(str(refused))
            try:
                rule = server._save_rule(system)
            except ValueError as refused:
                texts.append(str(refused))
            else:
                texts.append(server._set_by(rule))
                texts.append(str(server._save_denied(rule, "sap_send_key")))
                texts.append(server._person_only(rule))

        assert len(texts) > 30
        for text in texts:
            assert "ProgramData" not in text and "sap-rules" not in text


class _Com:
    def __init__(self):
        self.calls = 0

    async def __call__(self, fn):
        self.calls += 1
        return fn()


def _controller(system):
    controller = MagicMock(Busy=False)
    controller.scripting_read_only = False
    controller.plan_popup_button.return_value = None
    controller.covered_refusal.return_value = None
    controller.session_system.return_value = system
    return controller


class TestTheTools:
    async def test_a_transaction_the_machine_wide_rule_refuses(self, use):
        use(MACHINE_RULES, USER_RULES)
        controller, com = _controller(("DEV", "200")), _Com()
        with patch.multiple(
                server, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(ValueError, match="machine-wide rules file"):
                await server.sap_execute_transaction("FB01", MagicMock())
            with pytest.raises(ValueError, match="machine-wide rules file"):
                await server.sap_set_field(OKCD, "/nFB01", MagicMock())
            with pytest.raises(ValueError, match="machine-wide rules file"):
                await server.sap_set_batch_fields({OKCD: "/oF-02"}, MagicMock())

        controller.execute_transaction.assert_not_called()
        controller.set_field.assert_not_called()
        controller.set_batch_fields.assert_not_called()

    async def test_and_one_it_permits(self, use):
        use(MACHINE_RULES, USER_RULES)
        controller, com = _controller(("DEV", "100")), _Com()
        controller.execute_transaction.return_value = {"transaction": "FB01"}
        with patch.multiple(
                server, _ctrl=MagicMock(return_value=controller), _com=com):
            result = await server.sap_execute_transaction("FB01", MagicMock())

        assert result == {"transaction": "FB01"}

    async def test_with_the_machine_wide_file_alone_the_system_is_read(self, use):
        """One call on the COM thread: the system, the check, the action."""
        use('{"systems": {"PRD": {"transactions": "strict"}}}')
        controller, com = _controller(("DEV", "100")), _Com()
        with patch.multiple(
                server, _ctrl=MagicMock(return_value=controller), _com=com):
            await server.sap_execute_transaction("VA01", MagicMock())

        assert com.calls == 1
        assert [call[0] for call in controller.mock_calls] == [
            "session_system", "execute_transaction"]

    @pytest.mark.parametrize("points,tool,args", [
        (["transactions"], "sap_execute_transaction", {"tcode": "FB01"}),
        (["field_writes"], "sap_set_field", {"field_id": OKCD, "value": "/nFB01"}),
        (["batch_fields"], "sap_set_batch_fields", {"fields": {OKCD: "/nFB01"}}),
        (["all_writes"], "sap_set_textedit", {"textedit_id": OKCD, "text": "/nFB01"}),
    ])
    async def test_at_a_confirmation_point_the_refusal_comes_before_the_question(
            self, use, points, tool, args):
        """With the machine-wide file alone: the gate reads the system and
        refuses what the file blocks, in the words of the tool itself, and
        nobody is asked about a call that will not run."""
        from mcp_sap_gui.session_manager import SessionManager

        async def call(active):
            use(MACHINE_RULES, confirmation_floor=active)
            controller = _controller(("DEV", "200"))
            asked = []

            async def handler(message, response_type, params, context):
                asked.append(message)
                return ElicitResult(
                    action="accept", content=response_type(value=True))

            managed = MagicMock(controller=controller)
            with patch.multiple(
                    server, _ctrl=MagicMock(return_value=controller),
                    _com=_Com()), \
                    patch.object(SessionManager, "get_existing",
                                 return_value=managed):
                async with Client(
                        server.mcp, elicitation_handler=handler) as client:
                    result = await client.call_tool(
                        tool, args, raise_on_error=False)
            return result, asked, controller

        ungated, _, _ = await call([])
        gated, asked, controller = await call(points)

        text = " ".join(getattr(part, "text", "") for part in gated.content)
        assert ungated.is_error and gated.is_error and asked == []
        assert "the machine-wide rules file of this PC" in text
        assert text == " ".join(
            getattr(part, "text", "") for part in ungated.content)
        for method in ("execute_transaction", "set_field", "set_batch_fields",
                       "set_textedit"):
            getattr(controller, method).assert_not_called()

    @pytest.mark.parametrize("system", [("", ""), None, ("DEV", "")])
    async def test_a_session_without_a_system_starts_nothing(self, use, system):
        use('{"systems": {"PRD": {"transactions": "strict"}}}')
        controller, com = _controller(system), _Com()
        with patch.multiple(
                server, _ctrl=MagicMock(return_value=controller), _com=com):
            with pytest.raises(ValueError, match="reports no system ID and client"):
                await server.sap_execute_transaction("VA01", MagicMock())

        controller.execute_transaction.assert_not_called()


# ===========================================================================
# A save: the stricter rule
# ===========================================================================

# What the machine-wide file says, what the user's file says: what counts,
# and whose rule it is. Of two that say the same the machine-wide one is
# named: the user's file cannot undo it.
STRICTER = [
    (None, None, "ask", ""),
    (None, "ask", "ask", "user"),
    (None, "ask-user", "ask-user", "user"),
    (None, "deny", "deny", "user"),
    ("ask", None, "ask", "machine"),
    ("ask", "ask", "ask", "machine"),
    ("ask", "ask-user", "ask-user", "user"),
    ("ask", "deny", "deny", "user"),
    ("ask-user", None, "ask-user", "machine"),
    ("ask-user", "ask", "ask-user", "machine"),
    ("ask-user", "ask-user", "ask-user", "machine"),
    ("ask-user", "deny", "deny", "user"),
    ("deny", None, "deny", "machine"),
    ("deny", "ask", "deny", "machine"),
    ("deny", "ask-user", "deny", "machine"),
    ("deny", "deny", "deny", "machine"),
]


def _sid(row):
    return f"S{row:02d}"


def _one_system_each(column):
    """A rules file with one system for each row of STRICTER that sets a
    value in *column* (0: the machine-wide file, 1: the user's)."""
    return json.dumps({"systems": {
        _sid(row): {"save": values[column]}
        for row, values in enumerate(STRICTER) if values[column] is not None
    }})


# Each file is looked up on its own: the entry with system and client, the
# system alone, "default". Then the stricter of the two results counts.
MACHINE_SAVE = """{
  "default": {"save": "deny"},
  "systems": {"DEV": {"save": "ask-user"}, "DEV/100": {"save": "ask"}}
}"""
USER_SAVE = """{
  "default": {"save": "ask"},
  "systems": {
    "DEV/100": {"save": "ask-user"},
    "DEV/300": {"save": "deny"},
    "QAS/100": {"save": "ask"}
  }
}"""
# system -> what counts, whose rule, the entry that set it
ENTRIES = [
    (("DEV", "100"), ("ask-user", "user", "DEV/100")),
    (("DEV", "200"), ("ask-user", "machine", "DEV")),
    (("DEV", "300"), ("deny", "user", "DEV/300")),
    (("QAS", "100"), ("deny", "machine", "default")),
    (("PRD", "100"), ("deny", "machine", "default")),
]

MACHINE_DENIED = (
    "Save not sent: a save is refused on PRD/100 (the machine-wide "
    'rules file of this PC: "save": "deny" in its entry "default"). Nothing '
    f"was sent. {WHO}" + NOT_FROM_INSIDE
    + " The entries are on the screen: leave every save on PRD/100 to the "
    "user, who can press Save in SAP GUI.")
MACHINE_POPUP_DENIED = (
    "Popup button not pressed: this press may save, and a save is refused "
    "on PRD/100 (the machine-wide rules file of this PC: \"save\": "
    f'"deny" in its entry "default"). Nothing was pressed. {WHO}'
    + NOT_FROM_INSIDE
    + " The popup is on the screen: leave every save on PRD/100 to the "
    "user, who can answer it in SAP GUI.")
MACHINE_PERSON_ONLY = (
    " On DEV/200 only a person's yes counts for a save (the machine-wide "
    'rules file of this PC: "save": "ask-user" in its entry "DEV").')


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
def real_threshold(monkeypatch, frozen_clock):
    """An answer given at once takes 0 ms: too fast for a person."""
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", REAL_THRESHOLD)


class TestTheStricterRuleForASave:
    def test_the_table_has_every_pair(self):
        values = [None, "ask", "ask-user", "deny"]
        assert [(m, u) for m, u, _, _ in STRICTER] == [
            (m, u) for m in values for u in values]

    @pytest.mark.parametrize("row", range(len(STRICTER)))
    def test_the_stricter_of_the_two(self, use, row):
        _, _, mode, layer = STRICTER[row]
        use(_one_system_each(0), _one_system_each(1))

        rule = server._save_rule((_sid(row), "100"))

        assert (rule.mode, rule.layer) == (mode, layer)
        assert rule.system == f"{_sid(row)}/100"
        assert rule.entry == (_sid(row) if layer else "")

    @pytest.mark.parametrize("system,expected", ENTRIES)
    def test_each_file_is_looked_up_on_its_own(self, use, system, expected):
        use(MACHINE_SAVE, USER_SAVE)

        rule = server._save_rule(system)

        assert (rule.mode, rule.layer, rule.entry) == expected

    @pytest.mark.parametrize("machine,user,by_system", [
        (None, None, False),
        ('{"default": {"save": "ask"}}', None, False),
        ('{"default": {"save": "ask"}}', '{"default": {"save": "ask"}}', False),
        ('{"default": {"transactions": "strict"}}', None, False),
        ('{"default": {"save": "ask-user"}}', None, True),
        ('{"systems": {"PRD": {"save": "deny"}}}', None, True),
        ('{"default": {"save": "ask"}}', '{"default": {"save": "deny"}}', True),
        ('{"default": {"save": "deny"}}', '{"default": {"save": "ask"}}', True),
    ])
    def test_when_a_save_goes_by_the_system(self, use, machine, user, by_system):
        """Only a value other than "ask" makes a save depend on the system.
        Without one nothing is read and a save is asked about as before."""
        cfg = use(machine, user)

        assert cfg.save_by_system is by_system
        if not by_system:
            assert server._save_rule(None) == server._SaveRule()

    @pytest.mark.parametrize("system", [
        None, ("PRD", None), ("PRD", ""), ("", "100"), ("PRD",), "PRD/100"])
    @pytest.mark.parametrize("machine,user,files", [
        (MACHINE_SAVE, None, "the machine-wide rules file"),
        (MACHINE_SAVE, '{"default": {"save": "deny"}}',
         "systems.json and the machine-wide rules file"),
        (MACHINE_SAVE, '{"default": {"save": "ask"}}',
         "the machine-wide rules file"),
        ('{"default": {"save": "ask"}}', '{"default": {"save": "deny"}}',
         "systems.json"),
    ])
    def test_without_a_system_there_is_no_rule(
            self, use, machine, user, files, system):
        use(machine, user)

        with pytest.raises(ValueError) as refused:
            server._save_rule(system)

        assert str(refused.value).startswith(
            "What happens at a save depends on the SAP system here (rules "
            f"per system in {files}), and this session reports no system ID "
            "and client to look the rule up by (got ")


class TestASaveUnderTheMachineWideRule:
    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_deny_sends_nothing_and_asks_nobody(
            self, use, tools, caplog, tool, call):
        use(MACHINE_SAVE, USER_SAVE)
        controller = tools(_save_controller("PRD", "100"))
        ctx = _Ctx()
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        with pytest.raises(ValueError) as refused:
            asyncio.run(call(ctx))

        assert str(refused.value) == MACHINE_DENIED
        assert ctx.prompts == []
        assert not _sent(controller)
        assert _confirmations(caplog) == [("save", tool, "denied_by_rule")]

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_the_users_ask_does_not_open_it(self, use, tools, tool, call):
        """QAS/100: the user's file says ask, the machine-wide default says
        deny."""
        use(MACHINE_SAVE, USER_SAVE, client_approves=["save"])
        controller = tools(_save_controller("QAS", "100"))
        ctx = _Ctx()

        with pytest.raises(ValueError, match="a save is refused on QAS/100"):
            asyncio.run(call(ctx))

        assert ctx.prompts == [] and not _sent(controller)

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_ask_user_a_persons_yes_sends_it(self, use, tools, tool, call):
        use(MACHINE_SAVE)
        controller = tools(_save_controller("DEV", "200"))

        result = asyncio.run(call(_Ctx()))

        assert result.get("confirmed_by_user") is True
        assert _sent(controller)

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_ask_user_switches_the_launch_approval_off(
            self, use, tools, real_threshold, tool, call):
        """A machine-wide ask-user: no program answers a save on that PC."""
        use(MACHINE_SAVE, client_approves=["save"])
        controller = tools(_save_controller("DEV", "200"))

        result = asyncio.run(call(_Ctx()))

        assert result["status"] == "cancelled"
        assert "confirmed_by_launch" not in result
        assert result["error"].endswith(MACHINE_PERSON_ONLY)
        assert not _sent(controller)

    @pytest.mark.parametrize("tool,call", SAVES, ids=SAVE_IDS)
    def test_a_yes_that_is_not_a_persons_sends_nothing(
            self, use, tools, monkeypatch, caplog, tool, call):
        async def by_launch(*args, **kwargs):
            return confirmation.APPROVED_BY_LAUNCH

        monkeypatch.setattr(server, "_confirm_save", by_launch)
        use(MACHINE_SAVE, client_approves=["save"])
        controller = tools(_save_controller("DEV", "200"))
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        result = asyncio.run(call(_Ctx()))

        assert (result["status"], result["action"]) == ("cancelled", "not_a_person")
        assert result["error"] == (
            "Save not sent: the approval was not a person's."
            + MACHINE_PERSON_ONLY + " Nothing was sent.")
        assert not _sent(controller)
        assert _confirmations(caplog) == [("save", tool, "not_a_person")]

    def test_where_both_say_ask_the_launch_approval_answers(
            self, use, tools, real_threshold):
        """DEV/100 under a machine-wide file whose entry for it says ask,
        and no file of the user's."""
        use(MACHINE_SAVE, client_approves=["save"])
        controller = tools(_save_controller("DEV", "100"))

        result = asyncio.run(server.sap_send_key("F11", _Ctx()))

        assert result.get("confirmed_by_launch") is True
        assert _sent(controller)

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_a_popup_answer_that_may_save(self, use, tools, caplog, tool, call):
        use(MACHINE_SAVE, USER_SAVE)
        controller = tools(_Popups("PRD", "100"))
        _open(controller, SAVE_FIRST)
        ctx = _Ctx()
        caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

        with pytest.raises(ValueError) as refused:
            asyncio.run(call(ctx))

        assert str(refused.value) == MACHINE_POPUP_DENIED
        assert ctx.prompts == [] and controller.session.log == []
        assert _confirmations(caplog) == [("save", tool, "denied_by_rule")]

    def test_no_refusal_names_a_launch_option(self, use):
        """The texts as the server makes them, for every rule of either
        file, under the launch approval."""
        use(MACHINE_SAVE, USER_SAVE, client_approves=["save"])
        texts = []
        for system, (mode, _, _) in ENTRIES:
            rule = server._save_rule(system)
            assert rule.mode == mode
            texts += [
                str(server._save_denied(rule, "sap_send_key")),
                str(server._save_denied(rule, "sap_handle_popup", popup=True)),
                server._person_only(rule),
                server._not_a_person(rule, {}, "sap_send_key")["error"],
                server._not_a_person(rule, {}, "sap_handle_popup",
                                     popup=True)["error"],
            ]

        assert len(texts) == 5 * len(ENTRIES)
        # "The launch options cannot loosen it" is said of them all; the
        # one that answers a save is never named.
        for text in texts:
            assert "--" not in text and "approves" not in text
            assert "confirmed_by_launch" not in text

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_ask_user_switches_the_launch_approval_off_for_a_popup_answer(
            self, use, tools, real_threshold, tool, call):
        use(MACHINE_SAVE, client_approves=["save"])
        controller = tools(_Popups("DEV", "200"))
        _open(controller, SAVE_FIRST)

        result = asyncio.run(call(_Ctx()))

        assert result["status"] == "cancelled"
        assert "confirmed_by_launch" not in result
        assert result["error"].endswith(MACHINE_PERSON_ONLY)
        assert controller.session.log == []

    @pytest.mark.parametrize("tool,call", POPUP_SAVES, ids=POPUP_IDS)
    def test_where_it_says_ask_the_launch_approval_answers_a_popup(
            self, use, tools, real_threshold, tool, call):
        """The control: DEV/100, where the machine-wide entry says ask."""
        use(MACHINE_SAVE, client_approves=["save"])
        controller = tools(_Popups("DEV", "100"))
        _open(controller, SAVE_FIRST)

        result = asyncio.run(call(_Ctx()))

        assert result["confirmed_by_launch"] is True
        assert controller.session.log == [f"press {YES_BUTTON}"]


# ===========================================================================
# The start
# ===========================================================================

def _main(monkeypatch, tmp_path, *argv):
    """Run main() without a transport; return the policy line of its audit
    log."""
    audit = tmp_path / "audit.jsonl"
    monkeypatch.setattr(server, "config", server.config)
    monkeypatch.setattr(server, "load_dotenv", lambda *a, **k: None)
    monkeypatch.setattr(server.mcp, "run", lambda *a, **k: None)
    monkeypatch.setattr(
        sys, "argv", ["mcp-sap-gui", "--audit-log", str(audit), *argv])
    audit_logger = logging.getLogger("mcp_sap_gui.audit")
    before = list(audit_logger.handlers)
    try:
        server.main()
    finally:
        for handler in audit_logger.handlers[:]:
            if handler not in before:
                audit_logger.removeHandler(handler)
                handler.close()
    events = [json.loads(line)
              for line in audit.read_text(encoding="utf-8").splitlines()]
    return next(event for event in events if event["event"] == "policy")


def _write_user_rules(user_appdata, content, name="systems.json"):
    folder = user_appdata / "mcp-sap-gui"
    folder.mkdir(exist_ok=True)
    (folder / name).write_text(content, encoding="utf-8")
    return folder / name


class TestTheServerStart:
    def test_without_the_value_nothing_changes(
            self, user_appdata, monkeypatch, tmp_path):
        event = _main(monkeypatch, tmp_path)

        assert server.config.machine_rules is None
        assert server.config.transactions_by_system is False
        assert server.config.save_by_system is False
        assert "machine_systems_file" not in event
        assert server.machine_rules_at_start() is None

    def test_the_file_is_in_force_and_in_the_audit_log(
            self, user_appdata, machine_file, monkeypatch, tmp_path, caplog):
        path = machine_file(MACHINE_RULES)

        with caplog.at_level("INFO", logger="mcp_sap_gui.server"):
            event = _main(monkeypatch, tmp_path)

        assert server.config.machine_rules.kind == MACHINE
        assert server.config.user_rules is None
        assert server.config.transactions_by_system is True
        assert server.config.save_by_system is True
        assert _layer("FB01", ("DEV", "200")) == "machine"
        assert _layer("VA01", ("DEV", "200")) is None
        assert server._save_rule(("QAS", "100")).mode == "deny"
        assert event["machine_systems_file"] == {
            "path": path,
            "sha256": hashlib.sha256(MACHINE_RULES.encode("utf-8")).hexdigest(),
            # The rules as read, entry by entry: "open" still blocks the
            # session commands, and the file's own block list follows.
            "rules": {
                "default": {"transactions": {
                    "preset": "open",
                    "block": ["EX", "END", "/I", "F-*", "FB*"],
                    "allow": []}},
                "PRD": {"transactions": {
                    "preset": "strict", "block": ["*"], "allow": []}},
                "DEV/100": {"transactions": {
                    "preset": "open", "block": ["EX", "END", "/I"],
                    "allow": []}},
                "QAS": {"save": "deny"},
            },
            "transactions_set_in": ["default", "PRD", "DEV/100"],
            "save_set_in": {"QAS": "deny"},
            "attach_set_in": {},
        }
        assert "systems_file" not in event
        said = " ".join(record.getMessage() for record in caplog.records)
        assert f"Machine-wide rules: {path}, named by the registry" in said
        assert "Machine-wide rules: transactions set in default, PRD, DEV/100" in said
        assert "Machine-wide rules: save set in QAS deny" in said

    def test_both_files_are_in_force_and_in_the_audit_log(
            self, user_appdata, machine_file, monkeypatch, tmp_path):
        machine = machine_file(MACHINE_RULES)
        user = _write_user_rules(user_appdata, USER_RULES)

        event = _main(monkeypatch, tmp_path)

        assert event["machine_systems_file"]["path"] == machine
        assert event["systems_file"]["path"] == str(user)
        assert event["systems_file"]["transactions_set_in"] == ["DEV/100", "PRD/100"]
        for system, codes in BOTH.items():
            for code, layer in codes.items():
                assert _layer(code, system) == layer

    def test_its_default_beside_a_policy_file_of_the_users_starts(
            self, user_appdata, machine_file, monkeypatch, tmp_path):
        """Only the user's "default" and the user's policy.json would be two
        policies for the same systems. The machine-wide "default" is another
        layer: both count."""
        machine_file('{"default": {"transactions": {"preset": "open",'
                     ' "block": ["FB*"]}}}')
        _write_user_rules(user_appdata, '{"block": ["VA*"]}', "policy.json")

        _main(monkeypatch, tmp_path)

        assert _layer("FB01", ("DEV", "100")) == "machine"
        assert _layer("VA01", ("DEV", "100")) == "general"
        assert _layer("MM03", ("DEV", "100")) is None

    @pytest.mark.parametrize("content,denied,allowed,set_in", [
        ('{"default": {"attach": "deny"}}', ("DEV", "100"), None,
         {"default": "deny"}),
        ('{"systems": {\n "PRD": {"save": "deny", "attach": "deny"}}}',
         ("PRD", "100"), ("DEV", "100"), {"PRD": "deny"}),
        ('{"systems": {"DEV/100": {"attach": "allow"}}}', None, ("DEV", "100"),
         {"DEV/100": "allow"}),
    ])
    def test_attach_starts_and_is_in_force(
            self, user_appdata, machine_file, monkeypatch, tmp_path,
            content, denied, allowed, set_in):
        """"attach" used to stop the start, as a key that was not enforced."""
        machine_file(content)

        policy = _main(monkeypatch, tmp_path)

        # The audit log says what was in force, without the file.
        said = policy["machine_systems_file"]
        assert said["attach_set_in"] == set_in
        assert {name: said["rules"][name]["attach"] for name in set_in} == set_in
        if denied is not None:
            assert "machine-wide rules file of this PC says" in (
                server._attach_refusal(denied))
        if allowed is not None:
            assert server._attach_refusal(allowed) is None
        # "allow" everywhere refuses nothing, so nothing is read for it.
        assert server.config.attach_by_system is (denied is not None)

    @pytest.mark.parametrize("content,said", [
        (None, "Cannot read"),
        ('{"default": {"save": "deny"},}', "not valid JSON"),
        ('{"default": {"save": "never"}}', '"save" is "never"'),
        ('{"systems": {"PRD*": {"save": "deny"}}}', "is not a system"),
    ])
    def test_a_file_that_cannot_be_used_stops_it(
            self, user_appdata, machine_file, monkeypatch, tmp_path, capsys,
            content, said):
        path = machine_file("{}" if content is None else content)
        if content is None:
            os.remove(path)

        with pytest.raises(SystemExit) as stopped:
            _main(monkeypatch, tmp_path)

        assert stopped.value.code == 2
        message = capsys.readouterr().err
        assert "machine-wide rules: " in message and said in message
        assert "An administrator of this PC has to correct it." in message

    def test_two_files_in_the_two_views_stop_it(
            self, user_appdata, monkeypatch, tmp_path, capsys):
        for name in ("a.json", "b.json"):
            (tmp_path / name).write_text("{}", encoding="utf-8")
        _named(monkeypatch,
               ("64-bit", str(tmp_path / "a.json"), REG_SZ),
               ("32-bit", str(tmp_path / "b.json"), REG_SZ))

        with pytest.raises(SystemExit) as stopped:
            _main(monkeypatch, tmp_path)

        assert stopped.value.code == 2
        assert "names two files" in capsys.readouterr().err

    def test_it_is_read_before_the_users_file(
            self, user_appdata, machine_file, monkeypatch, tmp_path, capsys):
        """Both cannot be used: the start names the machine-wide one, which
        the user cannot repair."""
        machine_file("{")
        _write_user_rules(user_appdata, "{")

        with pytest.raises(SystemExit):
            _main(monkeypatch, tmp_path)

        message = capsys.readouterr().err
        assert "machine-wide rules: " in message
        assert "rules per system: " not in message

    def test_the_launch_approval_beside_its_rule_for_a_save_is_said(
            self, user_appdata, machine_file, monkeypatch, tmp_path, caplog):
        machine_file('{"default": {"save": "ask-user"}}')

        with caplog.at_level("INFO", logger="mcp_sap_gui.server"):
            _main(monkeypatch, tmp_path, "--client-approves", "save")

        assert any(
            record.levelname == "WARNING"
            and "--client-approves counts only where the rule for a save is "
                "'ask'" in record.getMessage()
            for record in caplog.records)

    def test_and_not_beside_a_file_that_says_ask_alone(
            self, user_appdata, machine_file, monkeypatch, tmp_path, caplog):
        machine_file('{"default": {"save": "ask"}}')

        with caplog.at_level("INFO", logger="mcp_sap_gui.server"):
            _main(monkeypatch, tmp_path, "--client-approves", "save")

        assert server.config.save_by_system is False
        assert not any("counts only where the rule" in record.getMessage()
                       for record in caplog.records)

    def test_no_option_and_no_variable_names_the_file(self):
        """The registry value is the only way: a launch option can come
        from a project file that an assistant may edit."""
        import inspect

        source = inspect.getsource(server.main)
        assert "machine" not in " ".join(
            line for line in source.splitlines() if "add_argument" in line)
        # No way to the environment in the module that finds and reads the
        # file, by any spelling.
        code = "\n".join(
            line for line in inspect.getsource(systems).splitlines()
            if not line.lstrip().startswith("#"))
        for way in ("environ", "getenv", "expandvars", "expanduser"):
            assert way not in code, way

    def test_no_variable_moves_the_lookup(self, monkeypatch, tmp_path):
        """What the lookup asks the registry for is the same whatever the
        environment of the process says."""
        asked = []

        class _Reg:
            HKEY_LOCAL_MACHINE = "HKLM"
            KEY_QUERY_VALUE, KEY_WOW64_64KEY, KEY_WOW64_32KEY = 1, 256, 512

            def OpenKey(self, root, key, reserved, access):  # noqa: N802
                asked.append((root, key))
                raise FileNotFoundError

        monkeypatch.setitem(sys.modules, "winreg", _Reg())
        REAL_MACHINE_VALUES()
        for name in ("MCP_SAP_GUI_SYSTEMS_FILE", "MCP_SAP_GUI_MACHINE_FILE",
                     "MCP_SAP_GUI_POLICY_FILE", "ProgramData", "ProgramFiles",
                     "APPDATA", "SystemRoot"):
            monkeypatch.setenv(name, str(tmp_path / "decoy.json"))
        REAL_MACHINE_VALUES()

        assert asked[:2] == asked[2:] == [
            ("HKLM", r"SOFTWARE\Policies\mcp-sap-gui")] * 2


# ===========================================================================
# A real server process
# ===========================================================================

class TestARealServer:
    """Started as a client starts it, as ``__main__``."""

    def test_a_missing_file_stops_the_process(self, empty_appdata, tmp_path):
        result = subprocess.run(
            [sys.executable,
             *server_args(empty_appdata,
                          machine_file=str(tmp_path / "gone.json"))],
            capture_output=True, text=True, timeout=60,
            env={**os.environ, "MCP_SAP_GUI_POLICY_FILE": ""})

        assert result.returncode == 2
        assert "machine-wide rules: Cannot read" in result.stderr
        assert "named by the registry value" in result.stderr

    async def test_attach_is_refused_in_a_running_server(
            self, empty_appdata, tmp_path):
        """No SAP here, so no session is attached either way. With a rule
        that says deny the server starts (it used to stop) and a call goes
        on to the missing SAP GUI: the rule needs a session to judge."""
        from fastmcp import Client
        from fastmcp.client.transports import StdioTransport

        machine = tmp_path / "rules.json"
        machine.write_text('{"default": {"attach": "deny"}}', encoding="utf-8")
        transport = StdioTransport(
            command=sys.executable,
            args=server_args(empty_appdata, machine_file=str(machine)),
            env={"MCP_SAP_GUI_POLICY_FILE": ""})
        async with Client(transport, init_timeout=30) as client:
            result = await client.call_tool(
                "sap_get_session_info", {}, raise_on_error=False)

        assert result.is_error
        text = "".join(block.text for block in result.content
                       if hasattr(block, "text"))
        assert "attach" not in text

    async def test_the_running_server_goes_by_the_file(
            self, empty_appdata, tmp_path):
        """No SAP here, so no transaction starts either way. Without the
        file SE38 is refused by the general policy at once. With it the
        policy depends on the system, which the server asks the session for
        first: the call ends at the missing session, not at the policy."""
        from fastmcp import Client
        from fastmcp.client.transports import StdioTransport

        machine = tmp_path / "rules.json"
        machine.write_text(
            '{"systems": {"PRD": {"transactions": "strict"}}}', encoding="utf-8")

        async def refusal(machine_file):
            transport = StdioTransport(
                command=sys.executable,
                args=server_args(empty_appdata, machine_file=machine_file),
                env={"MCP_SAP_GUI_POLICY_FILE": ""})
            async with Client(transport, init_timeout=30) as client:
                result = await client.call_tool(
                    "sap_execute_transaction", {"tcode": "SE38"},
                    raise_on_error=False)
            assert result.is_error
            return "".join(
                block.text for block in result.content
                if hasattr(block, "text"))

        assert "SE38 is blocked by security policy" in await refusal(None)
        assert "blocked by security policy" not in await refusal(str(machine))
