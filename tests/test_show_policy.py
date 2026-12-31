"""``--show-policy``: the rules a start would run with, printed, and nothing
started.

From the accepted format: a check on the command line prints the files read
and the rule in force for a named system, then exits. It is the way to test
a rules file before a restart.

The report is for the person at the command line. What it says about a
system has to be what the checks do there: one test holds the layers of the
report and the verdict of the check together.
"""

from __future__ import annotations

import hashlib
import logging
import os
import subprocess
import sys

import pytest

from mcp_sap_gui import __version__, server
from mcp_sap_gui.systems import MACHINE, USER, parse_systems_file
from tests.stdio_launcher import server_args

MACHINE_PATH = r"C:\Program Files\corp\sap-rules.json"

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

HEAD = (
    f"mcp-sap-gui {__version__}: the rules a start with these options and "
    "files runs with. Nothing was started.\n\n")
SESSION_COMMANDS = (
    "A save is what the server recognises as one: F11, the Save button and "
    "a popup answer that may save.\n"
    "The session commands (/nex, /nend, /i) start only where a policy names "
    "them in its allow list.")


def _sha(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


FILES = (
    f"Machine-wide rules file: {MACHINE_PATH}\n"
    f"  SHA-256 {_sha(MACHINE_RULES)}\n"
    "  \"default\": transactions preset 'open', also blocks F-*, FB*\n"
    "  \"PRD\": transactions preset 'strict'\n"
    "  \"DEV/100\": transactions preset 'open'\n"
    "  \"QAS\": save deny\n"
    "The user's rules file: systems.json\n"
    f"  SHA-256 {_sha(USER_RULES)}\n"
    "  \"default\": save ask-user\n"
    "  \"DEV/100\": transactions preset 'open'; save ask\n"
    "  \"PRD/100\": transactions preset 'default', also allows SE38\n")


def _normalize(code):
    return server._normalize_transaction_code(code)


@pytest.fixture
def use(monkeypatch):
    def _use(machine=None, user=None, **settings):
        cfg = server.ServerConfig(
            machine_rules=None if machine is None else parse_systems_file(
                machine.encode("utf-8"), MACHINE_PATH, _normalize, kind=MACHINE),
            user_rules=None if user is None else parse_systems_file(
                user.encode("utf-8"), "systems.json", _normalize, kind=USER),
            **settings)
        monkeypatch.setattr(server, "config", cfg)
        return cfg
    return _use


# ===========================================================================
# The report says what the check does
# ===========================================================================

LAUNCH = dict(blocked_transactions=["*"], allowed_exceptions=["SE38", "VA01"],
              policy_preset="strict", policy_from_launch=True)
CONFIGS = {
    "no rules": dict(),
    "the user's file": dict(user=USER_RULES),
    "the machine-wide file": dict(machine=MACHINE_RULES),
    "both files": dict(machine=MACHINE_RULES, user=USER_RULES),
    "both and a launch option": dict(
        machine=MACHINE_RULES, user=USER_RULES, **LAUNCH),
    "both and the allowlist": dict(
        machine=MACHINE_RULES, user=USER_RULES,
        allowed_transactions=["VA01", "FB01", "SE38"]),
    "a launch option alone": dict(**LAUNCH),
    "a machine-wide file with save alone": dict(
        machine='{"default": {"save": "deny"}}'),
}
SYSTEMS = [("DEV", "100"), ("DEV", "200"), ("PRD", "100"), ("PRD", "200"),
           ("QAS", "100"), ("XYZ", "000")]
CODES = ["SE38", "SU01", "VA01", "FB01", "F-02", "MM03", "EX", "/SCWM/MON"]


class TestTheLayersAreTheCheck:
    @pytest.mark.parametrize("name", list(CONFIGS))
    def test_the_first_layer_that_does_not_permit_is_the_refusal(self, use, name):
        use(**CONFIGS[name])

        for system in SYSTEMS:
            layers = server._transaction_layers(system)
            assert layers, "a transaction always has a policy to pass"
            for code in CODES:
                said_no = next(
                    (layer["layer"] for layer in layers
                     if not (code in layer["codes"] if "codes" in layer
                             else layer["policy"].permits(code))),
                    None)
                refusal = server._transaction_refusal(code, system)
                assert said_no == (refusal.layer if refusal else None), (
                    name, system, code)

    def test_each_layer_is_seen_somewhere(self, use):
        seen = set()
        for settings in CONFIGS.values():
            use(**settings)
            for system in SYSTEMS:
                seen |= {layer["layer"]
                         for layer in server._transaction_layers(system)}

        assert seen == {"machine", "general", "launch", "system", "allowlist"}

    @pytest.mark.parametrize("policy,words", [
        (lambda: server.ServerConfig().policy, "preset 'default'"),
        (lambda: server.ServerConfig(
            blocked_transactions=["*"], policy_preset="strict").policy,
         "preset 'strict'"),
        (lambda: server.ServerConfig(
            blocked_transactions=[*server._DEFAULT_BLOCKED_TRANSACTIONS, "ZHR*"],
            allowed_exceptions=["ST22"]).policy,
         "preset 'default', also blocks ZHR*, also allows ST22"),
    ])
    def test_a_policy_in_a_line(self, policy, words):
        assert server._policy_words(policy()) == words


# ===========================================================================
# The text
# ===========================================================================

class TestTheReport:
    def test_without_files(self, use):
        use()
        report = server._policy_report(None)

        assert report.startswith(
            HEAD + "Transaction policy: preset 'default' (built in, no policy "
            "file)\nMachine-wide rules file: none (nothing names one in the "
            r"registry: HKEY_LOCAL_MACHINE\SOFTWARE\Policies\mcp-sap-gui, "
            "value SystemsFile)\nThe user's rules file: none (no "
            "systems.json beside the per-user policy.json, in ")
        assert report.endswith(
            "\n\nName a system to see what counts there: --show-policy DEV/100")

    def test_both_files(self, use):
        use(MACHINE_RULES, USER_RULES)

        assert server._policy_report(None) == (
            HEAD + "Transaction policy: preset 'default' (built in, no policy "
            "file)\n" + FILES
            + "\nName a system to see what counts there: --show-policy DEV/100")

    @pytest.mark.parametrize("system,what_counts", [
        ("dev/100",
         "On DEV/100, the assistant may attach to a session (no rule per "
         "system says \"attach\": \"deny\" for it).\n"
         "On DEV/100, a transaction starts when each of these permits it:\n"
         "  - the machine-wide rules file, entry \"DEV/100\": preset 'open'\n"
         "  - systems.json, entry \"DEV/100\": preset 'open'\n"
         "On DEV/100, a save is asked about (\"ask\", set by systems.json, "
         "entry \"DEV/100\").\n"),
        ("QAS/100",
         "On QAS/100, the assistant may attach to a session (no rule per "
         "system says \"attach\": \"deny\" for it).\n"
         "On QAS/100, a transaction starts when each of these permits it:\n"
         "  - the machine-wide rules file, entry \"default\": preset 'open', "
         "also blocks F-*, FB*\n"
         "  - the general policy (no entry of systems.json stands in for it "
         "there): preset 'default'\n"
         "On QAS/100, a save is refused (\"deny\", set by the machine-wide "
         "rules file, entry \"QAS\").\n"),
        ("PRD/100",
         "On PRD/100, the assistant may attach to a session (no rule per "
         "system says \"attach\": \"deny\" for it).\n"
         "On PRD/100, a transaction starts when each of these permits it:\n"
         "  - the machine-wide rules file, entry \"PRD\": preset 'strict'\n"
         "  - systems.json, entry \"PRD/100\": preset 'default', also allows "
         "SE38\n"
         "On PRD/100, a save is asked about, and only a person's yes counts "
         "(\"ask-user\", set by systems.json, entry \"default\").\n"),
    ])
    def test_what_counts_on_a_system(self, use, system, what_counts):
        use(MACHINE_RULES, USER_RULES)

        assert server._policy_report(system) == (
            HEAD + "Transaction policy: preset 'default' (built in, no policy "
            "file)\n" + FILES + "\n" + what_counts + (
                SESSION_COMMANDS.replace("may save.\n", "may save. There it also refuses "
                                         "what looks like a save or a post by its text, "
                                         "icon or function code.\n")
                if system.startswith("QAS") else SESSION_COMMANDS))

    @pytest.mark.parametrize("machine,user,system,said", [
        ('{"systems": {"PRD": {"attach": "deny"}}}', None, "PRD/100",
         "On PRD/100, the assistant may not attach to a session or work in "
         "one: the machine-wide rules file of this PC says \"attach\": "
         "\"deny\" in its entry \"PRD\".\n"),
        (None, '{"default": {"attach": "deny"}, "systems": {"DEV/100": '
               '{"attach": "allow"}}}', "DEV/200",
         "On DEV/200, the assistant may not attach to a session or work in "
         "one: the rules per system say \"attach\": \"deny\" in the entry "
         "\"default\" of systems.json.\n"),
        (None, '{"default": {"attach": "deny"}, "systems": {"DEV/100": '
               '{"attach": "allow"}}}', "DEV/100",
         "On DEV/100, the assistant may attach to a session (no rule per "
         "system says \"attach\": \"deny\" for it).\n"),
        # The machine-wide file cannot be loosened by the user's.
        ('{"systems": {"DEV": {"attach": "deny"}}}',
         '{"systems": {"DEV/100": {"attach": "allow"}}}', "DEV/100",
         "the machine-wide rules file of this PC says \"attach\": \"deny\" "
         "in its entry \"DEV\".\n"),
    ])
    def test_attach(self, use, machine, user, system, said):
        use(machine, user)

        report = server._policy_report(system)

        assert said in report
        # The rest still says what would count there.
        assert f"On {system}, a transaction starts when" in report

    def test_a_launch_option_and_the_allowlist(self, use):
        use(MACHINE_RULES, USER_RULES, allowed_transactions=["VA01", "FB01"],
            policy_source=r"C:\named\policy.json", **LAUNCH)

        report = server._policy_report("DEV/100")

        assert (
            "Transaction policy: preset 'strict', also allows SE38, VA01 "
            r"(from C:\named\policy.json). A launch option names it: it "
            "counts on every system\n"
            "--allowed-transactions: only VA01, FB01 may start\n") in report
        assert (
            "  - the machine-wide rules file, entry \"DEV/100\": preset 'open'\n"
            "  - the policy of the launch options: preset 'strict', also "
            "allows SE38, VA01\n"
            "  - systems.json, entry \"DEV/100\": preset 'open'\n"
            "  - --allowed-transactions: VA01, FB01\n") in report

    def test_without_rules_a_save_is_asked_about(self, use):
        use()

        report = server._policy_report("DEV/100")

        assert ("  - the general policy: preset 'default'\n"
                "On DEV/100, a save is asked about (\"ask\", no rule sets "
                "it).\n") in report

    def test_an_empty_allowlist_and_a_file_that_sets_nothing(self, use):
        use(None, "{}", allowed_transactions=[])

        report = server._policy_report("DEV/100")

        assert "--allowed-transactions: only nothing may start\n" in report
        assert "  - --allowed-transactions: nothing\n" in report
        assert "The user's rules file: systems.json\n" in report
        assert "  It sets nothing.\n" in report

    @pytest.mark.parametrize("system,said", [
        ("DEV", "names no client"),
        ("D/100", "expected a system ID"),
        ("DEV/1", "expected a system ID"),
        ("DEV/100/1", "expected a system ID"),
    ])
    def test_a_system_that_cannot_be_looked_up(self, use, system, said):
        use(MACHINE_RULES, USER_RULES)

        with pytest.raises(ValueError, match=said):
            server._policy_report(system)

    def test_it_names_no_way_to_answer_a_save_by_program(self, use):
        use(MACHINE_RULES, USER_RULES, client_approves=["save"])

        for system in (None, "DEV/100", "QAS/100", "PRD/100"):
            assert "client-approves" not in server._policy_report(system)


# ===========================================================================
# The option
# ===========================================================================

def _main(monkeypatch, tmp_path, *argv):
    """Run main(); return what would have started and the audit log."""
    started = []
    audit = tmp_path / "audit.jsonl"
    monkeypatch.setattr(server, "config", server.config)
    monkeypatch.setattr(server, "load_dotenv", lambda *a, **k: None)
    monkeypatch.setattr(server.mcp, "run", lambda *a, **k: started.append(a))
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
    return started, audit.read_text(encoding="utf-8")


class TestTheOption:
    def test_it_prints_and_starts_nothing(
            self, user_appdata, machine_file, monkeypatch, tmp_path, capsys):
        path = machine_file(MACHINE_RULES)
        folder = user_appdata / "mcp-sap-gui"
        folder.mkdir()
        (folder / "systems.json").write_bytes(USER_RULES.encode("utf-8"))

        started, audit = _main(monkeypatch, tmp_path, "--show-policy", "QAS/100")

        printed = capsys.readouterr().out
        assert started == [] and audit == ""
        assert f"Machine-wide rules file: {path}\n" in printed
        assert f"The user's rules file: {folder / 'systems.json'}\n" in printed
        assert 'On QAS/100, a save is refused ("deny", set by' in printed

    def test_without_a_system_it_shows_the_files(
            self, user_appdata, monkeypatch, tmp_path, capsys):
        started, audit = _main(monkeypatch, tmp_path, "--show-policy")

        printed = capsys.readouterr().out
        assert started == [] and audit == ""
        assert printed.startswith(HEAD + "Transaction policy: ")
        assert f"in {user_appdata / 'mcp-sap-gui'})" in printed
        assert printed.rstrip().endswith("--show-policy DEV/100")

    def test_without_the_option_the_server_starts(
            self, user_appdata, monkeypatch, tmp_path, capsys):
        started, audit = _main(monkeypatch, tmp_path)

        assert len(started) == 1 and '"event": "policy"' in audit
        assert "Nothing was started" not in capsys.readouterr().out

    def test_the_other_options_count_in_it(
            self, user_appdata, monkeypatch, tmp_path, capsys):
        _main(monkeypatch, tmp_path, "--policy-preset", "strict",
              "--allowed-transactions", "VA01", "--show-policy", "DEV/100")

        printed = capsys.readouterr().out
        assert "A launch option names it" in printed
        assert "  - the policy of the launch options: preset 'strict'\n" in printed
        assert "  - --allowed-transactions: VA01\n" in printed

    @pytest.mark.parametrize("system", ["DEV", "D/100", "PRD/1000"])
    def test_a_system_that_cannot_be_looked_up_stops_it(
            self, user_appdata, monkeypatch, tmp_path, capsys, system):
        with pytest.raises(SystemExit) as stopped:
            _main(monkeypatch, tmp_path, "--show-policy", system)

        assert stopped.value.code == 2
        assert "--show-policy: " in capsys.readouterr().err

    @pytest.mark.parametrize("which", ["machine", "user"])
    def test_a_file_that_cannot_be_used_stops_it_as_at_a_start(
            self, user_appdata, machine_file, monkeypatch, tmp_path, capsys,
            which):
        """The way to test a file before a restart."""
        if which == "machine":
            machine_file('{"default": {"save": "never"}}')
        else:
            folder = user_appdata / "mcp-sap-gui"
            folder.mkdir()
            (folder / "systems.json").write_text(
                '{"default": {"save": "never"}}', encoding="utf-8")

        with pytest.raises(SystemExit) as stopped:
            _main(monkeypatch, tmp_path, "--show-policy", "DEV/100")

        assert stopped.value.code == 2
        captured = capsys.readouterr()
        assert '"save" is "never"' in captured.err
        assert "Nothing was started" not in captured.out


class TestARealProcess:
    def test_it_prints_and_ends(self, empty_appdata, tmp_path):
        machine = tmp_path / "rules.json"
        machine.write_bytes(MACHINE_RULES.encode("utf-8"))

        result = subprocess.run(
            [sys.executable,
             *server_args(empty_appdata, "--show-policy", "PRD/100",
                          machine_file=str(machine))],
            capture_output=True, text=True, timeout=60,
            env={**os.environ, "MCP_SAP_GUI_POLICY_FILE": ""})

        assert result.returncode == 0, result.stderr
        assert f"Machine-wide rules file: {machine}\n" in result.stdout
        assert ("  - the machine-wide rules file, entry \"PRD\": preset "
                "'strict'\n") in result.stdout
        assert "  - the general policy: preset 'default'\n" in result.stdout

    def test_a_file_with_attach_starts_and_says_so(self, empty_appdata, tmp_path):
        """"attach" used to stop the start, as a key that was not enforced."""
        machine = tmp_path / "rules.json"
        machine.write_text('{"systems": {"PRD": {"attach": "deny"}}}',
                           encoding="utf-8")

        result = subprocess.run(
            [sys.executable,
             *server_args(empty_appdata, "--show-policy", "PRD/100",
                          machine_file=str(machine))],
            capture_output=True, text=True, timeout=60,
            env={**os.environ, "MCP_SAP_GUI_POLICY_FILE": ""})

        assert result.returncode == 0, result.stderr
        assert ("On PRD/100, the assistant may not attach to a session or "
                "work in one: the machine-wide rules file of this PC says "
                "\"attach\": \"deny\" in its entry \"PRD\".\n") in result.stdout
