"""``--doctor``: what is missing on this PC, printed, and nothing started.

The report is for a person whose setup does not work, so each test puts one
thing out of order and looks at what the report says about it. The registry
and the process list of the PC the suite runs on are replaced, and so is SAP
GUI: no test here starts a real process, which would find the real one.
"""

from __future__ import annotations

import builtins
import io
import logging
import platform
import sys
from types import SimpleNamespace

import pytest

from mcp_sap_gui import __version__, controller, doctor, server


class _Children(list):
    @property
    def Count(self):  # noqa: N802 - COM name
        return len(self)

    def __call__(self, index):
        return self[index]


class _Unreadable:
    def __getattr__(self, name):
        raise RuntimeError(f"cannot read {name}")


def session(system="DEV", client="100", user="TESTUSER", read_only=False):
    return SimpleNamespace(Info=SimpleNamespace(
        SystemName=system, Client=client, User=user,
        ScriptingModeReadOnly=read_only))


def connection(*sessions, name="My DEV", disabled=False):
    return SimpleNamespace(Description=name, DisabledByServer=disabled,
                           Children=_Children(sessions))


def engine(*connections):
    return SimpleNamespace(MajorVersion=8100, Patchlevel=1,
                           Children=_Children(connections))


@pytest.fixture
def pc(monkeypatch):
    """A PC where everything is in order; a test changes one thing."""
    state = SimpleNamespace(
        registry={"UserScripting": (1, 1), "WarnOnAttach": (None, 0)},
        engines=[("saplogon", "SAPGUI", engine(connection(session())))],
        saplogon_answers=True, saplogon_runs=True, sandbox=False)
    monkeypatch.setattr(platform, "system", lambda: "Windows")
    monkeypatch.setattr(doctor, "_security_values",
                        lambda name: state.registry[name])
    monkeypatch.setattr(doctor, "_saplogon_runs", lambda: state.saplogon_runs)
    monkeypatch.setattr(doctor, "_in_a_sandbox", lambda: state.sandbox)
    base = controller.SAPGUIControllerBase
    monkeypatch.setattr(base, "_iter_scripting_engines",
                        lambda self: iter(state.engines))
    monkeypatch.setattr(base, "saplogon_answers",
                        lambda self: state.saplogon_answers)
    return state


def report(**kwargs):
    """Run the checks; return (no problem, the printed report)."""
    out = io.StringIO()
    fine = doctor.run("1.2.3", doctor.checks(**kwargs), out)
    return fine, out.getvalue()


def found(state, **kwargs):
    return [c for c in doctor.checks(**kwargs) if c.state == state]


# ===========================================================================
# The checks
# ===========================================================================

class TestInOrder:
    def test_the_report(self, pc):
        fine, text = report(rules="Rules: the built-in ones")

        assert fine
        assert text.startswith("mcp-sap-gui 1.2.3: ")
        assert "[ok]       Rules: the built-in ones\n" in text
        assert "[ok]       SAP GUI 8.10 PL1: scripting is on\n" in text
        assert "[ok]       DEV/100: scripting works.\n" in text
        assert "\nNo problems.\n" in text
        assert "What to do" not in text

    def test_several_sessions_of_a_system_are_one_line(self, pc):
        pc.engines = [("saplogon", "SAPGUI", engine(
            connection(session(), session()), connection(session())))]

        assert report()[1].count("DEV/100") == 1

    def test_it_names_no_user(self, pc):
        assert "TESTUSER" not in report()[1]

    def test_business_client_is_named(self, pc):
        pc.engines.append(("sapguiserver", "SAPGUISERVER-1A",
                           engine(connection(session("QAS")))))

        text = report()[1]

        assert "SAP GUI in SAP Business Client 8.10 PL1: scripting is on" in text
        assert "QAS/100: scripting works" in text


class TestThePC:
    def test_not_windows_ends_there(self, pc, monkeypatch):
        monkeypatch.setattr(platform, "system", lambda: "Linux")

        made = list(doctor.checks(rules="Rules: x"))

        assert made[0].state == doctor.PROBLEM and "Linux" in made[0].text
        assert [c.text for c in made[1:]] == ["Rules: x"]

    def test_without_pywin32(self, pc, monkeypatch):
        monkeypatch.setitem(sys.modules, "win32com", None)
        monkeypatch.setitem(sys.modules, "win32com.client", None)

        problem, = found(doctor.PROBLEM)

        assert "pywin32" in problem.text and "--refresh" in problem.todo

    def test_without_pillow_is_a_note(self, pc, monkeypatch):
        real = builtins.__import__

        def no_pillow(name, *args, **kwargs):
            if name == "PIL":
                raise ImportError(name)
            return real(name, *args, **kwargs)

        monkeypatch.setattr(builtins, "__import__", no_pillow)

        fine, text = report()

        assert fine and "mcp-sap-gui[screenshots]" in text
        assert "\nNo problems, 1 note.\n" in text

    def test_a_sandbox_ends_there(self, pc):
        """What it would say of SAP GUI and the rules is not true of the
        server: the terminal of an assistant ran it as another user."""
        pc.sandbox = True
        pc.engines = []

        fine, text = report(rules="Rules: x", start_problem="y")

        assert not fine and "PowerShell window of your own" in text
        assert "Rules: x" not in text and "does not start" not in text
        assert "not running" not in text and "\n1 problem.\n" in text

    def test_a_start_problem_does_not_end_the_look(self, pc):
        fine, text = report(start_problem="rules per system: line 3")

        assert not fine
        assert ("[problem]  The server does not start: rules per system: "
                "line 3\n") in text
        assert "DEV/100: scripting works" in text
        assert "\n1 problem.\n" in text


class TestSAPGUIIsNotReached:
    @pytest.fixture(autouse=True)
    def _nothing_answers(self, pc):
        pc.engines = []

    @pytest.mark.parametrize(
        "registry, answers, runs, said, todo", [
            ((0, 1), True, True, "switched off for this PC", "administrator"),
            ((1, 0), True, True, "switched off in SAP GUI", "Enable scripting"),
            ((None, None), True, True, "no access to scripting", "installed"),
            ((1, 1), False, True, "cannot reach it", "same Windows user"),
            ((1, 1), False, False, "SAP Logon is not running", "log on"),
            ((1, 1), False, None, "does not say whether it runs", "same Windows user"),
        ])
    def test_the_reason(self, pc, registry, answers, runs, said, todo):
        pc.registry["UserScripting"] = registry
        pc.saplogon_answers, pc.saplogon_runs = answers, runs

        problem, = found(doctor.PROBLEM)

        assert said in problem.text and todo in problem.todo

    def test_a_no_to_the_box_is_one_of_the_reasons(self, pc):
        pc.registry["WarnOnAttach"] = (None, None)

        problem, = found(doctor.PROBLEM)

        assert "run this again and allow it" in problem.todo


class TestTheBoxOfSAPGUI:
    @pytest.mark.parametrize("values, asks", [
        ((None, None), True), ((1, None), True), ((0, None), False),
        ((0, 1), True), ((1, 0), False),
    ])
    def test_the_users_value_comes_first_and_the_default_is_on(
            self, pc, values, asks):
        pc.registry["WarnOnAttach"] = values

        assert ("asks you before a script attaches" in report()[1]) is asks

    def test_it_is_said_before_sap_gui_is_asked(self, pc, monkeypatch):
        """The box holds up the call: the line about it has to be out."""
        pc.registry["WarnOnAttach"] = (None, 1)
        out, printed_by_then = io.StringIO(), []
        monkeypatch.setattr(
            controller.SAPGUIControllerBase, "_iter_scripting_engines",
            lambda self: printed_by_then.append(out.getvalue())
            or iter(pc.engines))

        doctor.run("1", doctor.checks(), out)

        assert "If its box comes up now" in printed_by_then[0]


class TestTheSystems:
    def _with(self, pc, *connections):
        pc.engines = [("saplogon", "SAPGUI", engine(*connections))]

    def test_none_is_open(self, pc):
        self._with(pc)

        note, = found(doctor.NOTE)

        assert note.text == "No SAP system is open"

    def test_scripting_is_off_on_the_system(self, pc):
        self._with(pc, connection(name="My QAS", disabled=True),
                   connection(session()))

        problem, = found(doctor.PROBLEM)

        assert problem.text.startswith("My QAS: ")
        assert "sapgui/user_scripting" in problem.todo
        assert "DEV/100: scripting works" in report()[1]

    def test_read_only_on_the_system(self, pc):
        self._with(pc, connection(session(read_only=True)))

        note, = found(doctor.NOTE)

        assert "read, not write" in note.text
        assert "user_scripting_set_readonly" in note.todo

    def test_the_logon_screen(self, pc):
        self._with(pc, connection(session(client="000", user="")))

        note, = found(doctor.NOTE)

        assert note.text == "DEV: a session is on the logon screen"

    def test_a_session_that_cannot_be_read(self, pc):
        self._with(pc, connection(SimpleNamespace(Info=_Unreadable())))

        note, = found(doctor.NOTE)

        assert note.text == "My DEV: a session could not be read"

    def test_what_the_rules_say(self, pc):
        self._with(pc, connection(session()),
                   connection(session("PRD", read_only=True)))

        made = list(doctor.checks(
            rules_on=lambda system, client: (system == "PRD", "A save asks.")))

        assert made[-2].text == "DEV/100: scripting works. A save asks."
        assert made[-1].state == doctor.NOTE
        assert "keep the assistant out" in made[-1].text
        assert "--show-policy PRD/100" in made[-1].todo


class TestTheLookups:
    """What the fixture above replaces."""

    @pytest.mark.parametrize("wide, narrow, user, read", [
        (None, None, None, (None, None)),
        (0, None, 1, (0, 1)),
        # A SAP GUI removed long ago may have left a 0 in the other view.
        (1, 0, None, (1, None)),
        (0, 0, 0, (0, 0)),
    ])
    def test_the_registry(self, monkeypatch, wide, narrow, user, read):
        class Key:
            def __init__(self, value):
                self.value = value

            def __enter__(self):
                return self

            def __exit__(self, *exc):
                return False

        def open_key(root, path, reserved, access):
            value = user if root == "HKCU" else {1: wide, 2: narrow}[access]
            if value is None:
                raise FileNotFoundError(path)
            return Key(value)

        monkeypatch.setitem(sys.modules, "winreg", SimpleNamespace(
            HKEY_LOCAL_MACHINE="HKLM", HKEY_CURRENT_USER="HKCU", KEY_READ=0,
            KEY_WOW64_64KEY=1, KEY_WOW64_32KEY=2, OpenKey=open_key,
            QueryValueEx=lambda key, name: (key.value, 4)))

        assert doctor._security_values("UserScripting") == read

    @pytest.mark.parametrize("listed, code, runs", [
        (b"\r\nsaplogon.exe   4711 Console  1  90,000 K\r\n", 0, True),
        (b"INFO: No tasks are running which match the criteria.\r\n", 0, False),
        # "ERROR: Access denied", in a sandbox: that does not say no.
        (b"", 1, None),
    ])
    def test_the_process_list(self, monkeypatch, listed, code, runs):
        monkeypatch.setattr(
            doctor.subprocess, "run",
            lambda *a, **k: SimpleNamespace(stdout=listed, returncode=code))

        assert doctor._saplogon_runs() is runs

    def test_no_process_list(self, monkeypatch):
        def missing(*args, **kwargs):
            raise FileNotFoundError("tasklist")

        monkeypatch.setattr(doctor.subprocess, "run", missing)

        assert doctor._saplogon_runs() is None

    @pytest.mark.parametrize("opened, restricted, sandbox", [
        (1, 1, True), (1, 0, False), (0, 1, False)])
    def test_a_restricted_token_is_a_sandbox(
            self, monkeypatch, opened, restricted, sandbox):
        closed = []

        class Kernel32:
            def GetCurrentProcess():  # noqa: N802, N805 - Windows name
                return -1

            CloseHandle = closed.append

        advapi32 = SimpleNamespace(
            OpenProcessToken=lambda process, access, token: opened,
            IsTokenRestricted=lambda token: restricted)
        monkeypatch.setattr(doctor.ctypes, "windll", SimpleNamespace(
            kernel32=Kernel32, advapi32=advapi32), raising=False)

        assert doctor._in_a_sandbox() is sandbox
        assert len(closed) == opened

    def test_not_windows_has_no_such_token(self, monkeypatch):
        monkeypatch.delattr(doctor.ctypes, "windll", raising=False)

        assert doctor._in_a_sandbox() is False

    def test_sap_logon(self):
        one = controller.SAPGUIControllerBase()
        assert one.saplogon_answers()

        one._win32com.GetObject.side_effect = RuntimeError("Invalid syntax")
        assert not one.saplogon_answers()


def test_a_name_the_console_cannot_show_does_not_stop_the_report():
    raw = io.BytesIO()
    out = io.TextIOWrapper(raw, encoding="cp1252")

    doctor.run("1", [doctor.Check(doctor.OK, "Αποθήκη")], out)
    out.flush()

    assert b"[ok]       ????" in raw.getvalue()


# ===========================================================================
# The option
# ===========================================================================

def _main(monkeypatch, tmp_path, *argv):
    """Run main(); return the exit code, what would have started and the
    audit log."""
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
        with pytest.raises(SystemExit) as stopped:
            server.main()
    finally:
        for handler in audit_logger.handlers[:]:
            if handler not in before:
                audit_logger.removeHandler(handler)
                handler.close()
    written = audit.read_text(encoding="utf-8") if audit.exists() else ""
    return stopped.value.code, started, written


RULES = """{
  "systems": {
    "DEV/100": {"transactions": "open", "save": "allow"},
    "QAS":     {"save": "deny"},
    "PRD":     {"attach": "deny"}
  }
}"""


class TestTheOption:
    @pytest.fixture
    def rules(self, user_appdata):
        def write(text):
            folder = user_appdata / "mcp-sap-gui"
            folder.mkdir()
            (folder / "systems.json").write_text(text, encoding="utf-8")
        return write

    def test_it_prints_and_starts_nothing(
            self, pc, monkeypatch, tmp_path, capsys):
        code, started, audit = _main(monkeypatch, tmp_path, "--doctor")

        printed = capsys.readouterr().out
        assert (code, started, audit) == (0, [], "")
        assert printed.startswith(f"mcp-sap-gui {__version__}: ")
        assert "preset 'default', no rules per SAP system" in printed
        assert "DEV/100: scripting works. A save is asked about." in printed

    def test_a_problem_is_exit_code_1(self, pc, monkeypatch, tmp_path):
        pc.engines = []

        assert _main(monkeypatch, tmp_path, "--doctor")[0] == 1

    def test_the_rules_of_each_open_system(
            self, pc, rules, monkeypatch, tmp_path, capsys):
        rules(RULES)
        pc.engines = [("saplogon", "SAPGUI", engine(*(
            connection(session(name)) for name in ("DEV", "QAS", "PRD"))))]

        code, _, _ = _main(monkeypatch, tmp_path, "--doctor")

        printed = capsys.readouterr().out
        assert code == 0 and "with systems.json" in printed
        assert "DEV/100: scripting works. A save is sent without a question." in printed
        assert "QAS/100: scripting works. A save is refused." in printed
        assert "PRD/100: scripting works, but your rules keep the assistant out" in printed

    def test_read_only_mode_is_said(self, pc, rules, monkeypatch, tmp_path, capsys):
        rules(RULES)
        _main(monkeypatch, tmp_path, "--read-only", "--doctor")

        printed = capsys.readouterr().out
        assert "A save is refused (read-only mode)." in printed
        assert "without a question" not in printed

    def test_a_file_that_cannot_be_used_is_a_line_of_the_report(
            self, pc, rules, monkeypatch, tmp_path, capsys):
        """A start ends there with the message; the look goes on."""
        rules('{"default": {"save": "never"}}')

        code, started, audit = _main(monkeypatch, tmp_path, "--doctor")

        printed = capsys.readouterr().out
        assert (code, started, audit) == (1, [], "")
        assert "The server does not start: rules per system: " in printed
        assert '"save" is "never"' in printed
        assert "DEV/100: scripting works.\n" in printed

    @pytest.mark.parametrize("argv", [
        ("--allowed-transactions", "SU*"),
        ("--client-approves", "save", "--transport", "http"),
        ("--client-approves", "save", "--code-mode"),
        ("--policy-file", "no-such-file.json"),
    ])
    def test_options_a_start_refuses(self, pc, monkeypatch, tmp_path, capsys, argv):
        """The same message with and without --doctor."""
        code, started, _ = _main(monkeypatch, tmp_path, "--doctor", *argv)
        said = capsys.readouterr().out.split("The server does not start: ")[1]
        assert (code, started) == (1, [])

        code, started, _ = _main(monkeypatch, tmp_path, *argv)
        assert (code, started) == (2, [])
        assert said.splitlines()[0] in capsys.readouterr().err

    def test_not_together_with_show_policy(self, pc, monkeypatch, tmp_path):
        assert _main(monkeypatch, tmp_path, "--doctor", "--show-policy")[0] == 2
