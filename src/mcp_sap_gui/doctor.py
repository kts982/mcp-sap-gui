"""``--doctor``: what is missing on this PC, printed, and nothing started.

A setup can fail in several places: the package, SAP GUI on the PC, the
scripting switch of the SAP system, a rules file. Each one shows up in a chat
as "it does not work". This looks at them in the order they matter and says
for each one what to do.

It finds SAP GUI the way the server does (``SAPGUIController.survey``), so it
says what a start would see. It attaches to no session and changes nothing.

``server`` passes in what it knows (the version, the rules). This module must
not import ``server``: under ``python -m mcp_sap_gui.server`` that would load
a second copy of it with an empty configuration (AGENTS.md).
"""

from __future__ import annotations

import ctypes
import platform
import struct
import subprocess
import sys
from dataclasses import dataclass
from importlib import metadata
from typing import Any, Callable, Iterable, Iterator, List, Optional, Tuple

from .models import SAPGUIError, SAPGUINotAvailableError
from .sap_controller import SAPGUIController

OK = "ok"
NOTE = "note"
PROBLEM = "problem"

_DOCS = "https://github.com/kts982/mcp-sap-gui/blob/master/docs/"
_SETUP = _DOCS + "SAP_SETUP.md"

# SAP GUI Scripting Security Guide 8.10, "Installation" and "Protection on
# the Client Level": under HKEY_LOCAL_MACHINE a UserScripting of 0 cannot be
# overridden by the user; for WarnOnAttach the user's value comes first, and
# both are 1 when nothing sets them.
_SECURITY_KEY = r"SOFTWARE\SAP\SAPGUI Front\SAP Frontend Server\Security"

# What the rules say on a system and client: whether they keep the assistant
# out, and a sentence about a save.
RulesOn = Callable[[str, str], Tuple[bool, str]]


@dataclass(frozen=True)
class Check:
    """One line of the report, and what to do about it."""

    state: str
    text: str
    todo: str = ""


def _security_values(name: str) -> Tuple[Optional[int], Optional[int]]:
    """A value of SAP GUI's security settings: (this PC's, the user's).

    None where nothing sets it. A 32-bit SAP GUI on 64-bit Windows reads the
    32-bit view of the registry, a 64-bit one the other. Which one runs is
    not known here, so the PC's value is 0 only where no view says 1.
    """
    import winreg

    def read(root: int, view: int) -> Optional[int]:
        try:
            with winreg.OpenKey(root, _SECURITY_KEY, 0,
                                winreg.KEY_READ | view) as key:
                return int(winreg.QueryValueEx(key, name)[0])
        except (OSError, TypeError, ValueError):
            return None

    machine = [value for value in (
        read(winreg.HKEY_LOCAL_MACHINE, winreg.KEY_WOW64_64KEY),
        read(winreg.HKEY_LOCAL_MACHINE, winreg.KEY_WOW64_32KEY),
    ) if value is not None]
    return (max(machine) if machine else None,
            read(winreg.HKEY_CURRENT_USER, 0))


def _saplogon_runs() -> Optional[bool]:
    """Whether a SAP Logon process runs, also one this process cannot reach.
    None when Windows does not give the list: that is no "no"."""
    try:
        listed = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq saplogon.exe", "/NH"],
            capture_output=True, timeout=15,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if listed.returncode:
        return None
    return b"saplogon.exe" in listed.stdout.lower()


def _in_a_sandbox() -> bool:
    """Whether Windows runs this with a restricted token.

    Some AI assistants run the commands of their terminal that way. Seen with
    Codex CLI 0.180: another Windows account, so other rules files, no list of
    the processes, and SAP GUI out of reach, while the server that the same
    program starts reaches all of it.
    """
    try:
        kernel32, advapi32 = ctypes.windll.kernel32, ctypes.windll.advapi32
        kernel32.GetCurrentProcess.restype = ctypes.c_void_p
        token = ctypes.c_void_p()
        token_query = 0x0008
        if not advapi32.OpenProcessToken(
                ctypes.c_void_p(kernel32.GetCurrentProcess()), token_query,
                ctypes.byref(token)):
            return False
        try:
            return bool(advapi32.IsTokenRestricted(token))
        finally:
            kernel32.CloseHandle(token)
    except (AttributeError, OSError):
        return False


def _version_of(package: str) -> str:
    try:
        return metadata.version(package)
    except metadata.PackageNotFoundError:
        return ""


# ---------------------------------------------------------------------------
# The checks
# ---------------------------------------------------------------------------

def _this_pc() -> Check:
    python = f"Python {platform.python_version()}, {struct.calcsize('P') * 8}-bit"
    if platform.system() != "Windows":
        return Check(
            PROBLEM, f"This is {platform.system() or 'not Windows'}, {python}",
            "SAP GUI Scripting exists only in SAP GUI for Windows: run the "
            "server on the Windows PC where SAP GUI runs.")
    return Check(OK, f"Windows {platform.release()} ({platform.version()}), {python}")


def _screenshots() -> Check:
    try:
        import PIL
    except ImportError:
        return Check(
            NOTE, "Pillow is not installed: screenshots are larger, none can be "
                  "taken in SAP Business Client, and fields cannot be framed or "
                  "blacked out",
            "Write the package as mcp-sap-gui[screenshots] in the "
            "configuration of your MCP client.")
    return Check(OK, f"Screenshots: Pillow {PIL.__version__}")


def _sap_gui_asks() -> bool:
    """Whether SAP GUI shows a box before a script attaches."""
    machine, user = _security_values("WarnOnAttach")
    return (user if user is not None else machine) != 0


def _unreachable(controller: SAPGUIController, asks: bool) -> Check:
    """No scripting engine answered: say which of the reasons it is."""
    machine, user = _security_values("UserScripting")
    if machine == 0:
        return Check(
            PROBLEM, "SAP GUI Scripting is switched off for this PC",
            "An administrator of the PC set it (UserScripting = 0 under "
            f"HKEY_LOCAL_MACHINE\\{_SECURITY_KEY}). Only they can change it.")
    if user == 0:
        return Check(
            PROBLEM, "SAP GUI Scripting is switched off in SAP GUI",
            "In SAP GUI: Options > Accessibility & Scripting > Scripting, "
            "tick \"Enable scripting\", then restart SAP Logon.")
    if controller.saplogon_answers():
        return Check(
            PROBLEM, "SAP Logon runs, but gives no access to scripting",
            ("If SAP GUI asked whether a script may attach, run this again "
             "and allow it. If it did not ask, look" if asks else "Look")
            + " in SAP GUI at Options > Accessibility & Scripting > "
              "Scripting: without \"Enable scripting\" there, scripting was "
              "left out when SAP GUI was installed.")
    runs = _saplogon_runs()
    if runs is None:
        return Check(
            PROBLEM, "SAP Logon does not answer, and Windows does not say "
                     "whether it runs",
            "If it is not running, start it and log on to a system. If it is, "
            "start SAP Logon and your MCP client the same way: as the same "
            "Windows user, and both or neither as administrator.")
    if runs:
        return Check(
            PROBLEM, "SAP Logon runs, but this program cannot reach it",
            "Start SAP Logon and your MCP client the same way: as the same "
            "Windows user, and both or neither as administrator. If SAP "
            "Logon has just started, wait a moment and try again.")
    return Check(
        PROBLEM, "SAP Logon is not running",
        "Start SAP Logon, log on to a system, and run this again.")


def _session(name: str, session: dict, rules_on: Optional[RulesOn]) -> Check:
    system, client = session["system"], session["client"]
    if not system:
        return Check(
            NOTE, f"{name}: a session could not be read",
            "It may be busy, or a box may be waiting for an answer in SAP "
            "GUI. Run this again when it is free.")
    if not session["logged_on"]:
        return Check(
            NOTE, f"{system}: a session is on the logon screen",
            "Log on, and run this again to check the system.")
    where = f"{system}/{client}"
    denied, save = rules_on(system, client) if rules_on else (False, "")
    if denied:
        return Check(
            NOTE, f"{where}: scripting works, but your rules keep the "
                  "assistant out (\"attach\": \"deny\")",
            f"If that is not what you want, --show-policy {where} names the "
            "file and the entry.")
    if session["read_only"]:
        return Check(
            NOTE, f"{where}: the SAP system lets scripts read, not write",
            "The assistant can look things up there and nothing else. Your "
            "Basis team sets it (sapgui/user_scripting_set_readonly): "
            + _SETUP)
    return Check(OK, f"{where}: scripting works. {save}".rstrip())


def _systems(connections: List[dict], rules_on: Optional[RulesOn],
             ) -> Iterator[Check]:
    """One line per system and finding, however many sessions show it."""
    said = []
    for connection in connections:
        name = connection["name"] or "A connection"
        if connection["scripting_disabled"]:
            lines = [Check(
                PROBLEM, f"{name}: the SAP system does not allow scripting",
                "Ask your Basis team for sapgui/user_scripting = TRUE "
                f"(RZ11). It can be limited to named users: {_SETUP}")]
        else:
            lines = [_session(name, session, rules_on)
                     for session in connection["sessions"]]
        for line in lines:
            if line not in said:
                said.append(line)
                yield line
    if not said:
        yield Check(
            NOTE, "No SAP system is open",
            "Log on to a system in SAP Logon and run this again: only then "
            "does it show whether the system allows scripting.")


def checks(*, start_problem: str = "", rules: str = "",
           rules_on: Optional[RulesOn] = None) -> Iterator[Check]:
    """The checks, one after the other, as they are made.

    *start_problem* is the message a start with these options ends with.
    *rules* says in a line which rules count, and *rules_on* what they say on
    a system and client.
    """
    pc = _this_pc()
    yield pc
    if pc.state != PROBLEM and _in_a_sandbox():
        # Before the rules: here they are those of another Windows account.
        yield Check(
            PROBLEM, "This check runs in a sandbox, where it sees neither SAP "
                     "GUI nor your rules",
            "Run it in a PowerShell window of your own. An AI assistant that "
            "runs it in its terminal may be in such a sandbox. This says "
            "nothing about the server, which your MCP client starts.")
        return
    if start_problem:
        yield Check(PROBLEM, f"The server does not start: {start_problem}",
                    "Correct it in the file or in the server entry of your "
                    f"MCP client: {_DOCS}CONFIGURATION.md")
    if rules:
        yield Check(OK, rules)
    if pc.state == PROBLEM:
        return
    try:
        controller = SAPGUIController()
    except SAPGUINotAvailableError:
        yield Check(PROBLEM, "pywin32 is missing or damaged",
                    "Install the package again, with uvx: "
                    "uvx --refresh mcp-sap-gui --doctor")
        return
    yield Check(OK, f"pywin32 {_version_of('pywin32')}".rstrip())
    yield _screenshots()

    asks = _sap_gui_asks()
    if asks:
        yield Check(
            NOTE, "SAP GUI asks you before a script attaches",
            "If its box comes up now, allow it, or the rest cannot be "
            f"checked. About this setting: {_SETUP}")
    try:
        survey = controller.survey()
    except SAPGUIError:
        yield _unreachable(controller, asks)
        return
    for engine in survey["engines"]:
        name = ("SAP GUI" if engine["host"] == "saplogon"
                else "SAP GUI in SAP Business Client")
        yield Check(OK, f"{name} {engine['version']}".rstrip()
                    + ": scripting is on")
    yield from _systems(survey["connections"], rules_on)


# ---------------------------------------------------------------------------
# The report
# ---------------------------------------------------------------------------

def _lines(check: Check) -> str:
    mark = f"[{check.state}]".ljust(11)
    text = mark + check.text
    if check.todo:
        text += "\n" + " " * len(mark) + "What to do: " + check.todo
    return text


def _count(number: int, word: str) -> str:
    return f"{number} {word}{'' if number == 1 else 's'}"


def run(version: str, found: Iterable[Check], out: Any = None) -> bool:
    """Print each check as it is made; return whether there is no problem.

    One at a time: a check can wait for a box in SAP GUI, and the line that
    says so has to be on the screen by then.
    """
    out = out or sys.stdout
    if hasattr(out, "reconfigure"):
        # The name of a SAP Logon entry may hold characters the console's
        # code page lacks.
        out.reconfigure(errors="replace")
    print(f"mcp-sap-gui {version}: a look at this PC and at SAP GUI. The "
          "server is not started, and nothing is changed.\n",
          file=out, flush=True)
    states: List[str] = []
    for check in found:
        states.append(check.state)
        print(_lines(check), file=out, flush=True)
    problems, notes = states.count(PROBLEM), states.count(NOTE)
    print("\n" + (_count(problems, "problem") if problems else "No problems")
          + (f", {_count(notes, 'note')}" if notes else "") + ".", file=out)
    print("This does not look at your MCP client. If the tools do not appear "
          f"there: {_DOCS}TROUBLESHOOTING.md", file=out, flush=True)
    return not problems
