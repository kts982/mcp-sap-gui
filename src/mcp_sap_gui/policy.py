"""
Transaction policy - which transaction codes an agent may start.

What is dangerous depends on who runs the server and against which system, so
the list is not hard-coded: a preset picks a starting point, and a policy file
adds block patterns and allow exceptions on top.

This is a guardrail against agent mistakes, NOT a security boundary. A blocked
transaction can often be reached another way (a menu path, a screen the user
left open), and the effective boundary is the SAP user's authorizations. Pair
the policy with a minimal-authorization account.

Rules:

- ``block`` and ``allow`` hold transaction codes or glob patterns
  (``SU*``, ``/SCWM/*``, ``*``).
- ``allow`` always wins over ``block``: a transaction is permitted when it
  matches an allow pattern, or matches no block pattern.
- The ``strict`` preset blocks ``*``, so only allow-listed codes can start.

The policy is read once at startup. It cannot be changed from inside a
session: there is deliberately no tool for it.

This module must not import the server module (see ConfirmationMiddleware's
docstring for the double-module trap under ``python -m``).
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sys
from dataclasses import dataclass, field
from fnmatch import fnmatchcase
from typing import Any, Callable, Dict, List, Optional

POLICY_FILE_ENV = "MCP_SAP_GUI_POLICY_FILE"

# Session commands. The transaction normalizer strips /n, so /nex and /nend
# reach the policy as EX and END, and /i as /I, like transaction codes. None of
# them is a transaction; each ends sessions instead of starting anything.
# The descriptions follow SAP's documentation of the command field.
SESSION_COMMANDS: Dict[str, str] = {
    "EX": "/nex logs off and closes every session of the connection, "
          "without asking",
    "END": "/nend logs off and closes every session of the connection, "
           "after one confirmation popup",
    "/I": "/i closes the current session, /i<n> the session with that number",
}

# Shared by every preset except "strict" (which blocks everything anyway).
_BASE_BLOCK = [
    *SESSION_COMMANDS,        # Session commands: log off, close session
    "SU01", "SU10", "SU01D",  # User administration
    "PFCG", "SU53",           # Role administration
    "SM21", "ST22",           # System logs / dumps
    "SE16N",                  # Direct table maintenance
    "SE38", "SA38", "SE80",   # ABAP editor / program execution
    "SE37",                   # Function module test (runs any function)
    "STMS",                   # Transport management
    "SCC4",                   # Client administration
    "RZ10", "RZ11",           # Profile parameters
    "SM36",                   # Background jobs
    "SM49", "SM69",           # OS command execution
    "SM59",                   # RFC destination config
    "STRUST", "SICF",         # Trust manager / ICF services
    "SM01",                   # Lock transactions
    "SM18", "SM19",           # Security audit log: delete / configure
]

PRESETS: Dict[str, Dict[str, List[str]]] = {
    # Consultants and key users: customizing and reports, no basis/dev tools.
    "default": {"block": list(_BASE_BLOCK), "allow": []},
    # ABAP developers testing their own programs: run reports (SA38; SAP
    # recommends it over SE38), browse the dictionary and the repository.
    "abap-dev": {"block": list(_BASE_BLOCK), "allow": ["SA38", "SE11", "SE80"]},
    # Allowlist only: nothing starts unless the policy file allows it.
    "strict": {"block": ["*"], "allow": []},
}
DEFAULT_PRESET = "default"

# The presets an entry of the rules per system can name (systems.py). "open"
# is theirs alone: --policy-preset and policy.json apply to every system, and
# each open system has to be named, so they refuse it as an unknown preset.
SYSTEM_PRESETS: Dict[str, Dict[str, List[str]]] = {
    **PRESETS,
    # A trial or sandbox system: every transaction starts. The session
    # commands stay blocked, because they end the user's own windows.
    "open": {"block": list(SESSION_COMMANDS), "allow": []},
}

# A character of a transaction code after its first one: any visible ASCII
# character but '*', '/' and ';'. SAP's own codes use most of the keyboard
# (F-02, F.13, BRF+, FF$3, MC=1, MC?0, J3G(, F9C[): TSTC of an S/4HANA system
# holds about 520 codes with a character that is no letter, digit or '_'.
# None of them starts with one, which is what tells a code from a function
# code such as %PC or &ALL.
CODE_CHAR = r"(?:(?![*/;])[!-~])"

_GLOB_CHARS = "*?"
_PATTERN_RE = re.compile(rf"^(?:{CODE_CHAR}|[*/])+$")
# A pattern that starts with a command prefix (/n, /o, /*). A plain code loses
# its prefix in the transaction normalizer; a pattern is matched as written, so
# with the prefix it does not match what its author meant:
# - "/*SE38": the prefix /* before a code. As a pattern it matches codes in a
#   namespace that end in SE38, not SE38.
# - "/N/SCWM/*", "/O/...": no namespace is named N or O.
# - "/*/SCWM/MON": a code has one namespace, so nothing has three parts.
# "/*", "/*/MON" and "/OPT/*" are patterns and stay: the second part of the
# expression needs a slash right after the letter.
_PREFIXED_PATTERN_RE = re.compile(r"^/(?:\*[^/*?]|[NO]/|\*/[^/]*/)")


class PolicyError(ValueError):
    """The policy preset or file is invalid. Startup must fail closed."""


def normalize_pattern(entry: Any, normalize_code: Callable[[str], str]) -> str:
    """Normalize one block/allow entry.

    A plain code goes through the server's transaction normalizer (strips
    ``/n`` and friends, validates the shape); a glob pattern is uppercased and
    checked against the characters a transaction code can contain.
    """
    if not isinstance(entry, str) or not entry.strip():
        raise PolicyError(f"Policy entries must be non-empty strings, got {entry!r}")
    value = entry.strip().upper()
    if "]" in value:
        # Read as written it would match nothing the author meant, and a deny
        # list entry that matches nothing is not noticed.
        raise PolicyError(
            f"Invalid policy entry {entry!r}: sets of characters like [AB] are "
            "not supported; the wildcards are '*' and '?'."
        )
    if not any(ch in value for ch in _GLOB_CHARS):
        try:
            return normalize_code(value)
        except ValueError as exc:
            raise PolicyError(str(exc)) from exc
    if not _PATTERN_RE.fullmatch(value):
        raise PolicyError(
            f"Invalid transaction pattern {entry!r}: use the characters of a "
            "transaction code, '/', and the wildcards '*' and '?' (no spaces, "
            "no ';')."
        )
    if _PREFIXED_PATTERN_RE.match(value):
        # Like ']' above: it would match nothing its author meant, and a
        # block entry that matches nothing is not noticed.
        rest = value[2:]
        while _PREFIXED_PATTERN_RE.match(rest):
            rest = rest[2:]
        raise PolicyError(
            f"Invalid policy entry {entry!r}: it starts with the command "
            f"prefix '{value[:2].lower()}'. A pattern is matched as written, "
            f"so with the prefix it does not match {rest}. Write {rest!r}, "
            "without the prefix."
            + (
                " (A pattern for every namespace starts with '/*/', such as "
                "'/*/MON'.)" if value[2] != "/" else ""
            )
        )
    return value


def _matches(tcode: str, pattern: str) -> bool:
    """Match a code against a policy entry: '*' and '?' are the only wildcards.

    A '[' stands for itself. Transaction codes contain it (F9C[), and fnmatch
    would read '[...]' as a set of characters.
    """
    return fnmatchcase(tcode, pattern.replace("[", "[[]"))


def _dedupe(values: List[str]) -> List[str]:
    return list(dict.fromkeys(values))


@dataclass
class TransactionPolicy:
    """Effective transaction policy: block patterns plus allow exceptions."""

    block: List[str] = field(default_factory=list)
    allow: List[str] = field(default_factory=list)
    preset: str = DEFAULT_PRESET
    source: str = "preset"
    file_sha256: Optional[str] = None
    # Rules per system (systems.py): a session command starts only when an
    # allow entry names it. A wildcard does not open it there, as "*" still
    # does in policy.json.
    session_commands_by_name: bool = False

    def is_blocked_pattern(self, tcode: str) -> bool:
        return any(_matches(tcode, pattern) for pattern in self.block)

    def is_allowed_exception(self, tcode: str) -> bool:
        return any(_matches(tcode, pattern) for pattern in self.allow)

    def permits(self, tcode: str) -> bool:
        """Return True when *tcode* (already normalized) may be started."""
        if self.session_commands_by_name and tcode in SESSION_COMMANDS:
            return tcode in self.allow
        return self.is_allowed_exception(tcode) or not self.is_blocked_pattern(tcode)

    def describe(self) -> Dict[str, Any]:
        """The effective policy, for the startup log and the audit log."""
        info: Dict[str, Any] = {
            "preset": self.preset,
            "source": self.source,
            "block": list(self.block),
            "allow": list(self.allow),
        }
        if self.file_sha256:
            info["file_sha256"] = self.file_sha256
        return info

    def how_to_allow(self, tcode: str) -> str:
        """Text for a 'blocked' error: what the USER can do about it."""
        return (
            f" (transaction policy preset '{self.preset}'). Only the user can "
            f"change this: allow {tcode} in a policy file (--policy-file) or "
            "pick another --policy-preset, then restart the server. It cannot "
            "be changed from inside the session - tell the user instead of "
            "looking for another way in."
        )


def _account_appdata() -> str:
    """The roaming AppData folder of the Windows account the server runs as.

    Asked from Windows for the account of this process, not read from the
    APPDATA variable. A client starts the server with the environment it
    chooses, and the ``env`` block of a server entry can sit in a project
    file that an assistant may edit; a folder taken from the variable could
    be moved to a place where a repository supplies its own "per-user"
    rules.

    ``CreateEnvironmentBlock`` builds the environment a new logon of the
    account would get, without the variables of this process. Seen on
    Windows 11: a child process started with APPDATA and USERPROFILE
    pointing elsewhere still gets the account's real folder, and it follows
    a redirected folder, which the profile directory plus its AppData
    subfolder would not.

    When Windows gives no answer this raises: without the folder the server
    cannot tell whether a rules file exists, and going on without the file
    could be looser than the file.
    """
    if sys.platform != "win32":
        # The server runs on Windows only; the test suite runs anywhere.
        return os.path.join(os.path.expanduser("~"), ".config")
    try:
        import win32api
        import win32profile
        import win32security

        token = win32security.OpenProcessToken(
            win32api.GetCurrentProcess(), win32security.TOKEN_QUERY)
        try:
            block = win32profile.CreateEnvironmentBlock(token, False)
        finally:
            token.Close()
        folder = block.get("APPDATA")
    except Exception as exc:  # noqa: BLE001 - whatever fails, the answer is no
        raise PolicyError(
            "Cannot find the user's folder: Windows did not give the AppData "
            f"folder of the account the server runs as ({exc})"
        ) from exc
    if not isinstance(folder, str) or not os.path.isabs(folder):
        raise PolicyError(
            "Cannot find the user's folder: Windows named no AppData folder "
            f"for the account the server runs as (got {folder!r})"
        )
    return folder


def user_folder() -> str:
    """The user's own folder for this server's files: mcp-sap-gui in AppData.

    Outside any project workspace, and found from the Windows account
    (``_account_appdata``), so no variable in a client's server entry moves
    it.
    """
    return os.path.join(_account_appdata(), "mcp-sap-gui")


def default_policy_path() -> str:
    """Per-user policy file, outside any project workspace."""
    return os.path.join(user_folder(), "policy.json")


def resolve_policy_file(cli_path: Optional[str]) -> Optional[str]:
    """Pick the policy file: --policy-file, then the env var, then the
    per-user default when it exists. An explicitly named file must exist."""
    explicit = cli_path or os.environ.get(POLICY_FILE_ENV)
    if explicit:
        path = os.path.abspath(os.path.expanduser(explicit))
        if not os.path.isfile(path):
            raise PolicyError(f"Policy file not found: {path}")
        return path
    default = default_policy_path()
    return default if os.path.isfile(default) else None


def load_policy(
    normalize_code: Callable[[str], str],
    *,
    preset: Optional[str] = None,
    policy_file: Optional[str] = None,
) -> TransactionPolicy:
    """Build the effective policy from a preset and an optional JSON file.

    File format (every key optional)::

        {
          "preset": "abap-dev",
          "block": ["ZHR*"],
          "allow": ["SM59"]
        }

    ``block`` and ``allow`` are ADDED to the preset's lists. A preset named on
    the command line wins over the one in the file. Anything invalid raises
    PolicyError: a policy that cannot be read must stop the server rather
    than fall back to something more permissive.
    """
    data: Dict[str, Any] = {}
    file_sha256 = None
    if policy_file:
        try:
            with open(policy_file, "rb") as handle:
                raw = handle.read()
            data = json.loads(raw.decode("utf-8-sig"))
        except (OSError, ValueError) as exc:
            raise PolicyError(f"Cannot read policy file {policy_file}: {exc}") from exc
        if not isinstance(data, dict):
            raise PolicyError(f"Policy file {policy_file} must contain a JSON object")
        unknown = sorted(set(data) - {"preset", "block", "allow"})
        if unknown:
            raise PolicyError(
                f"Unknown keys in policy file {policy_file}: {', '.join(unknown)}"
            )
        file_sha256 = hashlib.sha256(raw).hexdigest()

    preset_name = preset or data.get("preset") or DEFAULT_PRESET
    if preset_name not in PRESETS:
        raise PolicyError(
            f"Unknown policy preset {preset_name!r}. Choose from: "
            + ", ".join(sorted(PRESETS))
        )

    for key in ("block", "allow"):
        if not isinstance(data.get(key, []), list):
            raise PolicyError(f"'{key}' in policy file {policy_file} must be a list")

    return preset_policy(
        normalize_code,
        preset_name,
        block=data.get("block", []),
        allow=data.get("allow", []),
        source=policy_file or "preset",
        file_sha256=file_sha256,
    )


def preset_policy(
    normalize_code: Callable[[str], str],
    preset_name: str,
    *,
    block: List[Any],
    allow: List[Any],
    presets: Optional[Dict[str, Dict[str, List[str]]]] = None,
    source: str = "preset",
    file_sha256: Optional[str] = None,
    session_commands_by_name: bool = False,
) -> TransactionPolicy:
    """The policy of a preset with *block* and *allow* entries added to it.

    *preset_name* must be a key of *presets* (PRESETS when not given); the
    caller checks that, so that its error can name the place. An invalid
    entry raises PolicyError.
    """
    base = (PRESETS if presets is None else presets)[preset_name]
    lists: Dict[str, List[str]] = {
        key: _dedupe([
            normalize_pattern(entry, normalize_code)
            for entry in [*base[key], *extra]
        ])
        for key, extra in (("block", block), ("allow", allow))
    }
    return TransactionPolicy(
        block=lists["block"],
        allow=lists["allow"],
        preset=preset_name,
        source=source,
        file_sha256=file_sha256,
        session_commands_by_name=session_commands_by_name,
    )
