"""
Rules per SAP system - the reader for ``systems.json``.

Two files have this format: the user's own ``systems.json`` and a
machine-wide file that an administrator names. Each gives rules by SAP
system::

    {
      "default": {"save": "deny"},
      "systems": {
        "DEV/100": {"transactions": "open", "save": "ask"},
        "PRD":     {"attach": "deny"}
      }
    }

An entry holds up to three keys, each optional:

- ``attach``: ``allow`` or ``deny``. May the agent attach to a session on
  the system and work in it. Checked at the attach and at every later call:
  a session attached on the logon screen gets its client only at the logon.
- ``transactions``: a preset name, or the object a policy file holds
  (``preset``, ``block``, ``allow``). Which transactions may start there.
- ``save``: ``deny``, ``ask-user``, ``ask`` or ``allow``. What happens at a
  save. ``allow`` (no question) needs an entry with system and client in the
  user's file; in the machine-wide file it only says that this file sets no
  limit there.

A system is written as the server shows it: ``DEV/100`` is client 100 of
system DEV, ``DEV`` alone is every client of DEV. For each key separately the
first place that sets it counts: the entry with system and client, then the
entry with the system alone, then ``default``. ``transactions`` is one unit:
lists are never merged across entries.

This module only reads a file and answers what it says for one system. How
the user's file, the machine-wide file and the launch options count together
is decided where the rules are enforced.

The user's file is ``systems.json`` in the user's own folder
(``policy.user_folder``). No option and no variable names another place: a
launch option can come from a project file that an assistant may edit, the
user's own folder cannot.

The machine-wide file is the one a registry value names
(``MACHINE_VALUE_SHOWN``). Only an administrator can write under
``HKEY_LOCAL_MACHINE``, so the value is the administrator's word for where
the file is; the administrator protects the folder it is in (one that the
users of the PC cannot write to: under Program Files, not under ProgramData,
where every user may create folders by default). A value that is set and
names no readable rules file stops the start.

A file that cannot be read as intended raises PolicyError with the file and
the line: startup must stop rather than fall back to something looser.

This module must not import the server module (see ConfirmationMiddleware's
docstring for the double-module trap under ``python -m``).
"""

from __future__ import annotations

import hashlib
import json
import os
import re
from bisect import bisect_left
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional, Tuple

from .policy import (
    DEFAULT_PRESET,
    NO_FOLDER_NO_START,
    SYSTEM_PRESETS,
    PolicyError,
    TransactionPolicy,
    normalize_pattern,
    preset_policy,
    user_folder,
)

# The user's own file, in the user's folder.
USER_FILE_NAME = "systems.json"

# Whose file it is. The user's file may loosen, so its loose values have to
# name system and client; the machine-wide file can only tighten, so every
# value is accepted on every entry.
USER = "user"
MACHINE = "machine"

# The registry value that names the machine-wide file.
MACHINE_KEY = r"SOFTWARE\Policies\mcp-sap-gui"
MACHINE_VALUE = "SystemsFile"
MACHINE_VALUE_SHOWN = rf"HKEY_LOCAL_MACHINE\{MACHINE_KEY}, value {MACHINE_VALUE}"
# Why a machine-wide file that cannot be used stops the start, and who can
# do something about it. Ends every message about that file.
MACHINE_NO_START = (
    "The server does not start: the machine-wide rules can only tighten, so "
    "going on without them could be looser than they are. An administrator "
    "of this PC has to correct it."
)
# The registry type of a plain text value (winreg.REG_SZ).
_REG_SZ = 1

ATTACH_VALUES = ("allow", "deny")
# From strict to loose.
SAVE_VALUES = ("deny", "ask-user", "ask", "allow")

ENTRY_KEYS = ("attach", "transactions", "save")
_TOP_KEYS = ("default", "systems")
_TRANSACTION_KEYS = ("preset", "block", "allow")

# System ID: three characters, letters and digits, the first a letter.
# Client: three digits. The classes are spelled out so that only ASCII
# matches: str.upper() would turn other letters into these ("ß" into "SS").
_SYSTEM_KEY_RE = re.compile(r"([A-Za-z][A-Za-z0-9]{2})(?:/([0-9]{3}))?")

_WHITESPACE = " \t\n\r"
# The format goes four objects deep (file, "systems", entry, "transactions").
# The limit keeps the reader's own recursion small and gives a file that is
# nested deeper a message about that.
_MAX_OBJECT_DEPTH = 16


@dataclass(frozen=True)
class SystemRule:
    """One entry of a file. None: the entry does not set the key."""

    attach: Optional[str] = None
    transactions: Optional[TransactionPolicy] = None
    save: Optional[str] = None
    line: int = 0


@dataclass(frozen=True)
class RuleInForce:
    """What one file says for one system and client, key by key.

    None: no place in the file sets the key. ``set_in`` names the place a
    value was taken from: ``DEV/100``, ``DEV`` or ``default``.
    """

    system: str
    attach: Optional[str] = None
    transactions: Optional[TransactionPolicy] = None
    save: Optional[str] = None
    set_in: Dict[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class SystemsFile:
    """A rules file as read: ``default`` and the entries by system."""

    path: str
    kind: str
    sha256: str
    default: SystemRule = field(default_factory=SystemRule)
    systems: Dict[str, SystemRule] = field(default_factory=dict)

    def rule_for(self, system: str, client: str) -> RuleInForce:
        """The rule for the system and client a session reports.

        Raises ValueError when they do not have the shape of a system ID and
        a client. The caller then has no system to look up and must not go
        on as if no entry matched.
        """
        if not isinstance(system, str) or not isinstance(client, str):
            raise ValueError("System ID and client must be strings")
        name = f"{system}/{client}"
        match = _SYSTEM_KEY_RE.fullmatch(name)
        if not match or match.group(2) is None:
            raise ValueError(
                f"Not a system ID and a client: {system!r}, {client!r}"
            )
        sid = match.group(1).upper()
        name = f"{sid}/{match.group(2)}"
        places: List[Tuple[str, Optional[SystemRule]]] = [
            (name, self.systems.get(name)),
            (sid, self.systems.get(sid)),
            ("default", self.default),
        ]
        values: Dict[str, Any] = {}
        set_in: Dict[str, str] = {}
        for key in ENTRY_KEYS:
            for place, rule in places:
                value = getattr(rule, key) if rule is not None else None
                if value is not None:
                    values[key] = value
                    set_in[key] = place
                    break
        return RuleInForce(system=name, set_in=set_in, **values)

    def attach_for(
        self, system: str, client: Optional[str],
    ) -> Tuple[Optional[str], str, str]:
        """``attach`` for the system and client a session reports: the value
        (None where no place sets it), the place that set it (``DEV/100``,
        ``DEV``, ``default``; empty where none did) and the name looked up.

        *client* None is a session that is not logged on: a logon screen
        has no client yet (SAP reports 000 there, whatever its field shows).
        Then only the system's own entry and ``default`` are asked. An
        entry for one client of that system cannot apply yet: the session is
        asked again once it reports a client (seen on SAP GUI 8.10: a session
        attached on the logon screen keeps its binding through the logon).

        Raises ValueError when they do not have the shape of a system ID and
        a client, as ``rule_for`` does.
        """
        if client is not None:
            rule = self.rule_for(system, client)
            return rule.attach, rule.set_in.get("attach", ""), rule.system
        match = (_SYSTEM_KEY_RE.fullmatch(system)
                 if isinstance(system, str) else None)
        if not match or match.group(2) is not None:
            raise ValueError(f"Not a system ID: {system!r}")
        sid = match.group(1).upper()
        for place, rule in ((sid, self.systems.get(sid)),
                            ("default", self.default)):
            if rule is not None and rule.attach is not None:
                return rule.attach, place, sid
        return None, "", sid

    def clients_that_deny_attach(self, system: str) -> List[str]:
        """The entries for one client of *system* that say "attach":
        "deny", as written (``DEV/100``). For a logon whose client is not
        known yet: one of them may be the client it leads to."""
        match = (_SYSTEM_KEY_RE.fullmatch(system)
                 if isinstance(system, str) else None)
        if not match or match.group(2) is not None:
            raise ValueError(f"Not a system ID: {system!r}")
        prefix = match.group(1).upper() + "/"
        return [name for name, rule in self.systems.items()
                if name.startswith(prefix) and rule.attach == "deny"]

    def places_that_set(self, key: str) -> List[Tuple[str, int]]:
        """The entries that set *key*, each with its line: ``default`` first,
        then the systems as written. Empty when no entry sets it."""
        if key not in ENTRY_KEYS:
            raise ValueError(f"Unknown key of an entry: {key!r}")
        return [
            (name, rule.line)
            for name, rule in [("default", self.default), *self.systems.items()]
            if getattr(rule, key) is not None
        ]


def load_user_systems_file(
    normalize_code: Callable[[str], str],
) -> Optional[SystemsFile]:
    """Read the user's own ``systems.json``. None when there is no such file.

    Only a file that is not there counts as none. A file that is there and
    cannot be read (no access, a folder of that name) raises, as does a
    user's folder that cannot be found: going on without the file could be
    looser than the file.
    """
    try:
        folder = user_folder()
    except PolicyError as exc:
        raise PolicyError(f"{exc}. {NO_FOLDER_NO_START}") from exc
    path = os.path.join(folder, USER_FILE_NAME)
    try:
        # Opened once and read: asking first whether the file exists would
        # leave a moment in which it can change.
        with open(path, "rb") as handle:
            raw = handle.read()
    except FileNotFoundError:
        return None
    except (OSError, ValueError) as exc:
        raise PolicyError(f"Cannot read {path!r}: {exc}") from exc
    return parse_systems_file(raw, path, normalize_code, kind=USER)


def _machine_values() -> List[Tuple[str, Any, int]]:
    """What the registry holds for the value that names the machine-wide
    file: ``(view, data, type)`` for each registry view that sets it.

    Both views are read, the 64-bit and the 32-bit one, whatever this
    process is. Microsoft lists ``HKEY_LOCAL_MACHINE\\SOFTWARE\\Policies``
    as shared between the two (one key, seen from both; so it was on
    Windows 11), so they are expected to agree. Reading both costs nothing
    and does not rest on that.

    Only "not there" counts as not set. Any other answer raises: a value
    that cannot be read may be set.
    """
    try:
        import winreg
    except ImportError:
        # Not Windows: no registry, and no SAP GUI to drive either.
        return []
    found: List[Tuple[str, Any, int]] = []
    for view, flag in (("64-bit", winreg.KEY_WOW64_64KEY),
                       ("32-bit", winreg.KEY_WOW64_32KEY)):
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, MACHINE_KEY, 0,
                                winreg.KEY_QUERY_VALUE | flag) as key:
                data, kind = winreg.QueryValueEx(key, MACHINE_VALUE)
        except FileNotFoundError:
            continue
        except OSError as exc:
            raise PolicyError(
                f"Cannot read the registry value {MACHINE_VALUE_SHOWN} "
                f"({view} view), which names the machine-wide rules file: "
                f"{exc}. {MACHINE_NO_START}"
            ) from exc
        found.append((view, data, kind))
    return found


def _is_full_path(path: str) -> bool:
    """True for a path that names one place whatever folder and drive the
    process is in: a drive or a share, then the folders from its root."""
    if os.name != "nt":
        return os.path.isabs(path)
    drive, rest = os.path.splitdrive(path)
    return bool(drive) and rest[:1] in ("\\", "/")


def machine_file_path() -> Optional[str]:
    """The file the registry names as the machine-wide rules file; None
    when the value is not set.

    Raises PolicyError for a value that does not name one file for certain:
    one that is no plain text, no full path, or not the same in the two
    registry views.
    """
    named: List[Tuple[str, str]] = []
    for view, data, kind in _machine_values():
        where = f"The registry value {MACHINE_VALUE_SHOWN} ({view} view)"
        if kind != _REG_SZ or not isinstance(data, str):
            # Not REG_EXPAND_SZ either: its variables would be filled in
            # from the environment of this process, and that is set by the
            # program that starts the server.
            raise PolicyError(
                f"{where} is not a plain text value (REG_SZ). It has to name "
                "the machine-wide rules file with its full path, without "
                f"variables. {MACHINE_NO_START}"
            )
        if not _is_full_path(data):
            # A path from the working directory could be moved by the
            # program that starts the server.
            raise PolicyError(
                f"{where} holds {data!r}, which is not a full path. It has "
                "to name the machine-wide rules file from the drive or the "
                r"share on, such as C:\Program Files\mcp-sap-gui\systems.json. "
                f"{MACHINE_NO_START}"
            )
        named.append((view, data))
    if not named:
        return None

    def as_one(path: str) -> str:
        return os.path.normcase(os.path.normpath(path))

    first_view, first = named[0]
    for view, path in named[1:]:
        if as_one(path) != as_one(first):
            raise PolicyError(
                f"The registry value {MACHINE_VALUE_SHOWN} names two files: "
                f"{first!r} in the {first_view} view of the registry and "
                f"{path!r} in the {view} view. It has to name one machine-"
                f"wide rules file. {MACHINE_NO_START}"
            )
    return first


def about_the_machine_file(message: str) -> str:
    """*message* about the machine-wide rules file, with the end every such
    message has: which file it is, why the server does not start and who
    can correct it. The person who reads it is the user, who cannot."""
    text = message.rstrip()
    return (
        f"{text}{'' if text.endswith('.') else '.'} This is the "
        "machine-wide rules file, named by the registry value "
        f"{MACHINE_VALUE_SHOWN}. {MACHINE_NO_START}"
    )


def load_machine_systems_file(
    normalize_code: Callable[[str], str],
) -> Optional[SystemsFile]:
    """Read the machine-wide rules file. None when the registry names none.

    A value that is set and a file that is missing, cannot be read or is not
    a rules file raises: the administrator said there are rules, and going
    on without them could be looser than they are.
    """
    path = machine_file_path()
    if path is None:
        return None
    try:
        return load_systems_file(path, normalize_code, kind=MACHINE)
    except PolicyError as exc:
        raise PolicyError(about_the_machine_file(str(exc))) from exc


def load_systems_file(
    path: str,
    normalize_code: Callable[[str], str],
    *,
    kind: str,
) -> SystemsFile:
    """Read the rules file at *path*. It must exist."""
    try:
        with open(path, "rb") as handle:
            raw = handle.read()
    except (OSError, ValueError) as exc:
        # ValueError: a path the system cannot take (an embedded NUL).
        raise PolicyError(f"Cannot read {path!r}: {exc}") from exc
    return parse_systems_file(raw, path, normalize_code, kind=kind)


def parse_systems_file(
    raw: bytes,
    path: str,
    normalize_code: Callable[[str], str],
    *,
    kind: str,
) -> SystemsFile:
    """Read a rules file from its bytes. *path* is for the messages."""
    if kind not in (USER, MACHINE):
        raise ValueError(f"Unknown kind of rules file: {kind!r}")
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        raise PolicyError(
            f"{path} is not UTF-8 text ({exc.reason} at byte {exc.start}). "
            "Save the file as UTF-8."
        ) from exc
    try:
        tree = _JsonWithLines(text, path).read()
        return _Validator(path, kind, normalize_code).file(
            tree, hashlib.sha256(raw).hexdigest()
        )
    except RecursionError as exc:
        # Lists inside lists, thousands deep: Python gives up while reading
        # or comparing them.
        raise PolicyError(
            f"{path}: the file is nested too deeply to be a rules file"
        ) from exc


# ---------------------------------------------------------------------------
# JSON with the line of every key
# ---------------------------------------------------------------------------

class _Object(dict):
    """A JSON object that knows its own line and the line of each key."""

    __slots__ = ("line", "lines")

    def __init__(self, line: int):
        super().__init__()
        self.line = line
        self.lines: Dict[str, int] = {}


class _JsonWithLines:
    """Reads the text twice: with json.loads, then for the lines.

    json.loads decides what valid JSON is. The second pass walks the objects
    itself, to note the line of every key and to refuse a key that is set
    twice (json.loads keeps the last one without notice). Every other value,
    a string, a list or a number, it leaves to the json module. Both passes
    must give the same data, or the file is refused.
    """

    def __init__(self, text: str, path: str):
        self._text = text
        self._path = path
        self._newlines = [pos for pos, char in enumerate(text) if char == "\n"]
        self._value_line = 1
        self._decoder = json.JSONDecoder(object_pairs_hook=self._object_in_a_list)

    def read(self) -> _Object:
        try:
            plain = json.loads(self._text, parse_constant=self._no_constant)
        except json.JSONDecodeError as exc:
            raise PolicyError(
                f"{self._path}, line {exc.lineno}: not valid JSON: {exc.msg} "
                f"(column {exc.colno})"
            ) from exc
        except ValueError as exc:
            raise PolicyError(f"{self._path}: not valid JSON: {exc}") from exc
        if not isinstance(plain, dict):
            raise PolicyError(
                f"{self._path}, line 1: the file must hold one JSON object, "
                'such as {"systems": {"DEV/100": {"save": "deny"}}}'
            )
        try:
            tree, end = self._object(self._skip(0), 1)
            complete = self._skip(end) == len(self._text)
        except (ValueError, IndexError) as exc:
            if isinstance(exc, PolicyError):
                raise
            raise self._mismatch() from exc
        if not complete or tree != plain:
            raise self._mismatch()
        return tree

    def _mismatch(self) -> PolicyError:
        return PolicyError(
            f"{self._path}: the file could not be read reliably (two readings "
            "of its JSON differ), so it is not used. Please report this."
        )

    def _no_constant(self, name: str) -> Any:
        raise ValueError(f"{name} is not valid JSON")

    def _object_in_a_list(self, pairs: List[Tuple[str, Any]]) -> Any:
        raise PolicyError(
            f"{self._path}, line {self._value_line}: an object inside a list "
            "is not part of the format (a list holds transaction codes as "
            "text)"
        )

    def _line(self, pos: int) -> int:
        return bisect_left(self._newlines, pos) + 1

    def _skip(self, pos: int) -> int:
        text = self._text
        while pos < len(text) and text[pos] in _WHITESPACE:
            pos += 1
        return pos

    def _value(self, pos: int, depth: int) -> Tuple[Any, int]:
        pos = self._skip(pos)
        if self._text[pos] == "{":
            return self._object(pos, depth + 1)
        self._value_line = self._line(pos)
        # From the position, not from a copy of the rest of the text: a copy
        # for every value makes a large file slow.
        return self._decoder.raw_decode(self._text, pos)

    def _object(self, pos: int, depth: int) -> Tuple[_Object, int]:
        text = self._text
        if text[pos] != "{":
            raise ValueError("not an object")
        if depth > _MAX_OBJECT_DEPTH:
            raise PolicyError(
                f"{self._path}, line {self._line(pos)}: objects are nested "
                "deeper than this format goes"
            )
        obj = _Object(self._line(pos))
        pos = self._skip(pos + 1)
        if text[pos] == "}":
            return obj, pos + 1
        while True:
            pos = self._skip(pos)
            line = self._line(pos)
            if text[pos] != '"':
                raise ValueError("a key is not a string")
            key, pos = self._decoder.raw_decode(text, pos)
            pos = self._skip(pos)
            if text[pos] != ":":
                raise ValueError("no colon after a key")
            value, pos = self._value(pos + 1, depth)
            if key in obj:
                raise PolicyError(
                    f"{self._path}, line {line}: the key {_quoted(key)} is set "
                    f"twice (first on line {obj.lines[key]})"
                )
            obj[key] = value
            obj.lines[key] = line
            pos = self._skip(pos)
            if text[pos] == ",":
                pos += 1
            elif text[pos] == "}":
                return obj, pos + 1
            else:
                raise ValueError("no comma or closing brace after a value")


# ---------------------------------------------------------------------------
# The format
# ---------------------------------------------------------------------------

def _quoted(value: Any) -> str:
    """A value for a message: as it is written in the file, or what it is.

    A list or an object is named, not printed: it can be large, and nested
    deeply enough to stop Python while it is printed.
    """
    if isinstance(value, list):
        return "a list"
    if isinstance(value, dict):
        return "an object"
    text = json.dumps(value, ensure_ascii=False)
    return text if len(text) <= 80 else text[:77] + '..."'


def _only_wildcards(pattern: str) -> bool:
    return bool(pattern) and set(pattern) <= set("*?")


class _Validator:
    def __init__(self, path: str, kind: str,
                 normalize_code: Callable[[str], str]):
        self._path = path
        self._kind = kind
        self._normalize_code = normalize_code
        self._sha256 = ""

    def _fail(self, line: int, text: str) -> PolicyError:
        return PolicyError(f"{self._path}, line {line}: {text}")

    def _known_keys(self, obj: _Object, known: Tuple[str, ...], where: str) -> None:
        for key in obj:
            if key not in known:
                raise self._fail(
                    obj.lines[key],
                    f"unknown key {_quoted(key)} {where}. The keys are: "
                    + ", ".join(known),
                )

    def file(self, tree: _Object, sha256: str) -> SystemsFile:
        self._sha256 = sha256
        self._known_keys(tree, _TOP_KEYS, "at the top of the file")

        default = SystemRule()
        if "default" in tree:
            default = self._entry(
                tree["default"], tree.lines["default"], "default",
                named_client=False,
            )

        systems: Dict[str, SystemRule] = {}
        entries = tree.get("systems", _Object(tree.line))
        if not isinstance(entries, _Object):
            raise self._fail(
                tree.lines["systems"],
                '"systems" must be an object with one entry for each system, '
                'such as {"DEV/100": {"save": "deny"}}',
            )
        written: Dict[str, Tuple[str, int]] = {}
        for key, value in entries.items():
            line = entries.lines[key]
            match = _SYSTEM_KEY_RE.fullmatch(key)
            if not match:
                raise self._fail(
                    line,
                    f"{_quoted(key)} is not a system. Write the system ID "
                    'alone ("DEV") or with the client ("DEV/100"): three '
                    "letters or digits, the first a letter, and three digits "
                    "for the client. Patterns are not supported.",
                )
            sid, client = match.group(1).upper(), match.group(2)
            name = f"{sid}/{client}" if client else sid
            if name in written:
                first, first_line = written[name]
                raise self._fail(
                    line,
                    f"the system {_quoted(key)} is set twice (first on line "
                    f"{first_line}, as {_quoted(first)})",
                )
            written[name] = (key, line)
            systems[name] = self._entry(
                value, line, name, named_client=client is not None
            )

        return SystemsFile(
            path=self._path, kind=self._kind, sha256=sha256,
            default=default, systems=systems,
        )

    def _entry(self, value: Any, line: int, name: str, *,
               named_client: bool) -> SystemRule:
        if not isinstance(value, _Object):
            raise self._fail(
                line,
                f"the entry {_quoted(name)} must be an object with the keys "
                + ", ".join(ENTRY_KEYS),
            )
        self._known_keys(value, ENTRY_KEYS, f"in the entry {_quoted(name)}")

        attach = save = transactions = None
        if "attach" in value:
            attach = self._choice(value, "attach", ATTACH_VALUES)
        if "save" in value:
            save = self._save(value, name, named_client=named_client)
        if "transactions" in value:
            transactions = self._transactions(
                value["transactions"], value.lines["transactions"], name,
                named_client=named_client,
            )
        return SystemRule(
            attach=attach, transactions=transactions, save=save, line=line
        )

    def _choice(self, entry: _Object, key: str, values: Tuple[str, ...]) -> str:
        value = entry[key]
        if not isinstance(value, str) or value not in values:
            raise self._fail(
                entry.lines[key],
                f"{_quoted(key)} is {_quoted(value)}. The values are: "
                + ", ".join(values),
            )
        return value

    def _save(self, entry: _Object, name: str, *, named_client: bool) -> str:
        """The value of "save". "allow" takes the save question away, so in
        the user's file each such system is named, with its client, as for
        the preset "open"."""
        if self._kind != USER or named_client:
            return self._choice(entry, "save", SAVE_VALUES)
        if entry["save"] == "allow":
            raise self._fail(
                entry.lines["save"],
                '"save": "allow" is accepted only in an entry for one client '
                f'of one system, such as "DEV/100", not in {_quoted(name)}',
            )
        return self._choice(
            entry, "save", tuple(v for v in SAVE_VALUES if v != "allow"))

    def _transactions(self, value: Any, line: int, name: str, *,
                      named_client: bool) -> TransactionPolicy:
        lines = {"preset": line, "block": line, "allow": line}
        lists: Dict[str, List[str]] = {"block": [], "allow": []}
        if isinstance(value, str):
            preset: Any = value
        elif isinstance(value, _Object):
            self._known_keys(
                value, _TRANSACTION_KEYS,
                f'in "transactions" of the entry {_quoted(name)}',
            )
            lines.update(value.lines)
            preset = value.get("preset", DEFAULT_PRESET)
            for key in lists:
                extra = value.get(key, [])
                if not isinstance(extra, list):
                    raise self._fail(
                        lines[key],
                        f"{_quoted(key)} must be a list of transaction codes "
                        'or patterns, such as ["SE38", "ZHR*"]',
                    )
                for item in extra:
                    if not isinstance(item, str):
                        raise self._fail(
                            lines[key],
                            f"{_quoted(key)} holds {_quoted(item)}. A list "
                            "holds transaction codes or patterns as text, "
                            'such as ["SE38", "ZHR*"]',
                        )
                    try:
                        lists[key].append(
                            normalize_pattern(item, self._normalize_code)
                        )
                    except PolicyError as exc:
                        raise self._fail(lines[key], str(exc)) from exc
        else:
            raise self._fail(
                line,
                f'"transactions" is {_quoted(value)}. It must be a preset '
                "name (" + ", ".join(sorted(SYSTEM_PRESETS))
                + ") or an object with the keys "
                + ", ".join(_TRANSACTION_KEYS),
            )

        # No switch for every system: in the user's file each loose system
        # is named, with its client.
        named_only = self._kind == USER and not named_client
        only_for = (
            "is accepted only in an entry for one client of one system, "
            f'such as "DEV/100", not in {_quoted(name)}'
        )
        if named_only and preset == "open":
            raise self._fail(lines["preset"], f'the preset "open" {only_for}')
        if not isinstance(preset, str) or preset not in SYSTEM_PRESETS:
            raise self._fail(
                lines["preset"],
                f"unknown preset: {_quoted(preset)}. The presets are: "
                + ", ".join(sorted(set(SYSTEM_PRESETS)
                                   - ({"open"} if named_only else set()))),
            )
        if named_only:
            for pattern in lists["allow"]:
                if _only_wildcards(pattern):
                    raise self._fail(
                        lines["allow"],
                        f"the allow entry {_quoted(pattern)} is made of "
                        f"wildcards only and {only_for}",
                    )

        return preset_policy(
            self._normalize_code,
            preset,
            block=lists["block"],
            allow=lists["allow"],
            presets=SYSTEM_PRESETS,
            source=self._path,
            file_sha256=self._sha256,
            session_commands_by_name=True,
        )
