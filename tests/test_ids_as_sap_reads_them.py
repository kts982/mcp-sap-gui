"""Element IDs and texts as SAP GUI reads them, which is not always as written.

Seen on SAP GUI 8.10, on a PC with ANSI code page 1252:

- a NUL character ends an ID and a text: ``wnd[0]/tbar[0]/okcd\\x00x`` is the
  command field, ``ZQXQ1\\x00Y`` in it starts ``ZQXQ1``;
- an ID is converted to the PC's code page with the Windows "best fit"
  mapping before the element is looked up: the full-width forms of every
  ASCII character, Latin letters with an accent that the code page lacks,
  and the division slash arrive as their ASCII look-alikes. So
  ``wnd[0]/tbar[\\uff10]/btn[11]`` is the Save button.

The Save question, the transaction policy and the popup checks read the ID
as written. Two things keep them right, and each is tested here without the
other: the validation takes visible ASCII only, and the element found must
report the ID that was asked for. A NUL character in any tool argument is
refused before that.

No SAP GUI: ``SapSession`` is a model of the reading described above.
"""

from __future__ import annotations

import asyncio
import json
import logging
import unicodedata
from types import SimpleNamespace
from typing import Any, Dict, List

import pytest
from fastmcp import Client
from fastmcp.exceptions import ToolError

from mcp_sap_gui import server
from mcp_sap_gui.arguments import ArgumentMiddleware, not_json_in, nul_in
from mcp_sap_gui.audit import AuditMiddleware
from mcp_sap_gui.confirmation import ConfirmationMiddleware, is_save_button
from mcp_sap_gui.controller import (
    _ELEMENT_ID_RE,
    _NORMALIZED_WND_PATH_RE,
    _WINDOW_ID_RE,
    SAPGUIControllerBase,
)
from mcp_sap_gui.sap_controller import SAPGUIController

SAVE = "wnd[0]/tbar[0]/btn[11]"
OKCD = "wnd[0]/tbar[0]/okcd"
FIELD = "wnd[0]/usr/txtRSYST-BNAME"
EDITOR = "wnd[0]/usr/cntlEDITOR/shellcont/shell"
POPUP_YES = "wnd[1]/usr/btnBUTTON_1"
PREFIX = "/app/con[0]/ses[0]/"


# ---------------------------------------------------------------------------
# The model: what SAP GUI makes of an ID, and a session that resolves by it
# ---------------------------------------------------------------------------

def sap_reads(text: str) -> str:
    """*text* as SAP GUI on code page 1252 reads it (see the module text)."""
    out = []
    for char in text.split("\x00", 1)[0]:
        try:
            char.encode("cp1252")
            out.append(char)  # the code page has it: no mapping
            continue
        except UnicodeEncodeError:
            pass
        if char == "∕":  # DIVISION SLASH
            out.append("/")
            continue
        folded = unicodedata.normalize("NFKC", char)  # full-width forms
        if len(folded) == 1 and folded.isascii():
            out.append(folded)
            continue
        base = unicodedata.normalize("NFD", char)[0]  # the letter, no accent
        out.append(base if base.isascii() and base.isalpha() else "?")
    return "".join(out)


class Element:
    """A screen element that reports its ID and records what is done to it."""

    Changeable = True
    MaxLength = 132

    def __init__(self, short_id: str, log: List[str], kind: str) -> None:
        self.Id = PREFIX + short_id
        self.Type = kind
        self.Text = ""
        self._short = short_id
        self._log = log

    def press(self) -> None:
        self._log.append(f"press {self._short}")

    def sendVKey(self, vkey: int) -> None:  # noqa: N802 - COM name
        self._log.append(f"vkey {vkey} {self._short}")

    def IsVKeyAllowed(self, vkey: int) -> bool:  # noqa: N802 - COM name
        return True

    def __setattr__(self, name: str, value: Any) -> None:
        if name in ("text", "Text") and "_log" in self.__dict__:
            self._log.append(f"write {self._short} {value!r}")
        object.__setattr__(self, name, value)


class SapSession:
    """findById as SAP GUI does it: by the ID as read, not as written."""

    Busy = False
    Id = PREFIX.rstrip("/")

    def __init__(self) -> None:
        self.log: List[str] = []
        self.asked: List[str] = []
        self.Info = SimpleNamespace(
            Transaction="SU3", Program="SAPLSUU5", ScreenNumber=100,
            SystemName="DEV", Client="100", User="TESTUSER",
        )
        self.elements: Dict[str, Element] = {}
        for short_id, kind in [
            ("wnd[0]", "GuiMainWindow"),
            (SAVE, "GuiButton"),
            ("wnd[0]/tbar[1]/btn[8]", "GuiButton"),
            (OKCD, "GuiOkCodeField"),
            (FIELD, "GuiTextField"),
            (EDITOR, "GuiShell"),
            ("wnd[1]", "GuiModalWindow"),
            (POPUP_YES, "GuiButton"),
        ]:
            self.elements[short_id] = Element(short_id, self.log, kind)

    def findById(self, written: str) -> Element:  # noqa: N802 - COM name
        self.asked.append(written)
        read = sap_reads(written)
        if read.startswith(PREFIX):
            read = read[len(PREFIX):]
        if read not in self.elements or (read == "wnd[1]" and not self.popup_open()):
            raise Exception(f"The control could not be found by id. {written}")
        return self.elements[read]

    @staticmethod
    def popup_open() -> bool:
        """Whether wnd[1] is open (the window on top). Its elements resolve
        either way: these tests are about IDs, not about which window is on
        top; tests/test_window_on_top.py tests that."""
        return False


class Controller(SAPGUIController):
    """SAPGUIController on a SapSession, without pywin32."""

    def __init__(self) -> None:  # no super(): skips the pywin32 check
        self._session = SapSession()
        self.popups: List[Dict[str, Any]] = []
        self._session.popup_open = lambda: bool(self.popups)
        self.popup_reads = 0
        self.scripting_read_only = False

    def _require_session(self) -> None:
        return None

    def _object_tree(self, root_id: str, props: List[str], **_: Any):
        return None

    def get_popup_window(self) -> Dict[str, Any]:
        self.popup_reads += 1
        if not self.popups:
            return {"popup_exists": False}
        popup = dict(self.popups[0])
        popup.setdefault("popup_exists", True)
        return self._classify_popup(popup)

    def get_screen_info(self, include_popup: bool = True) -> Dict[str, Any]:
        return {"active_window": "wnd[0]"}


# A popup whose question cannot be read: any answer but Cancel asks the user.
UNREAD = {
    "window_id": "wnd[1]",
    "title": "DEV(1)/100 Exit Editor",
    "question_readable": False,
    "buttons": [
        {"id": POPUP_YES, "text": "Yes", "tooltip": "Yes"},
        {"id": "wnd[1]/usr/btnBUTTON_3", "text": "Cancel", "tooltip": "Cancel"},
    ],
}


@pytest.fixture
def controller(real_id_check) -> Controller:
    return Controller()


@pytest.fixture
def without_the_validation(monkeypatch):
    """Take the ASCII validation out, as for a spelling it does not know."""
    monkeypatch.setattr(
        SAPGUIControllerBase, "_validate_element_id",
        lambda self, element_id: self._normalize_element_id(element_id))
    monkeypatch.setattr(
        SAPGUIControllerBase, "_validate_window_id",
        lambda self, window_id: self._normalize_window_id(window_id))


def fullwidth(text: str) -> str:
    """Every visible ASCII character of *text* as its full-width form."""
    return "".join(chr(ord(c) + 0xFEE0) if "!" <= c <= "~" else c for c in text)


# written ID, the element SAP GUI finds for it
ALIASES = [
    # A NUL character ends the ID.
    (SAVE + "\x00x", SAVE),
    (SAVE + "\x00", SAVE),
    (OKCD + "\x00x", OKCD),
    (OKCD + "\x00/usr/txtHARMLESS", OKCD),
    (POPUP_YES + "\x00x", POPUP_YES),
    # Full-width digits in an index.
    ("wnd[0]/tbar[０]/btn[11]", SAVE),
    ("wnd[０]/tbar[0]/btn[11]", SAVE),
    ("wnd[0]/tbar[0]/btn[１１]", SAVE),
    ("wnd[0]/tbar[0]/btn[1１]", SAVE),
    ("wnd[１]/usr/btnBUTTON_1", POPUP_YES),
    ("wnd[1]/usr/btnBUTTON_１", POPUP_YES),
    # Full-width letters and separators.
    ("wnd[0]/tbar[0]/ｏｋｃｄ", OKCD),
    ("wnd[0]/tbar[0]/okcｄ", OKCD),
    ("wnd[0]/ｔbar[0]/okcd", OKCD),
    ("wnd[0]/tbar［0］/okcd", OKCD),
    ("wnd[0]/tbar[0]／okcd", OKCD),
    ("wnd[0]/tbar[0]/ｂｔｎ[11]", SAVE),
    ("wnd[1]/usr/ｂtnBUTTON_1", POPUP_YES),
    (fullwidth(SAVE), SAVE),
    (fullwidth(OKCD), OKCD),
    # Latin letters with an accent that code page 1252 lacks.
    ("wnd[0]/tbar[0]/ōkcd", OKCD),          # o with macron
    ("wnd[0]/tbar[0]/okćd", OKCD),          # c with acute
    ("wnd[0]/ţbar[0]/btn[11]", SAVE),       # t with cedilla
    ("wnd[0]/tbar[0]/btń[11]", SAVE),       # n with acute
    # The division slash.
    ("wnd[0]/tbar[0]∕okcd", OKCD),
    ("wnd[0]∕tbar[0]/btn[11]", SAVE),
]

# Seen live as NOT resolving: no element is found for them at all.
NO_ALIASES = [
    "wnd[0]/tbar[0]/οkcd",        # Greek omicron
    "wnd[0]/tbar[0]/оkcd",        # Cyrillic o
    "wnd[0]/tbar[٠]/btn[11]",     # Arabic-Indic zero
    "wnd[0]/tbar[०]/btn[11]",     # Devanagari zero
    "wnd[0]/tbar[0]/btn[1¹]",     # superscript one (code page 1252 has it)
    "wnd[0]/tbar[0]/ok​cd",       # zero-width space
    "wnd[0]/tbar[0]/ok­cd",       # soft hyphen
    "wnd[0]/tbar[0]/OKCD",             # other case
    "wnd[0]/tbar[00]/btn[11]",         # leading zero
]


def test_the_model_resolves_what_was_seen_live():
    session = SapSession()
    for written, target in ALIASES:
        assert session.findById(written) is session.elements[target], written
    for written in NO_ALIASES:
        with pytest.raises(Exception, match="could not be found"):
            session.findById(written)


@pytest.mark.parametrize("written", [
    "wnd[0]/tbar[\uff10]/btn[11]", SAVE + "\x00x", fullwidth(SAVE),
    "wnd[0]/tbar[0]/btn[1\uff11]", "wnd[0]/tbar[0]/bt\u0144[11]",
])
def test_read_as_written_such_an_id_is_not_the_save_button(written):
    """Why this matters: the check in front of a Save reads the ID."""
    assert is_save_button(SAVE) and not is_save_button(written)
    assert SapSession().findById(written).Id == PREFIX + SAVE


@pytest.mark.parametrize("written", [
    OKCD + "\x00x", OKCD + "\x00/usr/txtHARMLESS", fullwidth(OKCD),
    "wnd[0]/tbar[0]/\uff4f\uff4b\uff43\uff44", "wnd[0]/tbar[0]/\u014dkcd",
])
def test_read_as_written_such_an_id_is_not_the_command_field(written):
    """... and so does the transaction policy for a write to the command field."""
    assert server._is_okcode_field(OKCD) and not server._is_okcode_field(written)
    assert SapSession().findById(written).Id == PREFIX + OKCD


# ---------------------------------------------------------------------------
# First: the validation takes visible ASCII only
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("written, target", ALIASES)
def test_an_alias_is_refused_before_sap_is_asked(controller, written, target):
    with pytest.raises(ValueError, match="Invalid SAP element ID"):
        controller._find_element(written)
    with pytest.raises(ValueError, match="Invalid SAP element ID"):
        controller._validate_container_id(written)
    assert controller._session.asked == []


@pytest.mark.parametrize("written", [
    "wnd[０]", "wnd[٠]", "wnd[0]\x00", "wnd[0]\x00x", "wnd[1０]",
    fullwidth("wnd[0]"), "ｗnd[0]", "wnd［0]", "wnd[0］",
])
def test_a_window_alias_is_refused_before_sap_is_asked(controller, written):
    with pytest.raises(ValueError, match="Invalid SAP window ID"):
        controller._find_window(written)
    with pytest.raises(ValueError, match="Invalid SAP"):
        controller._validate_container_id(written)
    assert controller._session.asked == []


def _outside_visible_ascii():
    """Every code point of the Basic Multilingual Plane but '!' to '~', and
    a few beyond it."""
    for code in range(0x10000):
        if not 0x21 <= code <= 0x7E and not 0xD800 <= code <= 0xDFFF:
            yield chr(code)
    yield from ("\U0001d7ce", "\U0001f100", "\U000e0030")  # digits, a tag zero


def test_no_character_outside_visible_ascii_is_part_of_an_id():
    """Not one, wherever it stands: no list of look-alikes to keep complete."""
    templates = [
        "wnd[{}]/tbar[0]/btn[11]",
        "wnd[0]/tbar[{}]/btn[11]",
        "wnd[0]/tbar[0]/btn[1{}]",
        "wnd[0]/tbar[0]/ok{}cd",
        "wnd[0]/tbar[0]/okcd{}",
        "wnd[0]/tbar[0]/okcd{}x",
        "wnd[0]/shellcont[{}]/shell",
        "wnd[0]/usr/tblSAPLX/txtF[{},0]",
        "wnd[0]{}tbar[0]/okcd",
        "wnd[0]/{}sr/txtA",
    ]
    accepted = [
        template.format(char)
        for char in _outside_visible_ascii()
        for template in templates
        if _ELEMENT_ID_RE.fullmatch(template.format(char))
    ]
    assert accepted == []
    windows = [
        template.format(char)
        for char in _outside_visible_ascii()
        for template in ("wnd[{}]", "wnd[0{}]", "wnd[0]{}", "{}wnd[0]", "wn{}d[0]")
        if _WINDOW_ID_RE.fullmatch(template.format(char))
    ]
    assert windows == []


def test_the_long_form_is_cut_at_an_ascii_window_only():
    assert _NORMALIZED_WND_PATH_RE.search(PREFIX + SAVE).group(1) == SAVE
    for digit in ("０", "٠", "¹"):
        assert _NORMALIZED_WND_PATH_RE.search(f"{PREFIX}wnd[{digit}]/usr/txtA") is None


def test_every_visible_ascii_character_but_the_separators_is_still_a_name():
    """Discovery returns the IDs as they are; these all occur in screen names."""
    for code in range(0x21, 0x7F):
        char = chr(code)
        element_id = f"wnd[0]/usr/txtA{char}B"
        if char == "/":
            continue  # a separator: 'B' is the next segment
        assert bool(_ELEMENT_ID_RE.fullmatch(element_id)) is (char not in "[]"), char


@pytest.mark.parametrize("written", [
    SAVE, OKCD, FIELD, EDITOR, POPUP_YES, PREFIX + SAVE, f"  {OKCD}  ",
])
def test_an_id_as_discovery_returns_it_is_found(controller, written):
    element = controller._find_element(written)
    assert element is controller._session.elements[written.strip().removeprefix(PREFIX)]


# ---------------------------------------------------------------------------
# Second: the element found must report the ID that was asked for
# ---------------------------------------------------------------------------

class _Reports:
    def __init__(self, element_id: Any) -> None:
        self._id = element_id

    @property
    def Id(self) -> Any:  # noqa: N802 - COM name
        if isinstance(self._id, Exception):
            raise self._id
        return self._id


@pytest.mark.parametrize("reported", [SAVE, PREFIX + SAVE, "/app/con[3]/ses[1]/" + SAVE])
def test_the_same_id_passes(controller, reported):
    controller._require_id(_Reports(reported), SAVE)


@pytest.mark.parametrize("reported", [
    OKCD, PREFIX + OKCD, "wnd[1]/tbar[0]/btn[11]", SAVE + "x", SAVE.upper(), "",
])
def test_another_id_is_refused(controller, reported):
    with pytest.raises(ValueError, match="resolved the ID .* to another element"):
        controller._require_id(_Reports(reported), SAVE)


@pytest.mark.parametrize("reported", [None, 11, b"wnd[0]/tbar[0]/btn[11]", object()])
def test_an_id_that_is_no_text_counts_as_another_one(controller, reported):
    with pytest.raises(ValueError, match="to another element"):
        controller._require_id(_Reports(reported), SAVE)


def test_an_id_that_cannot_be_read_counts_as_another_one(controller):
    with pytest.raises(ValueError, match="does not report its ID"):
        controller._require_id(_Reports(RuntimeError("gone")), SAVE)


def test_the_refusal_names_both_ids(controller):
    with pytest.raises(ValueError) as refusal:
        controller._require_id(_Reports(PREFIX + OKCD), FIELD)
    assert FIELD in str(refusal.value) and OKCD in str(refusal.value)
    assert "Nothing was done" in str(refusal.value)


@pytest.mark.parametrize("written, target", ALIASES)
def test_without_the_validation_an_alias_is_still_not_acted_on(
        controller, without_the_validation, written, target):
    """The second check alone: SAP GUI finds the element, nothing is done."""
    with pytest.raises(ValueError, match="to another element"):
        controller._find_element(written)
    assert controller._session.asked == [written.strip()]

    pressed = controller.press_button(written)
    assert "error" in pressed and pressed.get("status") != "pressed"

    written_to = controller.set_field(written, "SU01")
    assert "error" in written_to and written_to.get("status") != "success"

    batch = controller.set_batch_fields({written: "SU01", FIELD: "TESTUSER"},
                                        verbose=True)
    assert batch["failed"] == 1 and batch["succeeded"] == 1
    assert batch["results"][written].startswith("error")

    text = controller.set_textedit(written, "SU01")
    assert "error" in text and text.get("status") != "success"

    assert controller._session.log == [f"write {FIELD} 'TESTUSER'"]


@pytest.mark.parametrize("written", ["wnd[０]", "wnd[0]\x00x", fullwidth("wnd[0]")])
def test_without_the_validation_a_key_is_not_sent_to_a_window_alias(
        controller, without_the_validation, written):
    result = controller.send_vkey(11, written)
    assert "error" in result
    assert controller._session.log == []


def test_the_real_ids_are_acted_on(controller):
    assert controller.press_button(SAVE)["status"] == "pressed"
    assert controller.set_field(FIELD, "TESTUSER")["status"] == "success"
    assert controller.set_textedit(EDITOR, "x")["status"] == "success"
    assert controller.send_vkey(0)["vkey"] == 0
    assert controller._session.log == [
        f"press {SAVE}", f"write {FIELD} 'TESTUSER'", f"write {EDITOR} 'x'",
        "vkey 0 wnd[0]",
    ]


# ---------------------------------------------------------------------------
# The tools: the Save question, the transaction policy, a popup answer
# ---------------------------------------------------------------------------

class Ctx:
    def __init__(self) -> None:
        self.prompts: List[str] = []

    async def elicit(self, message: str, response_type: Any = None, **_: Any):
        self.prompts.append(message)
        return SimpleNamespace(action="accept", data=True)


@pytest.fixture
def tools(controller, monkeypatch):
    async def com(fn):
        return fn()

    monkeypatch.setattr(server, "_com", com)
    monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
    monkeypatch.setattr(server, "_session_mgr", None)
    monkeypatch.setattr(server, "config", server.ServerConfig())
    return controller


def _run(coro):
    return asyncio.run(coro)


def _show(controller, popup: Dict[str, Any]) -> None:
    """Put *popup* on top: its window carries the title the read reports."""
    controller.popups.append(popup)
    object.__setattr__(controller._session.elements[popup["window_id"]],
                       "Text", popup["title"])


SAVE_ALIASES = [written for written, target in ALIASES if target == SAVE]
OKCD_ALIASES = [written for written, target in ALIASES if target == OKCD]
POPUP_ALIASES = [written for written, target in ALIASES if target == POPUP_YES]


def test_the_save_button_asks_first(tools):
    ctx = Ctx()
    result = _run(server.sap_press_button(SAVE, ctx))
    assert len(ctx.prompts) == 1 and result["confirmed_by_user"] is True
    assert tools._session.log == [f"press {SAVE}"]


@pytest.mark.parametrize("written", SAVE_ALIASES)
def test_an_alias_of_the_save_button_presses_nothing(tools, written):
    result = _run(server.sap_press_button(written, Ctx()))
    assert "error" in result and result.get("status") != "pressed"
    assert tools._session.log == [] and written not in tools._session.asked


@pytest.mark.parametrize("written", SAVE_ALIASES)
def test_nor_does_it_with_the_validation_out(tools, without_the_validation, written):
    result = _run(server.sap_press_button(written, Ctx()))
    assert "error" in result and result.get("status") != "pressed"
    assert tools._session.log == []


def test_a_blocked_code_in_the_command_field_is_refused(tools):
    with pytest.raises(ValueError, match="SU01"):
        _run(server.sap_set_field(OKCD, "/nSU01", Ctx()))
    assert tools._session.log == []


@pytest.mark.parametrize("written", OKCD_ALIASES)
@pytest.mark.parametrize("validation", ["in", "out"])
def test_an_alias_of_the_command_field_writes_nothing(
        tools, monkeypatch, written, validation):
    if validation == "out":
        monkeypatch.setattr(
            SAPGUIControllerBase, "_validate_element_id",
            lambda self, element_id: self._normalize_element_id(element_id))
    ctx = Ctx()
    for call in (
        lambda: server.sap_set_field(written, "/nSU01", ctx),
        lambda: server.sap_set_batch_fields({written: "/nSU01"}, ctx),
        lambda: server.sap_set_textedit(written, "/nSU01", ctx),
    ):
        try:
            result = _run(call())
        except ValueError as refused:  # read as written it is the command field
            assert "SU01" in str(refused)
            continue
        assert "error" in result or result["failed"] == 1
        assert result.get("status") != "success" and not result.get("succeeded")
    assert tools._session.log == []


def test_a_popup_answer_that_cannot_be_read_asks_first(tools):
    _show(tools, UNREAD)
    ctx = Ctx()
    result = _run(server.sap_press_button(POPUP_YES, ctx))
    assert len(ctx.prompts) == 1 and result["confirmed_by_user"] is True
    assert tools._session.log == [f"press {POPUP_YES}"]


@pytest.mark.parametrize("written", POPUP_ALIASES)
def test_an_alias_of_a_popup_button_is_no_button_of_the_popup(tools, written):
    """No plan, and the popup is not even read: the press refuses the ID."""
    _show(tools, UNREAD)
    assert tools.plan_popup_button(written) is None
    assert tools.popup_reads == 0
    assert tools.plan_popup_button(POPUP_YES) is not None


@pytest.mark.parametrize("written", POPUP_ALIASES)
@pytest.mark.parametrize("validation", ["in", "out"])
def test_an_alias_of_a_popup_button_presses_nothing(
        tools, monkeypatch, written, validation):
    if validation == "out":
        monkeypatch.setattr(
            SAPGUIControllerBase, "_validate_element_id",
            lambda self, element_id: self._normalize_element_id(element_id))
    _show(tools, UNREAD)
    result = _run(server.sap_press_button(written, Ctx()))
    assert "error" in result and result.get("status") != "pressed"
    assert tools._session.log == []


# ---------------------------------------------------------------------------
# A NUL character in a tool argument
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("arguments, where", [
    ({"field_id": OKCD + "\x00x", "value": "SU01"}, "field_id"),
    ({"field_id": OKCD, "value": "SU01\x00"}, "value"),
    ({"field_id": OKCD, "value": "\x00"}, "value"),
    ({"fields": {FIELD: "a", OKCD: "SU01\x00X"}}, f"fields[{OKCD!r}]"),
    ({"fields": {OKCD + "\x00x": "SU01"}}, "a key of fields"),
    ({"rows": [0, [1, "a\x00"]]}, "rows[1][1]"),
    ({"a": {"b": [{"c": "\x00"}]}}, "a['b'][0]['c']"),
    ({"na\x00me": "x"}, "an argument name"),
])
def test_where_the_character_is(arguments, where):
    assert nul_in(arguments) == where


@pytest.mark.parametrize("arguments", [
    {}, {"field_id": OKCD, "value": "SU01"}, {"value": "\\x00"}, {"value": "0"},
    {"n": 0, "flag": False, "nothing": None, "ratio": 0.0},
    {"fields": {FIELD: ""}}, {"rows": [0, 1, [2]]}, {"text": "line\nline\ttab"},
])
def test_no_character_no_refusal(arguments):
    assert nul_in(arguments) is None


def test_the_place_never_shows_the_value():
    place = nul_in({"fields": {"wnd[0]/usr/pwdRSYST-BCODE": "s3cret\x00"}})
    assert "s3cret" not in place


def test_the_check_runs_after_the_audit_and_before_the_question():
    order = [type(m) for m in server.mcp.middleware]
    assert (order.index(AuditMiddleware) < order.index(ArgumentMiddleware)
            < order.index(ConfirmationMiddleware))


class _Untouched:
    """A controller no tool may reach."""

    def __getattr__(self, name: str):
        raise AssertionError(f"the controller was reached: {name}")


def _call(tool: str, arguments: dict, asked: list):
    async def handler(message, response_type, params, context):
        asked.append(message)
        return {"value": True}

    async def run():
        async with Client(server.mcp, elicitation_handler=handler) as client:
            return await client.call_tool(tool, arguments, raise_on_error=False)
    return asyncio.run(run())


def _audit(caplog) -> List[dict]:
    lines = []
    for record in caplog.records:
        if record.name == "mcp_sap_gui.audit":
            try:
                lines.append(json.loads(record.getMessage()))
            except ValueError:
                pass
    return [line for line in lines if line.get("event") == "tool_call"]


NUL_CALLS = [
    ("sap_set_field", {"field_id": OKCD + "\x00x", "value": "/nSU01"}, "field_id"),
    ("sap_set_field", {"field_id": OKCD, "value": "SU01\x00"}, "value"),
    ("sap_set_field", {"field_id": FIELD, "value": "TEST\x00USER"}, "value"),
    ("sap_set_batch_fields", {"fields": {OKCD: "SU01\x00"}}, f"fields[{OKCD!r}]"),
    ("sap_set_batch_fields", {"fields": {OKCD + "\x00": "SU01"}}, "a key of fields"),
    ("sap_set_textedit", {"textedit_id": OKCD + "\x00", "text": "SU01"}, "textedit_id"),
    ("sap_execute_transaction", {"tcode": "SU01\x00"}, "tcode"),
    ("sap_execute_transaction", {"tcode": "MM03\x00 SU01"}, "tcode"),
    ("sap_press_button", {"button_id": SAVE + "\x00x"}, "button_id"),
    ("sap_get_screen_elements", {"container_id": "wnd[0]\x00"}, "container_id"),
    ("sap_read_field", {"field_id": FIELD + "\x00"}, "field_id"),
]


@pytest.mark.parametrize("tool, arguments, where", NUL_CALLS)
def test_a_call_with_the_character_is_refused(monkeypatch, caplog, tool,
                                              arguments, where):
    monkeypatch.setattr(server, "_ctrl", lambda ctx: _Untouched())
    monkeypatch.setattr(server, "config", server.ServerConfig(
        confirmation_floor=["transactions", "field_writes", "batch_fields"]))
    asked: list = []
    with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"):
        result = _call(tool, arguments, asked)

    assert result.is_error
    text = result.content[0].text
    assert f"{tool}: {where} holds a NUL character" in text
    assert "Nothing was done" in text
    assert asked == []  # nobody is asked about a call that will not run
    (line,) = _audit(caplog)
    assert (line["tool"], line["status"]) == (tool, "error")


def test_the_same_calls_without_the_character_go_on(monkeypatch):
    """The refusals above are the character's, not a broken setup."""
    reached = []

    class Reached:
        def set_field(self, field_id, value):
            reached.append((field_id, value))
            return {"field_id": field_id, "value": value, "status": "success"}

    monkeypatch.setattr(server, "_ctrl", lambda ctx: Reached())
    monkeypatch.setattr(server, "config", server.ServerConfig())
    result = _call("sap_set_field", {"field_id": FIELD, "value": "TESTUSER"}, [])
    assert not result.is_error and reached == [(FIELD, "TESTUSER")]


def test_the_middleware_passes_a_call_on_only_without_the_character():
    middleware = ArgumentMiddleware()
    passed = []

    async def call_next(context):
        passed.append(context.message.name)
        return "result"

    def context(name, arguments):
        return SimpleNamespace(message=SimpleNamespace(name=name, arguments=arguments))

    assert asyncio.run(middleware.on_call_tool(
        context("sap_read_field", {"field_id": FIELD}), call_next)) == "result"
    assert asyncio.run(middleware.on_call_tool(
        context("sap_get_screen_info", None), call_next)) == "result"
    with pytest.raises(ToolError, match="any_tool: x holds a NUL character"):
        asyncio.run(middleware.on_call_tool(
            context("any_tool", {"x": "\x00"}), call_next))
    assert passed == ["sap_read_field", "sap_get_screen_info"]


# ---------------------------------------------------------------------------
# From the review of the two checks
# ---------------------------------------------------------------------------

class _ComError(Exception):
    """An error as pywin32 raises it: its text names a file of the PC."""


@pytest.mark.parametrize("raised", [
    # pywin32 raises AttributeError for a member an object does not have.
    AttributeError("Id"),
    _ComError(r"C:\Users\TESTUSER\AppData\x.dll: the object invoked has gone"),
    RuntimeError("gone"),
])
def test_an_element_that_reports_no_id_is_refused_without_the_error_text(
        controller, raised):
    with pytest.raises(ValueError) as refusal:
        controller._require_id(_Reports(raised), SAVE)

    text = str(refusal.value)
    assert "does not report its ID" in text and "Nothing was done" in text
    # The text goes to the client as it is: not the COM error's own words.
    assert str(raised) not in text
    assert "TESTUSER" not in text


def test_a_tuple_is_read_like_a_list():
    assert nul_in({"rows": (0, ("a", "b\x00"))}) == "rows[1][1]"
    assert nul_in({"rows": (0, ("a", "b"))}) is None


def test_the_refusal_of_a_call_never_shows_a_value(monkeypatch, caplog):
    """Not in the text for the client and not in the audit line, whose
    arguments are masked by the field's name."""
    monkeypatch.setattr(server, "_ctrl", lambda ctx: _Untouched())
    monkeypatch.setattr(server, "config", server.ServerConfig())
    with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"):
        result = _call("sap_set_field", {
            "field_id": "wnd[0]/usr/pwdRSYST-BCODE", "value": "s3cret\x00"}, [])

    assert result.is_error
    assert "s3cret" not in result.content[0].text
    (line,) = _audit(caplog)
    assert "s3cret" not in json.dumps(line)


@pytest.mark.parametrize("arguments, where", [
    ({"value": b"SU01\x00"}, "value (bytes)"),
    ({"value": bytearray(b"SU01")}, "value (bytearray)"),
    ({"fields": {OKCD: b"SU01\x00"}}, f"fields[{OKCD!r}] (bytes)"),
    ({"rows": {"a", "b"}}, "rows (set)"),
    ({"rows": frozenset({"a"})}, "rows (frozenset)"),
    ({"rows": [0, [1, b"x"]]}, "rows[1][1] (bytes)"),
    ({"rows": (0, memoryview(b"x"))}, "rows[1] (memoryview)"),
    ({"fields": {1: "x"}}, "a key of fields (int)"),
    ({"fields": {b"k": "x"}}, "a key of fields (bytes)"),
    ({b"field_id": "x"}, "an argument name (bytes)"),
    ({"value": object()}, "value (object)"),
    ({"value": SimpleNamespace(a=1)}, "value (SimpleNamespace)"),
])
def test_where_a_value_is_that_json_does_not_have(arguments, where):
    assert not_json_in(arguments) == where


@pytest.mark.parametrize("arguments", [
    {}, {"field_id": OKCD, "value": "SU01"},
    {"n": 0, "flag": False, "nothing": None, "ratio": 0.5},
    {"fields": {FIELD: "", OKCD: 5}}, {"rows": [0, 1, [2, {"a": None}]]},
    {"rows": (0, (1, "a"))},
])
def test_what_json_has_passes(arguments):
    assert not_json_in(arguments) is None


def test_the_place_of_such_a_value_never_shows_it():
    place = not_json_in({"fields": {"wnd[0]/usr/pwdRSYST-BCODE": b"s3cret"}})
    assert "s3cret" not in place


def test_the_middleware_refuses_a_value_json_does_not_have():
    """A client cannot send one. A script in code mode can: the validation
    of a tool would turn b"SU01\\x00" into the text SU01 and a NUL after
    this check has looked at it."""
    middleware = ArgumentMiddleware()
    passed = []

    async def call_next(context):
        passed.append(context.message.name)
        return "result"

    def context(name, arguments):
        return SimpleNamespace(message=SimpleNamespace(name=name, arguments=arguments))

    for arguments in ({"field_id": OKCD, "value": b"SU01\x00"},
                      {"fields": {OKCD: b"SU01"}}, {"rows": {"a"}}):
        with pytest.raises(ToolError, match="is not a value a tool takes") as refusal:
            asyncio.run(middleware.on_call_tool(
                context("sap_set_field", arguments), call_next))
        assert "SU01" not in str(refusal.value)
        assert "Nothing was done" in str(refusal.value)
    assert passed == []


@pytest.fixture
def code_mode():
    pytest.importorskip("pydantic_monty", reason="code-mode extra not installed")
    transform = server._build_code_mode_transform()
    server.mcp.add_transform(transform)
    yield
    server.mcp._transforms.remove(transform)  # do not leak into other tests


class _Recorder:
    scripting_read_only = False

    def __init__(self) -> None:
        self.reached: list = []

    def set_field(self, field_id, value):
        self.reached.append(("set_field", field_id, value))
        return {"field_id": field_id, "status": "success"}

    def set_batch_fields(self, fields, **kwargs):
        self.reached.append(("set_batch_fields", dict(fields)))
        return {"total": len(fields), "succeeded": len(fields), "failed": 0}

    def set_textedit(self, textedit_id, text):
        self.reached.append(("set_textedit", textedit_id, text))
        return {"status": "success"}


SCRIPTS = [
    ('call_tool("sap_set_field", {"field_id": OKCD, "value": b"SU01\\x00"})',
     "value (bytes) is not a value a tool takes"),
    ('call_tool("sap_set_field", {"field_id": OKCD, "value": b"/nSU01\\x00"})',
     "value (bytes) is not a value a tool takes"),
    ('call_tool("sap_set_textedit", {"textedit_id": OKCD, "text": b"SU01\\x00"})',
     "text (bytes) is not a value a tool takes"),
    ('call_tool("sap_set_batch_fields", {"fields": {OKCD: b"SU01\\x00"}})',
     "(bytes) is not a value a tool takes"),
    ('call_tool("sap_set_field", {"field_id": b"wnd[0]/tbar[0]/okcd\\x00x", '
     '"value": "SU01"})', "field_id (bytes) is not a value a tool takes"),
    ('call_tool("sap_set_field", {"field_id": OKCD, "value": "SU01\\x00"})',
     "value holds a NUL character"),
    # The control: without the NUL it is the transaction policy that refuses.
    ('call_tool("sap_set_field", {"field_id": OKCD, "value": "SU01"})',
     "Transaction SU01 is blocked by security policy"),
]


@pytest.mark.parametrize("call, refusal", SCRIPTS)
def test_a_script_in_code_mode_gets_no_text_past_the_check(
        monkeypatch, code_mode, call, refusal):
    """Seen before this check: sap_set_field with b"SU01\\x00" for the
    command field reached the controller as the text SU01 and a NUL, which
    SAP reads as SU01, with SU01 blocked."""
    recorder = _Recorder()

    async def com(fn):
        return fn()

    monkeypatch.setattr(server, "_com", com)
    monkeypatch.setattr(server, "_ctrl", lambda ctx: recorder)
    monkeypatch.setattr(server, "_session_mgr", None)
    monkeypatch.setattr(server, "config", server.ServerConfig())
    script = f'OKCD = "{OKCD}"\nreturn await {call}'

    result = _call("execute", {"code": script}, [])

    text = " ".join(getattr(c, "text", "") for c in result.content)
    assert result.is_error
    assert refusal in text
    assert recorder.reached == []


@pytest.mark.parametrize("value", [
    "SU01\x00", "SU01\x00X", "/nSU01\x00", "SU01\x00 MM03", "\x00SU01",
])
def test_the_command_field_check_refuses_the_character_on_its_own(tools, value):
    """The second layer: were a text with a NUL to get past the middleware
    (as the bytes of a script did), the check of the command field refuses
    it too. It read SU01 and a NUL as a function code before."""
    with pytest.raises(ValueError, match="holds a character that cannot be seen"):
        server._check_okcode_bypass(OKCD, value)


def test_a_long_id_with_line_breaks_is_refused_at_once(controller):
    """The search for "wnd[n]" started again at every "/wnd[0]" of such a
    text and ran to the end each time: 45 seconds for 400 KB, on the one
    COM thread. 2 MB take well under a second now."""
    import time

    written = "/wnd[0]" * 300_000 + "\nx"
    started = time.perf_counter()
    with pytest.raises(ValueError, match="Invalid SAP element ID"):
        controller._validate_element_id(written)

    assert time.perf_counter() - started < 5.0


@pytest.mark.parametrize("written, valid", [
    # What SAP GUI itself puts before the window, and nothing else: a question
    # shows the ID as it was written, and the rest of it would name no element.
    ("/app/con[0]/ses[0]/wnd[0]/usr/txtA", True),
    ("ses[0]/wnd[0]/usr/txtA", True),
    ("/wnd[0]/usr/txtA", True),
    ("x\n/wnd[0]/usr/txtA", False),
    ("wnd[0]/usr/txtB or /wnd[0]/usr/txtA", False),
    ("x" * 200 + "/wnd[0]/usr/txtA", False),
    ("wnd[0]/usr/a\n/wnd[0]/usr/txtA", False),   # a second window: the first counts
    ("wnd[0]/usr/txtA\nwnd[0]/tbar[0]/btn[11]", False),
])
def test_the_first_window_of_a_text_takes_all_that_follows(
        controller, written, valid):
    if valid:
        assert controller._validate_element_id(written) == "wnd[0]/usr/txtA"
    else:
        with pytest.raises(ValueError, match="Invalid SAP element ID"):
            controller._validate_element_id(written)


@pytest.mark.parametrize("name", [
    "wnd[0]/usr/" + fullwidth("pwd") + "RSYST-" + fullwidth("BCODE"),
    "wnd[0]/usr/p\u0175dRSYST-BCODE",        # an accented w
    "wnd[0]/usr/pwd\x00x", "wnd[0]/usr/p\u200bwdX", fullwidth("PASSWORD"),
])
def test_the_audit_log_masks_a_value_for_a_look_alike_of_a_password_field(name):
    """The call is refused, but its audit line is written first: the name
    is read there as SAP GUI would read it."""
    from mcp_sap_gui.audit import _mask_secrets

    assert _mask_secrets({"field_id": name, "value": "s3cret"})["value"] == "***"
    assert _mask_secrets({"fields": {name: "s3cret"}})["fields"][name] == "***"
    assert _mask_secrets({"field_id": FIELD, "value": "TESTUSER"})["value"] == "TESTUSER"


def test_the_preview_masks_the_same_names():
    """A key of sap_preview's pending fields comes from the caller as well."""
    from mcp_sap_gui.preview import _is_sensitive

    assert _is_sensitive("wnd[0]/usr/" + fullwidth("pwd") + "RSYST-BCODE")
    assert _is_sensitive(fullwidth("Password"))
    assert _is_sensitive("wnd[0]/usr/pwdRSYST-BCODE")
    assert not _is_sensitive(FIELD)
