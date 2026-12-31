"""
Data models, enums, and exceptions for SAP GUI Controller.

This module contains all shared types used across the controller modules.
"""

import re
from dataclasses import dataclass
from enum import IntEnum

from .policy import CODE_CHAR


# SAP GUI Virtual Keys
class VKey(IntEnum):
    """SAP GUI virtual key codes."""
    ENTER = 0
    F1 = 1   # Help
    F2 = 2
    F3 = 3   # Back
    F4 = 4   # Dropdown/Search help
    F5 = 5   # Refresh
    F6 = 6
    F7 = 7
    F8 = 8   # Execute
    F9 = 9
    F10 = 10
    F11 = 11  # Save
    F12 = 12  # Cancel
    SHIFT_F1 = 13
    SHIFT_F2 = 14
    SHIFT_F3 = 15  # Exit
    SHIFT_F4 = 16
    SHIFT_F5 = 17
    SHIFT_F6 = 18
    SHIFT_F7 = 19
    SHIFT_F8 = 20
    SHIFT_F9 = 21
    SHIFT_F11 = 23
    SHIFT_F12 = 24
    CTRL_S = 11     # Save (same as F11)
    # Ctrl+letter codes per the VKey table of the scripting API guide
    # (7.60 and 8.10): 32-34 are Ctrl+F8..F10, not Ctrl+F/G/P.
    CTRL_F = 71     # Find
    CTRL_G = 84     # Continue search
    CTRL_P = 86     # Print
    ESC = 12        # Cancel (same as F12)


@dataclass
class SessionInfo:
    """Information about the current SAP session."""
    system_name: str
    system_number: str
    client: str
    user: str
    language: str
    transaction: str
    program: str
    screen_number: int
    session_number: int
    # SAP GUI for Windows release of the bound engine, e.g. "8.10 PL0".
    sap_gui_version: str = ""
    # The server allows read-only scripting (sapgui/user_scripting_set_readonly,
    # or sapgui/nwbc_scripting in SAP Business Client): nothing can be set.
    scripting_read_only: bool = False


@dataclass
class ScreenElement:
    """Information about a screen element.

    No ``visible`` flag: SAP GUI Scripting has no Visible property (the 8.10
    guide says so), so it read as True for every element.
    """
    id: str
    type: str
    name: str
    text: str
    changeable: bool
    # Dropdowns (GuiComboBox) only: the selected entry's key; text is then
    # the entry's text. None elsewhere, and left out of tool responses.
    key: str | None = None
    # Radio buttons and checkboxes only: whether it is selected (read over
    # COM, never from GetObjectTree). None elsewhere, and left out.
    selected: bool | None = None
    # Shells (GuiShell) only: the control inside, its SubType: "Tree",
    # "GridView", "TextEdit", "HTMLViewer", "Toolbar", ... None elsewhere,
    # and left out of tool responses.
    subtype: str | None = None


class SAPGUIError(Exception):
    """Exception raised for SAP GUI errors."""
    pass


class SAPGUINotAvailableError(SAPGUIError):
    """Exception raised when SAP GUI is not available."""
    pass


class SAPGUINotConnectedError(SAPGUIError):
    """Exception raised when not connected to SAP."""
    pass


class NothingSentError(ValueError):
    """A refusal before anything was sent to SAP."""


class FocusNotSetError(SAPGUIError):
    """SetFocus() returned without an error, but the focus is not on the element.

    *focus* is the short ID of the element that has the focus, or None when
    no element has it. *not_done* says what the caller left out because of
    it (a key that would have acted on another element).
    """

    def __init__(self, focus: str | None, not_done: str = ""):
        self.focus = focus
        where = f"the focus is on {focus}" if focus else "no element has the focus"
        text = f"SAP GUI did not set the focus on this element: {where}"
        if not_done:
            text = f"{text}. {not_done}"
        super().__init__(text)


class WindowCoveredError(SAPGUIError):
    """A popup opened in the middle of a call, above the window it acts on.

    SAP GUI would hand the rest of the call to that popup (seen on SAP GUI
    8.10), so the rest is not done. *window_on_top* is the popup's ID.
    """

    def __init__(self, window_on_top: str, covered: str):
        self.window_on_top = window_on_top
        super().__init__(
            f"A popup opened during the call: {window_on_top} is now on top "
            f"of {covered}, and the rest of the call was not done. Read the "
            "popup with sap_get_popup_window and answer it with "
            "sap_handle_popup."
        )


# GetToolbarButtonType() returns strings per SAP GUI Scripting API v8.00,
# but some SAP GUI versions may return numeric values. Handle both.
_TOOLBAR_BUTTON_TYPES = {
    0: "Button", 1: "ButtonAndMenu", 2: "Menu",
    3: "Separator", 4: "CheckBox", 5: "Group",
    "Button": "Button", "ButtonAndMenu": "ButtonAndMenu",
    "Menu": "Menu", "Separator": "Separator",
    "CheckBox": "CheckBox", "Group": "Group",
}


# A code in a namespace: /NAME/CODE. The name has two characters or more, so
# "/N/..." and "/O/..." are a command prefix in front of a slash, never a
# namespace. More parts may follow (/NAME/A/B): whether SAP has such a code
# does not matter here, only that the text is read as one code.
_NAMESPACED_CODE_RE = re.compile(
    rf"/[A-Z0-9_]{{2,}}(?:/{CODE_CHAR}+)+", re.IGNORECASE
)
# One command prefix (/n, /o, /*) and the spaces after it.
_COMMAND_PREFIX_RE = re.compile(r"/(?:N|O|\*)\s*", re.IGNORECASE)
# Leading "=" signs, with the spaces after each.
_LEADING_EQUALS_RE = re.compile(r"(?:=\s*)+")


def _is_namespaced_code(text: str, pos: int = 0, endpos: int | None = None) -> bool:
    """True for a transaction code in a namespace, such as /SCWM/MON.

    *pos* and *endpos* limit the test to a part of *text* without copying it.
    """
    if endpos is None:
        endpos = len(text)
    return _NAMESPACED_CODE_RE.fullmatch(text, pos, endpos) is not None


def _split_transaction(text: str) -> tuple[str, str]:
    """Read a transaction a caller names: its command prefix and its code.

    Returns the first prefix as written (``/n``, ``/O``, ``/*``, or ``""``)
    and the code.

    - Prefixes come off one at a time, and a code in a namespace is where it
      stops, also when the namespace starts with N or O: ``/OPT/VIM_WP`` is
      that code, not ``/o`` and ``PT/VIM_WP``, and ``/n/OPT/VIM_WP`` is ``/n``
      and that code.
    - A second prefix comes off as well: ``/n/nSE38`` is ``/n`` and ``SE38``.
      SAP itself takes one prefix off and reads the rest as the code (seen on
      SAP GUI 8.10: ``/n/nSE11`` answers "Transaction /NSE11 is unknown"), so
      no real code is lost by it.
    - Leading ``=`` signs are dropped.

    This is the one reading of such a text. The transaction policy checks the
    code it returns, and the controller sends the code it returns. Two
    readings that could differ are a way past the policy: the server once
    checked ``/n/OPT/VIM_WP`` as ``PT/VIM_WP`` and started ``/OPT/VIM_WP``.
    The work is linear in the length of the text.
    """
    text = text.strip()
    lead = _LEADING_EQUALS_RE.match(text)
    pos = lead.end() if lead else 0
    first = ""
    while not _is_namespaced_code(text, pos):
        match = _COMMAND_PREFIX_RE.match(text, pos)
        if not match:
            break
        if not first:
            first = text[pos:pos + 2]
        pos = match.end()
    return first, text[pos:].strip()


def _strip_tcode_prefix(tcode: str) -> str:
    """The code of a transaction a caller named, without command prefixes."""
    return _split_transaction(tcode)[1]
