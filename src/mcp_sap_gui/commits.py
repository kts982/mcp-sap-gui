"""What looks like a save or a post, for a system whose rule says
``"save": "deny"``.

F11, the Save button and a popup answer that may save are recognised
everywhere (``server.py``). The rest of a save or a post is a matter of
words: a menu entry has nothing but its text, a button also a tooltip and an
icon, an entry of a grid's toolbar a function code. Where nothing may be
saved, a refusal too many costs little, so there, and only there, these are
read before the action. It is a rule for what can be recognised and no
guarantee: Enter, F8 and a button with another name can post as well.

The words were tried on the function texts of all GUI statuses of a test
system, in English and German (``tests/test_commits.py`` has a sample).
"""

from __future__ import annotations

import logging
import re
from typing import Any, Callable, Dict, Iterable, Optional

from .controller import before_sending
from .tables import with_toolbar

logger = logging.getLogger(__name__)

_NOT = (r"(?<!without )(?<!not )(?<!n't )(?<!n’t )(?<!no )(?<!last )(?<!nicht )(?<!ohne )"
        r"(?<!sans )(?<!sin )(?<!sem )(?<!senza )(?<!zonder )(?<!pas )(?<!não )(?<!non )(?<!niet )")
# Not "Post. street"; "Post..." is one.
_END = r"\b(?!\.(?!\.))"

#: "Save" in the other logon languages of SAP: the words of SAP's own
#: translations (the message bundles of OpenUI5), cut to the part that other
#: forms share. Also what makes a popup save-shaped (``discovery.py``).
SAVE_ELSEWHERE = (
    r"sauvegard|enregistr|guarda[rd]|graba[rd]|grava[rd]|salva(?!ge)"  # fr es pt it ro
    r"|opslaan|opgeslagen|\bdesa(?:r|ts?|da|des)\b"  # nl ca
    r"|\bgem(?:me[rs]?|t|te)?\b(?!\.)|lagre|\bo?spara(?:s|d|de|t|r)?\b"  # da no sv
    r"|\btallen|salvest|saglab|įraš|\bment(?:és|eni|ett|i\b|se)"  # fi et lv lt hu
    r"|zapis|ulož|\bsnimi|\bsnimlj|sačuva|shran"  # pl cs sk hr sr sl
    r"|сохран|збере[гж]|запаз|сақта"  # ru uk bg kk
    r"|αποθηκε|αποθήκε|\bsakla|\bkayde[dt]|حفظ|שמור|שמיר"  # el tr ar he
    r"|保存|儲存|저장|บันทึก|\blưu\b|\bsimpan|सहेज"  # ja zh ko th vi ms hi
)
_SAVE = re.compile(
    _NOT + r"(?:\b(?:save|\w*sichern|\w*speichern)\b(?!-)"
    # Also the French word for a record: "Enregistrement suivant".
    r"|(?!enregistrement)(?:" + SAVE_ELSEWHERE + "))", re.IGNORECASE)
# Not "Post-Method", "Post Processing" or "Pre/Post/Ovr".
_POST = re.compile(
    _NOT + r"\b(?<!pre/)(post(?![ -](?:processing|migration|publishing|installation|book"
    r"|method|enhancement|registration)\b)"
    r"|\w*(?<!s)buchen|comptabiliser|contabilizar|lançar|contabilizzare"
    r"|boeken)" + _END, re.IGNORECASE)
# These two only as the whole label: with an object behind them they are
# mostly traces, filters, notes and locks.
_ALONE = re.compile(
    r"(?:(?:activate|release)(?: all)?(?: objects?)?"
    r"|(?:alle )?(?:objekte? )?(?:aktivieren|freigeben))\s*(?:\.\.\.|…)?",
    re.IGNORECASE)
# A save that keeps a file on the PC or only the user's own view of a list.
_OWN = re.compile(
    r"\b(layouts?|variants?|\w*varianten?|files?|\w*datei|excel|locally|local|lokal"
    r"|\w*trace)\b", re.IGNORECASE)
# What a popup asks about: a Yes there does it.
_ASKED = re.compile(
    _NOT + r"\b(post|posted|activate|activated|release|released|delete|deleted"
    r"|buchen|gebucht|aktivieren|aktiviert|freigeben|freigegeben|löschen|gelöscht)"
    + r"\b(?!-)", re.IGNORECASE)

_CODES = frozenset({
    "&DATA_SAVE", "&SAVE", "WB_SAVE", "SAVE", "SAV", "SICH", "BU", "BUCH",
    "POST", "POST_ALL", "ACTIVATE", "WB_ACTIVATE", "RELEASE"})
#: IconName of a button, the same in every logon language. The buttons of
#: the standard toolbar have a number for it, and 1 is Save.
_ICONS = {"F_SAVE": "Save", "B_ACTI": "Activate"}
_STANDARD_SAVE_ICON = "1"
#: The same two in a cell of a list: "@2L\\QSave@".
_CELL_ICON = re.compile(r"@(\w\w)(?:\\Q([^@]*))?@")
_CELL_ICONS = {"2L": "F_SAVE", "3C": "B_ACTI"}

#: Transactions that replay recordings with every save in them.
_REPLAYS = {"SM35": "runs recorded sessions with their saves",
            "SHDB": "records and runs transactions with their saves"}
#: Where a code without a prefix starts a transaction. Not S000: a session
#: can report it while a program runs, and /n works there as well.
_START_SCREENS = frozenset({"SESSION_MANAGER", "SMEN"})

#: Keys that answer no popup and commit nothing: F1, F4, F12.
_HARMLESS_KEYS = frozenset({1, 4, 12})


def label_reason(*labels: Any, code: str = "", icon: str = "") -> str:
    """Why something with these *labels* (text, tooltip), this function
    *code* and *icon* looks like a save or a post, or ''."""
    own = False
    for label in labels:
        # A tooltip ends in its key: "Activate   (Ctrl+F3)".
        text = re.sub(r"\s*\([^()]*\)\s*$", "", str(label or "")).strip()
        if _POST.search(text) or _ALONE.fullmatch(text):
            return repr(text)
        if _SAVE.search(text):
            if not _OWN.search(text):
                return repr(text)
            own = True
    if icon in _ICONS:
        return f"with the icon {_ICONS[icon]}"
    if not own and code.strip().upper() in _CODES:
        return f"with the function code {code.strip()}"
    return ""


def command_reason(value: Any, transaction: str) -> str:
    """The same for what goes into the command field while *transaction*
    runs. A function code there does not say what it does, so only the start
    of a transaction and a session command pass."""
    text = str(value or "").strip()
    if not text:
        return ""
    if text.startswith("=") or (
            not text.startswith("/") and transaction.upper() not in _START_SCREENS):
        return (f"the function code {text.split()[0]!r} in the command field, where only "
                "the start of a transaction is taken (/n and its code)")
    return start_reason(text)


def start_reason(value: Any) -> str:
    """The same for the start of a transaction."""
    code = re.sub(r"^(?:=|/n|/o|/\*|\*)+", "", str(value or "").strip(), flags=re.IGNORECASE)
    code = (code.split() or [""])[0].upper()
    return f"{code}, which {_REPLAYS[code]}" if code in _REPLAYS else ""


class CommitsMixin:
    """The labels of what an action is about to press, read right before it."""

    #: Set by the server: refuses the action where a rule says so. Called
    #: with the controller, the method's name and a function that gives the
    #: reason; raises, or returns for the action to go on.
    commit_guard: Optional[Callable[[Any, str, Callable[[], str]], None]] = None

    @before_sending
    def _refuse_commit(self, method_name: str, arguments: Dict[str, Any]) -> None:
        """Raise when the call looks like a save or a post and the rule of
        this system forbids one. Without such a rule nothing is read."""
        if self.commit_guard is not None and hasattr(self, f"_commit_in_{method_name}"):
            self.commit_guard(self, method_name,
                              lambda: self.commit_reason(method_name, arguments))

    @before_sending
    def commit_reason(self, method: str, arguments: Dict[str, Any]) -> str:
        """What makes the call of *method* look like a save or a post, or ''.
        Reads only."""
        read = getattr(self, f"_commit_in_{method}", None)
        if read is None:
            return ""
        return read(**{name: value for name, value in arguments.items() if name != "self"})

    def _labels(self, element, *names: str) -> Iterable[str]:
        for name in names:
            try:
                value = getattr(element, name)
            except Exception as e:
                self._not_read(e)
                continue
            yield value if isinstance(value, str) else ""

    def _element_or_none(self, element_id: Any):
        """None for an element that is not there: the action reports it."""
        try:
            return self._find_element(element_id)
        except Exception as e:
            self._not_read(e)
            logger.debug("commit check: %s not found: %s", element_id, e)
            return None

    def _button_reason(self, element, element_id: str) -> str:
        text, tooltip, icon = ([*self._labels(element, "Text", "Tooltip", "IconName")]
                               + ["", "", ""])[:3]
        if icon == _STANDARD_SAVE_ICON and "/tbar[0]/" in element_id:
            icon = "F_SAVE"
        found = label_reason(text, tooltip, icon=icon)
        return f"the button {found}" if found else ""

    def _popup_reason(self, popup: Dict[str, Any], button: Optional[Dict[str, Any]]) -> str:
        """For an answer to *popup*; *button* None is a key without one."""
        # Before the test for a No or a Cancel, which looks for parts of words:
        # "Post now", "Post and Close".
        found = label_reason(button.get("text"), button.get("tooltip")) if button else ""
        if found:
            return f"the button {found}"
        if not self._may_go_ahead(button):
            return ""
        if len(popup.get("buttons", [])) < 2:
            return ""  # a notice, not a question
        text = self._popup_text_blob(popup)
        asked = _ASKED.search(text)
        if "?" in text:
            asked = asked or _ASKED.fullmatch(str((button or {}).get("text") or "").strip())
        elif popup.get("classification") != "confirmation" or (
                asked and asked[1].lower().startswith(("release", "freig"))):
            return ""  # "Release" alone is also the release of the system
        return f"a yes to a question with the word {asked[1]!r}" if asked else ""

    def _commit_in_press_button(self, button_id: str, **_) -> str:
        element = self._element_or_none(button_id)
        if element is None or str(button_id).endswith("/sbar"):
            return ""
        full = self._normalize_element_id(button_id)
        if not full.startswith("wnd[0]/"):
            popup = self.get_popup_window()
            button = self._button_as_read(full)
            if full.startswith(f"{popup.get('window_id')}/") and button:
                found = self._popup_reason(popup, button)
                if found:
                    return found
        return self._button_reason(element, full)

    def _commit_in_send_vkey(self, vkey: int, window: Optional[str] = None, **_) -> str:
        if vkey in _HARMLESS_KEYS:
            return ""
        window = window or self._top_window_id()
        if window != "wnd[0]":
            popup = self.get_popup_window()
            own = f"{window}/tbar[0]/btn[{int(vkey)}]"
            button = next((b for b in popup.get("buttons", []) if b.get("id") == own), None)
            return self._popup_reason(popup, button)
        # Key N is the button btn[N] of a toolbar, where there is one.
        for bar in ("tbar[1]", "tbar[0]"):
            button_id = f"{window}/{bar}/btn[{int(vkey)}]"
            element = self._element_or_none(button_id)
            found = self._button_reason(element, button_id) if element is not None else ""
            if found:
                return found
        return ""

    def _commit_in_select_menu(self, menu_id: str, **_) -> str:
        element = self._element_or_none(menu_id)
        found = label_reason(*self._labels(element, "Text")) if element is not None else ""
        return f"the menu entry {found}" if found else ""

    def _commit_in_press_alv_toolbar_button(self, grid_id: str, button_id: str, **_) -> str:
        grid = with_toolbar(self._element_or_none(grid_id))
        text = tooltip = ""
        try:
            for i in range(grid.ToolbarButtonCount):
                if grid.GetToolbarButtonId(i) == button_id:
                    text, tooltip = grid.GetToolbarButtonText(i), grid.GetToolbarButtonTooltip(i)
                    break
        except Exception as e:
            self._not_read(e)
            logger.debug("commit check: toolbar of %s not read: %s", grid_id, e)
            if grid is not None:
                return "a button of a toolbar that cannot be read does not say what it is"
        found = label_reason(text, tooltip, code=str(button_id))
        return f"the grid's button {found}" if found else ""

    def _commit_in_select_alv_context_menu_item(
            self, menu_item_id: str, text: str = "", select_by: Any = "", unread: bool = False,
            grid_id: str = "", toolbar_button_id: Optional[str] = None, **_) -> str:
        """*text* is the entry's own, read once the menu is open; *unread*
        when no open menu could be read."""
        if str(select_by or "").lower() == "position":
            return ("a menu entry named by its position does not say what it is "
                    "(name it by function code or text)")
        if unread:
            return ("a menu entry named by its function code, in a menu that cannot be read, "
                    "does not say what it is (name it by its text, with select_by='text')")
        if toolbar_button_id:
            # Opening the menu of a button that has none runs the button.
            grid = with_toolbar(self._element_or_none(grid_id))
            if self._alv_toolbar_button_type(grid, toolbar_button_id) not in (
                    "Menu", "ButtonAndMenu"):
                found = self._commit_in_press_alv_toolbar_button(grid_id, toolbar_button_id)
                if found:
                    return found
        found = label_reason(menu_item_id, text, code=str(menu_item_id))
        return f"the menu entry {found}" if found else ""

    def _commit_in_alv_cell_action(self, grid_id: str, action: str, row: Optional[int] = None,
                                   column: str = "", **_) -> str:
        if action not in ("press_button", "click"):
            return ""
        grid = self._element_or_none(grid_id)
        labels, icon = [], ""
        for read in ("GetCellValue", "GetCellTooltip"):
            try:
                label = str(getattr(grid, read)(row, column))
            except Exception as e:
                self._not_read(e)
                logger.debug("commit check: %s not read: %s", read, e)
                continue
            shown = _CELL_ICON.search(label)
            if shown:
                icon = icon or _CELL_ICONS.get(shown[1], "")
                label = _CELL_ICON.sub(lambda m: f" {m[2] or ''} ", label)
            labels.append(label)
        # The text stays out of the reason: a cell can hold a name.
        return "this button in a list" if label_reason(*labels, icon=icon) else ""

    def _commit_in_set_field(self, field_id: str, value: Any, **_) -> str:
        # By its ID: the write itself takes only an element that reports the
        # ID it was asked for (_require_id).
        if not str(field_id).strip().lower().endswith("/okcd"):
            return ""
        return command_reason(value, str(getattr(self._session.Info, "Transaction", "")))

    def _commit_in_set_batch_fields(self, fields: Dict[str, Any], **_) -> str:
        return next(filter(None, (self._commit_in_set_field(field, value)
                                  for field, value in fields.items())), "")

    def _commit_in_set_textedit(self, textedit_id: str, text: Any, **_) -> str:
        return self._commit_in_set_field(textedit_id, text)

    @staticmethod
    def _commit_in_execute_transaction(tcode: str, **_) -> str:
        return start_reason(tcode)

    def _commit_in_apply_popup_plan(self, plan: Dict[str, Any], **_) -> str:
        if plan.get("done") or plan.get("fallback_vkey") in _HARMLESS_KEYS:
            return ""
        return self._popup_reason(plan["popup"], plan.get("button"))
