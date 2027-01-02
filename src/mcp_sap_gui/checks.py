"""Values on the screen compared with expected ones (``sap_assert``, and the
``checks`` of ``sap_act``).

The comparison is done here and not by the model, so that it comes out the
same every time. A check is an object that names what to read and what should
be there::

    {"field": "wnd[0]/usr/ctxtWAERS", "expected": "EUR"}
    {"field": "wnd[0]/usr/chkLOCKED", "expected": false}
    {"field": "wnd[0]/sbar", "contains": "has been saved"}
    {"cell": GRID, "row": 0, "column": "PRICE", "expected": 1234.5}
    {"row_count": GRID, "expected": 3}

Each gets one of three verdicts: ``passed``, ``failed``, or ``error`` when it
could not be made. A check that cannot be read as meant, or a value that can
be read in two ways, is an ``error``: ``passed`` is used as evidence, so a
doubt never ends in it.

``check_of`` and ``compare`` know no SAP. ``ChecksMixin`` reads the values.
"""

from __future__ import annotations

import logging
import math
import re
from dataclasses import dataclass
from decimal import Decimal
from typing import Any, Dict, List, Mapping, Optional, Tuple, Union

logger = logging.getLogger(__name__)

CHECK_TOOL = "sap_assert"

#: More is a list nobody reads, and each one is a read over COM.
MAX_CHECKS = 50
#: The most of a long text that is given back as ``actual``.
_SHOWN_CHARS = 300


_PASSWORD = "SAP GUI gives no value of a password field"


class CheckError(ValueError):
    """A check that cannot be made: it says something else than a check, or
    the value does not answer it."""


@dataclass(frozen=True)
class Check:
    kind: str  # field, cell, row_count
    target: str
    expected: Union[str, int, float, bool]
    contains: bool = False
    row: int = 0
    column: str = ""
    separator: str = ""
    tolerance: Decimal = Decimal(0)


@dataclass(frozen=True)
class Entry:
    """What a dropdown shows: the text of the selected entry, and its key."""

    text: str
    key: str


#: What a check names, with the keys it has beside that.
_KINDS = {"field": (), "cell": ("row", "column"), "row_count": ()}
_COMPARED = ("expected", "contains")
_FOR_NUMBERS = ("decimal_separator", "tolerance")


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def check_of(item: Any) -> Check:
    """The check *item* stands for. Raises ``CheckError``: a key that is
    misspelt or left over is an error, since the check would otherwise run as
    another one than the caller meant."""
    if not isinstance(item, Mapping):
        raise CheckError(f"a check is an object with one of {', '.join(_KINDS)}")
    kinds = [key for key in _KINDS if key in item]
    if len(kinds) != 1:
        raise CheckError(f"a check has exactly one of {', '.join(_KINDS)}"
                         + (f", not {' and '.join(kinds)}" if kinds else ""))
    kind = kinds[0]
    compared = [key for key in _COMPARED if key in item]
    if len(compared) != 1:
        raise CheckError("a check has either 'expected' or 'contains'")
    needed = (kind, *_KINDS[kind])
    missing = [key for key in needed if key not in item]
    if missing:
        raise CheckError(f"a {kind!r} check needs {' and '.join(map(repr, missing))}")
    wanted = item[compared[0]]
    allowed = {*needed, compared[0]}
    if compared[0] == "expected" and _is_number(wanted) and kind != "row_count":
        allowed.update(_FOR_NUMBERS)
    left_over = sorted(str(key) for key in set(item) - allowed)
    if left_over:
        more = (" ('expected' has to be a number for it, not a text)"
                if set(left_over) <= set(_FOR_NUMBERS) and kind != "row_count" else "")
        raise CheckError(f"this check takes no {' and '.join(map(repr, left_over))}{more}")

    target = item[kind]
    if not isinstance(target, str) or not target.strip():
        raise CheckError(f"{kind!r} takes the full ID of an element")
    row, column = item.get("row", 0), item.get("column", "")
    if kind == "cell":
        if not isinstance(row, int) or isinstance(row, bool) or row < 0:
            raise CheckError("'row' is a row number, counted from 0")
        if not isinstance(column, str) or not column.strip():
            raise CheckError("'column' is the name of a column")

    if compared[0] == "contains":
        if not isinstance(wanted, str) or not wanted.strip():
            raise CheckError("'contains' takes a text that is not empty: every text "
                             "contains the empty one")
        if kind == "row_count":
            raise CheckError("a row count is compared with 'expected'")
        return Check(kind, target, wanted, True, row, column)
    if not isinstance(wanted, (str, int, float)) or (
            isinstance(wanted, float) and not math.isfinite(wanted)):
        raise CheckError("'expected' is a text, a number, or true or false")
    if kind == "row_count" and (not isinstance(wanted, int) or isinstance(wanted, bool)):
        raise CheckError("a row count is compared with a whole number")

    separator, tolerance = item.get("decimal_separator", ""), item.get("tolerance", 0)
    if "decimal_separator" in item and separator not in (".", ","):
        raise CheckError("'decimal_separator' is '.' or ','")
    if not _is_number(tolerance) or not math.isfinite(tolerance) or tolerance < 0:
        raise CheckError("'tolerance' is a number, 0 or more")
    return Check(kind, target, wanted, False, row, column, separator, Decimal(str(tolerance)))


def checks_of(items: Any) -> List[Union[Check, CheckError]]:
    """For each of *items* the check, or why it is none. Raises
    ``CheckError`` for a list that is none or too long."""
    if not isinstance(items, (list, tuple)) or not items:
        raise CheckError("checks is a list with at least one check")
    if len(items) > MAX_CHECKS:
        raise CheckError(f"{len(items)} checks are too many: at most {MAX_CHECKS} in one call")

    def one(item: Any) -> Union[Check, CheckError]:
        try:
            return check_of(item)
        except CheckError as e:
            return e

    return [one(item) for item in items]


# ---------------------------------------------------------------------------
# Comparing
# ---------------------------------------------------------------------------

_BLANKS = " \u00a0\u202f"


def number_of(text: str, separator: str = "") -> Decimal:
    """The number SAP shows as *text*.

    The decimal separator is the caller's or, without one, the only one that
    makes a number of *text*: "1.234,50" and "422,94" can be read in one way.
    "1.234" can be either number, and that is never guessed. Thousands are
    grouped by the other sign or by blanks, in threes. The sign stands in
    front or, as SAP writes it, behind.
    """
    if not text:
        raise CheckError("it is empty, and not a number")
    readings = {sign: number for sign in (separator or ".,")
                if (number := _read_number(text, sign)) is not None}
    if not readings:
        raise CheckError(f"it is not a number with the decimal separator '{separator}'"
                         if separator else "it is not a number")
    if len(set(readings.values())) > 1:
        raise CheckError("it can be read as two numbers: give 'decimal_separator'")
    return next(iter(readings.values()))


def _read_number(text: str, separator: str) -> Optional[Decimal]:
    other = "," if separator == "." else "."
    match = re.fullmatch(
        rf"([+-]?)[{_BLANKS}]*"
        rf"([0-9]*|[0-9]{{1,3}}(?:([{re.escape(other)}{_BLANKS}])[0-9]{{3}}(?:\3[0-9]{{3}})*))"
        rf"(?:{re.escape(separator)}([0-9]+))?[{_BLANKS}]*(-?)", text)
    if not match or not (match[2] or match[4]) or match[1] and match[5]:
        return None
    whole = re.sub(r"[^0-9]", "", match[2]) or "0"
    sign = "-" if "-" in (match[1], match[5]) else ""
    return Decimal(f"{sign}{whole}.{match[4] or '0'}")


def _plain(text: str) -> str:
    """Without the blanks around it, which SAP pads with, and with one kind
    of line end."""
    return text.replace("\r\n", "\n").replace("\r", "\n").strip()


def compare(check: Check, found: Union[str, int, bool, Entry]) -> bool:
    """Whether *found* is what *check* expects. Raises ``CheckError`` where
    the two cannot be compared."""
    wanted = check.expected
    if isinstance(found, bool) or isinstance(wanted, bool):
        if not isinstance(found, bool):
            raise CheckError("true and false are for a checkbox or a radio button, and "
                             "this is none")
        if not isinstance(wanted, bool):
            raise CheckError("a checkbox or a radio button is compared with true or false")
        return found is wanted
    if isinstance(found, int):  # a row count, whose 'expected' is one, too
        return found == wanted
    text = _plain(found.text if isinstance(found, Entry) else found)
    if isinstance(wanted, str):
        wanted = _plain(wanted)
        if check.contains:
            return wanted in text
        if wanted == text:
            return True
        # "" asks for an empty dropdown, and an entry with a text can have a
        # blank key.
        return isinstance(found, Entry) and wanted != "" and wanted == _plain(found.key)
    if isinstance(found, Entry):
        raise CheckError("a dropdown is compared with the text or the key of an entry")
    return abs(number_of(text, check.separator) - Decimal(str(wanted))) <= check.tolerance


def all_passed(results: List[Mapping[str, Any]]) -> bool:
    return bool(results) and all(one["verdict"] == "passed" for one in results)


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------

class ChecksMixin:
    """The values the checks ask for, and their verdicts."""

    #: Elements whose Text is what the screen shows there. Any other (a
    #: container, a grid) has a text that says nothing or none at all, and ""
    #: would pass for an empty field.
    _CHECK_TEXTS = frozenset({
        "guitextfield", "guictextfield", "guilabel", "guistatusbar", "guistatuspane"})

    def run_checks(self, checks: List[Union[Check, CheckError]]) -> List[Dict[str, Any]]:
        """One entry per check, in order: ``verdict``, what was expected, what
        is there (``actual``) and, for an ``error``, why.

        Reads only. One that cannot be made does not keep the others from
        being made. A grid is scrolled to a row off the screen and back.
        """
        self._require_session()
        tables: Dict[str, Tuple[List[str], List[str]]] = {}
        return [{"check": number, **self._checked(check, tables)}
                for number, check in enumerate(checks, 1)]

    def _checked(self, check: Union[Check, CheckError], tables) -> Dict[str, Any]:
        if isinstance(check, CheckError):
            return {"verdict": "error", "error": str(check)}
        name = check.column or check.target
        secret = self._is_sensitive_field_id(name)
        result: Dict[str, Any] = {
            "verdict": "error",
            "contains" if check.contains else "expected": "***" if secret else check.expected}
        try:
            found = self._check_value(check, tables)
            shown = found.text if isinstance(found, Entry) else found
            if isinstance(shown, str):
                shown = _plain(shown)
                if len(shown) > _SHOWN_CHARS:
                    shown = shown[:_SHOWN_CHARS] + "..."
            result["actual"] = self._mask_field_value(name, shown) if secret else shown
            if isinstance(found, Entry) and found.key and found.key != shown and not secret:
                result["key"] = found.key
            result["verdict"] = "passed" if compare(check, found) else "failed"
        except CheckError as e:
            result["error"] = f"Not checked: {e}"
        except Exception as e:  # noqa: BLE001 - the other checks still count
            logger.warning("Check of %s: %s", check.target, e)
            result["error"] = self._sanitize_error_message(e, "Could not read the value")
        return result

    def _check_value(self, check: Check, tables) -> Union[str, int, bool, Entry]:
        if check.kind == "field" and re.fullmatch(r"wnd\[[0-9]\]", check.target):
            return str(self._find_window(check.target).Text)  # its title
        element = self._find_element(check.target)
        kind = str(getattr(element, "Type", ""))
        if check.kind == "field":
            return self._check_field(element, kind, check.target)
        is_table = kind == "GuiTableControl"
        if not is_table and self._control_kind(element, check.target) != "GridView":
            raise CheckError(f"a {check.kind!r} check is for a grid or a table control, and "
                             "this is neither")
        count = int(element.RowCount)
        if check.kind == "row_count":
            return count
        if check.row >= count:
            raise CheckError(f"row {check.row} is not there: the rows are 0 to {count - 1}"
                             if count else "there are no rows")
        if check.target not in tables:  # the same for every check of this call
            if is_table:
                found = self._get_table_control_columns(element)
                tables[check.target] = (  # without a cell the name is the title again
                    ["" if column.get("name_is_title") else str(column.get("name") or "")
                     for column in found],
                    [str(column.get("title") or "") for column in found])
            else:
                tables[check.target] = (
                    [str(element.ColumnOrder(i)) for i in range(int(element.ColumnCount))], [])
        column = self._check_column(check.column, *tables[check.target])
        if is_table:
            return self._check_table_cell(element, check.row, column)
        return self._check_grid_cell(element, check.row, check.column)

    def _check_field(self, element, kind: str, element_id: str) -> Union[str, bool, Entry]:
        if kind in self._SELECTABLE_TYPES:
            return self._check_box(element)
        if kind == "GuiComboBox":
            return self._check_entry(element)
        if kind == "GuiPasswordField":
            raise CheckError(_PASSWORD)
        control = self._control_kind(element, element_id)
        if control == "ComboBox":
            key = str(element.Selected)
            entries = element.Entries
            for i in range(int(entries.Count)):
                if str(entries(i).Key) == key:
                    return Entry(str(entries(i).Value).strip(), key.strip())
            raise CheckError("the entry of this dropdown cannot be read")
        if kind.lower() in self._CHECK_TEXTS or control in ("TextEdit", "Inputfield"):
            return str(element.Text)
        raise CheckError(
            f"this is a {control or kind or 'n unknown element'}, which has no value of its "
            "own" + (": use 'cell' or 'row_count'"
                     if control == "GridView" or kind == "GuiTableControl" else ""))

    def _check_box(self, element) -> bool:
        selected = self._selected(element=element)
        if selected is None:
            raise CheckError("SAP GUI does not say whether it is selected")
        return selected

    def _check_entry(self, combobox) -> Entry:
        key = str(getattr(combobox, "Key", "") or "").strip()
        return Entry(self._combobox_text(combobox) or str(combobox.Text).strip(), key)

    def _check_table_cell(self, table, row: int, column: int) -> Union[str, bool, Entry]:
        """A cell of a table control, only where its row is shown: scrolling
        one is a round trip to SAP, which runs the screen's logic."""
        first, shown = int(table.VerticalScrollbar.Position), int(table.VisibleRowCount)
        if not first <= row < first + shown:
            raise CheckError(f"row {row} is not on the screen: rows {first} to "
                             f"{min(first + shown, int(table.RowCount)) - 1} are")
        try:
            cell = table.GetCell(row - first, column)
            kind = str(cell.Type)
        except Exception as e:
            raise CheckError("there is no such cell in this row: it is below the last "
                             "entry, or a separator") from e
        if kind in self._SELECTABLE_TYPES:
            return self._check_box(cell)
        if kind == "GuiPasswordField":
            raise CheckError(_PASSWORD)
        return self._check_entry(cell) if kind == "GuiComboBox" else str(cell.Text)

    @staticmethod
    def _check_column(column: str, names: List[str], titles: List[str]) -> int:
        """The place of *column*, by its name or else by its title. Two with
        the same one are not told apart."""
        for known in (names, titles):
            if known.count(column) > 1:
                raise CheckError(f"{known.count(column)} columns are called '{column}'")
            if column in known:
                return known.index(column)
        raise CheckError(f"there is no column '{column}'. The columns: "
                         f"{', '.join(filter(None, names[:30]))}")

    def _check_grid_cell(self, grid, row: int, column: str) -> Union[str, bool]:
        """A cell of an ALV grid. For a row off the screen SAP GUI gives the
        number of the row in place of the value (seen live), so the grid is
        scrolled to it and back; where that fails, nothing is compared."""
        shown = int(grid.VisibleRowCount)
        with self._grid_put_back(grid) as first:
            if not first <= row < first + shown:
                try:
                    grid.FirstVisibleRow = row
                except Exception as e:  # read-only scripting sets no property
                    logger.debug("check: the grid does not scroll: %s", e)
                first = int(grid.FirstVisibleRow)
            if not first <= row < first + shown:
                raise CheckError(f"row {row} is not on the screen, and the grid cannot be "
                                 "scrolled to it")
            if self._grid_cell_type(grid, row, column) == "CheckBox":
                return bool(grid.GetCellCheckBoxChecked(row, column))
            return str(grid.GetCellValue(row, column))

    @staticmethod
    def _grid_cell_type(grid, row: int, column: str) -> str:
        try:
            return str(grid.GetCellType(row, column))
        except Exception:  # not in every SAP GUI version, nor for every cell
            return ""
