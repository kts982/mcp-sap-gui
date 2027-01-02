"""One read of the whole screen: what is on it and what can be done there.

``LookMixin.look`` puts together what otherwise takes three reads (screen
info, elements, toolbar buttons). It looks at the window on top only: with a
popup open nothing below it can be acted on.
"""

from __future__ import annotations

import hashlib
import json
import logging
import re
from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Tuple

from .tables import BUTTON_OFF, CELL_CLOSED, ROW_FIXED, with_toolbar

logger = logging.getLogger(__name__)

#: A screen_id: a hash and, when a grid is scrolled, the first row each shows.
_SCREEN_ID = re.compile(r"[0-9a-f]{16}((?:-[0-9]{1,9})*)")


@dataclass
class _Node:
    """One element as the look needs it, from the object tree or from COM."""

    id: str
    type: str
    name: str = ""
    text: str = ""
    changeable: bool = False
    key: str = ""
    value: str = ""
    subtype: str = ""
    tooltip: str = ""
    required: bool = False
    # Radio buttons and checkboxes, where the read already had it.
    selected: Optional[bool] = None
    # Position inside the container; None where it could not be read.
    left: Optional[int] = None
    top: Optional[int] = None
    height: int = 0

    @property
    def container(self) -> str:
        return self.id.rpartition("/")[0]

    @property
    def leaf(self) -> str:
        return self.id.rpartition("/")[2]


@dataclass
class _Screen:
    """What one read of the window gave."""

    nodes: List[_Node]
    #: The row numbers of the classic list's cells, per container.
    list_rows: Dict[str, List[int]]
    #: Every element with its text, the cells of tables and lists included:
    #: for the screen_id, never shown.
    contents: List[Tuple]
    #: Every checkbox and radio button whose state no tree read gives.
    boxes: List[str] = field(default_factory=list)


def _one_line(text: Any, limit: int = 200) -> str:
    """*text* on one line, runs of blanks as one ("Back   (F3)")."""
    return " ".join(str(text or "").split())[:limit]


def _number(value: Any) -> Optional[int]:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


class LookMixin:
    """The screen in one read (``sap_look``)."""

    _LOOK_PROPS = ["Id", "Type", "Name", "Text", "Changeable", "Key", "Value",
                   "SubType", "Tooltip", "Required", "Left", "Top", "Height"]

    _LOOK_INPUTS = ("GuiTextField", "GuiCTextField", "GuiPasswordField",
                    "GuiComboBox")
    #: Shells that hold other elements or show nothing to act on.
    _LOOK_SKIPPED_SHELLS = ("", "Splitter", "Picture")

    #: The most entries of a section. A screen with more is a job for
    #: sap_get_screen_elements with a filter; ``left_out`` counts the rest.
    _LOOK_LIMITS = {"fields": 100, "display": 60, "choices": 60, "tabs": 40,
                    "buttons": 80, "texts": 40, "controls": 20}
    _LOOK_MAX_COLUMNS = 40
    #: From this many nodes on, reading a whole tree is a waste: 200 nodes
    #: of the Warehouse Monitor are 30,000 characters.
    _LOOK_BIG_TREE = 60

    #: The main window's standard toolbar repeats the keys (Enter, F3, F11,
    #: ...) on every screen. Only its page buttons have no key in ``keys``.
    _LOOK_PAGE_BUTTON_RE = re.compile(r"wnd\[0\]/tbar\[0\]/btn\[8[0-3]\]$")

    #: What changes on a screen that stays the same: SAP's last message, and
    #: a session that opened beside this one. Not part of the screen_id.
    _LOOK_VOLATILE = ("message", "message_type", "message_id", "message_number",
                      "message_has_long_text", "message_as_popup",
                      "new_sessions", "new_sessions_note")
    #: The cells of an ALV grid the screen_id covers: a sort or a filter
    #: changes no element, only them. 1.5 ms per 10 cells.
    _LOOK_ID_ROWS = 5
    _LOOK_ID_COLUMNS = 6
    #: The lines of the ABAP editor it covers, from the first one shown.
    _LOOK_ID_LINES = 60
    #: The columns of a grid whose cells a list of steps watches.
    _STEP_COLUMNS = 6
    #: The checkboxes and radio buttons it covers beside those under
    #: ``choices``: in the rows of a table control or a list ("delete the
    #: marked ones" acts on them). One COM read each.
    _LOOK_ID_BOXES = 200

    #: What get_popup_window says beyond the elements the look lists itself.
    _LOOK_POPUP_KEYS = ("classification", "message_type", "texts", "list",
                        "calendar", "time_picker", "prefilled_inputs",
                        "notice", "question_readable", "question_note",
                        "recommended_action", "safe_auto_action")

    def look(self) -> Dict[str, Any]:
        """The window on top: its screen, what it shows and what it takes.

        The sections ``fields``, ``display``, ``choices``, ``tabs`` and
        ``buttons`` are grouped by container: an element's ID is the group's
        key, a slash and the entry's key. Empty sections are left out, and
        so are an entry's empty label and value.

        ``screen_id`` names the screen with its contents: the same screen
        gives the same one, whoever reads it (see _look_id).

        Returns:
            The keys of get_screen_info, and the sections
        """
        self._require_session()

        screen = self.get_screen_info(include_popup=False)
        if "active_window" not in screen:
            return screen  # its own error
        # Listed under buttons, with their containers.
        screen.pop("buttons", None)
        result: Dict[str, Any] = {
            key: value for key, value in screen.items()
            if value or not key.startswith("message")}
        # An action goes to the window on top, whichever has the focus.
        window = self._top_window_id()
        if window != screen["active_window"]:
            result["window_on_top"] = window

        is_popup = window != "wnd[0]"
        if is_popup:
            popup = self.get_popup_window()
            if popup.get("popup_exists"):
                result["popup"] = {key: popup[key] for key in self._LOOK_POPUP_KEYS
                                   if key in popup}

        read = self._look_nodes(window)
        sections = self._look_sections(read.nodes)
        sections["controls"] = self._look_controls(read)
        if is_popup:
            # Most of its texts and display-only fields are popup.texts, but
            # not a dropdown, the title of a frame or what lies deeper.
            said = {_one_line(text) for text in result.get("popup", {}).get("texts", ())}
            sections["texts"] = [t for t in sections["texts"] if t not in said]
            sections["display"] = [
                (node, entry) for node, entry in sections["display"]
                if _one_line(entry["value"]) not in said]
            self._popup_without_fields(result.get("popup", {}), sections)

        left_out: Dict[str, int] = {}
        for name, entries in sections.items():
            limit = self._LOOK_LIMITS[name]
            if len(entries) > limit:
                left_out[name] = len(entries) - limit
                entries = entries[:limit]
            if not entries:
                continue
            if name in ("texts", "controls"):
                result[name] = entries
                continue
            grouped: Dict[str, Dict[str, Any]] = {}
            for node, entry in entries:
                grouped.setdefault(node.container, {})[node.leaf] = entry
            result[name] = grouped

        result["keys"] = self._look_keys(window)
        if left_out:
            result["left_out"] = left_out
            result["note"] = (
                "This screen has more than is shown (left_out counts it). "
                "sap_get_screen_elements lists it, with container_id and "
                "type_filter to keep it small."
            )
        return {"screen_id": self._look_id(result, read), **result}

    def _popup_without_fields(self, popup: Dict[str, Any], sections: Dict[str, Any]) -> None:
        """Take out of *popup* what the sections below show with its ID: the
        labels of the fields, and the inputs that are filled already. The
        ``notice`` about these stays."""
        shown, labels = set(), set()
        for name in ("fields", "choices"):
            for node, entry in sections[name][:self._LOOK_LIMITS[name]]:
                shown.add(f"{node.container}/{node.leaf}")
                labels.add(entry.get("label"))
        texts = [text for text in popup.get("texts", ()) if _one_line(text) not in labels]
        if texts:
            popup["texts"] = texts
        else:
            popup.pop("texts", None)
        filled = popup.get("prefilled_inputs")
        if filled and all(entry.get("id") in shown for entry in filled):
            del popup["prefilled_inputs"]

    def same_screen(self, screen_id: str) -> Tuple[bool, Dict[str, Any]]:
        """Whether the screen is still the one *screen_id* names, and the
        look at it now (which then replaces the one the caller has)."""
        now = self.look()
        same = bool(screen_id) and now.get("screen_id") == screen_id
        if screen_id and not same:
            same = self._only_scrolled(str(screen_id), now)
        if same:
            self._report_again(now)  # nobody reads this look
        return same, now

    def _report_again(self, look: Dict[str, Any]) -> None:
        """Keep the new sessions of a look nobody reads: a session is
        reported once."""
        if look.get("new_sessions"):
            self._pending_new_sessions = [
                *look["new_sessions"], *(getattr(self, "_pending_new_sessions", None) or [])]

    def _only_scrolled(self, screen_id: str, now: Dict[str, Any]) -> bool:
        """Whether the screen is the one of *screen_id* but for a grid that is
        scrolled. Reading a grid scrolls it (sap_read_table), and the caller
        read it to find the row it now names. The id says where each grid
        stood: only there can its rows be compared. They stay there when it
        is the same screen, and else go back.
        """
        grids = [entry for entry in now.get("controls", ()) if entry["kind"] == "GridView"]
        stood = [entry.get("first_visible_row") for entry in grids]
        then = _SCREEN_ID.fullmatch(screen_id)
        if then is None or None in stood:
            return False
        rows = [int(row) for row in then[1].split("-")[1:]] or [0] * len(grids)
        if len(rows) != len(grids) or rows == stood:
            return False

        def scroll(to: List[int]) -> None:
            for entry, row in zip(grids, to):
                grid = self._find_element(entry["id"])
                if int(grid.FirstVisibleRow) != row:
                    grid.FirstVisibleRow = row

        try:
            scroll(rows)
            there = self.look()
            self._report_again(there)
            if there.get("screen_id") == screen_id:
                return True
            scroll(stood)
        except Exception as e:
            logger.debug("look: grids not scrolled back: %s", e)
        return False

    def _look_session(self) -> List[str]:
        """The SAP session and who is logged on there."""
        info = self._session.Info
        return [str(self._session.Id), *(str(getattr(info, name, "")) for name in (
            "SystemSessionId", "SystemName", "Client", "User"))]

    def step_frame(self, elements: bool = False, tables: Iterable[str] = ()) -> Dict[str, Any]:
        """What must stay the same from one step of a list to the next: the
        session, the window on top, the program and screen, SAP's error
        message, where the *tables* stand that the steps name and, with
        *elements*, which elements the window has and which take input, and
        what the cells of those tables show."""
        self._require_session()
        info = self._session.Info
        window = self._top_window_id()
        status = self._get_status_bar_info(window)
        # A step names a cell or a row by its place: in a table control that
        # moved, the same cell ID is another record.
        place = {"first": lambda t: int(t.VerticalScrollbar.Position),
                 "rows": lambda t: int(t.RowCount)}
        frame: Dict[str, Any] = {
            "session": self._look_session(),
            "window": window,
            "screen": [str(info.Transaction), str(info.Program), str(info.ScreenNumber)],
            "error": (str(status.get("text") or "")
                      if status.get("message_type") in ("E", "A") else ""),
            "named": {table: self._look_facts(self._normalize_element_id(table), place)
                      for table in tables},
        }
        if elements:
            nodes = self._look_nodes(window).nodes
            frame["elements"] = sorted((node.id, node.changeable) for node in nodes)
            frame["tables"] = {
                node.id: self._look_facts(node.id, place) for node in nodes
                if node.type == "GuiTableControl" or node.subtype == "GridView"}
            frame["cells"] = {}
            for table in map(self._normalize_element_id, tables):
                frame["cells"].update(self._shown_cells(table))
        return frame

    def _shown_cells(self, table_id: str) -> Dict[str, Any]:
        """What a table control or a grid shows, by ``<table>[row,column]``
        with the row and the column as a step names them: in a table control
        the numbers of a cell's ID. {} where it cannot be read."""

        def of_table(table):
            values = self._table_control_values(table_id)
            if values is None:  # a SAP GUI before 7.70 PL3
                cells = table.Children
                values = {(match[2], match[1]): str(cells(i).Text)
                          for i in range(int(cells.Count))
                          if (match := self._TABLE_CELL_RE.search(str(cells(i).Id)))}
            return {f"{table_id}[{row},{column}]": value
                    for (row, column), value in values.items()}

        def of_grid(grid):
            first = int(grid.FirstVisibleRow)
            last = min(first + int(grid.VisibleRowCount), int(grid.RowCount))
            columns = [str(grid.ColumnOrder(i)) for i in range(int(grid.ColumnCount))]
            return {f"{table_id}[{row},{column}]": str(grid.GetCellValue(row, column))
                    for row in range(first, last) for column in columns[:self._STEP_COLUMNS]}

        try:
            element = self._session.findById(table_id)
            if str(element.Type) == "GuiTableControl":
                return of_table(element)
            return of_grid(element)
        except Exception as e:
            logger.debug("look: cells of %s not readable: %s", table_id, e)
            return {}

    def missing_element(self, element_id: str) -> Optional[Dict[str, Any]]:
        """The error (``error``, ``error_code``) for an ID that names nothing
        on the screen, or None. Changes nothing."""
        self._require_session()
        try:
            self._find_element(element_id)
        except Exception as e:
            return self._error_result({}, e, "Could not find the element")
        return None

    _KINDS = {"grid": "an ALV grid", "table": "a table control", "tree": "a tree",
              "toolbar": "a toolbar"}

    def target_problem(
        self, target: str, *, kind: str, rows: Iterable[int] = (),
        columns: Iterable[str] = (), expect: Optional[Dict[str, Any]] = None,
        node_key: Optional[str] = None, writes: bool = False, selects: bool = False,
        button: Optional[str] = None,
    ) -> Optional[Dict[str, Any]]:
        """Why a step on a grid, a table control or a tree does not fit what
        is there now (``error``, ``error_code``), or None. Changes nothing.

        *kind* is ``grid``, ``table``, ``tree``, ``any`` (grid or table) or
        ``toolbar`` (a grid's, or one of its own).
        A row of a table control has to be on the screen: the tools scroll
        to one that is not, and the cell IDs of the next step would then be
        those of other records. *expect* holds the texts the caller read in
        the first of *rows*, by column. With *writes* the cell has to take
        input, with *selects* the rows to be selectable. *button* is one of
        the grid's toolbar.
        """
        self._require_session()

        def problem(error: str, code: str) -> Dict[str, Any]:
            return {"error": error, "error_code": code}

        try:
            element = self._find_element(target)
            found = ("table" if getattr(element, "Type", "") == "GuiTableControl" else
                     {"GridView": "grid", "Tree": "tree", "Toolbar": "toolbar"}.get(
                         str(getattr(element, "SubType", "")), ""))
            kinds = {"any": ("grid", "table"), "toolbar": ("grid", "toolbar")}.get(kind, (kind,))
            if found not in kinds:
                wanted = " or ".join(self._KINDS[k] for k in kinds)
                error = (f"This is {self._KINDS.get(found, 'neither a grid, a table nor a tree')}"
                         f", and the step is for {wanted}")
                if found == "table":
                    error += (". A cell of a table control is an element of its own: "
                              "'set', 'focus' and 'press' take its ID")
                return problem(error, "wrong_control")
            if found == "tree":
                if self._node_key_gone(target, node_key or ""):
                    return problem(f"The tree has no node with the key '{node_key}'. Keys "
                                   "have their leading blanks, and change when the tree is "
                                   "built again", "no_such_node")
                return None
            if button and self._alv_toolbar_button_off(with_toolbar(element), button):
                return problem(f"The button {button} is not active now", BUTTON_OFF["error_code"])
            if found == "toolbar":
                return None
            return self._cells_problem(element, found == "table", list(rows), columns,
                                       expect, writes, selects, problem)
        except Exception as e:
            return self._error_result({}, e, "Could not check the step")

    def _cells_problem(self, table, is_table: bool, rows: List[int],
                       columns: Iterable[str], expect: Optional[Dict[str, Any]],
                       writes: bool, selects: bool, problem) -> Optional[Dict[str, Any]]:
        """target_problem for the rows and columns of a grid or a table."""
        count = int(table.RowCount)
        first = int(table.VerticalScrollbar.Position) if is_table else 0
        shown = int(table.VisibleRowCount) if is_table else count
        for row in rows:
            if row >= count:
                return problem(f"Row {row} is not there: the rows are 0 to {count - 1}",
                               "no_such_row")
            if not first <= row < first + shown:
                return problem(
                    f"Row {row} is not on the screen: rows {first} to "
                    f"{min(first + shown, count) - 1} are. 'scroll' brings it there, as "
                    "the last step of a list", "row_not_shown")

        names = [*columns, *(expect or ())]
        places: Dict[str, Any] = {}
        order = [] if is_table or not names else [
            str(table.ColumnOrder(i)) for i in range(int(table.ColumnCount))]
        for name in names:
            try:
                places[name] = (self._resolve_table_control_column(table, name)
                                if is_table else order[order.index(name)])
            except ValueError:
                known = f" Its columns: {', '.join(order[:30])}" if order else ""
                return problem(f"There is no column '{name}'.{known}", "no_such_column")

        if expect:
            row = rows[0]
            now = ({name: self._read_cell_value(table.GetCell(row - first, places[name]))
                    for name in expect} if is_table
                   else self._grid_row(table, row, list(expect)))
            for name, wanted in expect.items():
                if now.get(name) is None or str(now[name]).strip() != str(wanted).strip():
                    # What stands there goes beside the error and not into it:
                    # the audit log keeps the error, and a cell can hold a name.
                    has = ("could not be read" if now.get(name) is None else
                           f"is not '{self._mask_field_value(name, str(wanted))}'")
                    found = {} if now.get(name) is None else {
                        "found": {name: self._mask_field_value(name, str(now[name]))}}
                    return {**problem(f"Row {row} is not the one you mean: {name} {has}. "
                                      "Read the table again", "row_not_as_expected"), **found}

        for row in rows if is_table and selects else ():
            if self._row_is_fixed(table.GetAbsoluteRow(row)):
                return problem(f"Row {row}: {ROW_FIXED['error']}", ROW_FIXED["error_code"])
        if writes:
            column = places[names[0]]
            if is_table:
                cell = table.GetCell(rows[0] - first, column)
                closed = getattr(cell, "Changeable", None) is False
            else:
                with self._grid_put_back(table):
                    closed = self._grid_cell_closed(table, rows[0], column)
            if closed:
                return problem("This cell does not take input", CELL_CLOSED["error_code"])
        return None

    @staticmethod
    @contextmanager
    def _grid_put_back(grid):
        """What a check scrolls in *grid* it scrolls back."""
        before = int(grid.FirstVisibleRow)
        try:
            yield before
        finally:
            if int(grid.FirstVisibleRow) != before:
                grid.FirstVisibleRow = before

    def _grid_row(self, grid, row: int, columns: List[str]) -> Dict[str, Any]:
        """The cells of one grid row. A row off the screen gives no real
        values, so the grid is scrolled there and back."""
        with self._grid_put_back(grid) as first:
            if first <= row < first + int(grid.VisibleRowCount):
                return {name: grid.GetCellValue(row, name) for name in columns}
            found, _, _ = self._read_alv_rows(grid, columns, row, row + 1)
            return found[0] if found else {}

    def _look_id(self, result: Dict[str, Any], read: _Screen) -> str:
        """A hash of the session, the look, every element's text and what a
        control shows. Nothing is stored: whoever compares computes it again.

        Without SAP's last message and without positions. The field with the
        cursor counts, because a key acts there. Not covered: a row selected
        in a table control and scrolled out of sight, the cells of a grid
        below and to the right of the first ones shown, a tree's nodes other
        than the first shown and the selected one, more than _LOOK_ID_BOXES
        marks in tables and lists, and without the object tree the cells of
        tables and lists.
        """
        shown = {key: value for key, value in result.items()
                 if key not in self._LOOK_VOLATILE}
        known = {f"{container}/{leaf}" for container, entries in result.get("choices", {}).items()
                 for leaf in entries}
        boxes = [box for box in read.boxes if box not in known][:self._LOOK_ID_BOXES]
        parts = [
            *self._look_session(), shown, read.contents,
            [self._selected(box) for box in boxes],
            [self._look_control_state(entry) for entry in result.get("controls", ())],
        ]
        text = json.dumps(parts, sort_keys=True, ensure_ascii=True, default=str)
        # Where the grids stand, for _only_scrolled; nothing when all are at 0.
        rows = [entry.get("first_visible_row") or 0 for entry in result.get("controls", ())
                if entry["kind"] == "GridView"]
        return "-".join([hashlib.sha256(text.encode("ascii")).hexdigest()[:16],
                         *(map(str, rows) if any(rows) else ())])

    def _look_control_state(self, entry: Dict[str, Any]) -> Dict[str, Any]:
        """What a control shows that no element carries, for the screen_id."""

        def cells(grid):
            first = int(grid.FirstVisibleRow)
            last = min(first + self._LOOK_ID_ROWS, int(grid.RowCount))
            return [str(grid.GetCellValue(row, column))
                    for row in range(first, last)
                    for column in entry.get("columns", ())[:self._LOOK_ID_COLUMNS]]

        def source(editor):  # about 0.1 ms per line
            first, lines = int(editor.GetFirstVisibleLine()), int(editor.GetLineCount())
            last = min(first + self._LOOK_ID_LINES, lines + 1)
            return [first, *(str(editor.GetLineText(n)) for n in range(first, last))]

        facts = {
            "GridView": {
                "cells": cells,
                "current": lambda g: [int(g.CurrentCellRow), str(g.CurrentCellColumn)],
            },
            "Tree": {
                "top": lambda t: str(t.TopNode),
                "top_text": lambda t: str(t.GetNodeTextByKey(t.TopNode)),
            },
            "TextEdit": {"text": lambda e: str(e.Text)},
            # Its Text is the name of the control.
            "AbapEditor": {"lines": lambda e: int(e.GetLineCount()),
                           "modified": lambda e: bool(e.IsModified()),
                           "source": source},
        }.get(entry["kind"])
        return self._look_facts(entry["id"], facts) if facts else {}

    # ------------------------------------------------------------------
    # Reading the elements
    # ------------------------------------------------------------------

    def _look_nodes(self, window: str) -> _Screen:
        """The window's elements in screen order, without menus, status bar
        and the cells of table controls and classic lists."""
        tree = self._object_tree(window, self._LOOK_PROPS, site="look")
        if tree is None:
            return self._look_nodes_com(window)
        nodes: List[_Node] = []
        list_rows: Dict[str, List[int]] = {}
        stack = [tree]
        while stack:
            raw = stack.pop()
            props = raw.get("properties") or {}
            node = _Node(
                id=self._normalize_element_id(props.get("Id", "")),
                type=props.get("Type", ""),
                name=props.get("Name", ""),
                text=props.get("Text", ""),
                changeable=props.get("Changeable") == "true",
                key=props.get("Key", ""),
                value=props.get("Value", ""),
                subtype=props.get("SubType", ""),
                tooltip=props.get("Tooltip", ""),
                required=props.get("Required") == "true",
                left=_number(props.get("Left")),
                top=_number(props.get("Top")),
                height=_number(props.get("Height")) or 0,
            )
            if (node.type in ("GuiMenubar", "GuiStatusbar", "GuiTitlebar")
                    or self._tally_list_cell(node.id, list_rows)):
                continue
            nodes.append(node)
            if node.type != "GuiTableControl":
                stack.extend(reversed(raw.get("children") or []))
        return _Screen(nodes, list_rows, *self._look_contents(tree))

    def _look_text(self, kind: str, element_id: str, text: str) -> str:
        """*text* for the screen_id. A secret field gives only whether it
        holds something."""
        if text and kind == "GuiPasswordField":
            return "***"
        return self._mask_field_value(element_id, text) if text else ""

    def _look_contents(self, tree: Dict[str, Any]) -> Tuple[List[Tuple], List[str]]:
        """ID, text, key and state of every element but the menus and the
        status bar; and the IDs of the checkboxes and radio buttons."""
        contents: List[Tuple] = []
        boxes: List[str] = []
        stack = [tree]
        while stack:
            raw = stack.pop()
            props = raw.get("properties") or {}
            kind = props.get("Type", "")
            if kind in ("GuiMenubar", "GuiStatusbar"):
                continue
            element_id = self._normalize_element_id(props.get("Id", ""))
            if kind in self._SELECTABLE_TYPES:
                boxes.append(element_id)
            contents.append((
                element_id, self._look_text(kind, element_id, str(props.get("Text", ""))),
                props.get("Key", ""), props.get("Changeable", "")))
            stack.extend(reversed(raw.get("children") or []))
        return contents, boxes

    def _look_nodes_com(self, window: str) -> _Screen:
        """The same over COM, for a SAP GUI without GetObjectTree (before
        7.70 PL3): no positions and no tooltips but the toolbars'."""
        nodes: List[_Node] = []
        list_rows: Dict[str, List[int]] = {}
        for root in (f"{window}/usr", *self.get_docking_containers(window)):
            try:
                found = self._enumerate_elements(
                    self._session.findById(root), 30, list_rows=list_rows)
            except Exception as e:
                logger.debug("look: %s not readable: %s", root, e)
                continue
            nodes.extend(
                _Node(id=el.id, type=el.type, name=el.name, text=el.text,
                      changeable=bool(el.changeable), key=el.key or "",
                      subtype=el.subtype or "", selected=el.selected)
                for el in found)
        for bar in self.get_toolbar_buttons(window)["toolbars"].values():
            nodes.extend(
                _Node(id=b["id"], type="GuiButton", text=b["text"],
                      tooltip=b["tooltip"], changeable=b["enabled"])
                for b in bar)
        return _Screen(nodes, list_rows, [
            (n.id, self._look_text(n.type, n.id, n.text), n.key, n.changeable, n.selected)
            for n in nodes])

    # ------------------------------------------------------------------
    # The sections
    # ------------------------------------------------------------------

    def _look_sections(self, nodes: List[_Node]) -> Dict[str, List[Any]]:
        """Fields, display-only fields, choices, tabs, buttons and texts:
        (node, entry) pairs, the texts as plain lines."""
        lines: Dict[str, List[_Node]] = {}
        for node in nodes:
            lines.setdefault(node.container, []).append(node)

        used: set = set()  # texts shown as the label of something
        fields, display, choices, tabs, buttons = [], [], [], [], []
        for node in nodes:
            if node.type in self._LOOK_INPUTS:
                label = self._look_label(node, lines[node.container])
                if label is not None and (node.changeable or node.text.strip()):
                    used.add(id(label))
                entry = self._look_field(node, label)
                if node.changeable:
                    fields.append((node, entry))
                elif entry.get("value"):
                    display.append((node, entry))
            elif node.type in self._SELECTABLE_TYPES:
                text = _one_line(node.text)
                if not text:
                    label = self._look_label(node, lines[node.container])
                    if label is not None:
                        used.add(id(label))
                        text = _one_line(label.text)
                entry = {"label": text} if text else {}
                selected = node.selected
                if selected is None and len(choices) < self._LOOK_LIMITS["choices"]:
                    # One COM read each: not for those that are not shown.
                    selected = self._selected(node.id)
                if selected is not None:
                    entry["selected"] = selected
                if not node.changeable:
                    entry["changeable"] = False
                choices.append((node, entry))
            elif node.type == "GuiTab":
                tabs.append((node, {"label": _one_line(node.text)}))
            elif node.type == "GuiButton":
                if self._look_shows_button(node):
                    buttons.append((node, self._look_button_label(node)))
        self._look_mark_active_tabs(tabs)
        return {
            "fields": fields,
            "display": [(n, e) for n, e in display if id(n) not in used],
            "choices": choices, "tabs": tabs, "buttons": buttons,
            "texts": [_one_line(n.text) for n in nodes
                      if n.type in ("GuiLabel", "GuiBox") and id(n) not in used
                      and n.text.strip()],
        }

    def _look_field(self, node: _Node, label: Optional[_Node]) -> Dict[str, Any]:
        entry: Dict[str, Any] = {}
        if label is not None:
            entry["label"] = _one_line(label.text)
        if node.type == "GuiComboBox":
            # Text is padded and may carry the key; Value is the entry's text.
            text, key = _one_line(node.value or node.text), node.key.strip()
            if key:
                entry["key"] = key
        else:
            text = node.text.rstrip()
        if text and node.type == "GuiPasswordField":
            text = "***"
        if text:
            entry["value"] = self._mask_field_value(node.id, text)
        if node.required:
            entry["required"] = True
        return entry

    @staticmethod
    def _look_label(node: _Node, siblings: Iterable[_Node]) -> Optional[_Node]:
        """The text that names *node*: the next label to its left on the
        same line; for an input field without one, the next display-only
        text field (a selection screen writes its names into such fields).

        From the positions in the object tree, which cost nothing. SAP's own
        LeftLabel takes about 5 ms per field; for input fields both name the
        same text (compared on SAP GUI 8.10, selection screens, SU3, SM37).
        Without positions, the label with the field's own name.
        """
        siblings = [s for s in siblings if s is not node and s.text.strip()
                    and s.type in ("GuiLabel", "GuiTextField")]
        if node.left is None or node.top is None:
            return next((s for s in siblings if s.type == "GuiLabel"
                         and s.name and s.name == node.name), None)
        line = sorted(
            (s for s in siblings
             if s.left is not None and s.top is not None and s.left < node.left
             and abs(s.top - node.top) * 2 < max(node.height, 1)),
            key=lambda s: -s.left)
        for s in line:
            if s.type == "GuiLabel":
                return s
        if node.changeable:
            return next((s for s in line if not s.changeable), None)
        return None

    def _look_shows_button(self, node: _Node) -> bool:
        """Enabled, and not one the main window has on every screen."""
        if not node.changeable:
            return False
        if node.id.startswith("wnd[0]/tbar[0]/"):
            return bool(self._LOOK_PAGE_BUTTON_RE.search(node.id))
        return True

    @staticmethod
    def _look_button_label(node: _Node) -> str:
        """Text, and the tooltip where it says more (it carries the key)."""
        text, tooltip = _one_line(node.text), _one_line(node.tooltip)
        if not text or text.lower() in tooltip.lower():
            return tooltip or text
        return text

    def _look_mark_active_tabs(self, tabs: List[Any]) -> None:
        """Say which tab of each strip is open (over COM, once per strip)."""
        active: Dict[str, str] = {}
        for node, entry in tabs:
            strip = node.container
            if strip not in active:
                try:
                    selected = self._session.findById(strip).SelectedTab.Id
                    active[strip] = self._normalize_element_id(selected)
                except Exception as e:
                    logger.debug("look: open tab of %s not readable: %s", strip, e)
                    active[strip] = ""
            if node.id == active[strip]:
                entry["selected"] = True

    # ------------------------------------------------------------------
    # Controls and keys
    # ------------------------------------------------------------------

    def _look_controls(self, read: _Screen) -> List[Dict[str, Any]]:
        """Grids, table controls, trees, editors: one entry each. What they
        hold is for the tool that reads them."""
        controls: List[Dict[str, Any]] = []
        for node in read.nodes:
            if node.type == "GuiTableControl":
                controls.append({"id": node.id, "kind": "TableControl",
                                 **self._look_table(node.id)})
            elif (node.type == "GuiShell"
                    and node.subtype not in self._LOOK_SKIPPED_SHELLS):
                entry: Dict[str, Any] = {"id": node.id, "kind": node.subtype}
                if node.subtype == "GridView":
                    entry.update(self._look_grid(node.id))
                elif node.subtype == "Tree":
                    entry.update(self._look_tree(node.id))
                elif node.subtype == "Toolbar":
                    entry.update(self._look_facts(
                        node.id, {"toolbar_buttons": self._look_toolbar}))
                elif node.subtype == "AbapEditor":
                    entry.update(self._look_facts(
                        node.id, {"lines": lambda e: int(e.GetLineCount())}))
                elif node.subtype in ("ComboBox", "Inputfield"):
                    # A dropdown and an input field that are controls of their
                    # own (SE80). The dropdown's text is its key and its text.
                    value = self._look_text(node.type, node.id, _one_line(node.text))
                    entry.update({"value": value} if value else {})
                controls.append(entry)
        controls.extend(
            {"id": container, "kind": "List", "visible_rows": len(set(rows))}
            for container, rows in read.list_rows.items())
        return controls

    def _look_tree(self, tree_id: str) -> Dict[str, Any]:
        found = self._look_facts(tree_id, {
            "nodes": lambda t: int(t.GetAllNodeKeys().Count),
            "selected_node": lambda t: str(t.SelectedNode),
        })
        if not found.get("selected_node"):
            found.pop("selected_node", None)
        if found.get("nodes", 0) >= self._LOOK_BIG_TREE:
            found["hint"] = "Find a node by its text with sap_search_tree_nodes"
        return found

    def _look_toolbar(self, toolbar) -> Dict[str, str]:
        """The active buttons of a toolbar control: what they say, by ID. A
        grid's toolbar is not listed, it has the same buttons everywhere."""
        bar = with_toolbar(toolbar)
        buttons = {}
        for i in range(min(int(bar.ToolbarButtonCount), self._LOOK_LIMITS["buttons"])):
            name = str(bar.GetToolbarButtonId(i))
            if name and bar.GetToolbarButtonEnabled(i) is not False:
                buttons[name] = _one_line(
                    str(bar.GetToolbarButtonText(i)) or str(bar.GetToolbarButtonTooltip(i)))
        return buttons

    def _look_facts(self, element_id: str, facts: Dict[str, Any]) -> Dict[str, Any]:
        """What the readers in *facts* give for the element; one that fails
        is left out."""
        found: Dict[str, Any] = {}
        try:
            element = self._session.findById(element_id)
        except Exception as e:
            logger.debug("look: %s not readable: %s", element_id, e)
            return found
        for key, read in facts.items():
            try:
                found[key] = read(element)
            except Exception as e:
                logger.debug("look: %s of %s not readable: %s", key, element_id, e)
        return found

    def _look_table(self, table_id: str) -> Dict[str, Any]:
        def selected(table):
            # Of the rows shown, by their number in the table as the other
            # tools take it. About 1 ms per row.
            first = int(table.VerticalScrollbar.Position)
            last = min(first + int(table.VisibleRowCount), int(table.RowCount))
            return ",".join(str(row) for row in range(first, last)
                            if table.GetAbsoluteRow(row).Selected)

        def columns(table):
            return [i for i in range(int(table.Columns.Count)) if table.Columns(i).Selected]

        return self._look_selection(self._look_facts(table_id, {
            "rows": lambda t: int(t.RowCount),
            "visible_rows": lambda t: int(t.VisibleRowCount),
            "first_visible_row": lambda t: int(t.VerticalScrollbar.Position),
            "selected_rows": selected,
            "selected_columns": columns,
        }))

    @staticmethod
    def _look_selection(found: Dict[str, Any]) -> Dict[str, Any]:
        """No ``selected_rows`` means that none is selected: a selection that
        could not be read is null, because a button may act on it."""
        if found and found.setdefault("selected_rows", None) == "":
            del found["selected_rows"]
        if not found.get("selected_columns"):
            found.pop("selected_columns", None)
        return found

    def _look_grid(self, grid_id: str) -> Dict[str, Any]:
        def columns(grid):
            order = grid.ColumnOrder
            count = min(int(grid.ColumnCount), self._LOOK_MAX_COLUMNS)
            return [str(order(i)) for i in range(count)]

        def selected_columns(grid):
            selected = grid.SelectedColumns
            return [str(selected(i)) for i in range(int(selected.Count))]

        found = self._look_selection(self._look_facts(grid_id, {
            "title": lambda g: _one_line(g.Title),
            "rows": lambda g: int(g.RowCount),
            "first_visible_row": lambda g: int(g.FirstVisibleRow),
            "selected_rows": lambda g: str(g.SelectedRows),
            "selected_columns": selected_columns,
            "column_count": lambda g: int(g.ColumnCount),
            "columns": columns,
        }))
        if not found.get("title"):
            found.pop("title", None)
        if found.get("column_count") == len(found.get("columns", ())):
            found.pop("column_count")  # all of them are listed
        return found

    def _look_keys(self, window: str) -> List[str]:
        """The keys sap_send_key can send that this screen accepts."""
        try:
            target = self._find_window(window)
        except Exception as e:
            logger.debug("look: keys of %s not readable: %s", window, e)
            return []
        return [self._vkey_name(key) for key in self._SENDABLE_VKEYS
                if self._vkey_allowed(target, key)]
