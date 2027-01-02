"""The steps of ``sap_act``: each one is a call of an existing tool, written
shorter.

``calls_of`` turns the list a client sends into those calls and does nothing
else: no SAP, no server, no second set of checks. The gate and the tool body
both read the list with it, so they see the same calls, and every call then
gets the checks of its own tool.

A step is an object with one verb::

    {"set": "wnd[0]/usr/ctxtMATNR", "value": "M-01"}
    {"set": "wnd[0]/usr/chkLOCKED", "value": true}
    {"focus": "wnd[0]/usr/ctxtMATNR"}
    {"press": "wnd[0]/tbar[1]/btn[8]"}
    {"key": "F8"}
    {"menu": "wnd[0]/mbar/menu[0]/menu[1]"}
    {"start": "MM03"}
    {"answer": "cancel"}
    {"cell": GRID, "row": 3, "column": "MENGE", "value": "5"}
    {"cell": GRID, "row": 3, "column": "VBELN", "do": "double_click"}
    {"rows": GRID, "select": [1, 4]}
    {"columns": GRID, "select": ["WERKS"]}
    {"toolbar": GRID, "button": "&MB_FILTER", "item": "&FILTER"}
    {"scroll": TABLE, "to": 40}
    {"node": TREE, "node_key": "          5", "do": "expand"}

It names its element by the full ID, because every check reads the ID.

``run_steps`` does the steps one after the other, with a function that makes
one call, and stops where going on would act on a screen nobody has seen.
"""

from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass
from typing import Any, Awaitable, Callable, Iterable, Mapping

ACT_TOOL = "sap_act"

#: More is a list nobody reads in a question.
MAX_STEPS = 20
#: No further step is started after this many seconds. A step that runs is
#: not cut off: SAP may take its time with the last one.
MAX_SECONDS = 40.0


#: The tools a step stands for, and the batch write that several ``set`` steps
#: replace. With --compact-tools they are left out of the tool list.
STEP_TOOLS = frozenset({
    "sap_alv_cell_action", "sap_click_tree_link", "sap_collapse_tree_node",
    "sap_double_click_cell", "sap_double_click_tree_item",
    "sap_double_click_tree_node", "sap_execute_transaction",
    "sap_expand_tree_node", "sap_handle_popup", "sap_modify_cell",
    "sap_press_alv_toolbar_button", "sap_press_button",
    "sap_scroll_table_control", "sap_select_all_rows",
    "sap_select_all_table_control_columns", "sap_select_alv_columns",
    "sap_select_alv_context_menu_item", "sap_select_checkbox",
    "sap_select_combobox_entry", "sap_select_menu", "sap_select_multiple_rows",
    "sap_select_radio_button", "sap_select_tab", "sap_select_table_row",
    "sap_select_tree_node", "sap_send_key", "sap_set_batch_fields",
    "sap_set_current_cell", "sap_set_field", "sap_set_focus", "sap_set_textedit",
})


class StepError(ValueError):
    """A list that cannot be read as steps; *number* is the step it is about,
    counted from 1, or 0 for the list as a whole."""

    def __init__(self, number: int, message: str) -> None:
        super().__init__(f"Step {number}: {message}" if number else message)
        self.number = number


@dataclass(frozen=True)
class Call:
    """One step as the call it stands for."""

    number: int
    verb: str
    #: What the verb names: an element ID, a key, a transaction code.
    target: str
    tool: str
    arguments: Mapping[str, Any]
    #: What a question and an error say beside the target.
    detail: str = ""
    #: SAP answers this step for certain, with a screen nobody has seen.
    reaches_sap: bool = False
    #: The program can have tied an action to the element: a checkbox, a
    #: radio button and a dropdown can run it at once (seen: a checkbox that
    #: left the program), and so can a cell or a selection of a grid. A text
    #: field cannot.
    may_reach_sap: bool = False
    #: The step writes a value into a field or a cell.
    writes: bool = False
    #: What has to be there for the step (``target_problem`` of the look
    #: module): the kind of control, its rows, columns, tree node.
    check: Mapping[str, Any] | None = None

    @property
    def names_element(self) -> bool:
        """Whether the target is an element ID."""
        return self.verb not in ("key", "start", "answer")

    def __str__(self) -> str:
        """The step without the value it writes, which may be a password."""
        return f"{self.verb} {self.target}{self.detail}"


def tables_of(calls: list[Call]) -> list[str]:
    """The grids and table controls the steps act in, by a row or by a cell's
    own ID: ``.../tblT/txtT-A[0,3]`` is the third row shown."""
    found: dict[str, None] = {}
    for call in calls:
        inside = _IN_A_TABLE.match(call.target) if call.names_element else None
        if inside:
            found[inside[0]] = None
        elif call.check and call.check["kind"] != "tree":
            found[call.target] = None
    return list(found)


_IN_A_TABLE = re.compile(r".*/tbl[^/]*(?=/)")


def same_call(tool: str, arguments: Mapping[str, Any]) -> str:
    """A text that is equal for two calls of one tool with equal arguments."""
    return json.dumps([tool, dict(arguments)], sort_keys=True, default=repr)


def _leaf(element_id: str) -> str:
    return element_id.strip().rsplit("/", 1)[-1]


# ---------------------------------------------------------------------------
# The verbs: each builder takes its target and the step, and gives the fields
# of the Call.
# ---------------------------------------------------------------------------

def _call(tool: str, arguments: dict[str, Any], detail: str = "", *,
          reaches: bool = False, may_reach: bool = False, writes: bool = False,
          check: dict[str, Any] | None = None) -> dict[str, Any]:
    return {"tool": tool, "arguments": arguments, "detail": detail,
            "reaches_sap": reaches, "may_reach_sap": reaches or may_reach,
            "writes": writes, "check": check}


def _set(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    leaf, value = _leaf(target), step["value"]
    if leaf.startswith("chk"):
        if not isinstance(value, bool):
            raise ValueError("a checkbox takes true or false as its value")
        return _call("sap_select_checkbox", {"checkbox_id": target, "selected": value},
                     may_reach=True, writes=True)
    if leaf.startswith("rad"):
        if value is not True:
            raise ValueError("a radio button takes true as its value; to clear "
                             "it, set another one of its group")
        return _call("sap_select_radio_button", {"radio_id": target},
                     may_reach=True, writes=True)
    _check_text(value)
    if leaf.startswith("shell"):
        # A text editor, or the dropdown or input field that is a control.
        return _call("sap_set_textedit", {"textedit_id": target, "text": value},
                     may_reach=True, writes=True)
    return _call("sap_set_field", {"field_id": target, "value": value},
                 may_reach=leaf.startswith("cmb"), writes=True)


def _check_text(value: Any) -> None:
    if not isinstance(value, str):
        # SAP GUI would convert a number its own way (1.5 arrives as 1,5).
        raise ValueError("the value has to be text, as it is typed into the field")


def _press(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    leaf = _leaf(target)
    if leaf.startswith("tabp"):
        return _call("sap_select_tab", {"tab_id": target}, reaches=True)
    if leaf.startswith(("txt", "ctxt", "pwd", "lbl", "chk", "rad", "cmb")):
        raise ValueError("'press' takes a button or a tab; for this element there are "
                         "'set' and 'focus'")
    return _call("sap_press_button", {"button_id": target}, reaches=True)


def _answer(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    """``confirm`` and ``cancel`` as in sap_handle_popup, else a button's text."""
    arguments = ({"action": target} if target in ("confirm", "cancel")
                 else {"action": "press", "button_text": target})
    return _call("sap_handle_popup", arguments, reaches=True)


#: What a cell step does besides writing, as the action of sap_alv_cell_action;
#: None for the two that have a tool of their own.
_CELL_DO: dict[str, str | None] = {
    "focus": None, "double_click": None, "click": "click", "press": "press_button",
    "f4": "f4", "context_menu": "context_menu", "toggle_total": "toggle_total",
    "enter": "enter"}
_NODE_DO = {
    "expand": "sap_expand_tree_node", "collapse": "sap_collapse_tree_node",
    "select": "sap_select_tree_node", "double_click": "sap_double_click_tree_node",
    "click": "sap_click_tree_link"}


def _is_number(value: Any) -> bool:
    return isinstance(value, int) and not isinstance(value, bool) and value >= 0


def _is_name(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip())


def _expected(step: Mapping[str, Any]) -> dict[str, Any]:
    """The ``expect`` of a step as part of its check."""
    if "expect" not in step:
        return {}
    expect = step["expect"]
    if not (isinstance(expect, dict) and expect and all(
            _is_name(key) and isinstance(value, (str, bool)) for key, value in expect.items())):
        raise ValueError("'expect' names columns of the row, each with the text you "
                         "read there")
    return {"expect": expect}


def _cell(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    if ("value" in step) == ("do" in step):
        raise ValueError("a 'cell' step has either 'value', to write it, or 'do'")
    do = step.get("do")
    if "do" in step and (not isinstance(do, str) or do not in _CELL_DO):
        raise ValueError(f"'do' of a cell is one of {', '.join(_CELL_DO)}")
    row, column = step.get("row"), step.get("column")
    without_cell = do == "enter" and "row" not in step and "column" not in step
    if not without_cell and not _is_number(row):
        raise ValueError("'row' is a row number, counted from 0")
    if not (without_cell or do == "toggle_total" and "column" not in step
            or _is_name(column)):
        raise ValueError("'column' is the name of a column")
    if without_cell and "expect" in step:
        raise ValueError("'expect' needs a row")

    where = {key: step[key] for key in ("row", "column") if key in step}
    detail = f"[{row}]" if where else ""
    if column:
        detail += f".{column}"
    check = {"kind": "grid", "rows": [row] if where else [],
             "columns": [column] if column else [], **_expected(step)}
    either = {**check, "kind": "any"}  # a table control, too
    if "value" in step:
        value = step["value"]
        if isinstance(value, bool):
            return _call("sap_alv_cell_action", {"grid_id": target, "action": "set_checkbox",
                                                 **where, "checked": value},
                         detail, may_reach=True, writes=True, check={**check, "writes": True})
        _check_text(value)
        return _call("sap_modify_cell", {"grid_id": target, **where, "value": value},
                     detail, may_reach=True, writes=True, check={**either, "writes": True})
    detail += f" {do}"
    if do == "focus":
        return _call("sap_set_current_cell", {"grid_id": target, **where}, detail,
                     may_reach=True, check=either)
    if do == "double_click":
        return _call("sap_double_click_cell", {"table_id": target, **where}, detail,
                     reaches=True, check=either)
    return _call("sap_alv_cell_action", {"grid_id": target, "action": _CELL_DO[do], **where},
                 detail, reaches=True, check=check)


def _ranges(rows: list[int]) -> str:
    """Rows in short, none left out: ``1-3,7``."""
    parts: list[list[int]] = []
    for row in sorted(set(rows)):
        if parts and row == parts[-1][1] + 1:
            parts[-1][1] = row
        else:
            parts.append([row, row])
    return ",".join(str(a) if a == b else f"{a}-{b}" for a, b in parts) or "none"


def _rows(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    rows = step["select"]
    if rows == "all":
        if "expect" in step:
            raise ValueError("'expect' goes with one selected row")
        return _call("sap_select_all_rows", {"grid_id": target}, " select all",
                     may_reach=True, check={"kind": "grid"})
    if not isinstance(rows, list) or not all(_is_number(row) for row in rows):
        raise ValueError("'select' is a list of row numbers, counted from 0, or \"all\"")
    if "expect" in step and len(rows) != 1:
        raise ValueError("'expect' goes with one selected row")
    return _call("sap_select_multiple_rows", {"table_id": target, "rows": rows},
                 f" select {_ranges(rows)}", may_reach=True,
                 # An empty list clears the selection, which only a grid can do.
                 check={"kind": "any" if rows else "grid", "rows": rows, "selects": True,
                        **_expected(step)})


def _columns(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    names = step["select"]
    if names == "all":
        return _call("sap_select_all_table_control_columns", {"table_id": target},
                     " select all", may_reach=True, check={"kind": "table"})
    if not isinstance(names, list) or not all(
            _is_name(name) and "," not in name for name in names):
        raise ValueError("'select' is a list of column names, or \"all\"")
    return _call("sap_select_alv_columns", {"grid_id": target, "columns": ",".join(names)},
                 f" select {', '.join(names) or 'none'}", may_reach=True,
                 check={"kind": "grid", "columns": names})


def _toolbar(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    button, item = step.get("button"), step.get("item")
    if not (button or item) or not all(
            _is_name(step[key]) for key in ("button", "item") if key in step):
        raise ValueError("a 'toolbar' step has 'button', 'item' (an entry of its "
                         "menu) or both")
    check = {"kind": "toolbar", **({"button": button} if button else {})}
    if not item:
        return _call("sap_press_alv_toolbar_button", {"grid_id": target, "button_id": button},
                     f" {button}", reaches=True, check=check)
    arguments = {"grid_id": target, "menu_item_id": item}
    if button:
        arguments["toolbar_button_id"] = button
    return _call("sap_select_alv_context_menu_item", arguments,
                 f" {button} > {item}" if button else f" open menu > {item}",
                 reaches=True, check=check)


def _scroll(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    if not _is_number(step["to"]):
        raise ValueError("'to' is the row to put at the top, counted from 0")
    return _call("sap_scroll_table_control", {"table_id": target, "position": step["to"]},
                 f" to {step['to']}", reaches=True, check={"kind": "table"})


def _node(target: str, step: Mapping[str, Any]) -> dict[str, Any]:
    key, do, item = step["node_key"], step["do"], step.get("item")
    if not isinstance(do, str) or do not in _NODE_DO:
        raise ValueError(f"'do' of a node is one of {', '.join(_NODE_DO)}")
    if not _is_name(key):
        raise ValueError("'node_key' is the key of the node, with its blanks")
    if "item" in step and (not _is_name(item) or do not in ("double_click", "click")):
        raise ValueError("'item' is a column name, for double_click and click")
    if do == "click" and not item:
        raise ValueError("'click' needs 'item', the column with the link")
    arguments = {"tree_id": target, "node_key": key}
    tool = _NODE_DO[do]
    if item:
        arguments["item_name"] = item
        if do == "double_click":
            tool = "sap_double_click_tree_item"
    return _call(tool, arguments, f" {do} node '{key}'" + (f" {item}" if item else ""),
                 reaches=do != "select", may_reach=True,
                 check={"kind": "tree", "node_key": key})


def _plain(tool: str, argument: str, *, reaches: bool):
    """A builder for a verb with a target and nothing else."""
    return lambda target, step: _call(tool, {argument: target}, reaches=reaches)


#: Each verb with its builder, the keys a step has beside it and the ones it
#: can have.
_VERBS: dict[str, tuple[Callable[..., dict[str, Any]], tuple[str, ...], tuple[str, ...]]] = {
    "set": (_set, ("value",), ()),
    "focus": (_plain("sap_set_focus", "element_id", reaches=False), (), ()),
    "press": (_press, (), ()),
    "key": (_plain("sap_send_key", "key", reaches=True), (), ()),
    "menu": (_plain("sap_select_menu", "menu_id", reaches=True), (), ()),
    "start": (_plain("sap_execute_transaction", "tcode", reaches=True), (), ()),
    "answer": (_answer, (), ()),
    "cell": (_cell, (), ("row", "column", "value", "do", "expect")),
    "rows": (_rows, ("select",), ("expect",)),
    "columns": (_columns, ("select",), ()),
    "toolbar": (_toolbar, (), ("button", "item")),
    "scroll": (_scroll, ("to",), ()),
    "node": (_node, ("node_key", "do"), ("item",)),
}


def _call_of(number: int, step: Any) -> Call:
    if not isinstance(step, dict):
        raise StepError(number, "a step is an object with one of "
                                f"{', '.join(_VERBS)}")
    verbs = [key for key in step if key in _VERBS]
    if len(verbs) != 1:
        raise StepError(number, f"a step has exactly one of {', '.join(_VERBS)}"
                                + (f", not {' and '.join(verbs)}" if verbs else ""))
    verb = verbs[0]
    build, needed, possible = _VERBS[verb]
    others = set(step) - {verb}
    if not set(needed) <= others or others - set(needed) - set(possible):
        keys = " and ".join(repr(key) for key in (verb, *needed))
        more = f", can have {', '.join(map(repr, possible))}," if possible else ""
        raise StepError(number, f"a {verb!r} step has {keys}{more} and nothing else")
    target = step[verb]
    if not isinstance(target, str) or not target.strip():
        raise StepError(number, f"{verb!r} takes a text that is not empty")
    try:
        return Call(number, verb, target, **build(target, step))
    except ValueError as exc:
        raise StepError(number, str(exc)) from exc


def calls_of(steps: Any) -> list[Call]:
    """The calls *steps* stands for, in order. Raises ``StepError`` for a
    list that has to be refused whole: nothing of it may run.

    One step that reaches SAP, and only as the last one: after it the
    assistant has not seen the screen the next step would act on.
    """
    if not isinstance(steps, list) or not steps:
        raise StepError(0, "steps is a list with at least one step")
    if len(steps) > MAX_STEPS:
        raise StepError(0, f"{len(steps)} steps are too many: at most {MAX_STEPS} in one call")
    calls = [_call_of(number, step) for number, step in enumerate(steps, 1)]
    for call in calls[:-1]:
        if call.reaches_sap:
            raise StepError(call.number, (
                f"{call.verb!r} is sent to SAP, which answers with a screen you "
                "have not seen, so it can only be the last step. End the list "
                "there and go on from the screen in the result"))
    return calls


# ---------------------------------------------------------------------------
# Running them
# ---------------------------------------------------------------------------

#: What a tool's error says when nothing was sent: it was refused before.
_NOT_SENT_CODES = frozenset({
    "element_not_found", "window_covered", "popup_needs_an_answer", "focus_not_set",
    "no_such_button", "popup_changed", "no_popup"})
_NOT_SENT_STATUS = frozenset({"rejected", "cancelled"})


def _was_not_sent(result: Mapping[str, Any]) -> bool:
    return (result.get("error_code") in _NOT_SENT_CODES
            or result.get("status") in _NOT_SENT_STATUS
            or "available_keys" in result)


def written_cells(calls: list[Call]) -> set[str]:
    """The cells the steps write, as a frame names them (``_shown_cells`` of
    the look module). The ID of a cell in a table control ends in
    ``[column,row]``."""
    found = set()
    for call in calls:
        if call.verb == "cell":
            found.add(f"{call.target}[{call.arguments.get('row')},{call.arguments.get('column')}]")
        elif cell := _TABLE_CELL.fullmatch(call.target):
            found.add(f"{cell[1]}[{cell[3]},{cell[2]}]")
    return found


_TABLE_CELL = re.compile(r"(?:.*/)?(wnd\[[0-9]\]/.*/tbl[^/]*)/.*\[([0-9]+),([0-9]+)\]")


def what_changed(before: Mapping[str, Any], after: Mapping[str, Any],
                 written: Iterable[str] = ()) -> str:
    """What is different in two frames of the screen, '' for nothing. Only
    what both frames have is compared, and not the cells in *written*."""
    if before.get("session") != after.get("session"):
        return "another SAP session is attached, or another user is logged on"
    if before.get("window") != after.get("window"):
        return f"{after.get('window')} is on top now"
    if before.get("screen") != after.get("screen"):
        return "SAP went to another screen"
    if after.get("error") and before.get("error") != after["error"]:
        return f"SAP answered: {after['error']}"
    if "elements" in before and "elements" in after \
            and before["elements"] != after["elements"]:
        return "SAP showed the screen with other fields"
    for tables in ("named", "tables"):
        if tables in before and tables in after and before[tables] != after[tables]:
            return "the rows of a table moved, or it has more or fewer of them"
    # A table that was sorted has as many rows as before, in the same place.
    old, new = before.get("cells") or {}, after.get("cells") or {}
    if any(old[cell] != new[cell] for cell in (old.keys() & new.keys()).difference(written)):
        return "a table shows something else in its cells"
    return ""


async def run_steps(
    calls: list[Call], *,
    run: Callable[[Call], Awaitable[Mapping[str, Any]]],
    frame: Callable[[bool], Awaitable[Mapping[str, Any]]],
    asks_apart: bool = False,
    clock: Callable[[], float] = time.monotonic,
) -> tuple[dict[str, Any], Mapping[str, Any], Mapping[str, Any]]:
    """Do *calls* in order; (what came of it, the result of the last one done,
    the frame before the first one).

    *run* makes one call and returns its result. *frame* reads what must
    stay the same from step to step: the session, the window on top, the
    screen, SAP's error message, where the tables stand that the steps name
    and, when asked for, which elements there are and which of them take
    input.

    With *asks_apart* the user is asked before the last step, so the list
    stops before it: on MCP 2026-07-28 the whole call runs again when the
    answer arrives, and the steps before the question would run twice.

    ``outcome`` is ``done``; ``stopped`` when a step was refused or the
    screen is not the one the steps were made for any more; or ``unknown``
    when a step that goes to SAP failed and may have got there. ``steps`` has
    one word per step: ``ok``, ``failed`` or ``not_run``.
    """
    began = clock()
    states = ["not_run"] * len(calls)
    result: Mapping[str, Any] = {}
    # The elements are read only where a step can change them.
    before = await frame(any(call.may_reach_sap for call in calls[:-1]))

    def ended(outcome: str, call: Call, error: str, **more: Any):
        return {"outcome": outcome, "steps": states, "step": call.number,
                "error": error, **more}, result, before

    for index, call in enumerate(calls):
        if index:
            last = calls[index - 1]
            try:
                changed = what_changed(before, await frame(last.may_reach_sap),
                                       written_cells(calls[:index]))
            except Exception as exc:  # noqa: BLE001 - said in the result
                changed = f"the screen could not be read ({exc})"
            if changed:
                return ended("stopped", call, (
                    f"Stopped before step {call.number}: after step {last.number} "
                    f"({last}) {changed}. Work out the rest from 'look'."))
            if clock() - began > MAX_SECONDS:
                return ended("stopped", call, (
                    f"Stopped before step {call.number}: the steps took more than "
                    f"{MAX_SECONDS:.0f} seconds. The ones before it are done."))
            if asks_apart and call is calls[-1]:
                return ended("stopped", call, (
                    f"Stopped before step {call.number} ({call}): the user is asked "
                    "before it, so it is a call of its own. The steps before it are "
                    "done. Send it as the only step, with the screen_id in 'look'."),
                    error_code="asks_the_user")
        try:
            result = await run(call)
            error = result.get("error")
            sent = call.reaches_sap and not _was_not_sent(result)
        except Exception as exc:  # noqa: BLE001 - said in the result
            result, error, sent = {}, str(exc) or type(exc).__name__, call.reaches_sap
        if not error:
            states[index] = "ok"
            continue
        states[index] = "failed"
        text = f"Step {call.number} ({call}): {str(error).rstrip('.')}."
        more = {key: result[key] for key in ("error_code", "available_keys", "found")
                if key in result}
        if sent:
            return ended("unknown", call, (
                f"{text} It may have reached SAP all the same: read 'look' before "
                "you repeat it."), **more)
        return ended("stopped", call, text, **more)
    return {"outcome": "done", "steps": states}, result, before
