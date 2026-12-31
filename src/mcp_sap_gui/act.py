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

It names its element by the full ID, because every check reads the ID.

``run_steps`` does the steps one after the other, with a function that makes
one call, and stops where going on would act on a screen nobody has seen.
"""

from __future__ import annotations

import json
import time
from dataclasses import dataclass
from typing import Any, Awaitable, Callable, Mapping

ACT_TOOL = "sap_act"

#: More is a list nobody reads in a question.
MAX_STEPS = 20
#: No further step is started after this many seconds. A step that runs is
#: not cut off: SAP may take its time with the last one.
MAX_SECONDS = 40.0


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

    @property
    def reaches_sap(self) -> bool:
        """Whether SAP answers this step for certain, with a screen nobody
        has seen."""
        return self.verb in _REACH_SAP

    @property
    def may_reach_sap(self) -> bool:
        """Whether the program can have tied an action to this element: a
        checkbox, a radio button and a dropdown can run it at once (seen: a
        checkbox that left the program). A text field cannot."""
        return self.reaches_sap or (
            self.verb == "set" and _leaf(self.target).startswith(("chk", "rad", "cmb")))

    def __str__(self) -> str:
        """The step without the value it writes, which may be a password."""
        return f"{self.verb} {self.target}"


def same_call(tool: str, arguments: Mapping[str, Any]) -> str:
    """A text that is equal for two calls of one tool with equal arguments."""
    return json.dumps([tool, dict(arguments)], sort_keys=True, default=repr)


def _leaf(element_id: str) -> str:
    return element_id.strip().rsplit("/", 1)[-1]


def _set(target: str, value: Any) -> tuple[str, dict[str, Any]]:
    leaf = _leaf(target)
    if leaf.startswith("chk"):
        if not isinstance(value, bool):
            raise ValueError("a checkbox takes true or false as its value")
        return "sap_select_checkbox", {"checkbox_id": target, "selected": value}
    if leaf.startswith("rad"):
        if value is not True:
            raise ValueError("a radio button takes true as its value; to clear "
                             "it, set another one of its group")
        return "sap_select_radio_button", {"radio_id": target}
    if not isinstance(value, str):
        # SAP GUI would convert a number its own way (1.5 arrives as 1,5).
        raise ValueError("the value has to be text, as it is typed into the field")
    if leaf.startswith("shell"):
        return "sap_set_textedit", {"textedit_id": target, "text": value}
    return "sap_set_field", {"field_id": target, "value": value}


def _press(target: str) -> tuple[str, dict[str, Any]]:
    if _leaf(target).startswith("tabp"):
        return "sap_select_tab", {"tab_id": target}
    return "sap_press_button", {"button_id": target}


def _answer(target: str) -> tuple[str, dict[str, Any]]:
    """``confirm`` and ``cancel`` as in sap_handle_popup, else a button's text."""
    if target in ("confirm", "cancel"):
        return "sap_handle_popup", {"action": target}
    return "sap_handle_popup", {"action": "press", "button_text": target}


#: Each verb with the call it stands for, and the keys a step has beside it.
_VERBS: dict[str, tuple[Callable[..., tuple[str, dict[str, Any]]], tuple[str, ...]]] = {
    "set": (_set, ("value",)),
    "focus": (lambda target: ("sap_set_focus", {"element_id": target}), ()),
    "press": (_press, ()),
    "key": (lambda target: ("sap_send_key", {"key": target}), ()),
    "menu": (lambda target: ("sap_select_menu", {"menu_id": target}), ()),
    "start": (lambda target: ("sap_execute_transaction", {"tcode": target}), ()),
    "answer": (_answer, ()),
}
_REACH_SAP = frozenset({"press", "key", "menu", "start", "answer"})


def _call_of(number: int, step: Any) -> Call:
    if not isinstance(step, dict):
        raise StepError(number, "a step is an object with one of "
                                f"{', '.join(_VERBS)}")
    verbs = [key for key in step if key in _VERBS]
    if len(verbs) != 1:
        raise StepError(number, f"a step has exactly one of {', '.join(_VERBS)}"
                                + (f", not {' and '.join(verbs)}" if verbs else ""))
    verb = verbs[0]
    build, others = _VERBS[verb]
    if set(step) - {verb} != set(others):
        keys = " and ".join(repr(key) for key in (verb, *others))
        raise StepError(number, f"a {verb!r} step has {keys} and nothing else")
    target = step[verb]
    if not isinstance(target, str) or not target.strip():
        raise StepError(number, f"{verb!r} takes a text that is not empty")
    try:
        tool, arguments = build(target, *(step[key] for key in others))
    except ValueError as exc:
        raise StepError(number, str(exc)) from exc
    return Call(number, verb, target, tool, arguments)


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


def what_changed(before: Mapping[str, Any], after: Mapping[str, Any]) -> str:
    """What is different in two frames of the screen, '' for nothing. Only
    what both frames have is compared."""
    if before.get("window") != after.get("window"):
        return f"{after.get('window')} is on top now"
    if before.get("screen") != after.get("screen"):
        return "SAP went to another screen"
    if after.get("error") and before.get("error") != after["error"]:
        return f"SAP answered: {after['error']}"
    if "elements" in before and "elements" in after \
            and before["elements"] != after["elements"]:
        return "SAP showed the screen with other fields"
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
    stay the same from step to step: the window on top, the screen, SAP's
    error message and, when asked for, which elements there are and which
    of them take input.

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
                changed = what_changed(before, await frame(last.may_reach_sap))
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
        more = {key: result[key] for key in ("error_code", "available_keys") if key in result}
        if sent:
            return ended("unknown", call, (
                f"{text} It may have reached SAP all the same: read 'look' before "
                "you repeat it."), **more)
        return ended("stopped", call, text, **more)
    return {"outcome": "done", "steps": states}, result, before
