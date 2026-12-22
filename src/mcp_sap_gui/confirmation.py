"""Confirmation points: blocking user confirmation before write operations.

A *confirmation point* is a named category of write operations that requires a
blocking ``ctx.elicit`` round-trip to the user before the server executes it.
Points are resolved per MCP session (``sap_set_confirmation_points``) on top of
an immutable server floor (``--confirm``).  ``save`` is always on and can never
be removed.

``ConfirmationMiddleware`` is the single chokepoint.  It is registered AFTER
``AuditMiddleware`` so that a blocked call still produces an audit line
(``add_middleware`` order is outermost-first), and it also covers the
``--code-mode`` sandbox because ``FastMCP.call_tool`` re-enters the middleware
chain.

Three consequences of running as middleware, all handled here:

* The gate runs BEFORE the tool lookup, so a name no tool has, or a tool the
  server profile hides, would be asked about and refused afterwards.  The
  lookup is made here first and such a call is refused in FastMCP's words.
* The gate runs BEFORE the tool body, i.e. before ``_check_write()`` and
  ``_enforce_transaction_policy()``.  Those checks are re-run here so a call
  that was going to be rejected is rejected without prompting the user.
* Blocking must ``raise`` (not return a bare ``ToolResult``): a content-only
  result fails fastmcp's outputSchema validation for ``-> dict`` tools.

The middleware never touches COM; every SAP operation still happens inside the
tool body on the single-threaded COM executor.
"""

from __future__ import annotations

import contextvars
import inspect
import json
import logging
import os
import time
import uuid
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any, Callable, Iterable, Mapping

import mcp.types
from fastmcp.exceptions import McpError, NotFoundError, ToolError
from fastmcp.server.elicitation import handle_elicit_accept, parse_elicit_response_type
from fastmcp.server.middleware import CallNext, Middleware, MiddlewareContext
from fastmcp.server.providers.addressing import parse_hashed_backend_name
from fastmcp.tools import InputRequiredToolResult, ToolResult
from mcp.server.request_state import AESGCMRequestStateCodec, InvalidRequestState
from mcp_types import ElicitRequest, ElicitRequestFormParams, InputRequiredResult
from mcp_types.version import MODERN_PROTOCOL_VERSIONS

from .audit import logger as audit_logger
from .preview import _normalize_fields, _overflow_line

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Point taxonomy
# ---------------------------------------------------------------------------

#: Always on, never settable, never removable.  Asked in the tool bodies, not
#: by this middleware: F11 / Save in ``sap_send_key``, the Save toolbar button
#: in ``sap_press_button`` (both through the server's ``_gated_save``) and
#: save-shaped popup answers in ``sap_handle_popup`` / ``sap_press_button``.
SAVE_POINT = "save"

#: Points a session or the ``--confirm`` floor may activate.
SETTABLE_POINTS: tuple[str, ...] = (
    "batch_fields",
    "field_writes",
    "transactions",
    "all_writes",
    "attach",
)

#: Not a yes/no gate: ``sap_connect_existing`` asks in its tool body which
#: session to attach to (a choice dialog), so no tool maps to it here.
ATTACH_POINT = "attach"

ALL_POINTS: tuple[str, ...] = (SAVE_POINT, *SETTABLE_POINTS)

#: Points the launch option ``--client-approves`` may name. Only ``save``
#: for now: it is the one point a script cannot avoid; the others are on
#: only when someone turns them on.
LAUNCH_APPROVABLE_POINTS: tuple[str, ...] = (SAVE_POINT,)

#: Who approved an accepted question (``approved_by`` in the audit log): a
#: person answered the dialog, or the launch option answers for its points.
APPROVED_BY_USER = "user"
APPROVED_BY_LAUNCH = "launch"

#: The approvers a yes may name. A gate goes on only for one of them: any
#: other value, an empty ``approved_by`` included, is refused (fail closed).
APPROVERS = (APPROVED_BY_USER, APPROVED_BY_LAUNCH)


def confirmed_key(approved_by: str) -> str:
    """The result key that says an approved call was approved, and by whom:
    ``confirmed_by_launch`` under ``--client-approves``, else
    ``confirmed_by_user``."""
    if approved_by == APPROVED_BY_LAUNCH:
        return "confirmed_by_launch"
    return "confirmed_by_user"

#: Static tool -> point map.  ``all_writes`` is resolved from the tool's
#: ``write`` tag instead, so a newly added write tool is covered automatically.
POINT_BY_TOOL: dict[str, str] = {
    "sap_execute_transaction": "transactions",
    "sap_set_batch_fields": "batch_fields",
    "sap_set_field": "field_writes",
    "sap_modify_cell": "field_writes",
    "sap_set_textedit": "field_writes",
    "sap_select_checkbox": "field_writes",
    "sap_select_radio_button": "field_writes",
    "sap_select_combobox_entry": "field_writes",
}

#: The SAP-standard Save button on the system toolbar.  Pressing it reaches the
#: same code path as F11, so it hits the ``save`` point too — otherwise
#: ``sap_press_button`` is a complete bypass of the save gate.  Like F11, it
#: is asked in the tool body (server ``_gated_save``), not by the middleware:
#: the question is bound to the screen and read again just before the press.
#: Menu paths (System -> Save) and ALV/app-toolbar Save buttons remain a
#: documented gap: their IDs are positional and locale-dependent, so there is
#: no reliable static ID to match.
#: Popups: sap_handle_popup and sap_press_button (on a button outside wnd[0])
#: ask in their tool bodies before a press that may save (a Save button, or
#: Yes/OK on a popup about saving) and before any answer but Cancel to a popup
#: question the tool cannot read, using the sap_send_key Save prompt.
#: sap_send_key sends its key to the window on top and refuses a key that
#: would answer such a popup (popup_needs_an_answer).
#: Matched by suffix, so a popup's own tbar[0]/btn[11] (e.g. wnd[1]) also hits
#: the gate. Intentional: over-prompting on a dialog errs on the safe side.
_SAVE_BUTTON_SUFFIX = "tbar[0]/btn[11]"

#: Human one-liners for the elicitation prompt.
_TOOL_ACTIONS: dict[str, str] = {
    "sap_execute_transaction": "start an SAP transaction",
    "sap_set_batch_fields": "write several fields at once",
    "sap_set_field": "write a value into a screen field",
    "sap_modify_cell": "write a value into a table/grid cell",
    "sap_set_textedit": "replace the contents of a text editor",
    "sap_select_checkbox": "change a checkbox",
    "sap_select_radio_button": "select a radio button",
    "sap_select_combobox_entry": "change a dropdown selection",
    "sap_press_button": "press a button",
    "sap_alv_cell_action": "act on a grid cell",
}


def is_save_button(button_id: Any) -> bool:
    """Return True when *button_id* addresses the Save toolbar button."""
    if not isinstance(button_id, str):
        return False
    normalized = button_id.strip().replace("\\", "/").lower()
    return normalized.endswith(_SAVE_BUTTON_SUFFIX)


def effective_points(
    floor: Iterable[str] | None,
    session_points: Iterable[str] | None,
) -> set[str]:
    """Return the points active for a session: floor + session + ``save``."""
    return {SAVE_POINT} | set(floor or ()) | set(session_points or ())


def points_with_provenance(
    floor: Iterable[str] | None,
    session_points: Iterable[str] | None,
) -> list[dict[str, str]]:
    """Return the effective points, each tagged with where it came from.

    ``server-floor`` wins over ``session`` because a floor point stays active
    whether or not the session also asked for it.
    """
    floor_set = set(floor or ())
    rows: list[dict[str, str]] = []
    for point in sorted(effective_points(floor_set, session_points)):
        if point == SAVE_POINT:
            source = "always-on"
        elif point in floor_set:
            source = "server-floor"
        else:
            source = "session"
        rows.append({"point": point, "source": source})
    return rows


def is_effective_write(tool_name: str, args: Mapping[str, Any], tags: Iterable[str]) -> bool:
    """Return True when this *call* actually mutates (arg-aware, not tag-only).

    ``sap_get_tree_node_children`` is ``write``-tagged but only mutates when
    ``expand=True`` — its own ``_check_write()`` is conditional in the same way,
    so gating the read form would both prompt and (in read-only mode) reject a
    call the server otherwise allows.
    """
    if "write" not in set(tags):
        return False
    if tool_name == "sap_get_tree_node_children":
        return bool(args.get("expand", False))
    return True


def point_for_call(
    tool_name: str,
    args: Mapping[str, Any],
    active_points: Iterable[str],
    tags: Iterable[str],
) -> str | None:
    """Resolve the confirmation point that gates this call, or ``None``.

    The ``save`` point is not resolved here: F11 (``sap_send_key``) and the
    Save button (``sap_press_button``) ask in their tool bodies, bound to the
    screen. Under ``all_writes`` both ask that point first, then the save.
    """
    active = set(active_points)

    mapped = POINT_BY_TOOL.get(tool_name)
    if tool_name == "sap_alv_cell_action" and args.get("action") == "set_checkbox":
        # The one action of that tool that writes a value, as
        # sap_select_checkbox and sap_modify_cell do.
        mapped = "field_writes"
    if mapped is not None and mapped in active:
        return mapped

    if "all_writes" in active and is_effective_write(tool_name, args, tags):
        return "all_writes"

    return None


# ---------------------------------------------------------------------------
# Prompt rendering
# ---------------------------------------------------------------------------

def _prompt_fields(tool_name: str, args: Mapping[str, Any]) -> Mapping[str, Any]:
    """Map tool arguments onto the ``field -> value`` lines shown to the user."""
    if tool_name == "sap_set_batch_fields":
        fields = args.get("fields")
        return fields if isinstance(fields, Mapping) else {}
    if tool_name == "sap_set_field":
        return {args.get("field_id", "?"): args.get("value", "")}
    if tool_name == "sap_set_textedit":
        return {args.get("textedit_id", "?"): args.get("text", "")}
    if tool_name == "sap_modify_cell":
        cell = f"{args.get('grid_id', '?')}[{args.get('row', '?')}].{args.get('column', '?')}"
        return {cell: args.get("value", "")}
    if tool_name == "sap_select_checkbox":
        return {args.get("checkbox_id", "?"): args.get("selected", True)}
    if tool_name == "sap_select_radio_button":
        return {args.get("radio_id", "?"): "selected"}
    if tool_name == "sap_select_combobox_entry":
        return {args.get("combobox_id", "?"): args.get("key_or_value", "")}
    if tool_name == "sap_execute_transaction":
        return {"transaction": args.get("tcode", "")}
    if tool_name == "sap_press_button":
        return {"button": args.get("button_id", "")}
    if tool_name == "sap_alv_cell_action":
        cell = f"{args.get('grid_id', '?')}[{args.get('row', '?')}].{args.get('column', '?')}"
        action = args.get("action", "?")
        if action == "set_checkbox":
            return {cell: args.get("checked")}
        return {cell: action}
    # all_writes catch-all: show the raw arguments.  _normalize_fields masks
    # password-like keys and clips long values, so this is safe to render.
    return {k: v for k, v in args.items() if k != "ctx"}


#: An elicitation is a modal prompt, not a report: past ~15 rows the user is
#: scrolling a dialog to find the approve button.  The full list is
#: sap_preview's job; preview.py keeps its own (larger) cap for that.
_MAX_PROMPT_FIELD_ROWS = 15


def build_prompt(tool_name: str, args: Mapping[str, Any], point: str) -> str:
    """Render the elicitation message for a gated call."""
    action = _TOOL_ACTIONS.get(tool_name, "perform a write operation in SAP")
    lines = [
        f"Confirmation point '{point}' is active.",
        f"The agent wants to {action} via {tool_name}.",
    ]

    rows, overflow = _normalize_fields(_prompt_fields(tool_name, args))
    if len(rows) > _MAX_PROMPT_FIELD_ROWS:
        overflow += len(rows) - _MAX_PROMPT_FIELD_ROWS
        rows = rows[:_MAX_PROMPT_FIELD_ROWS]
    if rows:
        lines.append("")
        lines.extend(f"  {label} = {value}" for label, value in rows)
        if overflow:
            lines.append(f"  {_overflow_line(overflow)}")
        lines.append("")

    lines.append("Do you want to proceed?")
    return "\n".join(lines)


def build_relax_prompt(points: Iterable[str]) -> str:
    """Render the elicitation message for disabling confirmation points."""
    names = ", ".join(sorted(points))
    return (
        f"The agent asks to disable confirmation for: {names}. "
        "Those operations would then run without asking you first. "
        "Allow?"
    )


# ---------------------------------------------------------------------------
# Audit
# ---------------------------------------------------------------------------

#: Nobody reads a dialog and answers it this fast: an answer quicker than
#: this came from the client, which showed no dialog. Live on 2026-10-19 the
#: Claude Code desktop app answered "decline" in 7-13 ms, in auto and in
#: manual mode, while the Claude Code CLI showed the dialog.
NO_DIALOG_MS = 250.0


async def timed_elicit(ctx: Any, **kwargs: Any) -> tuple[Any, float]:
    """``ctx.elicit(**kwargs)`` and how long the answer took, in ms."""
    start = time.perf_counter()
    result = await ctx.elicit(**kwargs)
    return result, (time.perf_counter() - start) * 1000


# --- When no person answered ------------------------------------------------
#
# Three cases end without a person's answer: the client cannot show the
# question at all, it answered no without showing it, or it answered yes
# without showing it. Each gets one sentence that says which, then the gate's
# remedy (what can be done instead), then the docs section. A gate passes
# only its remedy to ask_user; it words nothing else about the client.

#: The docs section these refusals point to: what the user can do when the
#: client cannot show the server's question. Never a launch option or a
#: setting. tests/test_refusal_text.py checks that the page and anchor exist.
NO_DIALOG_DOCS = (
    "https://github.com/kts982/mcp-sap-gui/blob/master/docs/"
    "CONFIRMATIONS.md#clients-that-cannot-show-the-questions"
)

#: The remedies, by gate. For a save the simplest one needs no setting and
#: keeps the person in charge: the entries are on the screen.
REMEDY_SAVE = (
    " The entries are on the screen: the user can press Save in SAP GUI. "
    "Tell the user."
)
REMEDY_POPUP = (
    " The popup is on the screen: the user can answer it in SAP GUI. Tell "
    "the user."
)
# Without the first sentence the agent offered to turn the point off, which
# needs the same question (a --confirm point never goes).
REMEDY_POINT = " A confirmation point cannot be turned off here either. Tell the user."
REMEDY_RELAX = " Tell the user."
REMEDY_ATTACH = (
    " Ask the user in the chat which SAP system to use, then call "
    "sap_connect_existing(system='SID') (or system='SID/client')."
)


def _closing(remedy: str) -> str:
    return f"{remedy} More: {NO_DIALOG_DOCS}"


def cannot_show_note(remedy: str = "") -> str:
    """The sentence for a client that cannot show the server's question (the
    Claude desktop app's Chat and Cowork tabs)."""
    return " This client cannot show the server's question." + _closing(remedy)


def no_dialog_note(elapsed_ms: float, remedy: str = "") -> str:
    """A sentence for a decline that came back too fast for a person, else ''.

    The decline still counts (fail closed); the note keeps the error from
    claiming that the user declined, and tells the agent what to do.
    """
    if elapsed_ms >= NO_DIALOG_MS:
        return ""
    return (
        f" The client answered in {elapsed_ms:.0f} ms without showing a "
        "dialog, so no person saw this request." + _closing(remedy)
    )


def fast_yes_note(elapsed_ms: float, remedy: str = "") -> str:
    """The sentence for a yes that came back too fast for a person.

    No person can read a dialog, tick its box and press Accept this fast, so
    the yes came from the client (or something answering for it) and is
    refused: a gate exists so that a person approves.
    """
    return (
        f" The client answered yes in {elapsed_ms:.0f} ms without showing a "
        "dialog, so no person approved this, and it counts as declined."
        + _closing(remedy)
    )


def script_note(tool: str, outer: str) -> str:
    """The sentence for a tool that a code-mode script called on MCP
    2026-07-28. The client is not at fault and can show questions: the remedy
    is the direct call, so no client remedy and no docs section follow."""
    return (
        f" {tool} was called from a script ({outer}). On MCP 2026-07-28 a "
        f"script cannot ask the user: call {tool} directly."
    )


def log_confirmation_event(point: str, tool: str, outcome: str,
                           elapsed_ms: float | None = None,
                           client_answer: str | None = None,
                           approved_by: str | None = None) -> None:
    """Emit a confirmation outcome to the audit log.

    AuditMiddleware records only whether the call failed, not which point
    prompted or what the user answered — this is the only record of that.
    ``elapsed_ms`` is how long the answer took; ``no_dialog`` marks one that
    came back faster than a person can answer (``NO_DIALOG_MS``), and
    ``client_answer`` what the client said when that answer was overruled.
    ``approved_by`` says who approved an accepted question: ``user`` (a
    person) or ``launch`` (``--client-approves``).
    """
    line: dict[str, Any] = {
        "event": "confirmation",
        "ts": datetime.now(timezone.utc).isoformat(),
        "point": point,
        "tool": tool,
        "outcome": outcome,
    }
    if elapsed_ms is not None:
        line["elapsed_ms"] = round(elapsed_ms, 1)
        if elapsed_ms < NO_DIALOG_MS:
            line["no_dialog"] = True
    if client_answer is not None:
        line["client_answer"] = client_answer
    if approved_by is not None:
        line["approved_by"] = approved_by
    audit_logger.info(json.dumps(line, default=str))


@dataclass
class Answer:
    """What ask_user found out.

    ``yes`` is true only when a person approved (or picked a valid option).
    ``action`` is the client's action, ``decline`` for an overruled fast yes,
    or ``invalid`` for an accepted answer that is not one of the options.
    ``note`` is empty when a person answered; otherwise it explains why no
    person did, for the caller to append to its error. ``approved_by`` says
    who approved a yes (``APPROVED_BY_USER`` or ``APPROVED_BY_LAUNCH``) and
    is empty otherwise.

    ``action`` is ``CANNOT_ASK`` when no question could be asked at all, and
    ``cannot_ask`` then says why (``NO_QUESTION_CLIENT``, ``_SCRIPT`` or
    ``_PROTOCOL``). It is not a yes, so a caller that does not look at it
    still fails closed; a gate words it as "could not be asked", not as a
    decline.
    """

    yes: bool
    action: str
    data: Any
    elapsed_ms: float
    note: str
    approved_by: str = ""
    cannot_ask: str = ""


#: Answer.action when no question could be asked.
CANNOT_ASK = "cannot_ask"
#: Why (Answer.cannot_ask): the client cannot show questions; a code-mode
#: script called the tool; this protocol version has no way to ask it.
NO_QUESTION_CLIENT = "client"
NO_QUESTION_SCRIPT = "script"
NO_QUESTION_PROTOCOL = "protocol"


class _NoQuestionError(Exception):
    """Raised below ask_user where no question can be asked; ask_user turns
    it into an Answer, logs it and words it. *note* is the finished sentence
    where the reason has its own (a script), else ask_user builds it."""

    def __init__(self, reason: str, detail: str, note: str = "") -> None:
        super().__init__(detail)
        self.reason = reason
        self.note = note


def _is_true(data: Any) -> bool:
    return data is True


# ---------------------------------------------------------------------------
# Protocol eras
# ---------------------------------------------------------------------------
#
# A handshake-era connection (MCP 2025-11-25 and older) asks with
# ctx.elicit(): the server sends elicitation/create and waits. MCP 2026-07-28
# has no server-to-client requests: a tool asks by returning an
# InputRequiredResult, and the client shows the dialog and calls the tool
# again, with the answer in input_responses and our request_state echoed
# back. The SDK seals request_state (AES-GCM, bound to the tool, its
# arguments and a TTL), so a client cannot forge or edit it. In it we record
# which questions we asked and when; an answer counts only for a question we
# asked, and only once.


def is_modern(ctx: Any) -> bool:
    """True on an MCP 2026-07-28 connection (questions go by MRTR)."""
    rc = getattr(ctx, "request_context", None)
    return getattr(rc, "protocol_version", None) in MODERN_PROTOCOL_VERSIONS


@dataclass
class Ask:
    """A question for a 2026-07-28 client. The tool returns ``result`` (the
    middleware wraps it in ``InputRequiredToolResult``); the client shows the
    dialog and calls the tool again with the answer."""

    result: InputRequiredResult


#: Approvals already counted, as (nonce, gate): an answer is used once, even
#: if a client sends the same sealed state and answer again within its TTL.
_CONSUMED: set[tuple[str, str]] = set()
_ROUND_STATE = "mcp_sap_gui.confirmation_round"
#: Outcomes logged before an answer exists, so without elapsed_ms.
_UNTIMED = frozenset({"asked", "unsolicited_answer", "replayed"})

#: For an answer whose question is out of date (see ``shown`` in ask_user).
CHANGED_NOTE = (
    " What the question showed changed before the answer arrived (another "
    "popup, screen or session list), so the answer does not apply. Read the "
    "screen again and repeat the call if it is still wanted."
)


def _canonical(value: Any) -> Any:
    """``value`` as it reads back from the sealed JSON state."""
    return json.loads(json.dumps(value, default=str))


async def _round_state(ctx: Any) -> dict[str, Any]:
    """This call's question state: shared by the middleware and the tool body
    within one round, carried to the next round in request_state."""
    if _ARG_STATE.get() is not _ARG_STATE_UNSET:
        # DSH compat answer round: the sealed token of this call is the only
        # source of the state — never an earlier request's state store. A
        # token that did not open leaves None here: the state starts fresh,
        # so an answer counts for no question and the question is asked again.
        state = _COMPAT_STATE.get()
        if state is None:
            raw = _ARG_STATE.get()
            try:
                state = json.loads(raw) if raw else None
            except (TypeError, ValueError):
                state = None
            if not isinstance(state, dict):
                state = {"nonce": uuid.uuid4().hex, "asked": {}, "approved": []}
            _COMPAT_STATE.set(state)
        return state
    state = await ctx.get_state(_ROUND_STATE)
    if state is None:
        state = {"nonce": uuid.uuid4().hex, "asked": {}, "approved": []}
        raw = getattr(ctx, "request_state", None)
        if raw:
            try:
                state = json.loads(raw)
            except (TypeError, ValueError):
                pass  # not ours; the SDK rejects a state it did not seal
        await ctx.set_state(_ROUND_STATE, state, serializable=False)
    return state


#: The tool the client called, set by ConfirmationMiddleware on the outermost
#: call. A tool that code mode's ``execute`` calls runs in the same task, so
#: it sees ``execute`` here. (The request context does not say: on a nested
#: call it carries no tool name.)
_OUTER_TOOL: contextvars.ContextVar[str | None] = contextvars.ContextVar(
    "mcp_sap_gui_outer_tool", default=None,
)


#: When the outermost call reached ConfirmationMiddleware. On MCP 2026-07-28
#: an answer is timed from the question to the arrival of the call that
#: carries it, not to the point where the re-run tool reaches the question:
#: its SAP reads and any wait for the COM thread are the server's time, and
#: would let an instant yes from the client pass as a person's.
_ARRIVED: contextvars.ContextVar[float | None] = contextvars.ContextVar(
    "mcp_sap_gui_arrived", default=None,
)


# ---------------------------------------------------------------------------
# DSH compat (``--dsh-compat`` / MCP_SAP_GUI_DSH_COMPAT=1)
# ---------------------------------------------------------------------------
#
# Some MCP hosts (DSH, for one) speak MCP 2026-07-28 but their client SDK
# declares no elicitation capability and cannot read an ``input_required``
# tool result either: it would treat that result as an elicitation request
# and fail. A gated call would therefore never get a question to the person.
#
# With ``--dsh-compat`` the question travels as ordinary tool content: the
# middleware turns the ``InputRequiredToolResult`` into a plain ``ToolResult``
# whose JSON says which gate is asked, the question text and the sealed
# ``_request_state``. The assistant relays the question to the user and calls
# the same tool again with the same arguments plus ``_input_responses``
# (``{"<gate>": {"action": "accept"|"decline"}}``) and the ``_request_state``
# echoed back. The middleware strips both arguments before the tool body, so
# the tool never sees them. Everything the sealed state guards stays in
# force: an answer counts only for a question the server asked, only once,
# only for the screen it was asked on, and a yes faster than a person can
# give one is refused as before. Off by default: with the option off the
# behaviour is unchanged.
_DSH_COMPAT: bool = False

#: The environment switch of the DSH compat channel.
DSH_COMPAT_ENV = "MCP_SAP_GUI_DSH_COMPAT"


def set_dsh_compat(enabled: bool) -> None:
    """Turn the two-round tool-argument confirmation on or off. Called once
    at start-up from ``server.py``; never from a tool."""
    global _DSH_COMPAT
    _DSH_COMPAT = bool(enabled)


def dsh_compat_from_env(environ: Mapping[str, str]) -> bool:
    """Read ``MCP_SAP_GUI_DSH_COMPAT`` (1/true/yes/on)."""
    return environ.get(DSH_COMPAT_ENV, "").strip().lower() in {
        "1", "true", "yes", "on"}


#: DSH compat: the answer round carries the confirmation in tool arguments
#: instead of the SDK's ``ctx.input_responses``. The middleware extracts and
#: strips them at its entry (they never reach a tool body) and puts them
#: here for ``_round_state`` and ``_modern_answer``.
_ARG_INPUT: contextvars.ContextVar[dict] = contextvars.ContextVar(
    "mcp_sap_gui_arg_input", default={},
)
#: Marks a call that carries no compat arguments (the answer round sets a
#: string, or None when its token did not open).
_ARG_STATE_UNSET: Any = object()
_ARG_STATE: contextvars.ContextVar[Any] = contextvars.ContextVar(
    "mcp_sap_gui_arg_state", default=_ARG_STATE_UNSET,
)
#: The state dict of the compat answer round being handled: opened once from
#: the sealed token, shared by the gates of that one request.
_COMPAT_STATE: contextvars.ContextVar[dict | None] = contextvars.ContextVar(
    "mcp_sap_gui_compat_state", default=None,
)

#: How long the sealed state of a compat question stays valid.
_COMPAT_TTL = 600.0

#: Seals the compat state the way the SDK seals ``requestState`` on the
#: regular path: AES-256-GCM under a key only this process holds. The client
#: gets an opaque token; it cannot edit the asked times, the shown screen or
#: the nonce. A token minted before a restart or for another tool does not
#: open, and the question is asked again.
_COMPAT_CODEC = AESGCMRequestStateCodec([os.urandom(32)])


def _seal_compat_state(state: str, *, tool: str) -> str:
    """Seal *state* for the compat answer round, bound to *tool* and a TTL."""
    envelope = json.dumps(
        {"tool": tool, "exp": time.time() + _COMPAT_TTL, "state": state}
    ).encode("utf-8")
    return _COMPAT_CODEC.seal(envelope)


def _open_compat_state(token: Any, *, tool: str) -> str | None:
    """The state inside a sealed compat token, or None when the token is
    malformed, tampered with, expired or was minted for another tool."""
    if not isinstance(token, str) or not token:
        return None
    try:
        envelope = json.loads(_COMPAT_CODEC.unseal(token))
        if not isinstance(envelope, dict) or envelope.get("tool") != tool:
            return None
        if float(envelope.get("exp", 0)) < time.time():
            return None
        state = envelope.get("state")
        return state if isinstance(state, str) else None
    except (InvalidRequestState, TypeError, ValueError):
        return None


def _outer_tool(ctx: Any) -> str | None:
    return _OUTER_TOOL.get()


def _local_name(name: str) -> str:
    """The tool's own name. A tool an MCP App may call is also reachable under
    a hashed name (``__<hash>_<name>`` since FastMCP 4.2, ``<hash>_<name>``
    before); it is gated under its own name."""
    hashed = parse_hashed_backend_name(name)
    return hashed[1] if hashed else name


def client_declared_dialogs(ctx: Any) -> bool | None:
    """Whether the client declared that it can show questions (the
    elicitation capability), on either protocol version; None when the
    connection does not say. A client can declare it and still answer
    without showing anything, so True is no promise."""
    caps = getattr(getattr(ctx, "session", None), "client_capabilities", None)
    if caps is None:
        return None
    return getattr(caps, "elicitation", None) is not None


def _client_can_elicit(ctx: Any) -> bool:
    if _DSH_COMPAT:
        # The question is relayed as ordinary tool content; reading the
        # answer needs no elicitation capability on the client.
        return True
    return client_declared_dialogs(ctx) is True


async def _modern_answer(
    ctx: Any, *, gate: str, can_ask: bool, tool: str, message: str,
    response_type: Any, response_title: str | None, shown: Any,
    log: Callable[..., None],
) -> tuple[Any, Any, float | None] | Ask:
    """The answer to *gate* in this round as (action, data, elapsed_ms), or
    an Ask to return. elapsed_ms is None for a question approved in an
    earlier round of the same call; action is "changed" when *shown* differs
    from what the question showed. Raises _NoQuestionError where no question can
    be asked; ask_user returns it as an Answer, so every gate fails closed."""
    if not _client_can_elicit(ctx):
        raise _NoQuestionError(NO_QUESTION_CLIENT,
                          "the client did not declare elicitation support")
    outer = _outer_tool(ctx)
    if outer is not None and outer != tool:
        raise _NoQuestionError(NO_QUESTION_SCRIPT, f"called from a script ({outer})",
                          script_note(tool, outer))
    if not can_ask:
        raise _NoQuestionError(
            NO_QUESTION_PROTOCOL, "the caller cannot return an Ask",
            " This question cannot be asked on MCP 2026-07-28.")

    state = await _round_state(ctx)
    if gate in state["approved"]:
        # Approved in the round before this one, which then asked another
        # question. It counts in this round only: the same sealed state sent
        # again must not repeat the call without a question.
        key = (state.get("round", state["nonce"]), f"approved:{gate}")
        if key in _CONSUMED:
            log("replayed")
            raise ToolError(f"{tool}: this approval was already used. Nothing was executed.")
        _CONSUMED.add(key)
        return "accept", True, None
    cfg = parse_elicit_response_type(response_type, response_title=response_title)
    answer = (getattr(ctx, "input_responses", None) or {}).get(gate)
    if answer is None and _DSH_COMPAT:
        # DSH compat: the answer came back as an argument of the re-run call.
        answer = (_ARG_INPUT.get() or {}).get(gate)
    if answer is not None and gate in state["asked"]:
        key = (state["nonce"], gate)
        if key in _CONSUMED:
            log("replayed")
            raise ToolError(f"{tool}: this approval was already used. Nothing was executed.")
        _CONSUMED.add(key)
        arrived = _ARRIVED.get() or time.time()
        elapsed = (arrived - state["asked"][gate]) * 1000
        if state.get("shown", {}).get(gate) != _canonical(shown):
            return "changed", None, elapsed
        if isinstance(answer, dict):
            # DSH compat: {"action": "accept"|"decline", "content": ...}. An
            # accepted answer without content is the ticked box (True), as
            # for the SDK's boolean answer.
            action = answer.get("action")
            data = answer.get("content")
            if action == "accept" and data is None:
                data = True
        else:
            action = getattr(answer, "action", None)
            data = None
            if action == "accept":
                data = getattr(handle_elicit_accept(cfg, answer.content), "data", None)
        return action, data, elapsed
    if answer is not None:
        log("unsolicited_answer")  # an answer to a question we did not ask
    state["asked"][gate] = time.time()
    state.setdefault("shown", {})[gate] = _canonical(shown)
    state["round"] = uuid.uuid4().hex  # names this state for its approvals
    log("asked")
    return Ask(InputRequiredResult(
        result_type="input_required",
        input_requests={gate: ElicitRequest(
            method="elicitation/create",
            params=ElicitRequestFormParams(message=message, requested_schema=cfg.schema),
        )},
        request_state=json.dumps(state),
    ))


async def ask_user(
    ctx: Any,
    *,
    points: str | Iterable[str],
    tool: str,
    message: str,
    response_type: Any = bool,
    response_title: str | None = None,
    is_yes: Callable[[Any], bool] = _is_true,
    is_valid: Callable[[Any], bool] | None = None,
    gate: str | None = None,
    can_ask: bool = False,
    shown: Any = None,
    launch_points: Iterable[str] = (),
    remedy: str = "",
) -> Answer | Ask:
    """Ask the user one question; the same rules for every gate.

    - The answer is timed. An answer faster than ``NO_DIALOG_MS`` came from
      the client, not a person: a decline gets ``no_dialog_note``, and a yes
      is refused with ``fast_yes_note``.
    - ``is_yes(data)`` decides what an accepted answer means (a ticked box
      by default). ``is_valid(data)``, when given, separates a wrong answer
      (``action: invalid``) from a no.
    - Every outcome is written to the audit log, one line per point.
    - Where no question can be asked (a client without elicitation, a tool
      called from a code-mode script on MCP 2026-07-28) the result is an
      ``Answer`` with ``action: CANNOT_ASK`` and the reason, logged here
      (``unsupported_client`` or ``script_call``). It is not a yes: every
      gate fails closed, and words only what it did not do.
    - ``remedy`` is the gate's sentence on what can be done instead (one of
      the ``REMEDY_`` texts). It goes into the note whenever no person
      answered: the client cannot ask, or it answered without a dialog.
    - On MCP 2026-07-28 the first round returns an ``Ask`` for the caller to
      return, and the next round (with the answer) the ``Answer``. ``gate``
      names the question within the call (default: the points). Only a
      caller that passes ``can_ask=True`` gets an Ask; for the others the
      question fails closed there as unsupported.
    - The tool body runs again when the answer arrives, so a caller passes
      ``shown``: what the question is about (the screen, the popup and its
      button, the options), read again in the answer round. If it differs
      from the question's, the answer does not count (``action: changed``).
    - ``launch_points`` are the points the launch option ``--client-approves``
      names. A caller passes them only for a question the option may answer
      (a save, a confirmation point; never the attach picker or turning a
      point off). When every point of the question is among them, a yes
      counts as the launcher's, however fast or slow it came: it is accepted
      with ``approved_by: launch`` and never reads as a person's. A no still
      counts.
    """
    point_list = [points] if isinstance(points, str) else list(points)
    gate_name = gate or "+".join(point_list)
    by_launch = bool(point_list) and set(point_list) <= set(launch_points)
    elapsed: float | None = None

    def log(outcome: str, client_answer: str | None = None,
            approved_by: str | None = None) -> None:
        timed = None if outcome in _UNTIMED else elapsed
        for point in point_list:
            log_confirmation_event(point, tool, outcome, timed, client_answer,
                                   approved_by)

    def no_question(reason: str, detail: str, note: str) -> Answer:
        # The detail (often protocol words such as "Method not found") is
        # for the server log, not for the agent.
        logger.info("%s: no question could be asked (%s): %s", tool, reason, detail)
        log("script_call" if reason == NO_QUESTION_SCRIPT else "unsupported_client")
        return Answer(False, CANNOT_ASK, None, 0.0,
                      note or cannot_show_note(remedy), cannot_ask=reason)

    if is_modern(ctx) or _DSH_COMPAT:
        # DSH compat: a handshake-era client also goes the two-round way —
        # the question is returned as the tool's result and the answer
        # arrives in the arguments of the re-run call.
        try:
            found = await _modern_answer(
                ctx, gate=gate_name, can_ask=can_ask, tool=tool,
                message=message, response_type=response_type,
                response_title=response_title, shown=shown, log=log,
            )
        except _NoQuestionError as exc:
            return no_question(exc.reason, str(exc), exc.note)
        if isinstance(found, Ask):
            return found
        action, data, elapsed = found
        if elapsed is None:  # approved in an earlier round of this call
            # The round state records who approved it then. A question the
            # launch option answers is the launcher's, whatever it holds.
            approver = APPROVED_BY_LAUNCH if by_launch else (
                (await _round_state(ctx)).get("approved_by", {}).get(
                    gate_name, APPROVED_BY_USER))
            return Answer(True, "accept", data, 0.0, "", approver)
        if action == "changed":
            log("changed")
            return Answer(False, "changed", None, elapsed, CHANGED_NOTE)
    else:
        kwargs: dict[str, Any] = {"message": message, "response_type": response_type}
        if response_title is not None:
            kwargs["response_title"] = response_title
        try:
            result, elapsed = await timed_elicit(ctx, **kwargs)
        except McpError as exc:  # the client has no elicitation
            return no_question(NO_QUESTION_CLIENT, str(exc), "")
        action, data = result.action, getattr(result, "data", None)
    accepted = action == "accept"

    if accepted and is_valid is not None and not is_valid(data):
        log("invalid_answer")
        return Answer(False, "invalid", data, elapsed, "")
    if accepted and is_yes(data):
        if by_launch:
            # The server cannot tell a person's yes from the launching
            # program's, so no yes to these points reads as a person's.
            approver = APPROVED_BY_LAUNCH
        elif elapsed < NO_DIALOG_MS:
            log("declined", client_answer="accept")
            return Answer(False, "decline", data, elapsed,
                          fast_yes_note(elapsed, remedy))
        else:
            approver = APPROVED_BY_USER
        log("accepted", approved_by=approver)
        if is_modern(ctx) or _DSH_COMPAT:
            # Later rounds of this call (a second gate asks after this one)
            # must not ask this question again, and keep who approved it.
            state = await _round_state(ctx)
            state["approved"].append(gate_name)
            state.setdefault("approved_by", {})[gate_name] = approver
        return Answer(True, "accept", data, elapsed, "", approver)
    log("declined")
    # A form submitted without the box ticked is a no (VS Code: "False" and
    # Submit): it must not read as "declined by user (accept)". Under the
    # launch option a fast no is the launching program's own answer, so the
    # note ("It cannot be approved in this client") would be false there.
    return Answer(False, "no" if accepted else action, data, elapsed,
                  "" if by_launch else no_dialog_note(elapsed, remedy))


def log_attach_event(session: Mapping[str, Any], chosen_by: str) -> None:
    """Record which SAP session the agent was attached to, and how it was
    chosen: ``named`` (the call named the system), ``dialog`` (the user
    picked it) or ``index`` (connection and session index)."""
    audit_logger.info(
        json.dumps({
            "event": "attach",
            "ts": datetime.now(timezone.utc).isoformat(),
            "system": session.get("system"),
            "client": session.get("client"),
            "user": session.get("user"),
            "session": session.get("id"),
            "chosen_by": chosen_by,
        }, default=str),
    )


# ---------------------------------------------------------------------------
# Middleware
# ---------------------------------------------------------------------------

def _mark_confirmed(result: ToolResult,
                    approved_by: str = APPROVED_BY_USER) -> ToolResult:
    """Add ``confirmed_by_user: true`` to an accepted call's result, or
    ``confirmed_by_launch: true`` when the launch option approved it.

    The prompt goes to the user, not the agent: without the flag the agent
    cannot tell an approved write from an ungated one.  Only a plain dict
    result (one JSON text block) is rewritten; anything else passes as is.

    A result the tool body already marked ``confirmed_by_launch`` (its save
    was the launcher's) gets no ``confirmed_by_user``, although a person
    approved the confirmation point of the same call: a save the launch
    option approved never reads as a person's.
    """
    data = result.structured_content
    if (
        result.is_error
        or not isinstance(data, dict)
        or len(result.content) != 1
        or not isinstance(result.content[0], mcp.types.TextContent)
    ):
        return result
    key = confirmed_key(approved_by)
    if key == "confirmed_by_user" and data.get("confirmed_by_launch"):
        return result
    marked = {**data, key: True}
    return ToolResult(content=marked, structured_content=marked, meta=result.meta)


async def _tool_tags(ctx: Any, tool_name: str) -> set[str]:
    """Look up a tool's tags through the live server.

    Only consulted when ``all_writes`` is active.  A failed lookup (unknown
    tool, transformed catalog, no server on ctx) returns ``{"write"}`` —
    fail closed: a spurious prompt beats a silent write.
    """
    try:
        tool = await ctx.fastmcp.get_tool(tool_name)
    except Exception:
        return {"write"}
    if tool is None:  # FastMCP 4 returns None for an unknown tool
        return {"write"}
    return set(getattr(tool, "tags", None) or ())


async def _server_has_no_such_tool(ctx: Any, name: str) -> bool:
    """True when the server would answer *name* with "Unknown tool".

    The same two lookups ``FastMCP.call_tool`` makes: by the listed name, then
    by its hashed name (``_local_name``). Both come back empty for a name no tool has and for
    a tool the server profile hides (``--profile exploration`` hides the write
    tools). A lookup that raises is no answer: the caller goes on to ask.
    """
    try:
        server = ctx.fastmcp
        if await server.get_tool(name) is not None:
            return False
        hashed = parse_hashed_backend_name(name)
        if hashed is not None and await server.get_tool_by_hash(*hashed) is not None:
            return False
    except Exception:
        return False
    return True


class ConfirmationMiddleware(Middleware):
    """Gate write tools behind a blocking user confirmation.

    Register AFTER ``AuditMiddleware`` so blocked calls still get an audit line.

    ``active_points``, ``precheck`` and ``launch_points`` (the points of
    ``--client-approves``) are injected by the RUNNING server module at
    registration.  The middleware must never import the server
    module by name: under ``python -m mcp_sap_gui.server`` the running module
    is ``__main__``, and a ``from . import server`` here loads a SECOND copy
    of server.py with its own empty globals (``_session_mgr = None``, default
    config) — the gate then reads confirmation points from the wrong module
    and silently never fires.  Found live; pinned by tests/test_stdio_gate.py.
    """

    def __init__(self, *, active_points, precheck,
                 launch_points: Callable[[], Iterable[str]] = tuple) -> None:
        self._active_points = active_points
        self._precheck = precheck
        self._launch_points = launch_points

    async def on_call_tool(
        self,
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        call_next: CallNext[mcp.types.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        # DSH compat: the answer round carries the confirmation in tool
        # arguments: ``_input_responses`` (gate -> {"action": ..., "content": ...})
        # and ``_request_state`` (the sealed token of the question). Extract
        # them here, before anything else sees the arguments; no tool body
        # ever learns they were there. A token that does not open (tampered
        # with, expired, another tool) leaves no state: the answer counts
        # for no question asked, and the question is asked again.
        raw_args = context.message.arguments
        if (_DSH_COMPAT and isinstance(raw_args, dict)
                and "_input_responses" in raw_args):
            token = raw_args.pop("_request_state", None)
            state = _open_compat_state(
                token, tool=_local_name(context.message.name))
            st_token = _ARG_STATE.set(state)
            memo_token = _COMPAT_STATE.set(None)
            ir_token = _ARG_INPUT.set(raw_args.pop("_input_responses") or {})
            try:
                return self._compat_ask(
                    context, await self._run_gate(context, call_next))
            finally:
                _ARG_INPUT.reset(ir_token)
                _COMPAT_STATE.reset(memo_token)
                _ARG_STATE.reset(st_token)
        return self._compat_ask(
            context, await self._run_gate(context, call_next))

    async def _run_gate(
        self,
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        call_next: CallNext[mcp.types.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        if _OUTER_TOOL.get() is not None:  # called from a script
            return await self._gate(context, call_next)
        token = _OUTER_TOOL.set(_local_name(context.message.name))
        arrived = _ARRIVED.set(time.time())
        try:
            return await self._gate(context, call_next)
        finally:
            _ARRIVED.reset(arrived)
            _OUTER_TOOL.reset(token)

    @staticmethod
    def _compat_ask(
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        result: ToolResult,
    ) -> ToolResult:
        """DSH compat: hand an ask to a client that cannot read an MRTR
        ``input_required`` result (its SDK would take that for an elicitation
        request and fail) as ordinary tool content instead. The JSON names the
        gate and carries the question text, the sealed state and what to do
        next: relay the question, call the tool again with the answer and the
        state. Nothing runs until that second call, and everything the sealed
        state guards stays in force."""
        if not _DSH_COMPAT:
            return result
        ir = getattr(result, "input_required", None)
        if ir is None:
            return result
        requests = ir.input_requests or {}
        gate = next(iter(requests), "")
        message = ""
        first = requests.get(gate)
        if first is not None:
            message = getattr(getattr(first, "params", None), "message", "") or ""
        token = _seal_compat_state(
            ir.request_state or "", tool=_local_name(context.message.name))
        payload = {
            "_input_required": True,
            "gate": gate,
            "message": message,
            "_request_state": token,
            "instructions": (
                "Relay the question to the user in chat. When the user "
                "agrees, call the SAME tool again with the same arguments "
                f"plus _input_responses={{\"{gate}\": {{\"action\": \"accept\"}}}} "
                "and this _request_state echoed back unchanged. A refusal is "
                "{\"action\": \"decline\"}. Nothing runs until that second "
                "call; the state is sealed, bound to this tool and expires."
            ),
        }
        text = json.dumps(payload, ensure_ascii=False)
        return ToolResult(
            content=[mcp.types.TextContent(type="text", text=text)],
            structured_content=payload,
        )

    async def _gate(
        self,
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        call_next: CallNext[mcp.types.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        ctx = context.fastmcp_context
        if ctx is None:
            return await call_next(context)

        tool_name = _local_name(context.message.name)
        args = context.message.arguments or {}

        active = self._active_points(ctx)
        tags: set[str] = set()
        if "all_writes" in active:
            # Only needed for the tag-driven point; skip the lookup otherwise.
            tags = await _tool_tags(ctx, tool_name)

        point = point_for_call(tool_name, args, active, tags)
        if point is None:
            return await call_next(context)
        logger.debug("confirmation gate: tool=%s point=%s", tool_name, point)

        # A tool the server will not run is never asked about: one the profile
        # hides, or a name no tool has. Raised here in FastMCP's own words and
        # not left to call_next, so nothing can run on this path; the text is
        # the one an ungated call gets (tests/test_confirmation.py compares).
        if await _server_has_no_such_tool(ctx, context.message.name):
            raise NotFoundError(f"Unknown tool: {context.message.name!r}")

        # Ordering fix: this middleware runs upstream of the tool body, so a
        # call that read-only mode or the transaction policy would reject must
        # be rejected here — never prompt for a call that cannot run.
        # The precheck may be a coroutine function: with rules per SAP
        # system it reads the system of the session first, a COM call.
        checked = self._precheck(tool_name, args, ctx)
        if inspect.isawaitable(checked):
            checked = await checked
        if isinstance(checked, ToolResult):
            # The tool body would refuse the call (a target below an open
            # popup): its refusal, never a question about it, and no
            # confirmed_by_user on it.
            logger.debug("confirmation gate: %s refused before asking", tool_name)
            return checked

        answer = await ask_user(
            ctx,
            points=point,
            tool=tool_name,
            message=build_prompt(tool_name, args, point),
            # The CLI shows the answer as a checkbox: without a title it
            # reads "Value". Only a ticked box with Accept proceeds.
            response_title="Yes, run it",
            gate=f"point:{point}",
            can_ask=True,
            launch_points=self._launch_points(),
            remedy=REMEDY_POINT,
        )

        if isinstance(answer, Ask):
            return InputRequiredToolResult(answer.result)
        if answer.action == CANNOT_ASK:
            # Fail closed, as the save gate does; ask_user logged the reason.
            raise ToolError(
                f"{tool_name} is gated by confirmation point '{point}', and "
                f"the user could not be asked. Nothing was executed.{answer.note}"
            )
        if answer.yes:
            if answer.approved_by not in APPROVERS:
                # A yes that names no known approver runs nothing, as for a
                # save (server._gated_save): it must not read as a person's.
                log_confirmation_event(point, tool_name, "no_approver")
                raise ToolError(
                    f"{tool_name}: the approval at confirmation point "
                    f"'{point}' named no approver. Nothing was executed."
                )
            return _mark_confirmed(await call_next(context), answer.approved_by)
        raise ToolError(
            f"{tool_name} declined by user at confirmation point '{point}' "
            f"({answer.action}). Nothing was executed.{answer.note}"
        )
