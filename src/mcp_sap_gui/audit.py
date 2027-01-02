"""
Audit middleware for structured logging of MCP tool calls.

Logs every tool invocation with arguments, timing, and outcome.
Designed to feed downstream analysis (playbook generation, compliance).
"""

import hashlib
import json
import logging
import time
import unicodedata
from typing import Any, Callable, Mapping, Optional

import mcp.types
from fastmcp.server.middleware import CallNext, Middleware, MiddlewareContext
from fastmcp.tools import InputRequiredToolResult, ToolResult
from pydantic import ValidationError as PydanticValidationError

from .strict import result_error

# Patterns in field IDs or argument keys that indicate secrets
_SECRET_PATTERNS = frozenset({"password", "pwd", "bcode", "secret", "token"})

logger = logging.getLogger("mcp_sap_gui.audit")


def _folded(text: Any) -> str:
    """*text* in lower case, with look-alike characters as plain ones and
    without the characters that cannot be seen.

    SAP GUI reads an element ID through the PC's code page: full-width
    forms and accented letters the code page lacks find the plain ASCII
    element (seen on SAP GUI 8.10). The server refuses such an ID, but the
    audit line is written before that, so the name is read here the way SAP
    GUI would read it. Folding more than SAP GUI does only masks more.
    """
    decomposed = unicodedata.normalize("NFKD", str(text))
    return "".join(
        ch for ch in decomposed
        if ch.isprintable() and not unicodedata.combining(ch)
    ).lower()


def _is_secret_key(key: Any) -> bool:
    key_lower = _folded(key)
    return any(p in key_lower for p in _SECRET_PATTERNS)


# Arguments that carry what is written into the target another argument names
# (sap_set_field's value, sap_set_textedit's text, sap_modify_cell's value), or
# what a check expects there.
_WRITTEN_VALUE_KEYS = frozenset({"value", "text", "expected", "contains"})
# The other arguments of the tools that hold a text or a number, beside the
# element IDs ("..._id"), and those of a step of sap_act and of a check;
# tests/test_audit_masking.py compares both. What stands
# next to a secret-looking target under a name no tool has may be what was to
# be written there (seen: "val"). The call fails, but its line is written.
_KNOWN_KEYS = frozenset("""
    action button_text caption client column columns connection_index item_name
    key_or_value language max_depth max_lines max_nodes max_results max_rows
    node_key note path position row save_path scroll_to search_text select_by
    session_index start_line start_row system system_description target task tcode
    transaction type_filter user workflow
    checks decimal_separator tolerance
""".split())
# The keys of a step that only go with one of these verbs: {"set": a password
# field, "to": ...} is a value under a wrong name. "key", "answer" and "start"
# name no element, so beside a target they are misplaced, too.
_STEP_KEYS = {"do": ("cell", "node"), "item": ("node", "toolbar"), "button": ("toolbar",),
              "select": ("rows", "columns"), "to": ("scroll",)}


def _is_misplaced(key: Any, value: Any, args: Mapping[Any, Any]) -> bool:
    if isinstance(value, (list, tuple)):
        return any(_is_misplaced(key, item, args) for item in value)
    return (isinstance(value, (str, int, float)) and not isinstance(value, bool)
            and key not in _KNOWN_KEYS and not str(key).endswith("_id")
            and not any(verb in args for verb in _STEP_KEYS.get(key, ()))
            and "wnd[" not in str(value))


def _mask_secrets(args: dict[str, Any]) -> dict[str, Any]:
    """Return a copy of args with secret-looking values masked.

    - A key that looks secret (``password``, ``pwd``, ``bcode``, ...) has its
      value masked.
    - When another argument names a secret-looking target (sap_set_field's
      ``field_id`` "wnd[0]/usr/pwdRSYST-BCODE", sap_modify_cell's ``column``
      "PASSWORD"), the value written into it (``value`` / ``text``) is
      masked, and so is what stands there under a name that no tool has. The
      target itself stays visible: the audit shows which field was written,
      not what.
    - The same holds at every level below: in a field map
      (``sap_set_batch_fields``, ``sap_preview.pending_fields``) and in a
      list of objects that each name a target and a value.
    - A text that is a JSON object or list is read as one, and masked whole
      when it only begins like one and looks secret. No tool takes its
      arguments that way, and the call fails, but the line is written all
      the same (seen: ``fields`` sent as text, with the password in it).
    """
    return _mask_object(args)


def _names_a_secret(value: Any) -> bool:
    """Whether *value* names a target that looks secret: the text does, or
    one in a list, or the ID or the column in an object. Only the first is a
    way to call a tool; the line of a call that fails is written, too."""
    if _like_json(value):
        try:
            value = json.loads(value)
        except (ValueError, RecursionError):
            return False
    if isinstance(value, Mapping):
        value = [inner for key, inner in value.items()
                 if key == "column" or key == "id" or str(key).endswith("_id")]
    if isinstance(value, (list, tuple)):
        return any(isinstance(item, str) and _is_secret_key(item) for item in value)
    return isinstance(value, str) and _is_secret_key(value)


def _verdicts(structured: Any) -> list[str] | None:
    """The verdict of each check in a result (``sap_assert``, ``sap_act``),
    without what was read: the log holds what was asked and done."""
    checks = structured.get("checks") if isinstance(structured, Mapping) else None
    if not isinstance(checks, list):
        return None
    return [str(one.get("verdict")) if isinstance(one, Mapping) else "error" for one in checks]


def _mask_object(args: Mapping[Any, Any], secret_target: bool = False) -> dict[Any, Any]:
    secret_target = secret_target or any(
        _names_a_secret(value) for key, value in args.items()
        if key not in _WRITTEN_VALUE_KEYS
    )
    return {
        key: "***" if (_is_secret_key(key)
                       or secret_target and (key in _WRITTEN_VALUE_KEYS
                                             or _is_misplaced(key, value, args)))
        else _mask_below(value, secret_target, written=key in _WRITTEN_VALUE_KEYS)
        for key, value in args.items()
    }


def _mask_below(value: Any, secret_target: bool, written: bool = False) -> Any:
    if isinstance(value, Mapping):
        return _mask_object(value, secret_target)
    if isinstance(value, (list, tuple)):
        return [_mask_below(item, secret_target) for item in value]
    if not _like_json(value):
        return value
    try:
        inner = json.loads(value)
        masked = _mask_below(inner, secret_target)
    except (ValueError, RecursionError):
        # Not readable, so nothing in it can be masked by its name. What is
        # written into a field may begin with a bracket and stays.
        return "***" if _is_secret_key(value) and not written else value
    return value if masked == inner else json.dumps(masked)


def _like_json(value: Any) -> bool:
    """Whether the text *value* begins like a JSON object or list."""
    return isinstance(value, str) and value.lstrip()[:1] in ("{", "[")


def _error_text(exc: Exception) -> str:
    """What the line says about *exc*. The text of a failed validation
    quotes the value it refused, which may be a password: only where it was
    and what was wrong with it."""
    cause = exc if isinstance(exc, PydanticValidationError) else exc.__cause__
    if not isinstance(cause, PydanticValidationError):
        return str(exc)
    errors = cause.errors(include_url=False, include_context=False, include_input=False)
    return "invalid arguments: " + "; ".join(
        f"{'.'.join(str(part) for part in e['loc']) or 'arguments'}: {e['msg']}"
        for e in errors)


#: Tools whose argument is a script, by the argument that holds it: code
#: mode's ``execute`` (--code-mode). A script is source code, so masking by
#: argument name cannot find a password written into it (seen: a nested
#: sap_set_field was masked, the script around it was logged whole). The
#: line keeps the script's hash and size; the calls it makes are logged one
#: by one and masked as usual.
_SCRIPT_ARGS = {"execute": "code"}


def _summarize_script(script: Any) -> dict[str, Any]:
    text = script if isinstance(script, str) else json.dumps(script, default=str)
    return {
        "sha256": hashlib.sha256(text.encode("utf-8")).hexdigest(),
        "chars": len(text),
        "lines": text.count("\n") + 1,
    }


def _audit_args(tool_name: str, args: dict[str, Any]) -> dict[str, Any]:
    """The arguments as the audit line records them: a script by its hash
    and size, everything else with secrets masked."""
    script_arg = _SCRIPT_ARGS.get(tool_name)
    if script_arg is not None and script_arg in args:
        args = {**args, script_arg: _summarize_script(args[script_arg])}
    return _mask_secrets(args)


class AuditMiddleware(Middleware):
    """Logs every tool call with structured JSON for audit and analysis.

    Emits one JSON log line per tool call containing:
    - tool_name, arguments (secrets masked), timestamp
    - duration_ms, status (ok/error), error details

    ``status`` is ``error`` when the tool raised, and also when it returned a
    result that ``strict.result_error`` counts as failed (``error_msg`` then
    carries the reason). Exceptions keep their ``error`` (type) and
    ``error_msg`` keys.

    ``verdicts`` has one word per check the call made (``sap_assert``, the
    ``checks`` of ``sap_act``), and not the value that was read.

    ``sap`` names the system, client and user of the SAP session the chat is
    bound to, from ``identity(fastmcp_context)``: the binding after the call
    (an attach names the system it attached), or before it when the call
    ended the binding. Left out while nothing is bound.

    ``protocol`` is the MCP protocol version of the request and
    ``mcp_client`` the client's name and version as it reports them; each is
    left out when unknown.
    """

    def __init__(
        self,
        identity: Optional[Callable[[Any], Mapping[str, str]]] = None,
    ) -> None:
        self._identity = identity

    @staticmethod
    def _protocol(context: MiddlewareContext) -> str | None:
        """The MCP protocol version of this request (2026-07-28 asks by
        MRTR, older versions by elicitation requests)."""
        rc = getattr(context.fastmcp_context, "request_context", None)
        version = getattr(rc, "protocol_version", None)
        return version if isinstance(version, str) else None

    @staticmethod
    def _mcp_client(context: MiddlewareContext) -> str | None:
        """The MCP client's name and version as the client reports them
        (``clientInfo``), e.g. 'claude-code 2.1.312'. On MCP 2026-07-28 a
        client may leave it out."""
        try:
            params = context.fastmcp_context.session.client_params
        except Exception:  # no session: the audit never fails a tool call
            return None
        info = getattr(params, "client_info", None)
        name = getattr(info, "name", None)
        if not isinstance(name, str) or not name:
            return None
        version = getattr(info, "version", None)
        text = f"{name} {version}" if isinstance(version, str) and version else name
        return text[:100]

    def _sap(self, context: MiddlewareContext) -> dict[str, str]:
        if self._identity is None:
            return {}
        try:
            return dict(self._identity(context.fastmcp_context) or {})
        except Exception:  # the audit never fails a tool call
            logger.debug("SAP identity not available", exc_info=True)
            return {}

    async def on_call_tool(
        self,
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        call_next: CallNext[mcp.types.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        tool_name = context.message.name
        raw_args = context.message.arguments or {}
        safe_args = _audit_args(tool_name, raw_args)
        ts = context.timestamp.isoformat()
        sap_before = self._sap(context)
        protocol = self._protocol(context)
        mcp_client = self._mcp_client(context)

        start = time.perf_counter()
        try:
            result = await call_next(context)
            duration_ms = round((time.perf_counter() - start) * 1000, 1)
            sap = self._sap(context) or sap_before

            # Most SAP failures come back as a normal result with an
            # ``error`` key, not as an exception: the status follows the
            # result, in strict mode and without it.
            structured = getattr(result, "structured_content", None)
            error_msg = result_error(tool_name, structured)
            failed = error_msg is not None or (
                isinstance(result, ToolResult) and result.is_error
            )
            # On MCP 2026-07-28 a call that asks the user returns the
            # question and is called again with the answer: one line per round.
            status = ("input_required" if isinstance(result, InputRequiredToolResult)
                      else "error" if failed else "ok")
            line: dict[str, Any] = {
                "event": "tool_call",
                "ts": ts,
                "tool": tool_name,
                "args": safe_args,
                "status": status,
                "duration_ms": duration_ms,
            }
            if error_msg is not None:
                line["error_msg"] = error_msg
            verdicts = _verdicts(structured)
            if verdicts is not None:
                line["verdicts"] = verdicts
            if sap:
                line["sap"] = sap
            if protocol:
                line["protocol"] = protocol
            if mcp_client:
                line["mcp_client"] = mcp_client
            (logger.warning if failed else logger.info)(
                json.dumps(line, default=str),
            )
            return result

        except Exception as exc:
            duration_ms = round((time.perf_counter() - start) * 1000, 1)
            line = {
                "event": "tool_call",
                "ts": ts,
                "tool": tool_name,
                "args": safe_args,
                "status": "error",
                "duration_ms": duration_ms,
                "error": type(exc).__name__,
                "error_msg": _error_text(exc),
            }
            sap = self._sap(context) or sap_before
            if sap:
                line["sap"] = sap
            if protocol:
                line["protocol"] = protocol
            if mcp_client:
                line["mcp_client"] = mcp_client
            logger.warning(json.dumps(line, default=str))
            raise
