r"""Tool arguments that SAP GUI would not read as they are written.

SAP GUI stops reading a text at a NUL character: ``ZQXQ1\x00Y`` in the
command field starts ``ZQXQ1``, and ``wnd[0]/tbar[0]/okcd\x00x`` is the
command field (seen on SAP GUI 8.10). A check that reads the whole text, and
the user who approves it, see something else than SAP acts on. No element
ID, value, key or code needs the character, so a call that carries one in
any argument is refused before a question is asked or anything reaches SAP.

A client sends JSON: text, numbers, true, false, null, lists and objects. A
script in code mode calls the tools with Python values, and the validation
of a tool turns some of them into text after this check has looked at them:
``b"ZQXQ1\x00"`` becomes the text ``ZQXQ1\x00`` for a parameter that takes
text. So an argument that holds anything else than those values is refused
as well, and no text reaches a tool that was not read here.
"""

from __future__ import annotations

from typing import Any, Mapping, Optional

import mcp.types
from fastmcp.exceptions import ToolError
from fastmcp.server.middleware import CallNext, Middleware, MiddlewareContext
from fastmcp.tools import ToolResult

NUL = "\x00"


def nul_in(value: Any, where: str = "") -> Optional[str]:
    """Name the place in *value* that holds a NUL character, or None.

    Text is looked at wherever it sits: in lists, tuples and objects,
    nested. The place is the argument's name with the path below it
    (``fields['wnd[0]/usr/txtA']``, ``rows[2]``); for a key that holds the
    character itself, ``a key of fields``. Never the value: it may be a
    password.
    """
    if isinstance(value, str):
        return where if NUL in value else None
    if isinstance(value, Mapping):
        for key, item in value.items():
            if isinstance(key, str) and NUL in key:
                return f"a key of {where}" if where else "an argument name"
            below = f"{where}[{key!r}]" if where else str(key)
            found = nul_in(item, below)
            if found is not None:
                return found
        return None
    if isinstance(value, (list, tuple)):
        for index, item in enumerate(value):
            found = nul_in(item, f"{where}[{index}]")
            if found is not None:
                return found
    return None


def not_json_in(value: Any, where: str = "") -> Optional[str]:
    """Name the place in *value* that holds something JSON does not have,
    with its type, or None.

    JSON has text, numbers, true, false, null, lists and objects with text
    for keys. A tuple counts as a list: it is read item by item like one.
    Everything else is named, ``value (bytes)`` or ``a key of fields
    (int)``: bytes, a set, a date, any other object. Never the value.
    """
    if value is None or isinstance(value, (str, int, float)):
        return None  # a bool is an int
    if isinstance(value, dict):
        for key, item in value.items():
            if not isinstance(key, str):
                kind = type(key).__name__
                return (f"a key of {where} ({kind})" if where
                        else f"an argument name ({kind})")
            below = f"{where}[{key!r}]" if where else key
            found = not_json_in(item, below)
            if found is not None:
                return found
        return None
    if isinstance(value, (list, tuple)):
        for index, item in enumerate(value):
            found = not_json_in(item, f"{where}[{index}]")
            if found is not None:
                return found
        return None
    return f"{where or 'the arguments'} ({type(value).__name__})"


class ArgumentMiddleware(Middleware):
    """Refuse a tool call that carries a NUL character in an argument, or
    an argument that is no JSON value.

    Register after ``AuditMiddleware`` (the refusal gets its audit line) and
    before ``ConfirmationMiddleware`` (no question about a call that will
    not run). A script in code mode calls the tools through the middleware
    again, with the values of its own language: those calls are checked
    here as well, before a tool's validation turns a value into text.
    """

    async def on_call_tool(
        self,
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        call_next: CallNext[mcp.types.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        arguments = context.message.arguments or {}
        where = nul_in(arguments)
        if where is not None:
            raise ToolError(
                f"{context.message.name}: {where} holds a NUL character "
                "(\\x00). SAP GUI stops reading a text there, so it would "
                "act on something other than what was written and checked. "
                "Nothing was done. Send the text without it."
            )
        where = not_json_in(arguments)
        if where is not None:
            raise ToolError(
                f"{context.message.name}: {where} is not a value a tool "
                "takes. The arguments are text, numbers, true, false, null, "
                "lists and objects; anything else would be turned into text "
                "after it was checked. Nothing was done. Send it as text."
            )
        return await call_next(context)
