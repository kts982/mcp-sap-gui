r"""Tool arguments that SAP GUI would not read as they are written.

SAP GUI stops reading a text at a NUL character: ``ZQXQ1\x00Y`` in the
command field starts ``ZQXQ1``, and ``wnd[0]/tbar[0]/okcd\x00x`` is the
command field (seen on SAP GUI 8.10). A check that reads the whole text, and
the user who approves it, see something else than SAP acts on. No element
ID, value, key or code needs the character, so a call that carries one in
any argument is refused before a question is asked or anything reaches SAP.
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

    *value* is what JSON gives: text, numbers, lists and objects, nested.
    The place is the argument's name with the path below it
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


class ArgumentMiddleware(Middleware):
    """Refuse a tool call that carries a NUL character in an argument.

    Register after ``AuditMiddleware`` (the refusal gets its audit line) and
    before ``ConfirmationMiddleware`` (no question about a call that will
    not run). A script in code mode calls the tools through the middleware
    again, so its calls are checked as well.
    """

    async def on_call_tool(
        self,
        context: MiddlewareContext[mcp.types.CallToolRequestParams],
        call_next: CallNext[mcp.types.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        where = nul_in(context.message.arguments or {})
        if where is not None:
            raise ToolError(
                f"{context.message.name}: {where} holds a NUL character "
                "(\\x00). SAP GUI stops reading a text there, so it would "
                "act on something other than what was written and checked. "
                "Nothing was done. Send the text without it."
            )
        return await call_next(context)
