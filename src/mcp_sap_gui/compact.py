"""``--compact-tools``: ``sap_act`` instead of the tools its steps stand for.

Half of the tool list is single actions that a step of ``sap_act`` can do as
well. Some clients put the whole list into the model's context; for them this
option leaves the single actions out.
"""

from __future__ import annotations

from typing import Any, Callable, Sequence

from fastmcp.server.middleware import CallNext, Middleware, MiddlewareContext
from fastmcp.tools import Tool

from .act import ACT_TOOL, STEP_TOOLS

#: For the server instructions, because a guide, an error text or a tool
#: description can name a tool that is not in the list.
_NOTE = """\
## Short Tool List

This server lists no tools for single actions. Where a text or an error names \
one, send it as a step of `sap_act`: `sap_set_field`, `sap_select_checkbox`: \
`set`; `sap_press_button`, `sap_select_tab`: `press`; `sap_send_key`: `key`; \
`sap_set_focus`: `focus`; `sap_execute_transaction`: `start`; \
`sap_handle_popup`: `answer`; `sap_click_tree_link`, \
`sap_double_click_tree_item`: `node`.

"""
_NEXT_SECTION = "## Getting Started"


def compact_instructions(instructions: str) -> str:
    """The server instructions with the note, right after the rules: some
    clients cut a long text at its end."""
    rules, heading, rest = instructions.partition(_NEXT_SECTION)
    return rules + _NOTE + heading + rest


class CompactToolsMiddleware(Middleware):
    """Leave ``STEP_TOOLS`` out of the tool list.

    Only out of the list, which is what fills a model's context: the tools
    stay on the server, because every step of ``sap_act`` is a call of one of
    them. A call by name still runs, with all its checks. What an assistant
    may do is a matter of the profiles and the rules, not of this.

    ``enabled`` is injected for the same reason as in
    ``StrictErrorMiddleware``.
    """

    def __init__(self, *, enabled: Callable[[], bool]) -> None:
        self._enabled = enabled

    async def on_list_tools(
        self,
        context: MiddlewareContext[Any],
        call_next: CallNext[Any, Sequence[Tool]],
    ) -> Sequence[Tool]:
        tools = await call_next(context)
        if not self._enabled() or all(tool.name != ACT_TOOL for tool in tools):
            return tools
        return [tool for tool in tools if tool.name not in STEP_TOOLS]
