"""``--compact-tools``: sap_act in the tool list, the single actions not.

Everything the tools left out can do has to be a step of ``sap_act``, and
they have to stay on the server: a step is a call of one of them.
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
from pathlib import Path

from fastmcp import Client

from mcp_sap_gui import act, server
from mcp_sap_gui.act import STEP_TOOLS
from mcp_sap_gui.compact import compact_instructions
from tests.test_act_steps import Sap
from tests.test_act_steps import act as do_steps
from tests.test_settings_event import _main

#: Write tools that stay in the list, and why.
STAY = {
    "sap_act": "the tool itself",
    "sap_get_tree_node_children": "reads; a write only with expand",
    "sap_press_column_header": "no step does it",
}


async def listed(**settings):
    before = server.config
    async with Client(server.mcp) as client:
        server.config = server.ServerConfig(**settings)
        try:
            return {tool.name: tool for tool in await client.list_tools()}
        finally:
            server.config = before


async def test_the_single_actions_are_left_out():
    every = await listed()
    short = await listed(compact_tools=True)

    assert set(every) - set(short) == STEP_TOOLS
    assert {"sap_look", "sap_act", "sap_read_table", "sap_connect_existing"} <= set(short)


async def test_every_write_tool_is_left_out_or_has_a_reason_here():
    writes = {tool.name for tool in await server.mcp.list_tools() if "write" in tool.tags}
    assert writes == STEP_TOOLS | set(STAY)


def test_every_tool_left_out_is_one_a_step_calls():
    called = set(re.findall(r'"(sap_\w+)"', Path(act.__file__).read_text(encoding="utf-8")
                            .split("# The verbs:")[1]))
    # One row is the list of one row, a dropdown takes a value like a field,
    # and several fields are several steps.
    assert STEP_TOOLS - called == {
        "sap_select_table_row", "sap_select_combobox_entry", "sap_set_batch_fields"}
    assert called <= STEP_TOOLS


async def test_the_list_is_much_shorter():
    def size(tools):
        return sum(len(json.dumps(t.model_dump(mode="json", exclude_none=True)))
                   for t in tools.values())
    assert size(await listed(compact_tools=True)) < 0.65 * size(await listed())


async def test_the_steps_still_run():
    sap = Sap()
    result, text, _ = await do_steps({"key": "Enter"}, controller=sap, compact_tools=True)
    assert not result.is_error, text
    assert sap.sent()


async def test_without_sap_act_nothing_is_left_out(monkeypatch):
    """A profile that hides the write tools hides sap_act: the list must not
    lose the single actions for a tool that is not there."""
    middleware = next(m for m in server.mcp.middleware
                      if type(m).__name__ == "CompactToolsMiddleware")
    monkeypatch.setattr(server, "config", server.ServerConfig(compact_tools=True))
    tools = [t for t in await server.mcp.list_tools(run_middleware=False)
             if t.name != "sap_act"]

    async def rest(_):
        return tools

    assert await middleware.on_list_tools(None, rest) == tools


def test_the_note_names_a_step_for_each_tool_it_mentions():
    note = compact_instructions("## Getting Started")
    pairs = re.findall(r"((?:`sap_\w+`,? ?)+): `([a-z]+)`", note)
    named = {}
    for tools, verb in pairs:
        named.update(dict.fromkeys(re.findall(r"sap_\w+", tools), verb))
    assert len(named) == note.count("`sap_") - 1  # sap_act itself
    steps = {
        "set": [{"set": "wnd[0]/usr/txtA", "value": "x"},
                {"set": "wnd[0]/usr/chkA", "value": True}],
        "press": [{"press": "wnd[0]/usr/btnA"}, {"press": "wnd[0]/usr/tabsA/tabpB"}],
        "key": [{"key": "F3"}], "focus": [{"focus": "wnd[0]/usr/txtA"}],
        "start": [{"start": "MM03"}], "answer": [{"answer": "confirm"}],
        "node": [{"node": "t", "node_key": "1", "do": do, "item": "2"}
                 for do in ("click", "double_click")]}
    for tool, verb in named.items():
        assert tool in {act.calls_of([step])[0].tool for step in steps[verb]}, tool


def test_the_note_is_where_a_client_does_not_cut_it():
    """Claude Code cuts the instructions at about 4,100 characters."""
    text = compact_instructions(server._INSTRUCTIONS)
    assert len(text) < 4050
    assert text.index("## Rules") < text.index("## Short Tool List") < text.index(
        "## Getting Started")
    assert text.replace(compact_instructions(""), "") == server._INSTRUCTIONS


def test_the_instructions_say_so(monkeypatch, tmp_path):
    monkeypatch.setattr(server.mcp, "instructions", server._INSTRUCTIONS)
    assert _main(monkeypatch, tmp_path)[0]["compact_tools"] is False
    assert server.mcp.instructions == server._INSTRUCTIONS
    (tmp_path / "short").mkdir()
    settings = _main(monkeypatch, tmp_path / "short", "--compact-tools")[0]
    assert settings["compact_tools"] is True
    assert server.mcp.instructions == compact_instructions(
        server._INSTRUCTIONS)


def test_it_does_not_go_with_code_mode():
    done = subprocess.run(
        [sys.executable, "-m", "mcp_sap_gui.server", "--compact-tools", "--code-mode"],
        capture_output=True, text=True, timeout=60)
    assert done.returncode == 2
    assert "--compact-tools cannot be used with --code-mode" in done.stderr
