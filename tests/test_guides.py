"""The guides hold for the tools there are, with the full and the short list."""

from __future__ import annotations

import json
import re

import pytest
from fastmcp import Client

from mcp_sap_gui import prompts, server
from mcp_sap_gui.act import STEP_TOOLS, calls_of

GUIDES = {
    "search_help": prompts.render_search_help_guide("wnd[0]/usr/ctxtMATNR"),
    "table_export": prompts.render_table_export_guide("wnd[0]/usr/tblMAIN"),
    "spro_navigate": prompts.render_spro_navigate_guide("Define Warehouse"),
    "warehouse monitor": prompts.render_scwm_mon_transaction_guide("find a document"),
    "table maintenance": prompts.render_sm30_transaction_guide("add an entry"),
}


@pytest.mark.parametrize("name", GUIDES)
async def test_a_guide_names_tools_that_exist_and_none_that_can_be_hidden(name):
    async with Client(server.mcp) as client:
        tools = {tool.name for tool in await client.list_tools()}
    named = set(re.findall(r"\bsap_[a-z_]+", GUIDES[name])) - {"sap_error"}  # an outcome
    assert named and named <= tools
    assert not named & STEP_TOOLS


def step_lists(text):
    """The ``steps:`` lines; a line that ends in ``, `` goes on in the next."""
    for line in re.findall(r"^steps: (\[.*\])", text, re.MULTILINE):
        yield json.loads(line)


@pytest.mark.parametrize("name", GUIDES)
def test_sap_act_takes_every_list_of_a_guide(name):
    text = GUIDES[name]
    lists = list(step_lists(text))
    assert len(lists) == text.count("\nsteps: ")
    for steps in lists:
        assert calls_of(steps)


def test_the_guides_have_steps():
    assert {name for name, text in GUIDES.items() if not list(step_lists(text))} == {
        "table_export"}  # it only reads
