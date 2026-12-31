"""Passwords in the audit log: at every level of the arguments, in arguments
sent as JSON text, and in the text of a failed validation."""

from __future__ import annotations

import json
import logging
from unittest.mock import MagicMock, patch

import pytest
from fastmcp import Client

from mcp_sap_gui import server
from mcp_sap_gui.act import _VERBS
from mcp_sap_gui.audit import _KNOWN_KEYS, _WRITTEN_VALUE_KEYS, _mask_secrets

PWD = "wnd[0]/usr/pwdRSYST-BCODE"
FIELD = "wnd[0]/usr/ctxtMATNR"


@pytest.mark.parametrize("args, masked", [
    # A list of objects that name a target and a value.
    ({"steps": [{"set": PWD, "value": "s3cret"}, {"set": FIELD, "value": "M-01"}]},
     {"steps": [{"set": PWD, "value": "***"}, {"set": FIELD, "value": "M-01"}]}),
    ({"steps": [{"cell": "wnd[0]/usr/shell", "column": "PASSWORD", "value": "s3cret"}]},
     {"steps": [{"cell": "wnd[0]/usr/shell", "column": "PASSWORD", "value": "***"}]}),
    # A map inside a list, and deeper.
    ({"steps": [{"row": 5, "expect": {"PASSWORD": "s3cret", "VBELN": "1"}}]},
     {"steps": [{"row": 5, "expect": {"PASSWORD": "***", "VBELN": "1"}}]}),
    ({"a": {"b": {"c": [{"token": "s3cret"}]}}}, {"a": {"b": {"c": [{"token": "***"}]}}}),
    # The target is named above the value.
    ({"field_id": PWD, "more": [{"value": "s3cret"}]},
     {"field_id": PWD, "more": [{"value": "***"}]}),
    # The value under a name the tool does not have, a number too; what says
    # where stays.
    ({"field_id": PWD, "val": "Password1"}, {"field_id": PWD, "val": "***"}),
    ({"field_id": PWD, "new": 12345}, {"field_id": PWD, "new": "***"}),
    ({"grid_id": "wnd[0]/usr/shell", "row": 3, "column": "PASSWORD", "vlaue": "s3cret"},
     {"grid_id": "wnd[0]/usr/shell", "row": 3, "column": "PASSWORD", "vlaue": "***"}),
    ({"field_id": FIELD, "val": "M-01"}, {"field_id": FIELD, "val": "M-01"}),
    ({"search_text": "Password rules", "tree_id": "wnd[0]/shellcont/shell", "max_results": 5},
     {"search_text": "Password rules", "tree_id": "wnd[0]/shellcont/shell", "max_results": 5}),
    # Lists of plain values stay.
    ({"table_id": "wnd[0]/usr/tblT", "rows": [1, 2]},
     {"table_id": "wnd[0]/usr/tblT", "rows": [1, 2]}),
])
def test_masked_at_every_level(args, masked):
    before = json.dumps(args)
    assert _mask_secrets(args) == masked
    assert json.dumps(args) == before  # a copy: the call keeps its values


async def test_every_argument_of_a_tool_is_known():
    """Else its value would be masked beside a target that looks secret."""
    for tool in await server.mcp.list_tools():
        for name, schema in (tool.parameters.get("properties") or {}).items():
            kinds = {s.get("type") for s in schema.get("anyOf", [schema])}
            if kinds & {"string", "integer", "number"} and not name.endswith("_id"):
                assert name in _KNOWN_KEYS | _WRITTEN_VALUE_KEYS, f"{tool.name}: {name}"


def test_every_key_of_a_step_is_known():
    for verb, (_, needed, possible) in _VERBS.items():
        for name in (verb, *needed, *possible):
            # The rest names an element, or holds more keys.
            if name not in ("set", "focus", "press", "menu", "cell", "rows", "columns", "toolbar",
                            "scroll", "node", "expect"):
                assert name in _KNOWN_KEYS | _WRITTEN_VALUE_KEYS, name


def test_a_step_with_a_wrong_key_beside_a_password():
    grid = {"cell": "wnd[0]/usr/shell", "row": 1, "column": "PASSWORD"}
    assert _mask_secrets({"steps": [{"set": PWD, "val": "s3cret"}, {**grid, "do": "focus"},
                                    {**grid, "new": "s3cret"}]}) == {"steps": [
        {"set": PWD, "val": "***"}, {**grid, "do": "focus"}, {**grid, "new": "***"}]}


@pytest.mark.parametrize("text, masked", [
    (json.dumps({PWD: "s3cret", FIELD: "M-01"}), json.dumps({PWD: "***", FIELD: "M-01"})),
    (json.dumps([{"set": PWD, "value": "s3cret"}]), json.dumps([{"set": PWD, "value": "***"}])),
    (' {"' + PWD + '": "s3cret"', "***"),  # cut off: not readable
    ("[1,2]", "[1,2]"),
    ('{"' + FIELD + '": "M-01"}', '{"' + FIELD + '": "M-01"}'),
    pytest.param("[" * 100_000 + "pwd", "***", id="nested too deep to read"),
])
def test_arguments_sent_as_json_text(text, masked):
    assert _mask_secrets({"fields": text}) == {"fields": masked}


@pytest.mark.parametrize("text", ["[Password reset] done", "{pwd}", "[1,2]"])
def test_a_text_that_is_written_stays(text):
    args = {"textedit_id": "wnd[0]/usr/cntlNOTE/shell", "text": text}
    assert _mask_secrets(args) == args


async def test_a_failed_validation_does_not_quote_the_value(caplog):
    calls = [("sap_set_batch_fields", {"fields": json.dumps({PWD: "s3cret"})}),
             ("sap_set_field", {"field_id": PWD, "value": ["s3cret"]})]
    with patch.object(server, "_ctrl", MagicMock()), \
            caplog.at_level(logging.INFO, "mcp_sap_gui.audit"):
        async with Client(server.mcp) as client:
            for tool, args in calls:
                result = await client.call_tool(tool, args, raise_on_error=False)
                assert result.is_error
    lines = [json.loads(r.message) for r in caplog.records if '"tool_call"' in r.message]
    assert [line["tool"] for line in lines] == [tool for tool, _ in calls]
    assert "s3cret" not in caplog.text
    assert lines[0]["error_msg"].startswith("invalid arguments: fields: Input should be")
    assert lines[1]["error_msg"].startswith("invalid arguments: value: Input should be")
