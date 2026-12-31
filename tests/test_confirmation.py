"""Tests for confirmation points: the middleware gate, the tool, and the CLI floor.

Client-driven tests use fastmcp's in-memory ``Client`` with an elicitation
handler so accept/decline round-trips exercise the real middleware chain
(audit -> confirmation -> tool), which direct tool calls bypass.
"""

import json
import logging
from contextlib import contextmanager
from unittest.mock import AsyncMock, MagicMock, patch

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult

import mcp_sap_gui.confirmation as _confirm_mod
import mcp_sap_gui.server as _server_mod
from mcp_sap_gui.session_manager import SessionManager

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


@pytest.fixture
def srv():
    """Configure the server module with a fresh SessionManager and config."""
    original = _server_mod.config
    _server_mod._session_mgr = SessionManager()
    _server_mod.config = _server_mod.ServerConfig()
    yield _server_mod
    _server_mod.config = original


def _make_mock_ctx():
    """Create a mock MCP Context for direct tool calls in tests."""
    return MagicMock()


def _make_elicit_ctx(action="accept", data=True, side_effect=None):
    """Mock Context whose elicit() returns a duck-typed elicitation result."""
    ctx = _make_mock_ctx()
    result = MagicMock()
    result.action = action
    result.data = data
    ctx.elicit = AsyncMock(return_value=result, side_effect=side_effect)
    return ctx


class _Elicitor:
    """Scripted client-side elicitation handler that records every prompt."""

    def __init__(self, action="accept", value=True):
        self.action = action
        self.value = value
        self.messages: list[str] = []

    @property
    def handler(self):
        async def _handler(message, response_type, params, context):
            self.messages.append(message)
            if self.action == "accept":
                return ElicitResult(action="accept", content=response_type(value=self.value))
            return ElicitResult(action=self.action)

        return _handler


async def _fake_com(fn):
    """Replacement for server._com: run the callable inline, no COM thread."""
    return fn()


def _patched_controller(**returns):
    """Patch _ctrl/_com so tool bodies hit a MagicMock instead of SAP GUI."""
    controller = MagicMock(Busy=False)
    # No popup answer to ask about: sap_press_button asks plan_popup_button
    # first, and a bare MagicMock would read as one.
    controller.plan_popup_button.return_value = None
    controller.covered_refusal.return_value = None
    for name, value in returns.items():
        getattr(controller, name).return_value = value
    ctx = patch.multiple(
        _server_mod,
        _ctrl=MagicMock(return_value=controller),
        _com=_fake_com,
    )
    return controller, ctx


def _text(result):
    return " ".join(getattr(c, "text", "") for c in result.content)


@contextmanager
def _cli(srv, argv):
    """Run server.main() hermetically: no transport, no developer .env."""
    with patch("sys.argv", argv), \
         patch.object(srv, "load_dotenv", MagicMock()), \
         patch.object(srv.mcp, "run", MagicMock()):
        yield


# ===========================================================================
# Point resolution (pure functions)
# ===========================================================================


class TestMarkConfirmed:
    """_mark_confirmed only rewrites a plain dict result."""

    def test_dict_result_gets_the_flag(self):
        from fastmcp.tools import ToolResult

        marked = _confirm_mod._mark_confirmed(ToolResult(structured_content={"a": 1}))

        assert marked.structured_content == {"a": 1, "confirmed_by_user": True}
        assert json.loads(marked.content[0].text) == marked.structured_content

    def test_error_and_multi_block_results_pass_unchanged(self):
        from fastmcp.tools import ToolResult
        from mcp.types import ImageContent, TextContent

        error = ToolResult(structured_content={"a": 1}, is_error=True)
        blocks = ToolResult(
            content=[
                TextContent(type="text", text="summary"),
                ImageContent(type="image", data="AA==", mimeType="image/png"),
            ],
            structured_content={"card": True},
        )
        text_only = ToolResult(content="plain text")

        for result in (error, blocks, text_only):
            assert _confirm_mod._mark_confirmed(result) is result


class TestPointResolution:
    """Static tool->point map, arg-aware refinements, save-button closure."""

    def test_save_button_recognised(self):
        assert _confirm_mod.is_save_button("wnd[0]/tbar[0]/btn[11]")
        assert _confirm_mod.is_save_button("/app/con[0]/ses[0]/wnd[0]/tbar[0]/btn[11]")
        assert not _confirm_mod.is_save_button("wnd[0]/tbar[1]/btn[8]")
        assert not _confirm_mod.is_save_button(None)

    def test_save_button_is_asked_in_the_tool_not_here(self):
        """The Save button asks in sap_press_button, bound to the screen (as
        F11 does in sap_send_key); all_writes still asks first, as for F11."""
        args = {"button_id": "wnd[0]/tbar[0]/btn[11]"}
        assert _confirm_mod.point_for_call(
            "sap_press_button", args, {"save"}, {"write"}) is None
        assert _confirm_mod.point_for_call(
            "sap_press_button", args, {"save", "all_writes"}, {"write"}) == "all_writes"

    def test_other_buttons_not_gated(self):
        assert _confirm_mod.point_for_call(
            "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"},
            {"save"}, {"write"},
        ) is None

    def test_send_key_is_not_mapped_to_save(self):
        """The F11 gate stays in the sap_send_key body — no double prompt."""
        assert _confirm_mod.point_for_call(
            "sap_send_key", {"key": "F11"}, {"save"}, {"write"},
        ) is None

    def test_field_writes_only_when_active(self):
        args = {"field_id": "wnd[0]/usr/txtX", "value": "1"}
        assert _confirm_mod.point_for_call("sap_set_field", args, {"save"}, {"write"}) is None
        assert _confirm_mod.point_for_call(
            "sap_set_field", args, {"save", "field_writes"}, {"write"},
        ) == "field_writes"

    def test_all_writes_covers_unmapped_write_tools(self):
        assert _confirm_mod.point_for_call(
            "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"},
            {"save", "all_writes"}, {"write"},
        ) == "all_writes"

    def test_all_writes_never_gates_read_tools(self):
        assert _confirm_mod.point_for_call(
            "sap_read_table", {"table_id": "x"}, {"save", "all_writes"}, {"read"},
        ) is None

    def test_tree_children_gated_only_when_expanding(self):
        """_check_write() is conditional for this tool; the gate mirrors it."""
        active = {"save", "all_writes"}
        assert _confirm_mod.point_for_call(
            "sap_get_tree_node_children", {"expand": False}, active, {"write"},
        ) is None
        assert _confirm_mod.point_for_call(
            "sap_get_tree_node_children", {"expand": True}, active, {"write"},
        ) == "all_writes"

    def test_prompt_includes_field_lines_and_masks_secrets(self):
        prompt = _confirm_mod.build_prompt(
            "sap_set_batch_fields",
            {"fields": {
                "wnd[0]/usr/txtMATNR": "MAT-001",
                "wnd[0]/usr/pwdRSYST-BCODE": "hunter2",
            }},
            "batch_fields",
        )
        assert "sap_set_batch_fields" in prompt
        assert "batch_fields" in prompt
        assert "MAT-001" in prompt
        assert "hunter2" not in prompt

    def test_prompt_caps_field_rows(self):
        """A modal prompt is not a report: the overflow line carries the rest."""
        prompt = _confirm_mod.build_prompt(
            "sap_set_batch_fields",
            {"fields": {f"wnd[0]/usr/txtF{i}": str(i) for i in range(60)}},
            "batch_fields",
        )
        rows = [ln for ln in prompt.splitlines() if ln.startswith("  wnd[0]")]
        assert len(rows) == 15
        assert "... and 45 more fields" in prompt

    def test_effective_points_always_include_save(self):
        assert _confirm_mod.effective_points([], []) == {"save"}
        assert _confirm_mod.effective_points(["transactions"], ["field_writes"]) == {
            "save", "transactions", "field_writes",
        }

    def test_provenance_sources(self):
        rows = _confirm_mod.points_with_provenance(["transactions"], ["field_writes"])
        by_point = {r["point"]: r["source"] for r in rows}
        assert by_point == {
            "save": "always-on",
            "transactions": "server-floor",
            "field_writes": "session",
        }

    def test_floor_wins_over_session_provenance(self):
        rows = _confirm_mod.points_with_provenance(["transactions"], ["transactions"])
        by_point = {r["point"]: r["source"] for r in rows}
        assert by_point["transactions"] == "server-floor"


# ===========================================================================
# sap_set_confirmation_points — point set management
# ===========================================================================


class TestConfirmationPointTool:
    """Add silently, elicit on effective removal, floor and save immutable."""

    async def test_adding_points_is_silent(self, srv):
        ctx = _make_elicit_ctx()
        result = await srv.sap_set_confirmation_points(["field_writes"], ctx)

        ctx.elicit.assert_not_called()
        assert result["active"] == ["field_writes", "save"]

    async def test_provenance_in_response(self, srv):
        ctx = _make_elicit_ctx()
        result = await srv.sap_set_confirmation_points(["transactions"], ctx)

        by_point = {r["point"]: r["source"] for r in result["points"]}
        assert by_point == {"save": "always-on", "transactions": "session"}

    async def test_removal_elicits_and_accept_removes(self, srv):
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["field_writes"], ctx)
        ctx.elicit.reset_mock()

        result = await srv.sap_set_confirmation_points([], ctx)

        ctx.elicit.assert_called_once()
        assert "field_writes" in ctx.elicit.call_args.kwargs["message"]
        assert result["active"] == ["save"]
        assert result["removal_declined"] == []

    async def test_removal_declined_keeps_point(self, srv):
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["field_writes"], ctx)
        ctx.elicit = AsyncMock(return_value=MagicMock(action="decline", data=None))

        result = await srv.sap_set_confirmation_points([], ctx)

        assert result["removal_declined"] == ["field_writes"]
        assert "field_writes" in result["active"]
        assert srv._session_mgr.get_confirmation_points(
            srv._session_key(ctx)
        ) == {"field_writes"}

    async def test_removal_cancelled_keeps_point(self, srv):
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["transactions"], ctx)
        ctx.elicit = AsyncMock(return_value=MagicMock(action="cancel", data=None))

        result = await srv.sap_set_confirmation_points([], ctx)

        assert "transactions" in result["active"]

    async def test_removal_accept_false_keeps_point(self, srv):
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["transactions"], ctx)
        ctx.elicit = AsyncMock(return_value=MagicMock(action="accept", data=False))

        result = await srv.sap_set_confirmation_points([], ctx)

        assert "transactions" in result["active"]

    async def test_floor_point_is_not_removable_and_does_not_elicit(self, srv):
        srv.config = srv.ServerConfig(confirmation_floor=["field_writes"])
        ctx = _make_elicit_ctx()

        result = await srv.sap_set_confirmation_points([], ctx)

        ctx.elicit.assert_not_called()
        by_point = {r["point"]: r["source"] for r in result["points"]}
        assert by_point["field_writes"] == "server-floor"

    async def test_save_point_is_not_settable(self, srv):
        ctx = _make_elicit_ctx()
        with pytest.raises(ValueError, match="Unknown confirmation point"):
            await srv.sap_set_confirmation_points(["save"], ctx)

    async def test_save_point_always_listed(self, srv):
        ctx = _make_elicit_ctx()
        result = await srv.sap_set_confirmation_points([], ctx)
        assert result["active"] == ["save"]
        assert result["always_on"] == ["save"]

    async def test_relax_fails_closed_without_elicitation(self, srv):
        from mcp.types import INVALID_REQUEST

        from tests.fakes import mcp_error

        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["field_writes"], ctx)
        ctx.elicit = AsyncMock(
            side_effect=mcp_error(INVALID_REQUEST, "Elicitation not supported")
        )

        with pytest.raises(ValueError, match="could not be asked") as exc:
            await srv.sap_set_confirmation_points([], ctx)

        assert "The points stay on: field_writes." in str(exc.value)
        assert "cannot show the server's question" in str(exc.value)
        # The client's own words are for the server log, not for the agent.
        assert "Elicitation not supported" not in str(exc.value)
        assert srv._session_mgr.get_confirmation_points(
            srv._session_key(ctx)
        ) == {"field_writes"}

    async def test_per_session_isolation(self, srv):
        ctx_a = _make_elicit_ctx()
        ctx_b = _make_elicit_ctx()

        await srv.sap_set_confirmation_points(["field_writes"], ctx_a)
        await srv.sap_set_confirmation_points(["transactions"], ctx_b)

        assert srv.active_confirmation_points(ctx_a) == {"save", "field_writes"}
        assert srv.active_confirmation_points(ctx_b) == {"save", "transactions"}

    async def test_release_does_not_clear_session_points(self, srv):
        """Point lifetime is the MCP session, not the SAP binding.

        Clearing on release would make sap_disconnect — or even a no-op
        disconnect with no binding at all — a one-call gate bypass.
        """
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["field_writes"], ctx)

        srv._session_mgr.release(srv._session_key(ctx))

        assert srv.active_confirmation_points(ctx) == {"save", "field_writes"}

    async def test_shutdown_clears_session_points(self, srv):
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["field_writes"], ctx)

        srv._session_mgr.shutdown()

        assert srv.active_confirmation_points(ctx) == {"save"}

    async def test_tool_is_read_tagged(self, srv):
        """Adding safety must be possible in every profile."""
        tools = await srv.mcp.list_tools()
        tool = next(t for t in tools if t.name == "sap_set_confirmation_points")
        assert "read" in tool.tags


# ===========================================================================
# Gating through the real middleware chain
# ===========================================================================


class TestGating:
    """Each point category gates a representative tool call end to end."""

    async def test_no_points_means_no_prompt(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor()
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_field",
                    {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                )
        assert elicitor.messages == []
        controller.set_field.assert_called_once()

    async def test_field_writes_accept_proceeds(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool(
                    "sap_set_field",
                    {"field_id": "wnd[0]/usr/txtMATNR", "value": "MAT-001"},
                )

        assert len(elicitor.messages) == 1
        assert "field_writes" in elicitor.messages[0]
        assert "MAT-001" in elicitor.messages[0]
        controller.set_field.assert_called_once()

    async def test_field_writes_decline_blocks(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_field",
                    {"field_id": "wnd[0]/usr/txtMATNR", "value": "MAT-001"},
                    raise_on_error=False,
                )

        assert result.is_error
        assert "declined by user at confirmation point 'field_writes'" in _text(result)
        controller.set_field.assert_not_called()

    async def test_field_writes_cancel_blocks(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("cancel")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_field",
                    {"field_id": "wnd[0]/usr/txtMATNR", "value": "MAT-001"},
                    raise_on_error=False,
                )

        assert result.is_error
        controller.set_field.assert_not_called()

    async def test_transactions_point_gates_execute_transaction(self, srv):
        controller, patcher = _patched_controller(
            execute_transaction={"screen": {"transaction": "MM03"}}
        )
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["transactions"]}
                )
                result = await client.call_tool(
                    "sap_execute_transaction", {"tcode": "MM03"}, raise_on_error=False
                )

        assert result.is_error
        assert "MM03" in elicitor.messages[0]
        controller.execute_transaction.assert_not_called()

    async def test_batch_fields_point_gates_batch_write(self, srv):
        controller, patcher = _patched_controller(set_batch_fields={"set": 2})
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["batch_fields"]}
                )
                await client.call_tool(
                    "sap_set_batch_fields",
                    {"fields": {"wnd[0]/usr/txtA": "1", "wnd[0]/usr/txtB": "2"}},
                )

        assert "wnd[0]/usr/txtA = 1" in elicitor.messages[0]
        controller.set_batch_fields.assert_called_once()

    async def test_save_button_is_gated_without_configuration(self, srv):
        """The Save toolbar button bypassed the F11 gate before this point."""
        controller, patcher = _patched_controller(press_button={"status": "ok"})
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                result = await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[0]/btn[11]"},
                    raise_on_error=False,
                )

        # The same refusal as a declined F11: status cancelled, nothing pressed.
        assert result.structured_content["status"] == "cancelled"
        assert result.structured_content["button_id"] == "wnd[0]/tbar[0]/btn[11]"
        assert "Save declined by user" in result.structured_content["error"]
        assert "triggers Save" in elicitor.messages[0]
        controller.press_button.assert_not_called()

    async def test_save_button_under_all_writes_asks_point_then_save(self, srv):
        controller, patcher = _patched_controller(press_button={"status": "ok"})
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )
                result = await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[0]/btn[11]"},
                )

        # As for F11: the point first, then the save (docs/CONFIRMATIONS.md).
        assert len(elicitor.messages) == 2
        assert "all_writes" in elicitor.messages[0]
        assert "triggers Save" in elicitor.messages[1]
        assert result.structured_content["confirmed_by_user"] is True
        controller.press_button.assert_called_once()

    async def test_all_writes_prompt_names_an_ordinary_button(self, srv):
        """It used to read "press the SAP Save button" for any button."""
        _, patcher = _patched_controller(press_button={"status": "ok"})
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )
                await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"},
                )

        assert "Save" not in elicitor.messages[0]
        assert "wnd[0]/tbar[1]/btn[8]" in elicitor.messages[0]

    async def test_accepted_save_button_reports_confirmed_by_user(self, srv):
        """The agent never sees the prompt, so the result must say a human
        approved it — in both the text the model reads and structured content."""
        _, patcher = _patched_controller(press_button={"status": "ok"})
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                result = await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[0]/btn[11]"},
                )

        assert result.structured_content == {"status": "ok", "confirmed_by_user": True}
        assert json.loads(_text(result)) == result.structured_content

    async def test_accepted_save_key_reports_confirmed_by_user(self, srv):
        _, patcher = _patched_controller(send_vkey={"status": "ok"}, check_vkey=None)
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                result = await client.call_tool("sap_send_key", {"key": "Save"})

        assert result.structured_content["confirmed_by_user"] is True
        assert json.loads(_text(result))["confirmed_by_user"] is True

    async def test_ungated_call_has_no_confirmed_by_user(self, srv):
        _, patcher = _patched_controller(press_button={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:
                result = await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"},
                )

        assert "confirmed_by_user" not in result.structured_content

    async def test_ordinary_button_is_not_gated(self, srv):
        controller, patcher = _patched_controller(press_button={"status": "ok"})
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"}
                )

        assert elicitor.messages == []
        controller.press_button.assert_called_once()

    async def test_all_writes_gates_sampled_write_tools(self, srv):
        controller, patcher = _patched_controller(
            press_button={"status": "ok"},
            select_tab={"status": "ok"},
            set_textedit={"status": "ok"},
        )
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )
                await client.call_tool(
                    "sap_press_button", {"button_id": "wnd[0]/tbar[1]/btn[8]"}
                )
                await client.call_tool(
                    "sap_select_tab", {"tab_id": "wnd[0]/usr/tabsT/tabpX"}
                )
                await client.call_tool(
                    "sap_set_textedit",
                    {"textedit_id": "wnd[0]/usr/cntlED/shell", "text": "note"},
                )

        assert len(elicitor.messages) == 3
        assert all("all_writes" in m for m in elicitor.messages)
        # Accepting must still run the tool, not just clear the prompt.
        controller.press_button.assert_called_once()
        controller.select_tab.assert_called_once()
        controller.set_textedit.assert_called_once()

    async def test_all_writes_never_gates_read_tools(self, srv):
        controller, patcher = _patched_controller(
            read_field={"value": "X"},
            get_screen_info={"active_window": "wnd[0]"},
        )
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )
                await client.call_tool("sap_read_field", {"field_id": "wnd[0]/usr/txtX"})
                await client.call_tool("sap_get_screen_info", {})

        assert elicitor.messages == []
        controller.read_field.assert_called_once()

    async def test_send_key_is_gated_once_by_the_body_gate(self, srv):
        """No point maps sap_send_key, so F11 keeps exactly its own gate."""
        controller, patcher = _patched_controller(
            send_vkey={"status": "ok"}, check_vkey=None,  # F11 is active
        )
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool("sap_send_key", {"key": "F11"})
                await client.call_tool("sap_send_key", {"key": "Enter"})

        assert len(elicitor.messages) == 1
        assert "triggers Save (F11)" in elicitor.messages[0]
        assert controller.send_vkey.call_count == 2

    async def test_all_writes_prompts_twice_for_the_save_key(self, srv):
        """Documented consequence: all_writes covers every write-tagged tool and
        the sap_send_key body gate is unchanged, so F11 asks twice."""
        controller, patcher = _patched_controller(
            send_vkey={"status": "ok"}, check_vkey=None,  # F11 is active
        )
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )
                await client.call_tool("sap_send_key", {"key": "F11"})

        assert len(elicitor.messages) == 2
        assert "all_writes" in elicitor.messages[0]
        assert "triggers Save (F11)" in elicitor.messages[1]
        controller.send_vkey.assert_called_once()

    async def test_points_survive_sap_disconnect(self, srv):
        """Regression: releasing the SAP binding must not disarm the gate.

        sap_disconnect is read-tagged and ungated, so if release() dropped the
        points it would be a one-call bypass — even when nothing was connected
        and the disconnect was a no-op.
        """
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool("sap_disconnect", {})
                result = await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        assert len(elicitor.messages) == 1
        assert result.is_error
        controller.set_field.assert_not_called()

    async def test_tag_lookup_is_skipped_when_no_points_are_active(self, srv):
        """Fast path: the catalog lookup only happens for all_writes."""
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("decline")
        exploding = AsyncMock(side_effect=AssertionError("tags must not be read"))
        with patcher, patch.object(_confirm_mod, "_tool_tags", exploding):
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"}
                )

        exploding.assert_not_called()
        assert elicitor.messages == []
        controller.set_field.assert_called_once()

    async def test_setting_points_is_itself_never_gated(self, srv):
        """sap_set_confirmation_points is read-tagged: adding safety never prompts."""
        _, patcher = _patched_controller()
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["all_writes"]}
                )

        assert elicitor.messages == []
        assert "all_writes" in result.data["active"]


class TestTagLookupFailsClosed:
    """A broken tag lookup must prompt, not wave the call through."""

    async def test_tool_tags_returns_write_on_lookup_failure(self):
        ctx = MagicMock()
        ctx.fastmcp.get_tool = AsyncMock(side_effect=RuntimeError("catalog gone"))

        assert await _confirm_mod._tool_tags(ctx, "sap_read_field") == {"write"}

    async def test_tool_tags_returns_write_for_an_unknown_tool(self):
        # FastMCP 4 returns None instead of raising.
        ctx = MagicMock()
        ctx.fastmcp.get_tool = AsyncMock(return_value=None)

        assert await _confirm_mod._tool_tags(ctx, "no_such_tool") == {"write"}

    def test_a_hashed_name_is_gated_under_the_tools_own_name(self):
        # FastMCP 4 also routes a tool an MCP App may call under a hashed
        # name. Built by FastMCP itself: the form changed in 4.2
        # (<hash>_<name> became __<hash>_<name>).
        from fastmcp.server.providers.addressing import hashed_backend_name

        hashed = hashed_backend_name("some-app", "sap_set_field")
        assert hashed != "sap_set_field"
        assert _confirm_mod._local_name(hashed) == "sap_set_field"
        assert _confirm_mod._local_name("sap_set_field") == "sap_set_field"

    async def test_all_writes_still_prompts_when_the_lookup_raises(self, srv):
        """Driven at the middleware directly: patching mcp.get_tool through a
        Client would break tool dispatch itself."""
        from datetime import datetime, timezone

        from fastmcp.exceptions import ToolError
        from fastmcp.server.middleware import MiddlewareContext

        ctx = MagicMock()
        ctx.session = object()
        ctx.fastmcp.get_tool = AsyncMock(side_effect=RuntimeError("catalog gone"))
        ctx.elicit = AsyncMock(return_value=MagicMock(action="decline", data=None))
        srv._session_mgr.set_confirmation_points(srv._session_key(ctx), {"all_writes"})

        params = MagicMock()
        params.name = "sap_some_unlisted_tool"
        params.arguments = {"value": "x"}
        mw_ctx = MiddlewareContext(
            message=params,
            fastmcp_context=ctx,
            timestamp=datetime.now(timezone.utc),
            method="tools/call",
        )
        ran = []

        async def _next(_ctx):
            ran.append(True)
            return MagicMock()

        with pytest.raises(ToolError, match="declined by user"):
            middleware = _confirm_mod.ConfirmationMiddleware(
                active_points=srv.active_confirmation_points,
                precheck=srv.precheck_before_confirmation,
            )
            await middleware.on_call_tool(mw_ctx, _next)

        ctx.elicit.assert_awaited_once()
        assert ran == []


class TestFailClosed:
    """Clients without elicitation support: match the save gate (fail closed)."""

    async def test_gated_call_fails_without_elicitation_handler(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher:
            async with Client(srv.mcp) as client:  # no elicitation_handler
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        assert result.is_error
        assert "the user could not be asked" in _text(result)
        assert "This client cannot show the server's question" in _text(result)
        # Live (Claude desktop Chat, Cowork): what to tell the user, and that
        # turning the point off is no way out.
        assert "Nothing was executed" in _text(result)
        assert "cannot be turned off here either" in _text(result)
        assert _confirm_mod.NO_DIALOG_DOCS in _text(result)
        controller.set_field.assert_not_called()

    async def test_save_gate_still_fails_closed(self, srv):
        """Pins the pre-existing sap_send_key behaviour this feature must match."""
        controller, patcher = _patched_controller(
            send_vkey={"status": "ok"}, check_vkey=None,  # F11 is active
        )
        with patcher:
            async with Client(srv.mcp) as client:
                result = await client.call_tool(
                    "sap_send_key", {"key": "F11"}, raise_on_error=False
                )

        assert result.is_error
        assert "Save not sent: the user could not be asked" in _text(result)
        assert "Nothing was sent to SAP" in _text(result)
        assert "the user can press Save in SAP GUI" in _text(result)
        controller.send_vkey.assert_not_called()


class TestPolicyOrdering:
    """Read-only, the blocklist and the OK-code guard reject before any prompt.

    Rejections must also be byte-identical with and without an active point,
    or the error text tells the agent which points are armed.
    """

    async def _call(self, srv, points, tool, args, controller_returns):
        controller, patcher = _patched_controller(**controller_returns)
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                if points:
                    await client.call_tool(
                        "sap_set_confirmation_points", {"points": points}
                    )
                result = await client.call_tool(tool, args, raise_on_error=False)
        return result, elicitor, controller

    async def test_read_only_wins_without_eliciting(self, srv):
        srv.config = srv.ServerConfig(read_only=True)
        args = {"field_id": "wnd[0]/usr/txtX", "value": "1"}

        ungated, _, _ = await self._call(
            srv, [], "sap_set_field", args, {"set_field": {"status": "ok"}},
        )
        gated, elicitor, controller = await self._call(
            srv, ["field_writes"], "sap_set_field", args, {"set_field": {"status": "ok"}},
        )

        assert gated.is_error and ungated.is_error
        assert "read-only mode" in _text(gated)
        # Byte-identical: the gate must not be observable through the error.
        assert _text(gated) == _text(ungated)
        assert elicitor.messages == []
        controller.set_field.assert_not_called()

    async def test_blocked_transaction_wins_without_eliciting(self, srv):
        args = {"tcode": "SE16N"}

        ungated, _, _ = await self._call(
            srv, [], "sap_execute_transaction", args, {"execute_transaction": {"ok": 1}},
        )
        gated, elicitor, controller = await self._call(
            srv, ["transactions"], "sap_execute_transaction", args,
            {"execute_transaction": {"ok": 1}},
        )

        assert gated.is_error and ungated.is_error
        assert "blocked by security policy" in _text(gated)
        assert _text(gated) == _text(ungated)
        assert elicitor.messages == []
        # The blocked t-code never reaches the approval dialog.
        assert "SE16N" not in "".join(elicitor.messages)
        controller.execute_transaction.assert_not_called()

    async def test_okcode_bypass_wins_without_eliciting(self, srv):
        """A blocked t-code smuggled through the OK-code field rejects first."""
        args = {"field_id": "wnd[0]/tbar[0]/okcd", "value": "/nSE16N"}

        ungated, _, _ = await self._call(
            srv, [], "sap_set_field", args, {"set_field": {"status": "ok"}},
        )
        gated, elicitor, controller = await self._call(
            srv, ["field_writes"], "sap_set_field", args, {"set_field": {"status": "ok"}},
        )

        assert gated.is_error and ungated.is_error
        assert "command field" in _text(gated)
        assert _text(gated) == _text(ungated)
        assert elicitor.messages == []
        controller.set_field.assert_not_called()

    async def test_okcode_bypass_in_batch_fields_wins_without_eliciting(self, srv):
        args = {"fields": {
            "wnd[0]/usr/txtMATNR": "MAT-001",
            "wnd[0]/tbar[0]/okcd": "SE38",
        }}

        ungated, _, _ = await self._call(
            srv, [], "sap_set_batch_fields", args, {"set_batch_fields": {"set": 0}},
        )
        gated, elicitor, controller = await self._call(
            srv, ["batch_fields"], "sap_set_batch_fields", args,
            {"set_batch_fields": {"set": 0}},
        )

        assert gated.is_error and ungated.is_error
        assert "command field" in _text(gated)
        assert _text(gated) == _text(ungated)
        assert elicitor.messages == []
        controller.set_batch_fields.assert_not_called()


# ===========================================================================
# Audit
# ===========================================================================


def _confirmation_records(caplog):
    """Confirmation outcomes. On MCP 2026-07-28 the question round also logs
    an "asked" line; it is left out here so one list fits both eras."""
    records = []
    for record in caplog.records:
        if record.name != "mcp_sap_gui.audit":
            continue
        payload = json.loads(record.message)
        if payload.get("event") == "confirmation" and payload.get("outcome") != "asked":
            records.append(payload)
    return records


class TestConfirmationAudit:
    """The audit log must distinguish accepted from declined confirmations."""

    async def test_accepted_confirmation_is_logged(self, srv, caplog):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("accept")
        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"), patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"}
                )

        events = _confirmation_records(caplog)
        assert events == [{
            "event": "confirmation",
            "ts": events[0]["ts"],
            "point": "field_writes",
            "tool": "sap_set_field",
            "outcome": "accepted",
            "elapsed_ms": events[0]["elapsed_ms"],
            "approved_by": "user",
        }]
        assert isinstance(events[0]["elapsed_ms"], float)

    async def test_declined_confirmation_is_logged(self, srv, caplog):
        _, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("decline")
        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"), patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        events = _confirmation_records(caplog)
        assert [e["outcome"] for e in events] == ["declined"]
        assert events[0]["tool"] == "sap_set_field"

    async def test_unsupported_client_is_logged(self, srv, caplog):
        _, patcher = _patched_controller(set_field={"status": "ok"})
        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"), patcher:
            async with Client(srv.mcp) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        events = _confirmation_records(caplog)
        assert [e["outcome"] for e in events] == ["unsupported_client"]

    @pytest.mark.parametrize("action, outcome", [
        ("accept", "accepted"), ("decline", "declined"), ("cancel", "declined"),
    ])
    async def test_save_key_outcome_is_logged(self, srv, caplog, action, outcome):
        """The sap_send_key body gate leaves the same audit record as the
        middleware: the save point, the tool, the outcome."""
        _, patcher = _patched_controller(send_vkey={"status": "ok"}, check_vkey=None)
        elicitor = _Elicitor(action)
        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"), patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool("sap_send_key", {"key": "Save"},
                                       raise_on_error=False)

        events = _confirmation_records(caplog)
        assert [(e["point"], e["tool"], e["outcome"]) for e in events] == [
            ("save", "sap_send_key", outcome),
        ]

    async def test_save_key_unsupported_client_is_logged(self, srv, caplog):
        _, patcher = _patched_controller(send_vkey={"status": "ok"}, check_vkey=None)
        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"), patcher:
            async with Client(srv.mcp) as client:
                await client.call_tool(
                    "sap_send_key", {"key": "F11"}, raise_on_error=False,
                )

        events = _confirmation_records(caplog)
        assert [e["outcome"] for e in events] == ["unsupported_client"]

    async def test_relaxation_outcome_is_logged(self, srv, caplog):
        ctx = _make_elicit_ctx()
        await srv.sap_set_confirmation_points(["field_writes"], ctx)
        ctx.elicit = AsyncMock(return_value=MagicMock(action="decline", data=None))

        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"):
            await srv.sap_set_confirmation_points([], ctx)

        events = _confirmation_records(caplog)
        assert events[0]["tool"] == "sap_set_confirmation_points"
        assert events[0]["outcome"] == "declined"
        assert events[0]["point"] == "field_writes"

    async def test_blocked_call_still_produces_a_tool_call_audit_line(self, srv, caplog):
        """Audit must stay outside the gate, else blocked calls vanish."""
        _, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("decline")
        with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"), patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        tool_calls = [
            json.loads(r.message) for r in caplog.records
            if r.name == "mcp_sap_gui.audit"
        ]
        # On MCP 2026-07-28 the question round has its own line first.
        errored = [
            e for e in tool_calls
            if e.get("event") == "tool_call" and e.get("tool") == "sap_set_field"
            and e.get("status") != "input_required"
        ]
        assert errored and errored[0]["status"] == "error"


# ===========================================================================
# CLI floor
# ===========================================================================


class TestConfirmationCLIFloor:
    """--confirm is an immutable floor, modelled on --read-only."""

    def test_cli_populates_the_floor(self, srv):
        argv = ["mcp-sap-gui", "--confirm", "field_writes", "transactions"]
        with _cli(srv, argv):
            srv.main()
        assert srv.config.confirmation_floor == ["field_writes", "transactions"]

    def test_cli_rejects_unknown_points(self, srv):
        argv = ["mcp-sap-gui", "--confirm", "everything"]
        with _cli(srv, argv), pytest.raises(SystemExit):
            srv.main()

    def test_config_rejects_unknown_floor_points(self, srv):
        with pytest.raises(ValueError, match="Unknown confirmation point"):
            srv.ServerConfig(confirmation_floor=["nope"])

    async def test_floor_applies_to_a_fresh_session(self, srv):
        srv.config = srv.ServerConfig(confirmation_floor=["transactions"])
        controller, patcher = _patched_controller(execute_transaction={"ok": True})
        elicitor = _Elicitor("decline")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                result = await client.call_tool(
                    "sap_execute_transaction", {"tcode": "MM03"}, raise_on_error=False
                )

        assert result.is_error
        assert "confirmation point 'transactions'" in _text(result)
        controller.execute_transaction.assert_not_called()

    async def test_floor_survives_a_removal_attempt(self, srv):
        srv.config = srv.ServerConfig(confirmation_floor=["transactions"])
        controller, patcher = _patched_controller(execute_transaction={"ok": True})
        elicitor = _Elicitor("accept")
        with patcher:
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool("sap_set_confirmation_points", {"points": []})
                await client.call_tool(
                    "sap_execute_transaction", {"tcode": "MM03"}, raise_on_error=False
                )

        # One prompt only: the gate. Removing a floor point never prompts.
        assert len(elicitor.messages) == 1
        assert "Confirmation point 'transactions' is active" in elicitor.messages[0]
        controller.execute_transaction.assert_called_once()



# ===========================================================================
# Read-only scripting on the SAP server
# ===========================================================================


class TestReadOnlyScripting:
    """A server with sapgui/user_scripting_set_readonly rejects every set in
    COM; the write gate says so up front instead."""

    @staticmethod
    def _bound(srv, controller, read_only):
        controller.scripting_read_only = read_only
        # The client's lifespan builds its own SessionManager: patch the class.
        return patch.object(SessionManager, "get_existing",
                            return_value=MagicMock(controller=controller))

    async def test_write_is_refused_with_the_reason(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher, self._bound(srv, controller, True):
            async with Client(srv.mcp) as client:
                result = await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        assert result.is_error
        assert "read-only scripting" in _text(result)
        controller.set_field.assert_not_called()

    async def test_reading_still_works(self, srv):
        controller, patcher = _patched_controller(read_field={"value": "A"})
        with patcher, self._bound(srv, controller, True):
            async with Client(srv.mcp) as client:
                result = await client.call_tool(
                    "sap_read_field", {"field_id": "wnd[0]/usr/txtX"},
                )

        assert not result.is_error
        controller.read_field.assert_called_once()

    async def test_gated_write_is_refused_before_prompting(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        elicitor = _Elicitor("accept")
        with patcher, self._bound(srv, controller, True):
            async with Client(srv.mcp, elicitation_handler=elicitor.handler) as client:
                await client.call_tool(
                    "sap_set_confirmation_points", {"points": ["field_writes"]}
                )
                result = await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                    raise_on_error=False,
                )

        assert result.is_error and "read-only scripting" in _text(result)
        assert elicitor.messages == []

    async def test_writable_session_is_unaffected(self, srv):
        controller, patcher = _patched_controller(set_field={"status": "ok"})
        with patcher, self._bound(srv, controller, False):
            async with Client(srv.mcp) as client:
                await client.call_tool(
                    "sap_set_field", {"field_id": "wnd[0]/usr/txtX", "value": "1"},
                )

        controller.set_field.assert_called_once()


# ===========================================================================
# A tool the server would not run is never asked about
# ===========================================================================


def _small_gated_server():
    """A small server with the production gate and tools named like ours.

    Hiding tools on ``srv.mcp`` itself would stay in place for the tests that
    follow, so the profile is applied to a server of its own.
    """
    from fastmcp import FastMCP

    small = FastMCP("gate-test")
    small.add_middleware(_confirm_mod.ConfirmationMiddleware(
        active_points=_server_mod.active_confirmation_points,
        precheck=_server_mod.precheck_before_confirmation,
    ))
    ran: list[str] = []

    @small.tool(tags={"write"})
    async def sap_set_field(field_id: str, value: str) -> dict:
        """Write-tagged, as in the real server."""
        ran.append(field_id)
        return {"status": "ok"}

    @small.tool(tags={"read"})
    async def sap_read_field(field_id: str) -> dict:
        """Read-tagged."""
        return {"value": "A"}

    return small, ran


async def _answer(server, floor, tool, args, srv, **config):
    """Call *tool* and return (error text, questions shown)."""
    srv.config = srv.ServerConfig(confirmation_floor=floor, **config)
    elicitor = _Elicitor("accept")
    async with Client(server, elicitation_handler=elicitor.handler) as client:
        try:
            result = await client.call_tool(tool, args, raise_on_error=False)
            text = _text(result) if result.is_error else ""
        except Exception as exc:  # an unknown tool may be a protocol error
            text = str(exc)
    return text, elicitor.messages


class TestHiddenToolIsRefusedBeforeAnyQuestion:
    """``--profile exploration`` hides the write tools. A call to one used to
    be asked about first and answered "Unknown tool" afterwards, when a
    confirmation point covered it. The refusal comes first now, in the same
    words as without the point."""

    ARGS = {"field_id": "wnd[0]/usr/txtX", "value": "1"}

    async def test_a_hidden_tool_is_refused_without_a_question(self, srv):
        server, ran = _small_gated_server()
        server.disable(tags={"write"})

        ungated, _ = await _answer(server, [], "sap_set_field", self.ARGS, srv)
        gated, asked = await _answer(
            server, ["field_writes"], "sap_set_field", self.ARGS, srv)

        assert "Unknown tool" in ungated and "sap_set_field" in ungated
        assert gated == ungated
        assert asked == []
        assert ran == []

    async def test_read_only_does_not_change_the_words(self, srv):
        server, _ = _small_gated_server()
        server.disable(tags={"write"})

        ungated, _ = await _answer(
            server, [], "sap_set_field", self.ARGS, srv, read_only=True)
        gated, asked = await _answer(
            server, ["field_writes"], "sap_set_field", self.ARGS, srv, read_only=True)

        assert "Unknown tool" in gated and gated == ungated
        assert asked == []

    async def test_a_name_no_tool_has_is_refused_without_a_question(self, srv):
        server, _ = _small_gated_server()

        ungated, _ = await _answer(server, [], "sap_no_such_tool", {"value": "x"}, srv)
        gated, asked = await _answer(
            server, ["all_writes"], "sap_no_such_tool", {"value": "x"}, srv)

        assert "Unknown tool" in gated and gated == ungated
        assert asked == []

    async def test_a_visible_tool_is_still_asked_about(self, srv):
        server, ran = _small_gated_server()

        text, asked = await _answer(
            server, ["field_writes"], "sap_set_field", self.ARGS, srv)

        assert text == ""
        assert len(asked) == 1 and "field_writes" in asked[0]
        assert ran == ["wnd[0]/usr/txtX"]

    async def test_the_gate_raises_what_the_server_raises(self, srv):
        """Over MCP, FastMCP words every NotFoundError itself, so the tests
        above would pass whatever text the gate used. In process nothing
        rewrites it: type and text have to be the server's own."""
        from fastmcp.exceptions import NotFoundError

        server, _ = _small_gated_server()
        server.disable(tags={"write"})

        async def raised(floor):
            srv.config = srv.ServerConfig(confirmation_floor=floor)
            with pytest.raises(NotFoundError) as caught:
                await server.call_tool("sap_set_field", self.ARGS)
            return str(caught.value)

        assert await raised(["field_writes"]) == await raised([])
        assert await raised(["field_writes"]) == "Unknown tool: 'sap_set_field'"

    async def test_a_tool_called_by_its_hashed_name_is_asked_about_and_runs(self, srv):
        """A tool an MCP App may call is also reachable under a hashed name,
        which the lookup by name does not find. It is a tool the server runs,
        so the gate asks about it; without the second lookup it would be
        refused as unknown."""
        from fastmcp import FastMCP
        from fastmcp.apps.app import FastMCPApp
        from fastmcp.server.providers.addressing import hashed_backend_name

        server = FastMCP("gate-test")
        server.add_middleware(_confirm_mod.ConfirmationMiddleware(
            active_points=_server_mod.active_confirmation_points,
            precheck=_server_mod.precheck_before_confirmation,
        ))
        ran: list[str] = []
        panel = FastMCPApp("panel")

        @panel.tool()
        async def sap_set_field(field_id: str, value: str) -> dict:
            """Write tool of an app."""
            ran.append(field_id)
            return {"status": "ok"}

        server.add_provider(panel)
        hashed = hashed_backend_name("panel", "sap_set_field")

        text, asked = await _answer(server, ["field_writes"], hashed, self.ARGS, srv)

        assert text == ""
        assert len(asked) == 1 and "field_writes" in asked[0]
        assert ran == ["wnd[0]/usr/txtX"]

        unknown = hashed.replace("sap_set_field", "sap_no_such_tool")
        text, asked = await _answer(server, ["all_writes"], unknown, self.ARGS, srv)

        assert "Unknown tool" in text and asked == []

    async def test_a_visible_tool_is_still_asked_about_under_all_writes(self, srv):
        server, ran = _small_gated_server()
        server.disable(tags={"read"})  # hides the other tool, not this one

        text, asked = await _answer(
            server, ["all_writes"], "sap_set_field", self.ARGS, srv)

        assert text == ""
        assert len(asked) == 1 and "all_writes" in asked[0]
        assert ran == ["wnd[0]/usr/txtX"]
