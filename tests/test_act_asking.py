"""A step of ``sap_act`` that asks the user: a save, or a popup answer that
may save. It is asked about as its own tool asks, once, and only when it is
the whole list. Fakes only, in both protocol versions."""

from __future__ import annotations

import json
import logging
from unittest.mock import patch

import pytest
from fastmcp import Client, Context

from mcp_sap_gui import confirmation, server
from mcp_sap_gui.act import ACT_TOOL
from tests.conftest import MCP_TEST_ERA
from tests.test_act_steps import FIELD, SAVE, Sap, User, act, call, serving
from tests.test_window_on_top import SAVE_FIRST, UNREAD

F11 = {"key": "F11"}
FILL = {"set": FIELD, "value": "1"}
IN_POPUP = {"set": "wnd[1]/usr/txtNAME", "value": "1"}
ALLOW = '{"systems": {"DEV/100": {"save": "allow"}}}'
DENY = '{"default": {"save": "deny"}}'
YES, NO = (f"wnd[1]/usr/btn{b}" for b in ("SPOP-OPTION1", "SPOP-OPTION2"))


def popup(kind=SAVE_FIRST):
    sap = Sap(windows=2, popup=kind)
    sap._session.findById("wnd[1]").Text = kind["title"]
    return sap


def pressed(sap):
    """The buttons that were pressed, with how often."""
    return {short: element.press.call_count
            for short, element in sap._session.elements.items() if element.press.called}


def keys(sap):
    return [c.args[0] for element in sap._session.elements.values()
            for c in element.sendVKey.call_args_list]


class TestASaveAlone:
    async def test_asks_as_its_tool_does_and_is_sent_once(self):
        _, _, single = await call("sap_send_key", {"key": "F11"})
        sap = Sap()
        result, _, asked = await act(F11, controller=sap)
        assert asked == single and len(asked) == 1
        assert keys(sap) == [11]
        found = result.structured_content
        assert found["outcome"] == "done" and found["steps"] == ["ok"]
        assert found["confirmed_by_user"] is True

    async def test_the_save_button_too(self):
        sap = Sap()
        result, _, asked = await act({"press": SAVE}, controller=sap)
        assert len(asked) == 1 and pressed(sap) == {SAVE: 1}
        assert result.structured_content["confirmed_by_user"] is True

    @pytest.mark.parametrize("action", ["decline", "cancel"])
    async def test_a_no_sends_nothing_and_is_not_unknown(self, action):
        sap = Sap()
        result, text, asked = await act(F11, controller=sap, user=User(action))
        found = json.loads(text)
        assert len(asked) == 1 and keys(sap) == [] and result.is_error
        assert found["outcome"] == "stopped" and found["steps"] == ["failed"]
        assert f"declined by user ({action})" in found["error"]
        assert "confirmed_by_user" not in found

    async def test_a_client_that_cannot_ask_sends_nothing(self):
        sap = Sap()
        with serving(sap):
            async with Client(server.mcp) as client:
                result = await client.call_tool(
                    ACT_TOOL, {"screen_id": "one", "steps": [F11]}, raise_on_error=False)
        found = json.loads(result.content[0].text)
        assert keys(sap) == [] and result.is_error
        assert found["outcome"] == "stopped"
        assert "the user could not be asked" in found["error"]
        assert "may have reached SAP" not in found["error"]

    async def test_a_save_that_broke_off_is_unknown(self):
        sap = Sap()

        def breaks(vkey, window=None):
            raise RuntimeError("the server went away")

        sap.send_vkey = breaks
        _, text, asked = await act(F11, controller=sap)
        found = json.loads(text)
        assert len(asked) == 1 and found["outcome"] == "unknown"
        assert "Step 1 (key F11): the server went away. It may have reached" in found["error"]

    async def test_another_screen_after_the_question_gets_no_save(self):
        sap = Sap()
        user = User(on_ask=lambda: setattr(
            sap, "save_target", lambda: {"system": "DEV", "client": "100",
                                         "user": "TESTUSER", "title": "Another"}))
        result, text, _ = await act(F11, controller=sap, user=user)
        assert keys(sap) == [] and result.is_error
        assert json.loads(text)["outcome"] == "stopped" and "changed" in text

    async def test_a_click_into_a_field_while_the_question_is_open_is_no_change(self):
        """The person looks at the screen before saying yes. The save goes
        to the screen the question named, as F11 through its own tool."""
        sap = Sap()
        user = User(on_ask=lambda: setattr(sap, "screen_id", "clicked"))
        result, _, asked = await act(F11, controller=sap, user=user)
        assert len(asked) == 1 and keys(sap) == [11]
        assert result.structured_content["outcome"] == "done"

    async def test_an_old_screen_id_is_refused_before_the_question(self):
        sap = Sap()
        result, text, asked = await act(F11, screen_id="old", controller=sap)
        assert asked == [] and keys(sap) == []
        assert json.loads(text)["error_code"] == "screen_changed"

    async def test_with_a_confirmation_point_both_ask(self):
        sap = Sap()
        result, _, asked = await act(F11, controller=sap, confirmation_floor=["all_writes"])
        assert len(asked) == 2 and "'all_writes'" in asked[0] and "Save (F11)" in asked[1]
        assert keys(sap) == [11]
        assert result.structured_content["confirmed_by_user"] is True

    async def test_a_no_to_the_second_question_sends_nothing(self):
        sap, user = Sap(), User()
        user.on_ask = lambda: setattr(
            user, "action", "accept" if len(user.asked) == 1 else "decline")
        _, text, asked = await act(F11, controller=sap, user=user,
                                   confirmation_floor=["all_writes"])
        assert len(asked) == 2 and keys(sap) == []
        assert json.loads(text)["outcome"] == "stopped"

    async def test_the_launch_option_answers_as_itself(self):
        sap = Sap()
        result, _, _ = await act(F11, controller=sap, client_approves=("save",))
        assert keys(sap) == [11]
        assert result.structured_content["confirmed_by_launch"] is True
        assert "confirmed_by_user" not in result.structured_content

    async def test_the_log_names_the_tool_that_asked(self, caplog):
        with caplog.at_level(logging.INFO, "mcp_sap_gui.audit"):
            await act(F11)
        lines = [json.loads(r.message) for r in caplog.records
                 if r.name == "mcp_sap_gui.audit"]
        accepted = [(x["point"], x["tool"]) for x in lines if x.get("outcome") == "accepted"]
        assert accepted == [("save", "sap_send_key")]


class TestASaveAfterOtherSteps:
    @pytest.mark.parametrize("last", [F11, {"key": "Save"}, {"press": SAVE}])
    async def test_the_list_stops_before_it(self, last):
        sap = Sap()
        result, text, asked = await act(FILL, last, controller=sap)
        found = json.loads(text)
        assert asked == [] and result.is_error
        assert keys(sap) == [] and pressed(sap) == {}
        assert FIELD in sap.sent()
        assert found["outcome"] == "stopped" and found["step"] == 2
        assert found["steps"] == ["ok", "not_run"]
        assert found["error_code"] == "asks_the_user"
        assert "Send it as the only step" in found["error"]
        assert found["look"]["screen_id"] == "one"

    async def test_where_the_user_needs_no_question_it_ends_the_list(self):
        sap = Sap()
        result, _, asked = await act(FILL, F11, controller=sap, rules=ALLOW,
                                     save_allow_counts=True)
        found = result.structured_content
        assert asked == [] and keys(sap) == [11]
        assert found["outcome"] == "done" and found["save_question"] == "not_asked"
        assert "confirmed_by_user" not in found

    async def test_the_same_for_a_popup_answer(self):
        sap = popup()
        result, _, asked = await act(IN_POPUP, {"answer": "Yes"}, controller=sap, rules=ALLOW,
                                     save_allow_counts=True)
        assert asked == [] and pressed(sap) == {YES: 1}
        assert result.structured_content["save_question"] == "not_asked"

    async def test_where_saves_are_denied_nothing_of_the_list_is_done(self):
        sap = Sap()
        _, text, asked = await act(FILL, F11, controller=sap, rules=DENY)
        found = json.loads(text)
        assert asked == [] and sap.sent() == [] and found["outcome"] == "refused"
        assert "a save is refused on DEV/100" in found["error"]

    async def test_not_known_whether_it_asks_counts_as_a_yes(self):
        with patch.object(server, "_saves_on", side_effect=RuntimeError("busy")):
            _, text, _ = await act(FILL, F11)
        assert json.loads(text)["error_code"] == "asks_the_user"

    async def test_a_question_nobody_saw_coming(self):
        """The popup answer turned into one that may save after the check."""
        async def no(*_):
            return False

        sap = Sap()
        with patch.object(server, "_asks_the_user", no):
            result, text, asked = await act(FILL, F11, controller=sap)
        if MCP_TEST_ERA == "legacy":  # asked in the middle of the call
            assert len(asked) == 1 and keys(sap) == [11]
        else:
            found = json.loads(text)
            assert asked == [] and keys(sap) == [] and found["outcome"] == "stopped"
            assert "send it as the only step of sap_act" in found["error"]


class TestAPopupAnswer:
    async def test_one_that_may_save_asks_as_its_tool_does(self):
        _, _, single = await call("sap_handle_popup", {"action": "press", "button_text": "Yes"},
                                  controller=popup())
        sap = popup()
        result, _, asked = await act({"answer": "Yes"}, controller=sap)
        assert asked == single and len(asked) == 1
        assert pressed(sap) == {YES: 1}
        assert result.structured_content["confirmed_by_user"] is True

    async def test_confirm_and_the_button_by_its_id_ask_too(self):
        for step in ({"answer": "confirm"}, {"press": YES}):
            sap = popup()
            _, _, asked = await act(step, controller=sap)
            assert len(asked) == 1 and pressed(sap) == {YES: 1}

    async def test_no_does_not_ask(self):
        sap = popup()
        result, _, asked = await act({"answer": "No"}, controller=sap)
        assert asked == [] and pressed(sap) == {NO: 1}
        assert result.structured_content["outcome"] == "done"

    @pytest.mark.parametrize("kind", [SAVE_FIRST, UNREAD])
    async def test_cancel_never_asks(self, kind):
        sap = popup(kind)
        _, _, asked = await act({"answer": "cancel"}, controller=sap)
        assert asked == []
        if kind is UNREAD:
            assert pressed(sap) == {"wnd[1]/usr/btnBUTTON_3": 1}
        else:  # no Cancel button: F12, never No
            assert pressed(sap) == {} and keys(sap) == [12]

    async def test_a_key_that_leaves_the_popup_open_is_not_called_done(self):
        sap = popup()
        result, text, _ = await act({"answer": "cancel"}, controller=sap)
        found = json.loads(text)
        assert keys(sap) == [12] and result.is_error
        assert (found["outcome"], found["steps"]) == ("stopped", ["failed"])
        assert "F12 changed nothing, the popup is still open" in found["error"]
        assert "action=" not in text  # that is the tool's own argument

        sap = popup()
        sap._session.findById("wnd[1]").sendVKey.side_effect = lambda vkey: (
            sap.popup.update(title="Next one"))
        result, _, _ = await act({"answer": "cancel"}, controller=sap)
        assert result.structured_content["outcome"] == "done"

    async def test_any_answer_to_a_question_nobody_can_read_asks(self):
        sap = popup(UNREAD)
        _, _, asked = await act({"answer": "No"}, controller=sap)
        assert len(asked) == 1 and "cannot read" in asked[0]
        assert pressed(sap) == {"wnd[1]/usr/btnBUTTON_2": 1}

    async def test_after_a_field_of_the_popup_the_list_stops_before_it(self):
        sap = popup()
        _, text, asked = await act(IN_POPUP, {"answer": "Yes"}, controller=sap)
        found = json.loads(text)
        assert asked == [] and pressed(sap) == {}
        assert found["steps"] == ["ok", "not_run"] and found["error_code"] == "asks_the_user"
        sap = popup()
        result, _, asked = await act(IN_POPUP, {"answer": "No"}, controller=sap)
        assert result.structured_content["steps"] == ["ok", "ok"] and pressed(sap) == {NO: 1}

    @pytest.mark.parametrize("kind, answer, code, words", [
        (None, "Yes", "no_popup", "no popup is open"),
        (SAVE_FIRST, "Perhaps", "no_such_button", "No button matching 'Perhaps'"),
        ({**SAVE_FIRST, "buttons": [{"id": NO, "text": "Later", "tooltip": ""}]},
         "confirm", "popup_needs_an_answer", "Enter was not sent")])
    async def test_an_answer_that_is_not_there_does_nothing_of_the_list(
            self, kind, answer, code, words):
        sap = Sap(windows=2, popup=kind)
        result, text, asked = await act(IN_POPUP, {"answer": answer}, controller=sap,
                                        confirmation_floor=["all_writes"])
        found = json.loads(text)
        assert asked == [] and sap.sent() == [] and result.is_error
        assert (found["outcome"], found["step"], found["error_code"]) == ("refused", 2, code)
        assert words in found["error"]

    async def test_a_popup_that_changed_before_the_press(self):
        sap = popup()
        with patch.object(Sap, "popup_changed", lambda self, popup: "It changed."):
            _, text, _ = await act({"answer": "Yes"}, controller=sap)
        found = json.loads(text)
        assert pressed(sap) == {} and found["outcome"] == "stopped"
        assert found["error_code"] == "popup_changed"

    async def test_a_press_that_broke_off_is_unknown(self):
        sap = popup()
        sap._session.findById(NO).press.side_effect = RuntimeError("RPC failed")
        _, text, _ = await act({"answer": "No"}, controller=sap)
        assert json.loads(text)["outcome"] == "unknown"

    async def test_where_saves_are_denied(self):
        sap = popup()
        _, text, asked = await act({"answer": "Yes"}, controller=sap, rules=DENY)
        assert asked == [] and pressed(sap) == {}
        assert json.loads(text)["outcome"] == "refused"


async def test_a_script_that_calls_sap_act_cannot_ask_on_2026_07_28():
    """Only a client's own call of sap_act can bring its answer back."""
    async def script(ctx: Context) -> dict:
        result = await ctx.fastmcp.call_tool(
            ACT_TOOL, {"screen_id": "one", "steps": [F11]})
        return result.structured_content

    sap = Sap()
    server.mcp.tool(script)
    try:
        result, text, asked = await call("script", {}, controller=sap)
    finally:
        server.mcp.local_provider.remove_tool("script")
    if MCP_TEST_ERA == "legacy":
        assert len(asked) == 1 and keys(sap) == [11]
    else:
        assert asked == [] and keys(sap) == []
        assert "called from a script (script)" in text


def test_what_a_step_may_ask_ends_with_the_step():
    with confirmation.only_step("sap_send_key"):
        assert confirmation._ONLY_STEP.get() == "sap_send_key"
    assert confirmation._ONLY_STEP.get() is None
