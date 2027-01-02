"""How ``sap_act`` runs its steps: in order, one at a time, and it stops where
going on would act on a screen nobody has seen."""

from __future__ import annotations

import asyncio
import json
from unittest.mock import patch

import pytest
from fastmcp import Client

from mcp_sap_gui import server
from mcp_sap_gui.act import MAX_SECONDS, calls_of, run_steps, tables_of, written_cells
from tests.test_act_steps import FIELD, GRID, TABLE, TREE, Sap, User, act, serving
from tests.test_look import Element, Session, controller, main_window

BOX = "wnd[0]/usr/chkX"
FILL = {"set": FIELD, "value": "1"}
TICK = {"set": BOX, "value": True}
ENTER = {"key": "Enter"}
FRAME = {"session": ["/app/con[0]/ses[0]"], "window": "wnd[0]",
         "screen": ["MM01", "SAPLMGMM", "60"], "error": "", "named": {},
         "cells": {f"{TABLE}[0,1]": "A"}}


class Fake:
    """*results* and *frames* by the number of the step they follow."""

    def __init__(self, results=None, frames=None, seconds=0.0):
        self.results, self.frames, self.seconds = results or {}, frames or {}, seconds
        self.done, self.asked, self.now = [], [], 0.0

    async def run(self, call):
        self.done.append(call.number)
        self.now += self.seconds
        result = self.results.get(call.number, {"status": "success"})
        if isinstance(result, Exception):
            raise result
        return result

    async def frame(self, elements):
        self.asked.append(elements)
        frame = {**FRAME, **({"elements": ["a"]} if elements else {})}
        change = self.frames.get(len(self.done), {})
        if isinstance(change, Exception):
            raise change
        return {**frame, **{k: v for k, v in change.items() if k != "elements" or elements}}

    async def go(self, *steps):
        result, _, _ = await run_steps(calls_of(list(steps)), run=self.run, frame=self.frame,
                                       clock=lambda: self.now)
        return result


class TestInOrder:
    async def test_all_of_them(self):
        fake = Fake()
        assert await fake.go(FILL, TICK, ENTER) == {"outcome": "done", "steps": ["ok"] * 3}
        assert fake.done == [1, 2, 3]

    async def test_the_elements_are_read_only_after_a_step_that_can_change_them(self):
        fake = Fake()
        await fake.go(FILL, FILL, ENTER)
        assert fake.asked == [False, False, False]
        fake = Fake()
        await fake.go(FILL, TICK, ENTER)
        assert fake.asked == [True, False, True]


def test_the_cells_the_steps_write():
    cell = {"cell": GRID, "row": 1, "column": "A", "value": "1"}
    assert written_cells(calls_of([
        FILL, TICK, cell, {"set": f"{TABLE}/txtT-A[2,3]", "value": "1"},
        {"set": f"/app/con[0]/ses[0]/{TABLE}/txtT-A[2,4]", "value": "1"}, ENTER])) == {
            f"{GRID}[1,A]", f"{TABLE}[3,2]", f"{TABLE}[4,2]"}


async def test_a_cell_the_list_wrote_does_not_stop_it():
    fake = Fake(frames={n: {"cells": {f"{TABLE}[0,1]": "5"}} for n in (1, 2, 3)})
    write = {"set": f"{TABLE}/txtT-A[1,0]", "value": "5"}
    assert (await fake.go(write, TICK, ENTER))["outcome"] == "done"


def test_the_tables_the_steps_act_in():
    cell = {"cell": GRID, "row": 1, "column": "A", "value": "1"}
    assert tables_of(calls_of([
        FILL, {"set": f"{TABLE}/txtT-A[0,3]", "value": "1"}, {"focus": f"{TABLE}/txtT-A[0,4]"},
        cell, cell, {"key": "Enter"}])) == [TABLE, GRID]
    assert tables_of(calls_of([{"node": TREE, "node_key": "1", "do": "expand"}])) == []
    assert tables_of(calls_of([{"scroll": TABLE, "to": 3}])) == [TABLE]


class TestStops:
    @pytest.mark.parametrize("change, words", [
        ({"session": ["/app/con[1]/ses[0]"]}, "another SAP session is attached"),
        ({"named": {TABLE: {"first": 10}}}, "the rows of a table moved"),
        ({"window": "wnd[1]"}, "wnd[1] is on top now"),
        ({"screen": ["SESSION_MANAGER", "SAPLSMTR", "100"]}, "SAP went to another screen"),
        ({"error": "Enter a plant"}, "SAP answered: Enter a plant"),
        ({"elements": ["b"]}, "SAP showed the screen with other fields"),
        ({"cells": {f"{TABLE}[0,1]": "B"}}, "a table shows something else in its cells"),
        (RuntimeError("gone"), "the screen could not be read (gone)"),
    ])
    async def test_when_a_step_changed_the_screen(self, change, words):
        fake = Fake(frames={2: change})
        result = await fake.go(FILL, TICK, FILL, ENTER)
        assert fake.done == [1, 2]
        assert result["outcome"] == "stopped" and result["step"] == 3
        assert result["steps"] == ["ok", "ok", "not_run", "not_run"]
        assert words in result["error"] and f"after step 2 (set {BOX})" in result["error"]

    async def test_an_error_that_stood_there_before_is_no_reason(self):
        old = {"error": "Enter a plant"}
        fake = Fake(frames={0: old, 1: old, 2: {"error": ""}})
        assert (await fake.go(FILL, FILL, ENTER))["outcome"] == "done"

    async def test_after_too_long(self):
        fake = Fake(seconds=MAX_SECONDS / 2 + 1)
        result = await fake.go(FILL, FILL, FILL)
        assert fake.done == [1, 2]
        assert result["outcome"] == "stopped" and "40 seconds" in result["error"]

    async def test_a_long_last_step_is_not_cut_off(self):
        assert (await Fake(seconds=1000).go(ENTER))["outcome"] == "done"

    @pytest.mark.parametrize("failure", [
        {"error": "field is not changeable", "status": "rejected"},
        {"error": "no element", "error_code": "element_not_found"}, RuntimeError("no element")])
    async def test_at_a_step_that_failed(self, failure):
        fake = Fake(results={2: failure})
        result = await fake.go(FILL, FILL, ENTER)
        assert fake.done == [1, 2]
        assert result["outcome"] == "stopped" and result["step"] == 2
        assert result["steps"] == ["ok", "failed", "not_run"]
        assert result["error"].startswith(f"Step 2 (set {FIELD}): ")


class TestTheLastStep:
    @pytest.mark.parametrize("failure", [
        {"error": "Could not send SAP key"}, RuntimeError("the server went away")])
    async def test_a_failure_that_may_have_reached_sap_is_unknown(self, failure):
        result = await Fake(results={2: failure}).go(FILL, ENTER)
        assert result["outcome"] == "unknown" and result["steps"] == ["ok", "failed"]
        assert "read 'look' before you repeat it" in result["error"]

    @pytest.mark.parametrize("facts", [
        {"error_code": "element_not_found"}, {"error_code": "window_covered"},
        {"error_code": "popup_needs_an_answer"}, {"status": "cancelled"},
        {"available_keys": ["Enter"]}])
    async def test_one_that_was_refused_is_not(self, facts):
        result = await Fake(results={1: {"error": "No.", **facts}}).go(ENTER)
        assert result["outcome"] == "stopped"
        assert result["error"] == "Step 1 (key Enter): No."
        for key in ("error_code", "available_keys"):
            assert result.get(key) == facts.get(key)


class Screen(Sap):
    """A screen that answers a key: with a message, or a popup."""

    message = {}
    popup_after = False

    def send_vkey(self, vkey, window=None):
        self.answered = True
        return {"vkey": vkey, "screen": {"new_sessions": [{"session_id": "s"}],
                                         "new_sessions_note": "tell the user"}}

    def look(self):
        after = getattr(self, "answered", False)
        return {"screen_id": "two" if after else "one",
                "active_window": "wnd[1]" if after and self.popup_after else "wnd[0]",
                **(self.message if after or self.popup_after else {})}

    def _get_status_bar_info(self, window_id="wnd[0]"):
        old = self.message if self.popup_after else {}
        return {"text": old.get("message"), "message_type": old.get("message_type")}


class TestWhatHappensBetweenTwoSteps:
    """With the real frame, on a screen that can be read."""

    @staticmethod
    def _screen(after_the_first):
        table = Element("GuiTableControl", "tblT", *(
            Element("GuiTextField", f"txtT-A[0,{i}]", Changeable=True, MaxLength=5)
            for i in range(3)), RowCount=50, VisibleRowCount=3)
        table.VerticalScrollbar = type("Bar", (), {"Position": 0})()
        ctrl = controller(Session(main_window(table)))
        ctrl._connection = ctrl._application = None
        ctrl.scripting_read_only = False
        real = ctrl.set_field

        def set_field(field_id, value):
            result = real(field_id, value)
            after_the_first(ctrl, table)
            return result
        ctrl.set_field = set_field
        return ctrl, table

    async def _two(self, change):
        ctrl, table = self._screen(change)
        _, text, _ = await act(*(
            {"set": f"{TABLE}/txtT-A[0,{i}]", "value": "x"} for i in (1, 2)),
            screen_id=ctrl.look()["screen_id"], controller=ctrl)
        return json.loads(text), [getattr(cell, "text", "") for cell in table.Children]

    async def test_nothing(self):
        found, texts = await self._two(lambda ctrl, table: None)
        assert found["outcome"] == "done" and texts == ["", "x", "x"]

    async def test_the_table_is_scrolled(self):
        """The second cell ID is another record by then."""
        def scroll(ctrl, table):
            table.VerticalScrollbar.Position = 10
        found, texts = await self._two(scroll)
        assert (found["outcome"], found["steps"]) == ("stopped", ["ok", "not_run"])
        assert "the rows of a table moved" in found["error"] and texts == ["", "x", ""]

    async def test_another_session_is_attached(self):
        """By a call of the same client that ran beside this one."""
        def attach(ctrl, table):
            ctrl._session.Id = "/app/con[1]/ses[0]"
        found, texts = await self._two(attach)
        assert found["steps"] == ["ok", "not_run"] and texts == ["", "x", ""]
        assert "another SAP session is attached" in found["error"]


ATTACH = '{"systems": {"PRD/100": {"attach": "deny"}}}'


class Logon(Sap):
    """The logon screen of PRD; Enter logs on to client 100."""

    client = None
    is_connected = True
    sap_identity: dict = {}

    def session_system(self):
        return "PRD", self.client

    def send_vkey(self, vkey, window=None):
        self.client = self.leads_to
        return {"vkey": vkey, "screen": {}}

    def look(self):
        return {"screen_id": "one", "title": "SALARIES" if self.client else "SAP"}


class TestALogon:
    @pytest.mark.parametrize("client, shown", [("100", False), ("200", True)])
    async def test_to_a_client_where_the_assistant_may_not_work(self, client, shown):
        """The next call would be refused there. Its screen came with this one."""
        sap = Logon()
        sap.leads_to = client
        _, text, _ = await act(ENTER, controller=sap, rules=ATTACH)
        found = json.loads(text)
        assert found["steps"] == ["ok"] and ("SALARIES" in text) is shown
        if not shown:
            assert "may not work in a session on PRD/100" in found["look"]["error"]
            assert "The steps ran, but the screen they led to is not shown" in text
            assert "Nothing was done" not in text


class TestTheResult:
    async def test_a_new_session_a_step_in_the_middle_noticed(self):
        """It is told once, in the result of that step, which nobody reads."""
        sap = Sap()
        sap.select_checkbox = lambda *a, **k: {
            "status": "success", "screen": {"new_sessions": [{"session": "ses[1]"}],
                                            "new_sessions_note": "tell the user"}}
        for steps in ((TICK, FILL), (TICK, ENTER), (FILL, TICK)):
            result, _, _ = await act(*steps, controller=sap)
            look = result.structured_content["look"]
            assert look["new_sessions"] == [{"session": "ses[1]"}]
            assert look["new_sessions_note"] == "tell the user"

    @pytest.mark.parametrize("steps, outcome", [
        ((TICK,), "done"), ((FILL, TICK), "done"), ((FILL,), "done"),
        ((ENTER,), "sap_error"), ((TICK, ENTER), "sap_error")])
    async def test_an_old_error_message_is_not_the_answer_to_a_checkbox(self, steps, outcome):
        class Old(Sap):
            def look(self):
                return {"screen_id": "one", "active_window": "wnd[0]",
                        "message": "Fill in all fields", "message_type": "E"}

            def _get_status_bar_info(self, window_id="wnd[0]"):
                return {"text": "Fill in all fields", "message_type": "E"}

        result, _, _ = await act(*steps, controller=Old())
        assert result.structured_content["outcome"] == outcome

    async def test_the_next_screen_and_the_notice_of_a_new_session(self):
        result, _, _ = await act(FILL, ENTER, controller=Screen())
        assert result.structured_content == {
            "outcome": "done", "steps": ["ok", "ok"],
            "look": {"screen_id": "two", "active_window": "wnd[0]",
                     "new_sessions": [{"session_id": "s"}],
                     "new_sessions_note": "tell the user"}}

    async def test_a_list_that_only_fills_says_that_sap_has_not_seen_it(self):
        result, _, _ = await act(FILL)
        assert "SAP checks it with the next key" in result.structured_content["note"]

    @pytest.mark.parametrize("kind, outcome", [
        ("E", "sap_error"), ("A", "sap_error"), ("W", "done"), ("S", "done")])
    async def test_an_error_message_of_sap_is_no_error_of_the_tool(self, kind, outcome):
        screen = Screen()
        screen.message = {"message": "Material does not exist", "message_type": kind}
        result, _, _ = await act(ENTER, controller=screen)
        assert result.structured_content["outcome"] == outcome
        assert not result.is_error

    async def test_an_old_message_under_a_popup_is_not_the_answer(self):
        screen = Screen()
        screen.message = {"message": "Old", "message_type": "E"}
        screen.popup_after = True
        result, _, _ = await act(ENTER, controller=screen)
        assert result.structured_content["outcome"] == "done"

    async def test_what_was_done_is_told_also_when_the_screen_is_gone(self):
        screen = Screen()
        with patch.object(Screen, "same_screen", lambda self, given: (True, {})), \
                patch.object(Screen, "look", side_effect=RuntimeError("closed")):
            result, _, _ = await act(ENTER, controller=screen)
        assert result.structured_content["outcome"] == "done"
        assert "closed" in result.structured_content["look"]["error"]

    async def test_stopped_and_unknown_are_mcp_errors(self):
        for failure, outcome in (({"error": "x", "status": "rejected"}, "stopped"),
                                 ({"error": "x"}, "unknown")):
            screen = Screen()
            screen.send_vkey = lambda vkey, failure=failure: failure
            result, text, _ = await act(ENTER, controller=screen)
            assert result.is_error and json.loads(text)["outcome"] == outcome


async def test_two_lists_sent_at_once_do_not_mix():
    """The second waits for the first and then finds another screen."""
    sap = Screen()
    order = []

    async def slowly(fn):
        await asyncio.sleep(0)
        return fn()

    sap.set_field = lambda field_id, value: order.append(value) or {"status": "success"}
    with serving(sap), patch.object(server, "_com", slowly):
        async with Client(server.mcp, elicitation_handler=User()) as client:
            results = await asyncio.gather(*(client.call_tool("sap_act", {
                "screen_id": "one", "steps": [{"set": FIELD, "value": who}] * 3 + [ENTER]},
                raise_on_error=False) for who in "ab"))
    outcomes = [json.loads(r.content[0].text) for r in results]
    assert sorted(o["outcome"] for o in outcomes) == ["done", "refused"]
    assert order in (["a"] * 3, ["b"] * 3)
    assert next(o for o in outcomes if o["outcome"] == "refused")["error_code"] == "screen_changed"


async def test_a_cancelled_list_does_not_go_on():
    fake = Fake()
    started = asyncio.Event()
    real = fake.run

    async def run(call):
        result = await real(call)
        started.set()
        await asyncio.sleep(0.05)
        return result

    fake.run = run
    task = asyncio.create_task(fake.go(FILL, FILL, ENTER))
    await started.wait()
    task.cancel()
    with pytest.raises(asyncio.CancelledError):
        await task
    await asyncio.sleep(0.1)
    assert fake.done == [1]
