"""A bare /n is not sent on the start screen of a Business Client session.

Seen on SAP GUI 8.10 PL1: on SAP Easy Access as the logon left it
(transaction SESSION_MANAGER) a /n takes the session to S000, and Business
Client takes that as the end of the tab and asks "Do you want to exit?".
From inside a transaction /n lands on SESSION_MANAGER and does no harm, and
a session of SAP Logon is not affected at all.
"""

from unittest.mock import MagicMock

import pytest

OKCD = "wnd[0]/tbar[0]/okcd"
SCREEN = {"active_window": "wnd[0]", "transaction": "SESSION_MANAGER"}


class _CommandField:
    """The command field: text stays empty unless a command was written."""

    text = ""


class _NoInfo:
    """Session.Info of a session that cannot say where it is."""

    @property
    def Transaction(self):  # noqa: N802 - COM name
        raise RuntimeError("not available")


def _controller(transaction, *, host="business_client"):
    """A controller on *transaction*; host: business_client, sap_logon or unknown."""
    from mcp_sap_gui.sap_controller import SAPGUIController

    controller = SAPGUIController()
    session = MagicMock(Busy=False)
    if transaction is None:
        session.Info = _NoInfo()
    else:
        session.Info.Transaction = transaction
    okcd, window = _CommandField(), MagicMock()
    session.findById.side_effect = (
        lambda element_id: okcd if element_id == OKCD else window
    )
    controller._session = session
    if host != "unknown":
        engine = object()
        controller._application = engine
        controller._rot_engines = (
            {"SAPGUI": object(), "SAPGUISERVER-1A2B": engine}
            if host == "business_client"
            else {"SAPGUI": engine, "SAPGUISERVER-1A2B": object()}
        )
    controller.get_screen_info = MagicMock(return_value=dict(SCREEN))
    return controller, okcd, window


def _was_sent(controller, okcd, window):
    """True when /n went through the command field with Enter."""
    controller._session.StartTransaction.assert_not_called()
    return okcd.text == "/n" and window.sendVKey.call_count == 1


class TestInBusinessClient:
    @pytest.mark.parametrize("tcode", ["/n", "/N", "  /n  "])
    def test_on_the_start_screen_nothing_is_sent(self, tcode):
        controller, okcd, window = _controller("SESSION_MANAGER")

        result = controller.execute_transaction(tcode)

        assert okcd.text == ""
        window.sendVKey.assert_not_called()
        controller._session.StartTransaction.assert_not_called()
        assert result["transaction"] == ""
        assert result["screen"] == SCREEN
        assert "error" not in result

    def test_the_result_says_why(self):
        controller, _, _ = _controller("SESSION_MANAGER")

        note = controller.execute_transaction("/n")["note"]

        assert note.startswith("/n was not sent")
        assert "already on the SAP Easy Access start screen" in note
        assert "ends the tab" in note

    def test_from_inside_a_transaction_it_is_sent(self):
        controller, okcd, window = _controller("VA03")

        result = controller.execute_transaction("/n")

        assert _was_sent(controller, okcd, window)
        assert "note" not in result
        assert "error" not in result

    def test_a_transaction_code_still_starts_from_the_start_screen(self):
        controller, okcd, _ = _controller("SESSION_MANAGER")
        controller.get_screen_info.return_value = {**SCREEN, "transaction": "MM03"}

        result = controller.execute_transaction("/nMM03")

        controller._session.StartTransaction.assert_called_once_with("MM03")
        assert okcd.text == ""
        assert result["transaction"] == "MM03"
        assert "note" not in result

    def test_s000_is_sent_as_before(self):
        """Not held back: a session inside an application can report S000
        too, and a start screen that reports it was not looked at."""
        controller, okcd, window = _controller("S000")

        result = controller.execute_transaction("/n")

        assert _was_sent(controller, okcd, window)
        assert "note" not in result

    def test_a_transaction_that_cannot_be_read_is_sent_as_before(self):
        controller, okcd, window = _controller(None)

        result = controller.execute_transaction("/n")

        assert _was_sent(controller, okcd, window)
        assert "note" not in result


class TestInSapGuiForWindows:
    def test_on_the_start_screen_it_is_sent(self):
        controller, okcd, window = _controller("SESSION_MANAGER", host="sap_logon")

        result = controller.execute_transaction("/n")

        assert _was_sent(controller, okcd, window)
        assert "note" not in result

    def test_a_host_that_cannot_be_told_sends_it(self):
        controller, okcd, window = _controller("SESSION_MANAGER", host="unknown")

        result = controller.execute_transaction("/n")

        assert _was_sent(controller, okcd, window)
        assert "note" not in result
