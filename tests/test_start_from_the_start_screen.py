"""A start that leaves SAP on SAP Easy Access without a message. Seen live: the
message window "Cannot start transaction SESSION_MANAGER" takes the next start,
and the start screen comes back as if nothing had been asked."""

from unittest.mock import MagicMock

import pytest

from mcp_sap_gui.sap_controller import SAPGUIController

MENU = {"active_window": "wnd[0]", "transaction": "SESSION_MANAGER", "message": ""}


def _start(code, screen):
    controller = SAPGUIController()
    controller._session = MagicMock(Busy=False)
    controller.get_screen_info = MagicMock(return_value=screen)
    return controller.execute_transaction(code)


@pytest.mark.parametrize("code", ["SE37", "/nSE37", "/SCWM/MON"])
def test_it_is_said(code):
    note = _start(code, dict(MENU))["note"]
    assert f"{code.removeprefix('/n')} did not start, or ended at once" in note


@pytest.mark.parametrize("code, screen", [
    ("SE37", {**MENU, "transaction": "SE37"}),
    ("SE37", {**MENU, "message": "You are not authorized to use transaction SE37"}),
    ("SE37", {**MENU, "active_window": "wnd[1]"}),
    ("SESSION_MANAGER", MENU), ("/nsmen", MENU), ("/n", MENU), ("/oSE37", MENU)],
    ids=["it started", "SAP gave a message", "a popup tells more", "the start screen",
         "the start screen, in lower case", "leaving", "in a new window"])
def test_nothing_to_say(code, screen):
    assert "note" not in _start(code, dict(screen))
