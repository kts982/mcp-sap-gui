"""The save gate on popups (sap_handle_popup) and the Save key's order of
checks (sap_send_key). Fakes only: no SAP GUI, no COM."""

from __future__ import annotations

import asyncio
from types import SimpleNamespace
from typing import Any, Dict, List

import pytest

from mcp_sap_gui import server
from mcp_sap_gui.sap_controller import SAPGUIController


class FakeElement:
    """A COM element that records what was done to it."""

    def __init__(self, element_id: str, log: List[str], text: str = "",
                 allowed_vkeys: set[int] | None = None) -> None:
        self.Id = element_id
        self.Text = text
        self._log = log
        self._allowed = allowed_vkeys

    def press(self) -> None:
        self._log.append(f"press {self.Id}")

    def sendVKey(self, vkey: int) -> None:  # noqa: N802 - COM name
        self._log.append(f"vkey {vkey} {self.Id}")

    def IsVKeyAllowed(self, vkey: int) -> bool:  # noqa: N802 - COM name
        if self._allowed is None:
            raise AttributeError("IsVKeyAllowed")
        return vkey in self._allowed


class FakeSession:
    """findById over a dict of FakeElements; a missing ID raises like COM."""

    def __init__(self) -> None:
        self.log: List[str] = []
        self.elements: Dict[str, FakeElement] = {}
        self.Busy = False
        self.Id = "/app/con[0]/ses[0]"
        self.Info = SimpleNamespace(
            Transaction="SU3", Program="SAPLSUU5", ScreenNumber=100,
            SystemName="DEV", Client="100", User="TESTUSER",
        )

    def add(self, element_id: str, **kwargs: Any) -> FakeElement:
        element = FakeElement(element_id, self.log, **kwargs)
        self.elements[element_id] = element
        return element

    def findById(self, element_id: str) -> FakeElement:  # noqa: N802 - COM name
        if element_id not in self.elements:
            raise Exception(f"element not found: {element_id}")
        return self.elements[element_id]


class FakeController(SAPGUIController):
    """SAPGUIController without pywin32: popup reads come from ``popups``."""

    def __init__(self) -> None:  # no super(): skips the pywin32 check
        self._session = FakeSession()
        self.popups: List[Dict[str, Any]] = []
        self.scripting_read_only = False

    @property
    def session(self) -> FakeSession:
        return self._session

    def _require_session(self) -> None:
        return None

    def get_popup_window(self) -> Dict[str, Any]:
        if not self.popups:
            return {"popup_exists": False}
        popup = dict(self.popups.pop(0))
        popup.setdefault("popup_exists", True)
        return self._classify_popup(popup)

    def get_screen_info(self, include_popup: bool = True) -> Dict[str, Any]:
        return {"active_window": "wnd[0]"}


@pytest.fixture
def controller() -> FakeController:
    return FakeController()

SAVE_FIRST = {
    "window_id": "wnd[1]",
    "title": "Exit Editing",
    "texts": ["Save the changes first?"],
    "buttons": [
        {"id": "wnd[1]/usr/btnSPOP-OPTION1", "text": "Yes", "tooltip": ""},
        {"id": "wnd[1]/usr/btnSPOP-OPTION2", "text": "No", "tooltip": ""},
        {"id": "wnd[1]/usr/btnSPOP-OPTION_CAN", "text": "Cancel", "tooltip": ""},
    ],
}

SAVE_FIRST_DE = {
    "window_id": "wnd[1]",
    "title": "Bearbeiten beenden",
    "texts": ["Sollen die Daten vorher gesichert werden? Sichern"],
    "buttons": [
        {"id": "wnd[1]/usr/btnSPOP-OPTION1", "text": "Ja", "tooltip": ""},
        {"id": "wnd[1]/usr/btnSPOP-OPTION2", "text": "Nein", "tooltip": ""},
    ],
}

CONTINUE = {
    "window_id": "wnd[1]",
    "title": "Information",
    "texts": ["Material 4711 is locked by user SMITH"],
    "buttons": [
        {"id": "wnd[1]/tbar[0]/btn[0]", "text": "", "tooltip": "Continue (Enter)"},
    ],
}

SAVED_NOTICE = {
    "window_id": "wnd[1]",
    "title": "Information",
    "texts": ["Data was saved"],
    "buttons": [
        {"id": "wnd[1]/tbar[0]/btn[0]", "text": "", "tooltip": "Continue (Enter)"},
    ],
}

NO_BUTTONS = {
    "window_id": "wnd[1]",
    "title": "Question",
    "texts": ["Do you want to proceed?"],
}


def _open(controller, popup: Dict[str, Any]) -> None:
    """Show *popup* for one read and register its window and buttons."""
    controller.popups.append(popup)
    controller.session.add("wnd[0]")
    controller.session.add(popup["window_id"], text=popup.get("title", ""))
    for btn in popup.get("buttons", []):
        controller.session.add(btn["id"])


# ---------------------------------------------------------------------------
# Controller: plan_popup_action / apply_popup_plan
# ---------------------------------------------------------------------------

def test_confirm_on_save_prompt_is_a_save_risk(controller):
    _open(controller, SAVE_FIRST)
    plan = controller.plan_popup_action("confirm")
    assert plan["save_risk"] is True
    assert plan["button"]["text"] == "Yes"
    assert controller.session.log == []  # planning presses nothing


def test_save_risk_from_german_text(controller):
    _open(controller, SAVE_FIRST_DE)
    plan = controller.plan_popup_action("press", "Ja")
    assert plan["save_risk"] is True


def test_pressing_no_on_save_prompt_is_not_gated(controller):
    _open(controller, SAVE_FIRST)
    plan = controller.plan_popup_action("press", "No")
    assert plan["save_risk"] is False
    result = controller.apply_popup_plan(plan)
    assert result["action"] == "pressed"
    assert controller.session.log == ["press wnd[1]/usr/btnSPOP-OPTION2"]


def test_cancel_on_save_prompt_is_not_gated(controller):
    _open(controller, SAVE_FIRST)
    plan = controller.plan_popup_action("cancel")
    assert plan["save_risk"] is False


def test_save_button_is_a_save_risk(controller):
    popup = {
        "window_id": "wnd[1]",
        "title": "Changes",
        "texts": ["Leave the editor?"],
        "buttons": [
            {"id": "wnd[1]/usr/btnSAVE", "text": "Save", "tooltip": ""},
            {"id": "wnd[1]/usr/btnBACK", "text": "Back", "tooltip": ""},
        ],
    }
    _open(controller, popup)
    assert controller.plan_popup_action("press", "Save")["save_risk"] is True


def test_non_save_popup_unchanged(controller):
    _open(controller, CONTINUE)
    plan = controller.plan_popup_action("confirm")
    assert plan["save_risk"] is False
    result = controller.apply_popup_plan(plan)
    assert result["action"] == "confirmed"
    assert controller.session.log == ["press wnd[1]/tbar[0]/btn[0]"]


def test_single_button_saved_notice_is_not_gated(controller):
    _open(controller, SAVED_NOTICE)
    assert controller.plan_popup_action("confirm")["save_risk"] is False


def test_enter_fallback_still_sent_on_non_save_popup(controller):
    _open(controller, NO_BUTTONS)
    result = controller.handle_popup("confirm")
    assert result["button_pressed"] == "Enter (fallback)"
    assert controller.session.log == ["vkey 0 wnd[1]"]


def test_no_enter_fallback_on_save_prompt(controller):
    popup = dict(SAVE_FIRST_DE)
    # Ja / Nein match no confirm pattern, so confirm would fall back to Enter.
    _open(controller, popup)
    result = controller.handle_popup("confirm")
    assert result["action"] == "error"
    assert "Enter was not sent" in result["error"]
    assert controller.session.log == []


def test_auto_never_confirms_a_save(controller):
    popup = {
        "window_id": "wnd[1]",
        "title": "Information",
        "texts": ["Changes were made"],
        "buttons": [{"id": "wnd[1]/usr/btnSAVE", "text": "Save", "tooltip": ""}],
    }
    _open(controller, popup)
    plan = controller.plan_popup_action("auto")
    assert plan["popup"]["auto_decision"] == "read"
    assert plan["done"] is True
    assert controller.apply_popup_plan(plan)["action"] == "read"
    assert controller.session.log == []


def test_auto_still_confirms_a_plain_notice(controller):
    _open(controller, CONTINUE)
    result = controller.handle_popup("auto")
    assert result["action"] == "confirmed"


def _labelled(*labels):
    """A popup with one button per label, text or (text, tooltip)."""
    pairs = [label if isinstance(label, tuple) else (label, "") for label in labels]
    return {"window_id": "wnd[1]", "title": "Exit", "texts": ["Leave the editor?"],
            "buttons": [{"id": f"wnd[1]/usr/btnB{n}", "text": text, "tooltip": tooltip}
                        for n, (text, tooltip) in enumerate(pairs)]}


@pytest.mark.parametrize("labels, wanted, pressed", [
    (["Don't Save", "Save", "Cancel"], "Save", 1),
    (["Do Not Continue", "Continue"], "continue", 1),
    (["Note", "Yes", "No"], "No", 2),
    ([("", "Do not save"), ("", "Save")], "Save", 1),
    ([("Help", "Yes"), ("Yes", "")], "Yes", 1),  # the text before a tooltip
    (["Yes  (Enter)", "No"], " yes (enter) ", 0),
    (["Continue (Enter)", "Cancel (F12)"], "Continue", 0),  # one contains it
])
def test_a_button_is_found_by_what_it_reads_exactly_first(controller, labels, wanted, pressed):
    _open(controller, _labelled(*labels))
    plan = controller.plan_popup_action("press", wanted)
    assert plan["button"]["id"] == f"wnd[1]/usr/btnB{pressed}"


@pytest.mark.parametrize("wanted, words", [
    ("Save", "Several buttons match 'Save'"), ("Post", "No button matching 'Post'"),
    ("  ", "No button matching")])
def test_a_text_that_does_not_name_one_button_presses_nothing(controller, wanted, words):
    _open(controller, _labelled("Do Not Save", "Save and Exit", ("", "")))
    result = controller.handle_popup("press", wanted)
    assert result["action"] == "error" and result["error_code"] == "no_such_button"
    assert words in result["error"] and "'Save and Exit'" in result["error"]
    assert controller.session.log == []


def test_recheck_refuses_a_changed_popup(controller):
    _open(controller, SAVE_FIRST)
    plan = controller.plan_popup_action("confirm")
    controller.session.add("wnd[2]", text="Something else")  # a new popup on top
    result = controller.apply_popup_plan(plan, recheck=True)
    assert result["action"] == "error"
    assert "changed" in result["error"]
    assert controller.session.log == []


def test_recheck_passes_on_the_same_popup(controller):
    _open(controller, SAVE_FIRST)
    plan = controller.plan_popup_action("confirm")
    result = controller.apply_popup_plan(plan, recheck=True)
    assert result["action"] == "confirmed"
    assert controller.session.log == ["press wnd[1]/usr/btnSPOP-OPTION1"]


# ---------------------------------------------------------------------------
# Controller: check_vkey
# ---------------------------------------------------------------------------

def test_check_vkey_refuses_inactive_key(controller):
    controller.session.add("wnd[0]", allowed_vkeys={0, 3})
    refusal = controller.check_vkey(11)
    assert refusal is not None
    assert refusal["error"] == "F11 is not active on this screen"
    assert refusal["available_keys"] == ["Enter", "F3"]
    assert controller.session.log == []


def test_check_vkey_allows_active_key(controller):
    controller.session.add("wnd[0]", allowed_vkeys={11})
    assert controller.check_vkey(11) is None
    assert controller.session.log == []


def test_send_vkey_refusal_unchanged(controller):
    controller.session.add("wnd[0]", allowed_vkeys={0})
    result = controller.send_vkey(11)
    assert result["error"] == "F11 is not active on this screen"
    assert controller.session.log == []


# ---------------------------------------------------------------------------
# Server tools
# ---------------------------------------------------------------------------

class FakeCtx:
    def __init__(self, answer: str = "accept", data: Any = True,
                 while_asking=None) -> None:
        self.prompts: List[str] = []
        self._answer = answer
        self._data = data
        self._while_asking = while_asking  # SAP changes while the dialog is open

    async def elicit(self, message: str, response_type: Any = None, **_: Any):
        self.prompts.append(message)
        if self._while_asking is not None:
            self._while_asking()
        return SimpleNamespace(action=self._answer, data=self._data)


@pytest.fixture
def tools(controller, monkeypatch):
    async def com(fn):
        return fn()

    monkeypatch.setattr(server, "_com", com)
    monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
    monkeypatch.setattr(server, "_session_mgr", None)
    return controller


def _run(coro):
    return asyncio.run(coro)


def test_handle_popup_asks_before_saving(tools):
    _open(tools, SAVE_FIRST)
    ctx = FakeCtx("accept", True)
    result = _run(server.sap_handle_popup(ctx, action="confirm"))
    assert len(ctx.prompts) == 1
    assert "'Yes'" in ctx.prompts[0] and "Exit Editing" in ctx.prompts[0]
    assert result["action"] == "confirmed"
    assert tools.session.log == ["press wnd[1]/usr/btnSPOP-OPTION1"]


def test_handle_popup_decline_presses_nothing(tools):
    _open(tools, SAVE_FIRST)
    ctx = FakeCtx("decline", None)
    result = _run(server.sap_handle_popup(ctx, action="confirm"))
    assert result["status"] == "cancelled"
    assert result["action"] == "none"
    assert result["buttons"]  # still there for the next step
    assert tools.session.log == []


def test_handle_popup_non_save_does_not_ask(tools):
    _open(tools, CONTINUE)
    ctx = FakeCtx()
    result = _run(server.sap_handle_popup(ctx, action="confirm"))
    assert ctx.prompts == []
    assert result["action"] == "confirmed"


def test_send_key_refused_save_is_not_asked(tools):
    tools.session.add("wnd[0]", allowed_vkeys={0})
    ctx = FakeCtx()
    result = _run(server.sap_send_key("F11", ctx))
    assert ctx.prompts == []
    assert result["error"] == "F11 is not active on this screen"
    assert tools.session.log == []


def test_send_key_active_save_is_asked_then_sent(tools):
    tools.session.add("wnd[0]", allowed_vkeys={11})
    ctx = FakeCtx()
    result = _run(server.sap_send_key("Save", ctx))
    assert len(ctx.prompts) == 1
    assert "error" not in result
    assert tools.session.log == ["vkey 11 wnd[0]"]


def test_send_key_declined_save_unchanged(tools):
    tools.session.add("wnd[0]", allowed_vkeys={11})
    ctx = FakeCtx("decline", None)
    result = _run(server.sap_send_key("F11", ctx))
    assert result == {
        "status": "cancelled",
        "action": "decline",
        "key": "F11",
        "reason": "User did not confirm save (decline)",
        "error": "Save declined by user (decline). Nothing was sent.",
    }
    assert tools.session.log == []


SAVE_BUTTON = "wnd[0]/tbar[0]/btn[11]"


def _other_screen(tools):
    def move():
        tools.session.Info.ScreenNumber = 200
    return move


def test_save_question_names_the_screen_and_system(tools):
    tools.session.add("wnd[0]", text="Maintain User Profile", allowed_vkeys={11})
    ctx = FakeCtx()
    _run(server.sap_send_key("F11", ctx))
    assert "screen 'Maintain User Profile (SU3, SAPLSUU5, 100)'" in ctx.prompts[0]
    assert "system DEV/100" in ctx.prompts[0]


def test_send_key_save_not_sent_when_the_screen_changes_while_asking(tools):
    # The handshake protocol asks inside one call: the screen is read again
    # in the same COM job as the save.
    tools.session.add("wnd[0]", allowed_vkeys={11})
    ctx = FakeCtx(while_asking=_other_screen(tools))
    result = _run(server.sap_send_key("F11", ctx))
    assert (result["status"], result["action"]) == ("cancelled", "changed")
    assert result["changed"] == ["screen_number"]
    assert result["key"] == "F11"
    assert result["error"].startswith("Save not sent")
    assert tools.session.log == []


def test_save_button_asks_then_presses(tools):
    tools.session.add(SAVE_BUTTON)
    ctx = FakeCtx()
    result = _run(server.sap_press_button(SAVE_BUTTON, ctx))
    assert len(ctx.prompts) == 1
    assert result["confirmed_by_user"] is True
    assert tools.session.log == [f"press {SAVE_BUTTON}"]


def test_save_button_not_pressed_when_the_screen_changes_while_asking(tools):
    tools.session.add(SAVE_BUTTON)
    ctx = FakeCtx(while_asking=_other_screen(tools))
    result = _run(server.sap_press_button(SAVE_BUTTON, ctx))
    assert (result["status"], result["action"]) == ("cancelled", "changed")
    assert result["button_id"] == SAVE_BUTTON
    assert tools.session.log == []


def test_save_button_not_pressed_on_another_session(tools):
    """Same screen, but another SAP session (or system) is bound now."""
    tools.session.add(SAVE_BUTTON)

    def rebind():
        tools.session.Id = "/app/con[1]/ses[0]"
        tools.session.Info.SystemName = "QAS"

    result = _run(server.sap_press_button(SAVE_BUTTON, FakeCtx(while_asking=rebind)))
    assert result["action"] == "changed"
    assert set(result["changed"]) == {"system", "session"}
    assert "system QAS/100" in result["error"]
    assert tools.session.log == []


def test_declined_save_button_unchanged_screen_not_pressed(tools):
    tools.session.add(SAVE_BUTTON)
    result = _run(server.sap_press_button(SAVE_BUTTON, FakeCtx("decline", None)))
    assert result["status"] == "cancelled"
    assert result["action"] == "decline"
    assert tools.session.log == []


def test_handle_popup_save_without_elicitation_fails_closed(tools):
    from tests.fakes import mcp_error

    class NoElicitCtx:
        async def elicit(self, message: str, response_type: Any = None, **_: Any):
            raise mcp_error(-32601, "elicitation not supported")

    _open(tools, SAVE_FIRST)
    with pytest.raises(ValueError, match="Popup button not pressed") as exc:
        _run(server.sap_handle_popup(NoElicitCtx(), action="confirm"))
    assert "the user could not be asked" in str(exc.value)
    assert tools.session.log == []


# ---------------------------------------------------------------------------
# Questions the tool cannot read (SAPLSPO1 0500 with the Edge control)
# ---------------------------------------------------------------------------

# As read live on a trial system, SAP GUI 8.10: the question is in an HTML viewer the
# Edge control keeps from scripts, so the read has buttons and a title only.
UNREAD = {
    "window_id": "wnd[1]",
    "title": "DEV(1)/100 Exit Editor",
    "question_readable": False,
    "buttons": [
        {"id": "wnd[1]/usr/btnBUTTON_1", "text": "Yes", "tooltip": "Yes"},
        {"id": "wnd[1]/usr/btnBUTTON_2", "text": "No", "tooltip": "No"},
        {"id": "wnd[1]/usr/btnBUTTON_3", "text": "Cancel", "tooltip": "Cancel"},
    ],
}

UNREAD_DE = {
    "window_id": "wnd[1]",
    "title": "DEV(1)/100 Editor beenden",
    "question_readable": False,
    "buttons": [
        {"id": "wnd[1]/usr/btnBUTTON_1", "text": "Ja", "tooltip": "Ja"},
        {"id": "wnd[1]/usr/btnBUTTON_2", "text": "Nein", "tooltip": "Nein"},
        {"id": "wnd[1]/usr/btnBUTTON_3", "text": "Abbrechen", "tooltip": "Abbrechen"},
    ],
}

UNREAD_NOTICE = {
    "window_id": "wnd[1]",
    "title": "Note",
    "question_readable": False,
    "buttons": [
        {"id": "wnd[1]/tbar[0]/btn[0]", "text": "", "tooltip": "Continue (Enter)"},
    ],
}


def test_confirm_on_unread_question_asks(controller):
    _open(controller, UNREAD)
    plan = controller.plan_popup_action("confirm")
    assert plan["save_risk"] is True
    assert plan["unread_question"] is True
    assert plan["button"]["text"] == "Yes"
    assert controller.session.log == []


@pytest.mark.parametrize("popup, answer, asks", [
    (UNREAD, "Yes", True),
    (UNREAD, "No", True),        # unread, No may drop the changes
    (UNREAD, "Cancel", False),
    (UNREAD_DE, "Ja", True),     # live: German answers matched no word
    (UNREAD_DE, "Nein", True),
    (UNREAD_DE, "Abbrechen", False),
])
def test_any_answer_but_cancel_to_unread_question_asks(controller, popup, answer, asks):
    _open(controller, popup)
    plan = controller.plan_popup_action("press", answer)
    assert plan["save_risk"] is asks
    assert controller.session.log == []


def test_no_enter_on_unread_question_without_a_yes_button(controller):
    """Live: confirm on Ja / Nein / Abbrechen fell back to Enter."""
    _open(controller, UNREAD_DE)
    result = controller.handle_popup("confirm")
    assert result["action"] == "error"
    assert "question cannot be read" in result["error"]
    assert "Enter was not sent" in result["error"]
    assert controller.session.log == []


def test_one_button_unread_popup_is_not_asked(controller):
    _open(controller, UNREAD_NOTICE)
    assert controller.plan_popup_action("confirm")["save_risk"] is False


# "Save" as SAP translates it (SEMANTIC_CONTROL_SAVE in the message bundles of
# OpenUI5), by language.
SAVE_IN = {
    "ar": "\u062d\u0641\u0638", "bg": "Запазване", "ca": "Desar", "cs": "Uložit", "da": "Gem",
    "de": "Sichern", "el": "Αποθήκευση", "en": "Save", "es": "Guardar", "et": "Salvesta",
    "fi": "Tallenna", "fr": "Sauvegarder", "he": "\u05e9\u05de\u05d5\u05e8", "hi": "सहेजें",
    "hr": "Snimi", "hu": "Mentés", "it": "Salva", "ja": "保存", "kk": "Сақтау", "ko": "저장",
    "lt": "Įrašyti", "lv": "Saglabāt", "ms": "Simpan", "nl": "Opslaan", "no": "Lagre",
    "pl": "Zapisz", "pt": "Gravar", "ro": "Salvare", "ru": "Сохранить", "sh": "Sačuvaj",
    "sk": "Uložiť", "sl": "Shranjevanje", "sv": "Spara", "th": "เก็บบันทึก", "tr": "Sakla",
    "uk": "Зберегти", "vi": "Lưu", "zh": "保存", "zf": "儲存",
}


@pytest.mark.parametrize("language", SAVE_IN)
def test_a_popup_about_saving_is_known_in_every_language(controller, language):
    word = SAVE_IN[language]
    asks = {"window_id": "wnd[1]", "title": "", "texts": [f"4711: {word}?"],
            "buttons": [{"text": "1", "tooltip": ""}, {"text": "2", "tooltip": ""}]}
    other = {**asks, "texts": ["4711?"]}
    yes = asks["buttons"][0]
    assert controller._popup_save_risk(asks, yes)
    assert not controller._popup_save_risk(other, yes)
    for label in (word, word.upper(), f"{word} (F11)"):
        assert controller._popup_save_risk(other, {"text": "", "tooltip": label}), label


@pytest.mark.parametrize("text, about_saving", [
    # Questions about entries that were not saved, in other forms of the word.
    ("Unsaved data will be lost. Exit?", True),
    ("Nicht gesicherte Daten gehen verloren. Beenden?", True),
    ("Les données non sauvegardées seront perdues.", True),
    ("Os dados não gravados serão perdidos. Sair?", True),
    ("Los datos no grabados se perderán. ¿Salir?", True),
    ("¿Desea grabar primero las modificaciones?", True),
    ("Dati non salvati. Uscire?", True),
    ("Niet-opgeslagen gegevens gaan verloren.", True),
    ("Niezapisane dane zostaną utracone.", True),
    ("Neuložená data budou ztracena.", True),
    ("Несохраненные данные будут потеряны.", True),
    ("Vil du gemme ændringerne?", True),
    ("Osparade data går förlorade.", True),
    # Words that only look like one of them.
    ("Delete order 4711?", False),
    ("Auftrag 4711 löschen?", False),
    ("Allgemeine Daten gem. Vorgabe übernehmen?", False),
    ("Document 4711: release payment?", False),
    ("Change the salvage value?", False),
    ("¿Cambiar la clase de desarrollo?", False),
    ("Metallenes Teil ersetzen?", False),
])
def test_what_a_question_is_about(controller, text, about_saving):
    popup = {"window_id": "wnd[1]", "title": "", "texts": [text],
             "buttons": [{"text": "1", "tooltip": ""}, {"text": "2", "tooltip": ""}]}
    assert controller._popup_save_risk(popup, popup["buttons"][0]) is about_saving


@pytest.mark.parametrize("button, is_cancel", [
    ({"text": "Cancel   (F12)", "tooltip": ""}, True),
    ({"text": "", "tooltip": "Cancel   (F12)"}, True),
    ({"text": "Abbrechen", "tooltip": ""}, True),
    ({"text": "No", "tooltip": "No"}, False),
    ({"text": "Nein", "tooltip": ""}, False),
    ({"text": "Execute in Background", "tooltip": ""}, False),
    ({"text": "Save and Close", "tooltip": ""}, False),
    ({"text": "Sichern und Zurück", "tooltip": ""}, False),
])
def test_cancel_button_is_matched_as_a_word(controller, button, is_cancel):
    assert controller._is_cancel_button(button) is is_cancel


# ---- sap_press_button on a popup button ----

@pytest.mark.parametrize("button_id", [
    "wnd[1]/usr/btnBUTTON_1",
    "/app/con[0]/ses[0]/wnd[1]/usr/btnBUTTON_2",
])
def test_press_button_plan_for_an_unread_answer(controller, button_id):
    _open(controller, UNREAD)
    plan = controller.plan_popup_button(button_id)
    assert plan is not None
    assert plan["unread_question"] is True
    assert plan["button"]["id"] == button_id.split("ses[0]/")[-1]


def test_press_button_plan_for_a_readable_save_prompt(controller):
    _open(controller, SAVE_FIRST)
    plan = controller.plan_popup_button("wnd[1]/usr/btnSPOP-OPTION1")
    assert plan is not None and plan["unread_question"] is False


@pytest.mark.parametrize("popup, button_id", [
    (UNREAD, "wnd[1]/usr/btnBUTTON_3"),        # Cancel
    (CONTINUE, "wnd[1]/tbar[0]/btn[0]"),       # nothing to decide
    (UNREAD, "wnd[1]/usr/btnELSEWHERE"),       # not one of the popup's buttons
])
def test_press_button_plan_none(controller, popup, button_id):
    _open(controller, popup)
    assert controller.plan_popup_button(button_id) is None


def test_press_button_on_main_window_reads_no_popup(controller):
    _open(controller, UNREAD)
    assert controller.plan_popup_button("wnd[0]/tbar[1]/btn[8]") is None
    assert len(controller.popups) == 1  # the popup was not read


# ---- server tools ----

def test_handle_popup_asks_before_answering_unread_question(tools):
    _open(tools, UNREAD)
    ctx = FakeCtx("accept", True)
    result = _run(server.sap_handle_popup(ctx, action="confirm"))
    assert len(ctx.prompts) == 1
    assert "cannot read" in ctx.prompts[0]
    assert "'Yes'" in ctx.prompts[0] and "Exit Editor" in ctx.prompts[0]
    assert result["confirmed_by_user"] is True
    assert tools.session.log == ["press wnd[1]/usr/btnBUTTON_1"]


def test_press_button_asks_before_unread_answer(tools):
    _open(tools, UNREAD)
    ctx = FakeCtx("accept", True)
    result = _run(server.sap_press_button("wnd[1]/usr/btnBUTTON_1", ctx))
    assert len(ctx.prompts) == 1 and "cannot read" in ctx.prompts[0]
    assert result["status"] == "pressed"
    assert result["confirmed_by_user"] is True
    assert tools.session.log == ["press wnd[1]/usr/btnBUTTON_1"]


def test_press_button_decline_presses_nothing(tools):
    _open(tools, UNREAD)
    ctx = FakeCtx("decline", None)
    result = _run(server.sap_press_button("wnd[1]/usr/btnBUTTON_2", ctx))
    assert result["status"] == "cancelled"
    assert result["reason"] == "User did not confirm the answer (decline)"
    assert result["buttons"]  # still there for the next step
    assert tools.session.log == []


def test_press_button_cancel_on_unread_popup_does_not_ask(tools):
    _open(tools, UNREAD)
    ctx = FakeCtx()
    result = _run(server.sap_press_button("wnd[1]/usr/btnBUTTON_3", ctx))
    assert ctx.prompts == []
    assert "confirmed_by_user" not in result
    assert tools.session.log == ["press wnd[1]/usr/btnBUTTON_3"]


def test_press_button_refuses_when_the_popup_changed(tools):
    _open(tools, UNREAD)

    class NewPopupCtx(FakeCtx):
        async def elicit(self, message, response_type=None, **_):
            tools.session.add("wnd[2]", text="Something else")  # opened meanwhile
            return await super().elicit(message, response_type)

    result = _run(server.sap_press_button("wnd[1]/usr/btnBUTTON_1", NewPopupCtx()))
    assert "changed" in result["error"]
    assert tools.session.log == []


@pytest.mark.parametrize("tool,call", [
    ("sap_press_button",
     lambda ctx: server.sap_press_button("wnd[1]/usr/btnBUTTON_1", ctx)),
    ("sap_handle_popup",
     lambda ctx: server.sap_handle_popup(ctx, action="press", button_text="Yes")),
], ids=["press_button", "handle_popup"])
def test_a_changed_popup_has_its_audit_line(tools, caplog, tool, call):
    """The yes is in the audit log as accepted: a line says what became of
    it, as for a session that moved to another system."""
    import json
    import logging

    _open(tools, UNREAD)

    class NewPopupCtx(FakeCtx):
        async def elicit(self, message, response_type=None, **_):
            tools.session.add("wnd[2]", text="Something else")  # opened meanwhile
            return await super().elicit(message, response_type)

    with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"):
        result = _run(call(NewPopupCtx("accept", True)))
    events = [json.loads(r.getMessage()) for r in caplog.records
              if '"confirmation"' in r.getMessage()]

    assert "changed before it was acted on" in result["error"]
    assert "confirmed_by_user" not in result
    assert tools.session.log == []
    assert [(e["tool"], e["outcome"]) for e in events
            if e["outcome"] != "asked"] == [(tool, "accepted"), (tool, "changed")]


def test_popup_confirmation_is_audited_under_its_tool(tools, caplog):
    import json
    import logging

    _open(tools, UNREAD)
    with caplog.at_level(logging.INFO, logger="mcp_sap_gui.audit"):
        _run(server.sap_press_button("wnd[1]/usr/btnBUTTON_1", FakeCtx("decline", None)))
    events = [json.loads(r.getMessage()) for r in caplog.records
              if '"confirmation"' in r.getMessage()]
    assert [(e["tool"], e["outcome"]) for e in events] == [("sap_press_button", "declined")]


# ---------------------------------------------------------------------------
# cancel never answers "No"; a fallback key that changed nothing says so
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("popup, pressed", [
    # Live on "Exit Editor": cancel matched "No" first and left without saving.
    (UNREAD, "press wnd[1]/usr/btnBUTTON_3"),
    (SAVE_FIRST, "press wnd[1]/usr/btnSPOP-OPTION_CAN"),
    (UNREAD_DE, "press wnd[1]/usr/btnBUTTON_3"),
])
def test_cancel_presses_cancel_not_no(controller, popup, pressed):
    _open(controller, popup)
    result = controller.handle_popup("cancel")
    assert result["action"] == "canceled"
    assert controller.session.log == [pressed]


def test_cancel_without_a_cancel_button_sends_f12(controller):
    _open(controller, SAVE_FIRST_DE)  # Ja / Nein only
    result = controller.handle_popup("cancel")
    assert result["button_pressed"] == "F12 (fallback)"
    assert controller.session.log == ["vkey 12 wnd[1]"]


def test_cancel_refuses_when_f12_is_not_active_either(controller):
    _open(controller, SAVE_FIRST_DE)
    controller.session.add("wnd[1]", allowed_vkeys={0})  # F12 refused
    result = controller.handle_popup("cancel")
    assert result["action"] == "error"
    assert "no Cancel button and F12 is not active" in result["error"]
    assert controller.session.log == []


def test_fallback_key_that_changed_nothing_says_so(controller):
    _open(controller, NO_BUTTONS)
    controller.popups.append(NO_BUTTONS)  # still there after Enter
    result = controller.handle_popup("confirm")
    assert result["action"] == "no_effect"
    assert "Enter changed nothing" in result["note"]
    assert controller.session.log == ["vkey 0 wnd[1]"]


def test_fallback_key_with_a_new_message_is_not_no_effect(controller):
    _open(controller, NO_BUTTONS)
    controller.popups.append({**NO_BUTTONS, "message": "Enter a value"})
    result = controller.handle_popup("confirm")
    assert result["action"] == "confirmed"


@pytest.mark.parametrize("button, goes_ahead", [
    ({"text": "Yes, now"}, True), ({"text": "Continue now"}, True), ({"text": "Ignore"}, True),
    ({"text": "Background"}, True), ({"text": "", "tooltip": "Continue now"}, True),
    ({"text": "No"}, False), ({"text": "  no"}, False), ({"text": "Nein"}, False),
    ({"text": "", "tooltip": "Cancel   (F12)"}, False), ({"text": " ", "tooltip": "Cancel"}, False),
    ({"text": "Yes", "tooltip": "No more questions"}, True), ({"text": "Abbrechen"}, False),
    ({"text": "Close and go on"}, True), ({"text": "Don't Save"}, True), (None, True),
])
def test_what_goes_ahead(controller, button, goes_ahead):
    assert controller._may_go_ahead(button) is goes_ahead


@pytest.mark.parametrize("button", ["Yes, now", "Ignore"])
def test_a_yes_to_a_save_with_the_letters_of_a_no_asks(controller, button):
    _open(controller, {**SAVE_FIRST_DE, "texts": ["Save the changes first?"], "buttons": [
        {"id": "wnd[1]/usr/btnSPOP-OPTION1", "text": button, "tooltip": ""},
        {"id": "wnd[1]/usr/btnSPOP-OPTION2", "text": "Cancel", "tooltip": ""}]})
    assert controller.plan_popup_action("press", button)["save_risk"] is True


def test_a_busy_sap_gui_is_not_one_without_a_popup(controller):
    """The call is tried again: without an answer nothing says that the
    button belongs to no popup about saving."""
    _open(controller, SAVE_FIRST_DE)

    class BusyError(Exception):
        hresult = -2147418111

    class Session:
        def findById(self, *_):  # noqa: N802
            raise BusyError()

    controller.get_popup_window = SAPGUIController.get_popup_window.__get__(controller)
    controller._session = Session()
    with pytest.raises(BusyError):
        controller.plan_popup_button("wnd[1]/usr/btnSPOP-OPTION1")
    assert controller._deciding is False
