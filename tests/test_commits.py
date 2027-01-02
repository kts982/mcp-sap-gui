"""What looks like a save or a post is refused where a rule says
``"save": "deny"``, and only there.

F11, the Save button and a popup answer that may save were refused before
(``test_save_per_system.py``). Here: a button or a key by the button's text
and icon, a menu entry by its text, a grid's button and menu by function
code, the command field, a yes to a question, and SM35 / SHDB. The labels
are function texts of a test system, each written out with the verdict it
must get. Fakes only: no SAP GUI, no COM.
"""

from __future__ import annotations

import inspect
import json
import logging
from types import SimpleNamespace
from typing import Any, Dict
from unittest.mock import MagicMock, patch

import pytest

from mcp_sap_gui import server
from mcp_sap_gui.commits import CommitsMixin, command_reason, label_reason, start_reason
from mcp_sap_gui.models import NothingSentError
from mcp_sap_gui.sap_controller import SAPGUIController
from mcp_sap_gui.systems import MACHINE, parse_systems_file
from tests.test_gate_window_on_top import Elicitor, bound, text
from tests.test_save_per_system import _rules
from tests.test_window_on_top import Controller, marked_methods

DENY = '{"systems": {"DEV": {"save": "deny"}, "QAS": {"save": "ask-user"}}}'
GRID = "wnd[0]/usr/cntlGRID/shellcont/shell"
OKCD = "wnd[0]/tbar[0]/okcd"

REFUSED = """
Save|Save...|Save as...|Save Changes|Save without check|Save INCLUDE|Lock and Save|Save & activate
Save/Activate|Close and save document|Save when you exit|Save Settings|Save selected Restrictions
Post|Post all|Post Delivery Note|Post Receipts|Post (Debugging)|Post Manually
Activate|Activate all|Activate...|Release|Release all
Sichern|Sichern...|Sichern ...|Sichern als...|Änderungen sichern|Speichern|Zwischenspeichern
Sichern ohne Prüfen|Flug buchen|Fehler nachbuchen|Buchen|Aktivieren|Alle aktivieren|Freigeben
Enregistrer|Guardar|Salvar|Salvare|Opslaan|Comptabiliser|Contabilizar|Lançar|Contabilizzare|Boeken
Sauvegarder|Gravar|Grabar|Uložit|Zapisz|Сохранить|保存|Kaydet|Tallenna|Spara
Post now|Post and Close|Post in Background|Post/Print|Post-Print|Print/Post|Buchen/Drucken
"""
PASSED = """
Save Layout...|Save Layout|Save as Variant...|Save List Variant|Save to PC file...
Save as Local File|Save Locally|Save Trace|Delete Saved Trace|Exit without save
Do not save changes|Don't save and reset|No save and roll back changes
Undo changes since last save|Last saved|Display saved lists|Postpone|Display Postponed Entries
Postprocess|Import post processing|Create Post-Enhancement|Insert Post-Method
Pre/Post/Ovr exit method|Post. street section|Postal codes|Execute post migration
Reverse Posting|Posting Date|Deactivate|Activate Trace|Activate/Deactivate|De/activate
Activate Log|Activate Filter|Inactive Objects|Release Notes|Released|Release History
Release line area protection|Cancel Release|Display Releases|Layout sichern...
Als Variante sichern|Anzeigevariante sichern|Datei lokal sichern|Trace sichern|Nicht sichern
Ohne Sichern beenden|Suchen|Weitersuchen|Suchen und Ersetzen|Absuchen|Deaktivieren|Execute
Delete|Transport|Confirm|Back|Continue|Display|Check|Goods Issue|
Post-Registration|Create Post-Enhancement|Start Post-Installation Actions|Pre/Post Processing
Enregistrement suivant|Ne pas enregistrer|Não gravar|Guardar variante|Salvage|Allgemein|Document
"""


def words(block: str):
    return [label for line in block.strip().splitlines() for label in line.split("|")]


# --- The words ------------------------------------------------------------

@pytest.mark.parametrize("label", words(REFUSED))
def test_a_label_that_saves_or_posts(label):
    # What stands in brackets at the end is left out: a tooltip has its key there.
    said = label.removesuffix(" (Debugging)")
    assert label_reason(label) == repr(said)
    assert label_reason(label.upper()) == repr(label.upper().removesuffix(" (DEBUGGING)"))


@pytest.mark.parametrize("label", words(PASSED))
def test_a_label_that_does_not(label):
    assert label_reason(label) == ""


@pytest.mark.parametrize("kwargs, reason", [
    ({"code": "&DATA_SAVE"}, "with the function code &DATA_SAVE"),
    ({"code": "post"}, "with the function code post"),
    ({"code": "&AVE"}, ""),
    ({"code": "%PC"}, ""),
    ({"icon": "B_ACTI"}, "with the icon Activate"),
    ({"icon": "F_SAVE"}, "with the icon Save"),
    ({"icon": "B_DELE"}, ""),
    ({"icon": "1"}, ""),
])
def test_codes_and_icons(kwargs, reason):
    assert label_reason("", "", **kwargs) == reason


def test_the_text_decides_before_the_code():
    # A screen may use SAVE for its own layout; the text says so.
    assert label_reason("Save Layout", code="SAVE") == ""
    assert label_reason("Continue", code="SAVE") == "with the function code SAVE"


def test_the_key_in_a_tooltip_is_no_part_of_the_label():
    assert label_reason("", "Activate   (Ctrl+F3)") == "'Activate'"
    assert label_reason("", "Save   (Ctrl+S)") == "'Save'"


@pytest.mark.parametrize("value, on_menu, in_transaction", [
    ("/nSE16", False, False), ("/oSE16", False, False), ("/n", False, False),
    ("/SCWM/MON", False, False), ("/h", False, False), ("", False, False),
    ("SE16", False, True), ("SE16 X", False, True), ("*SE16", False, True),
    ("=SAVE", True, True), ("=XYZ", True, True), ("SAVE", False, True), ("BU", False, True),
    ("/nSM35", True, True), ("/oshdb", True, True), ("/n SM35", True, True),
    ("/*SHDB X=1", True, True), ("SM35", True, True), ("sm35 X", True, True),
    ("/nSM350", False, False), ("/nSM36", False, False),
])
def test_the_command_field_takes_the_start_of_a_transaction_only(value, on_menu, in_transaction):
    assert bool(command_reason(value, "SESSION_MANAGER")) is on_menu
    # A session that opened with a document can report S000 while it shows it.
    assert bool(command_reason(value, "SU3")) is in_transaction
    assert bool(command_reason(value, "S000")) is in_transaction


def test_the_two_transactions_that_replay():
    assert start_reason("SM35") == "SM35, which runs recorded sessions with their saves"
    assert start_reason("/nshdb").startswith("SHDB, which")
    assert start_reason("SE38") == start_reason("") == ""


# --- Every method that acts -------------------------------------------------

# Marked methods without a reader, and why.
NOT_READ = {
    "select_checkbox": "a mark on the screen",
    "select_radio_button": "a mark on the screen; takes nothing but a radio button",
    "select_combobox_entry": "a value on the screen",
    "select_tab": "shows another tab; takes nothing but a tab",
    "set_focus": "moves the cursor",
    "modify_cell": "a value on the screen",
    "set_current_cell": "moves the cursor",
    "select_table_row": "a mark on the screen",
    "select_all_rows": "a mark on the screen",
    "select_multiple_rows": "a mark on the screen",
    "select_all_table_control_columns": "a mark on the screen",
    "select_alv_columns": "a mark on the screen",
    "press_column_header": "sorts",
    "scroll_table_control": "scrolls",
    "read_list": "scrolls",
    "expand_tree_node": "opens a branch",
    "collapse_tree_node": "closes a branch",
    "select_tree_node": "a mark on the screen",
    "get_tree_node_children": "opens a branch",
    # Named as not covered in docs/SYSTEM_RULES.md.
    "double_click_table_cell": "no label",
    "double_click_tree_node": "no label",
    "double_click_tree_item": "no label",
    "click_tree_link": "no label",
}


def test_every_acting_method_is_read_or_has_a_reason_here():
    checked = [*marked_methods(),
               *(n for n in dir(SAPGUIController)
                 if getattr(getattr(SAPGUIController, n), "may_commit", False))]
    readers = {n.removeprefix("_commit_in_") for n in dir(CommitsMixin)
               if n.startswith("_commit_in_")}
    assert {"send_vkey", "execute_transaction", "apply_popup_plan"} <= set(checked)
    assert readers | set(NOT_READ) == set(checked)
    assert not readers & set(NOT_READ)
    assert readers <= set(server._COMMIT_TOOLS)


def test_a_reader_takes_the_parameters_of_its_method():
    for name in dir(CommitsMixin):
        if name.startswith("_commit_in_"):
            method = getattr(SAPGUIController, name.removeprefix("_commit_in_"))
            takes = inspect.signature(getattr(CommitsMixin, name)).parameters
            assert "_" in takes, name
            required = {n for n, p in takes.items()
                        if p.default is p.empty and p.kind is not p.VAR_KEYWORD}
            assert required <= set(inspect.signature(method).parameters), name


# --- On the screen ------------------------------------------------------------

@pytest.fixture
def rule(monkeypatch):
    def _rule(rules=DENY):
        monkeypatch.setattr(server, "config", server.ServerConfig(user_rules=_rules(rules)))
    _rule()
    return _rule


class Screen(Controller):
    """The controller of ``test_window_on_top`` with labels on its elements."""

    def __init__(self, labels: Dict[str, Dict[str, Any]] | None = None, system="DEV",
                 transaction="SU3", **kwargs) -> None:
        super().__init__(**kwargs)
        self.commit_guard = server._commit_guard
        self._session.Info.SystemName = system
        self._session.Info.Transaction = transaction
        for element_id, values in (labels or {}).items():
            element = self._session.findById(element_id)
            element.configure_mock(**values)
            element.mock_calls.clear()

    def done(self):
        """What reached SAP: calls and texts written."""
        names = ("press", "Select", "sendVKey", "PressToolbarButton", "PressButton", "Click",
                 "SelectToolbarMenuItem", "SelectContextMenuItem", "StartTransaction",
                 "PressToolbarContextButton",
                 "SelectContextMenuItemByText", "SelectContextMenuItemByPosition")
        calls = [f"{short} {c[0]}" for short, element in self._session.elements.items()
                 for c in element.mock_calls if c[0].split(".")[-1] in names]
        return calls


def grid(kind="Button", **more):
    return {GRID: dict(
        Type="GuiShell", ToolbarButtonCount=2, RowCount=3, ColumnCount=1,
        GetToolbarButtonId=lambda i: ["&SORT_ASC", "ZGO"][i],
        GetToolbarButtonType=lambda i: kind,
        GetToolbarButtonEnabled=lambda i: True,
        GetToolbarButtonText=lambda i: ["", "Post"][i],
        GetToolbarButtonTooltip=lambda i: ["Sort", ""][i],
        ColumnOrder=lambda i: "C", IsCellHotspot=lambda *a: True,
        GetCellType=lambda *a: "Button", **more)}


def menu(**entries):
    children = [SimpleNamespace(Name=code, Text=label, Children=None)
                for code, label in entries.items()]
    listed = MagicMock(side_effect=lambda i: children[i])
    listed.Count = len(children)
    return SimpleNamespace(Children=listed)


BTN = "wnd[0]/tbar[1]/btn[27]"
MENU = "wnd[0]/mbar/menu[0]/menu[3]"
CASES = [
    ("press_button", {"button_id": BTN}, {BTN: {"Text": "Post"}}, "the button 'Post'"),
    ("press_button", {"button_id": BTN}, {BTN: {"IconName": "B_ACTI"}},
     "the button with the icon Activate"),
    ("press_button", {"button_id": "wnd[0]/tbar[0]/btn[11]"},
     {"wnd[0]/tbar[0]/btn[11]": {"IconName": "1"}}, "the button with the icon Save"),
    ("press_button", {"button_id": "wnd[0]/usr/btnGO"}, {"wnd[0]/usr/btnGO": {"Text": "Buchen"}},
     "the button 'Buchen'"),
    ("send_vkey", {"vkey": 27}, {BTN: {"Tooltip": "Activate   (Ctrl+F3)"}},
     "the button 'Activate'"),
    ("select_menu", {"menu_id": MENU}, {MENU: {"Text": "Save"}}, "the menu entry 'Save'"),
    ("press_alv_toolbar_button", {"grid_id": GRID, "button_id": "ZGO"}, grid(),
     "the grid's button 'Post'"),
    ("press_alv_toolbar_button", {"grid_id": GRID, "button_id": "&DATA_SAVE"}, grid(),
     "the grid's button with the function code &DATA_SAVE"),
    ("select_alv_context_menu_item", {"grid_id": GRID, "menu_item_id": "WB_SAVE"}, grid(),
     "the menu entry with the function code WB_SAVE"),
    ("select_alv_context_menu_item", {"grid_id": GRID, "menu_item_id": "Post all"}, grid(),
     "the menu entry 'Post all'"),
    ("select_alv_context_menu_item", {"grid_id": GRID, "menu_item_id": "ZGO"},
     grid(CurrentContextMenu=menu(ZGO="Release", ZNO="Sort")), "the menu entry 'Release'"),
    ("select_alv_context_menu_item",
     {"grid_id": GRID, "menu_item_id": "1", "select_by": "position"}, grid(),
     "a menu entry named by its position"),
    # Opening the menu of a button that has none runs the button (SAP GUI 8.10).
    ("select_alv_context_menu_item",
     {"grid_id": GRID, "menu_item_id": "ZNO", "toolbar_button_id": "ZGO"}, grid(),
     "the grid's button 'Post'"),
    ("select_alv_context_menu_item",
     {"grid_id": GRID, "menu_item_id": "Sort it", "toolbar_button_id": "&DATA_SAVE"}, grid(),
     "the grid's button with the function code &DATA_SAVE"),
    ("select_alv_context_menu_item", {"grid_id": GRID, "menu_item_id": "ZGO"}, grid(),
     "a menu entry named by its function code, in a menu that cannot be read"),
    ("select_alv_context_menu_item",
     {"grid_id": GRID, "menu_item_id": "Z GO", "select_by": "id"}, grid(),
     "a menu entry named by its function code, in a menu that cannot be read"),
    ("alv_cell_action", {"grid_id": GRID, "action": "press_button", "row": 0, "column": "C"},
     grid(GetCellValue=lambda *a: "Post"), "this button in a list"),
    ("alv_cell_action", {"grid_id": GRID, "action": "click", "row": 0, "column": "C"},
     grid(GetCellValue=lambda *a: "@2L@"), "this button in a list"),
    ("alv_cell_action", {"grid_id": GRID, "action": "click", "row": 0, "column": "C"},
     grid(GetCellValue=lambda *a: "@5Y\\QRelease@"), "this button in a list"),
    ("set_field", {"field_id": OKCD, "value": "=SAVE"}, {}, "the function code '=SAVE'"),
    ("set_batch_fields", {"fields": {"wnd[0]/usr/txtF": "x", OKCD: "BU"}}, {},
     "the function code 'BU'"),
    ("set_textedit", {"textedit_id": OKCD, "text": "/nSM35"}, {}, "SM35, which"),
    ("execute_transaction", {"tcode": "/nSHDB"}, {}, "SHDB, which"),
]
IDS = [f"{method}-{i}" for i, (method, *_) in enumerate(CASES)]


@pytest.mark.parametrize("method, args, labels, reason", CASES, ids=IDS)
def test_refused_where_the_rule_says_deny(rule, caplog, method, args, labels, reason):
    controller = Screen(labels)
    caplog.set_level(logging.INFO, logger="mcp_sap_gui.audit")

    with pytest.raises(NothingSentError) as refused:
        getattr(controller, method)(**args)

    said = str(refused.value)
    assert said.startswith(f"Not sent: {reason}")
    assert ('What looks like a save or a post is refused on DEV/100 (rules per system: '
            '"save": "deny" in the entry "DEV" of systems.json)') in said
    assert "Leave it to the user" in said
    assert controller.done() == []
    assert "x" not in [getattr(e, "text", None) for e in controller._session.elements.values()]
    lines = [json.loads(r.message) for r in caplog.records]
    assert [(x["tool"], x["outcome"]) for x in lines] == [
        (server._COMMIT_TOOLS[method], "denied_by_rule")]
    assert lines[0]["looks_like"].startswith(reason)


@pytest.mark.parametrize("method, args, labels, _reason", CASES, ids=IDS)
@pytest.mark.parametrize("system", ["QAS", "PRD"])
def test_on_every_other_system_nothing_changes(rule, system, method, args, labels, _reason):
    controller = Screen(labels, system=system)
    getattr(controller, method)(**args)


@pytest.mark.parametrize("method, args, labels, _reason", CASES, ids=IDS)
def test_without_a_deny_nothing_is_read(rule, method, args, labels, _reason):
    rule('{"default": {"save": "ask-user"}}')
    controller = Screen(labels)
    controller.session_system = MagicMock(side_effect=AssertionError("read"))
    controller.commit_reason = MagicMock(side_effect=AssertionError("read"))
    getattr(controller, method)(**args)


@pytest.mark.parametrize("method, args, labels", [
    ("press_button", {"button_id": BTN}, {BTN: {"Text": "Save Layout"}}),
    ("press_button", {"button_id": BTN}, {}),
    ("send_vkey", {"vkey": 0}, {}),
    ("select_menu", {"menu_id": MENU}, {MENU: {"Text": "Display"}}),
    ("press_alv_toolbar_button", {"grid_id": GRID, "button_id": "&SORT_ASC"}, grid()),
    ("select_alv_context_menu_item", {"grid_id": GRID, "menu_item_id": "&AVE"},
     grid(CurrentContextMenu=menu(**{"&AVE": "Save Layout..."}))),
    # The button of a menu does nothing itself: its entries are read.
    ("select_alv_context_menu_item",
     {"grid_id": GRID, "menu_item_id": "ZNO", "toolbar_button_id": "ZGO"},
     grid("Menu", CurrentContextMenu=menu(ZGO="Post", ZNO="Sort"))),
    ("select_alv_context_menu_item",
     {"grid_id": GRID, "menu_item_id": "Sort it", "select_by": "text"}, grid()),
    ("alv_cell_action", {"grid_id": GRID, "action": "click", "row": 0, "column": "C"},
     grid(GetCellValue=lambda *a: "4711")),
    ("set_field", {"field_id": OKCD, "value": "/nSE16"}, {}),
    ("set_field", {"field_id": "wnd[0]/usr/txtF", "value": "=SAVE"}, {}),
    ("execute_transaction", {"tcode": "SE16"}, {}),
])
def test_everything_else_goes_on_there(rule, method, args, labels):
    controller = Screen(labels)
    result = getattr(controller, method)(**args)
    assert "error" not in result, result


def test_a_logon_screen_has_no_rule_and_is_no_save(rule):
    controller = Screen({BTN: {"Text": "Post"}})
    controller._session.Info.User = ""
    assert "error" not in controller.send_vkey(0)
    with pytest.raises(NothingSentError, match="reports no system ID"):
        controller.press_button(BTN)


def test_a_deny_of_the_machine_wide_file_counts_too(monkeypatch):
    machine = parse_systems_file(
        DENY.encode(), r"C:\rules\systems.json", server._normalize_transaction_code, kind=MACHINE)
    monkeypatch.setattr(server, "config", server.ServerConfig(machine_rules=machine))
    controller = Screen({BTN: {"Text": "Post"}})
    with pytest.raises(NothingSentError, match="Only an administrator of this PC"):
        controller.press_button(BTN)
    assert controller.done() == []


# --- Popups ---------------------------------------------------------------------

def popup(question, *buttons, **more):
    ids = [f"wnd[1]/usr/btnSPOP-OPTION{i}" for i in range(1, len(buttons) + 1)]
    return {"window_id": "wnd[1]", "title": "Confirm", "texts": [question],
            "buttons": [{"id": i, "text": label, "tooltip": ""}
                        for i, label in zip(ids, buttons)], **more}


def answer(question, action="confirm", button="", buttons=("Yes", "No"), **more):
    controller = Screen(windows=2, popup=popup(question, *buttons, **more))
    for entry in controller.popup["buttons"]:
        controller._session.findById(entry["id"]).Text = entry["text"]
    plan = controller.plan_popup_action(action, button)
    assert not plan.get("save_risk"), "judged before"
    return controller, plan


@pytest.mark.parametrize("question, word", [
    ("Do you want to post the document?", "post"),
    ("Delete the entry?", "delete"),
    ("Objekt wirklich löschen?", "löschen"),
    ("Activate the object?", "activate"),
    ("Release the request?", "release"),
    ("The entry will be deleted", "deleted"),
])
def test_a_yes_to_a_question_about_posting_or_deleting(rule, question, word):
    controller, plan = answer(question)
    with pytest.raises(NothingSentError, match=f"a yes to a question with the word '{word}'"):
        controller.apply_popup_plan(plan)
    with pytest.raises(NothingSentError, match="a yes to a question"):
        controller.press_button("wnd[1]/usr/btnSPOP-OPTION1")
    with pytest.raises(NothingSentError, match="a yes to a question"):
        controller.send_vkey(0)
    assert controller.done() == []


@pytest.mark.parametrize("question, action, button, buttons", [
    ("Delete the entry?", "press", "No", ("Yes", "No")),
    ("Delete the entry?", "cancel", "", ("Yes", "Cancel")),
    ("Do you want to leave the list?", "confirm", "", ("Yes", "No")),
    ("The document was posted", "confirm", "", ("OK",)),
    ("SAP Release 7.58, Client 100", "confirm", "", ("Continue", "Cancel")),
    ("Posting date is in the past. Continue?", "confirm", "", ("Yes", "No")),
])
def test_other_answers_are_given(rule, question, action, button, buttons):
    controller, plan = answer(question, action, button, buttons)
    controller.apply_popup_plan(plan)
    assert len(controller.done()) == 1


@pytest.mark.parametrize("label", ["Post and Close", "Post now", "Post in Background"])
def test_a_label_that_holds_the_letters_of_a_no_or_a_cancel(rule, label):
    for question in ("Document 1", "What next?"):
        controller, plan = answer(question, "press", label, (label, "Cancel"))
        with pytest.raises(NothingSentError, match=f"the button '{label}'"):
            controller.apply_popup_plan(plan)
        with pytest.raises(NothingSentError, match=f"the button '{label}'"):
            controller.press_button("wnd[1]/usr/btnSPOP-OPTION1")
        assert controller.done() == []


@pytest.mark.parametrize("method, parameter", [
    ("select_tab", "tab_id"), ("select_radio_button", "radio_id")])
@pytest.mark.parametrize("rules", [DENY, '{"default": {"save": "ask-user"}}'])
def test_a_menu_entry_is_no_tab_and_no_radio_button(rule, rules, method, parameter):
    """It has a Select() like they do, and that runs the entry."""
    rule(rules)
    controller = Screen({MENU: {"Text": "Save"}})
    result = getattr(controller, method)(**{parameter: MENU})
    assert "Nothing was selected" in result["error"]
    assert controller.done() == []


def test_a_button_of_a_popup_goes_by_its_own_text_too(rule):
    controller, plan = answer("Document 1", "press", "Post", ("Post", "Cancel"))
    with pytest.raises(NothingSentError, match="the button 'Post'"):
        controller.apply_popup_plan(plan)
    controller, plan = answer("Object Z1?", "press", "Delete", ("Delete", "Cancel"))
    with pytest.raises(NothingSentError, match="the word 'Delete'"):
        controller.apply_popup_plan(plan)


def test_f12_and_help_are_sent_on_any_popup(rule):
    for vkey in (1, 4, 12):
        controller, _ = answer("Delete the entry?")
        controller.send_vkey(vkey)
        assert len(controller.done()) == 1


# --- Across the MCP boundary ----------------------------------------------------

async def called(tool, args, controller, *points):
    from fastmcp import Client
    elicitor = Elicitor()
    rules = server.config
    with bound(controller):
        async with Client(server.mcp, elicitation_handler=elicitor.handler) as client:
            server.config = rules
            if points:
                await client.call_tool("sap_set_confirmation_points", {"points": list(points)})
            result = await client.call_tool(tool, args, raise_on_error=False)
    return result, elicitor


GATED = [
    ("sap_press_button", {"button_id": BTN}, {BTN: {"Text": "Post"}}),
    ("sap_send_key", {"key": "F5"}, {"wnd[0]/tbar[1]/btn[5]": {"Text": "Activate"}}),
    ("sap_select_menu", {"menu_id": MENU}, {MENU: {"Text": "Save"}}),
    ("sap_press_alv_toolbar_button", {"grid_id": GRID, "button_id": "&DATA_SAVE"}, grid()),
    ("sap_set_field", {"field_id": OKCD, "value": "=SAVE"}, {}),
    ("sap_execute_transaction", {"tcode": "SM35"}, {}),
]


@pytest.mark.parametrize("tool, args, labels", GATED, ids=[g[0] for g in GATED])
async def test_nobody_is_asked_about_what_the_rule_refuses(rule, tool, args, labels):
    plain, _ = await called(tool, args, Screen(labels))
    controller = Screen(labels)
    gated, elicitor = await called(tool, args, controller, "all_writes", "transactions")

    assert plain.is_error and gated.is_error
    assert "What looks like a save or a post is refused on DEV/100" in text(plain)
    assert text(gated) == text(plain)
    assert elicitor.messages == []
    assert controller.done() == []


async def test_the_question_of_a_popup_is_refused_at_the_gate(rule):
    controller, _ = answer("Delete the entry?")
    gated, elicitor = await called(
        "sap_handle_popup", {"action": "confirm"}, controller, "all_writes")
    assert gated.is_error and "with the word 'delete'" in text(gated)
    assert elicitor.messages == [] and controller.done() == []


async def test_a_call_that_is_no_save_is_asked_about_as_before(rule):
    controller = Screen({BTN: {"Text": "Display"}})
    result, elicitor = await called(
        "sap_press_button", {"button_id": BTN}, controller, "all_writes")
    assert not result.is_error and len(elicitor.messages) == 1
    assert controller.done() == [f"{BTN} press"]


def test_every_controller_of_the_server_has_the_guard(monkeypatch):
    class Managed:
        controller = SimpleNamespace(commit_guard=None)

    monkeypatch.setattr(server, "_session_mgr", SimpleNamespace(
        get_or_create=lambda key: Managed))
    monkeypatch.setattr(server, "_session_key", lambda ctx: "chat")
    monkeypatch.setattr(server, "_forget_when_session_ends", lambda ctx, key: None)
    assert server._ctrl(None).commit_guard is server._commit_guard


class BusyError(Exception):
    """SAP GUI did not take the call (RPC_E_CALL_REJECTED)."""

    hresult = -2147418111


def once_busy(read):
    """*read*, which fails the first time because SAP GUI is busy."""
    calls = []

    def reading(*args):
        calls.append(args)
        if len(calls) == 1:
            raise BusyError("Call was rejected by callee.")
        return read(*args)
    return reading


class TestABusySapGui:
    """A label that could not be read does not say that nothing is saved."""

    def refused(self, controller, act, why="'Post'"):
        with patch.object(server, "_COM_BASE_DELAY", 0):
            with pytest.raises(NothingSentError, match=why):
                server._com_with_retry(act)
        assert controller.done() == []

    def test_a_menu_entry(self, rule):
        controller = Screen({MENU: {"Text": "Save"}})
        find = controller._session.findById
        busy = once_busy(find)
        controller._session.findById = lambda i, *a: (busy if i == MENU else find)(i, *a)
        self.refused(controller, lambda: controller.select_menu(MENU), "'Save'")

    def test_the_text_of_a_menu_entry(self, rule):
        text = once_busy(lambda: "Post")

        class Entry:
            Id = MENU
            Text = property(lambda _: text())

        controller = Screen()
        find = controller._session.findById
        controller._session.findById = lambda i, *a: Entry() if i == MENU else find(i, *a)
        self.refused(controller, lambda: controller.select_menu(MENU))

    def test_a_button_of_a_grid(self, rule):
        labels = grid()
        labels[GRID]["GetToolbarButtonText"] = once_busy(labels[GRID]["GetToolbarButtonText"])
        controller = Screen(labels)
        self.refused(controller, lambda: controller.press_alv_toolbar_button(GRID, "ZGO"))

    def test_a_button_in_a_cell(self, rule):
        controller = Screen(grid(GetCellValue=once_busy(lambda *a: "Post")))
        self.refused(controller, lambda: controller.alv_cell_action(GRID, "press_button", 0, "C"),
                     "button in a list")

    def test_a_toolbar_that_cannot_be_read(self, rule):
        labels = grid()
        labels[GRID]["GetToolbarButtonText"] = MagicMock(side_effect=OSError("no text"))
        controller = Screen(labels)
        with pytest.raises(NothingSentError, match="a toolbar that cannot be read"):
            controller.press_alv_toolbar_button(GRID, "ZGO")
        assert controller.done() == []

    def test_only_a_read_before_something_is_sent_is_tried_again(self):
        controller = Screen()
        controller._not_read(BusyError())  # after an action: a second try would repeat it
        assert controller._deciding is False


@pytest.mark.parametrize("question, button, buttons", [
    ("Do you want to release the delivery?", "Release now", ("Release now", "Cancel")),
    ("Do you want to post the document?", "Yes, now", ("Yes, now", "Later")),
    ("Do you want to post the document?", "Ignore", ("Ignore", "Cancel")),
    ("Delete the entry?", "Delete now", ("Delete now", "Cancel")),
    ("Post the document in background?", "Background", ("Background", "Cancel")),
    ("Post the document?", "Close and continue", ("Close and continue", "Cancel")),
    ("Post the document?", "Continue, no check", ("Continue, no check", "Cancel")),
])
def test_a_yes_that_holds_the_letters_of_a_no(rule, question, button, buttons):
    controller, plan = answer(question, "press", button, buttons)
    with pytest.raises(NothingSentError):
        controller.apply_popup_plan(plan)
    assert controller.done() == []


@pytest.mark.parametrize("button", [
    "No", "No, go back", "Cancel", "Abort", "Close", "Back", "Go back", "Do not post", "Don't post",
    "Don’t post", "Nein", "Abbrechen"])
def test_a_no_passes(rule, button):
    controller, plan = answer("Delete the entry?", "press", button, ("Yes", button))
    controller.apply_popup_plan(plan)
    assert len(controller.done()) == 1
