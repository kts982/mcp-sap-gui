"""The controls of the ABAP Workbench: the ABAP editor and the dropdown
control, as SAP GUI 8.10 shows them in SE38 and SE80."""

from types import SimpleNamespace

import pytest

from mcp_sap_gui.act import calls_of
from mcp_sap_gui.sap_controller import SAPGUIController
from tests.test_look import Element, Session, look, main_window
from tests.test_look import controller as looking

EDITOR = "wnd[0]/usr/cntlEDITOR/shellcont/shell"
DROPDOWN = "wnd[0]/shellcont/shell/shellcont[2]/shell"


class Editor:
    """GuiAbapEditor: methods for the lines, counted from 1; Text is the
    name of the control and cannot be written."""

    Type = "GuiShell"
    SubType = "AbapEditor"
    Changeable = True
    Id = EDITOR

    def __init__(self, lines, broken=()):
        self._lines, self._broken = lines, broken

    @property
    def Text(self):  # noqa: N802
        return "SAPGUI.AbapEditor.1"

    def GetLineCount(self):  # noqa: N802
        return len(self._lines)

    def GetLineText(self, number):  # noqa: N802
        if number in self._broken:
            raise OSError("no line")
        return self._lines[number - 1] if 1 <= number <= len(self._lines) else ""


class Dropdown:
    """GuiComboBoxControl: Selected takes a key, and keeps the old one
    without an error when it does not know the new one. It has no Key."""

    __slots__ = ("_selected", "_entries", "stuck")
    Type = "GuiShell"
    SubType = "ComboBox"
    Changeable = True
    Id = DROPDOWN

    def __init__(self, stuck=False):
        self._entries = [("K", "Package"), ("P", "Program"), ("FF", "Function Module")]
        self._selected, self.stuck = "P", stuck

    @property
    def Selected(self):  # noqa: N802
        return self._selected

    @Selected.setter
    def Selected(self, key):  # noqa: N802
        if not self.stuck and key in dict(self._entries):
            self._selected = key

    @property
    def Text(self):  # noqa: N802
        return f"{self._selected}  {dict(self._entries)[self._selected]}"

    @property
    def Entries(self):  # noqa: N802
        entries = [SimpleNamespace(Key=key, Value=value) for key, value in self._entries]

        class Collection:
            Count = len(entries)

            def __call__(self, index):
                return entries[index]

        return Collection()


@pytest.fixture
def controller(monkeypatch):
    c = SAPGUIController()
    monkeypatch.setattr(c, "_require_session", lambda: None)
    monkeypatch.setattr(c, "_check_still_on_top", lambda element_id: None)
    monkeypatch.setattr(c, "_refuse_if_covered", lambda *ids: None, raising=False)
    monkeypatch.setattr(c, "_find_element", lambda element_id: c.shown)
    return c


class TestTheAbapEditor:
    def test_the_source_is_read(self, controller):
        controller.shown = Editor(["REPORT ztest.", "", "WRITE 'a'."])
        assert controller.read_textedit(EDITOR) == {
            "textedit_id": EDITOR, "line_count": 3, "total_lines": 3,
            "text": "REPORT ztest.\n\nWRITE 'a'."}

    def test_a_long_source_comes_in_parts(self, controller):
        source = [f"* {n}" for n in range(1, 1201)]
        controller.shown = Editor(source)
        read, start = [], 1
        for _ in range(3):
            part = controller.read_textedit(EDITOR, start_line=start)
            read += part["text"].split("\n")
            start = part.get("next_start_line")
        assert read == source and start is None
        assert part["start_line"] == 1001 and part["line_count"] == 200

    def test_the_caller_names_the_number_of_lines(self, controller):
        controller.shown = Editor([f"* {n}" for n in range(1, 1201)])
        part = controller.read_textedit(EDITOR, max_lines=2, start_line=10)
        assert part["text"] == "* 10\n* 11" and part["next_start_line"] == 12
        assert controller.read_textedit(EDITOR, max_lines=1200)["line_count"] == 1200

    def test_a_start_behind_the_end_is_an_error(self, controller):
        controller.shown = Editor(["REPORT ztest."])
        result = controller.read_textedit(EDITOR, start_line=2)
        assert "1 line(s)" in result["error"] and "text" not in result

    def test_an_empty_source(self, controller):
        controller.shown = Editor([])
        assert controller.read_textedit(EDITOR)["text"] == ""

    def test_a_line_that_cannot_be_read_is_no_empty_line(self, controller):
        controller.shown = Editor(["a", "b", "c"], broken=(2,))
        result = controller.read_textedit(EDITOR)
        assert "error" in result and "text" not in result

    @pytest.mark.parametrize("write", ["set_textedit", "set_field"])
    def test_it_is_not_written(self, controller, write):
        controller.shown = Editor(["a"])
        result = getattr(controller, write)(EDITOR, "b")
        assert "sap_read_textedit" in result["error"] and "status" not in result

    def test_the_shell_content_names_the_tool(self, controller):
        controller.shown = Editor(["a"])
        result = controller.read_shell_content(EDITOR)
        assert "sap_read_textedit" in result["note"] and "text" not in result


class TestTheDropdownControl:
    def test_the_entries_and_the_selected_one(self, controller):
        controller.shown = Dropdown()
        result = controller.get_combobox_entries(DROPDOWN)
        assert (result["current_key"], result["current_value"]) == ("P", "Program")
        assert result["entry_count"] == 3

    @pytest.mark.parametrize("wanted", ["FF", "Function Module", "FF  Function Module",
                                        "FF Function Module"])
    @pytest.mark.parametrize("write", ["select_combobox_entry", "set_field", "set_textedit"])
    def test_an_entry_is_selected(self, controller, write, wanted):
        controller.shown = Dropdown()
        result = getattr(controller, write)(DROPDOWN, wanted)
        assert result["status"] == "success" and result["key"] == "FF"
        assert controller.shown.Selected == "FF"

    def test_in_a_batch(self, controller):
        controller.shown = Dropdown()
        result = controller.set_batch_fields({DROPDOWN: "K"})
        assert result["succeeded"] == 1 and controller.shown.Selected == "K"
        assert controller.set_batch_fields({DROPDOWN: "NOPE"})["failed"] == 1

    @pytest.mark.parametrize("write", ["select_combobox_entry", "set_field", "set_textedit"])
    def test_an_unknown_entry_is_an_error(self, controller, write):
        controller.shown = Dropdown()
        result = getattr(controller, write)(DROPDOWN, "NOPE")
        assert "not found" in result["error"] and "status" not in result

    def test_a_selection_that_was_not_taken_is_an_error(self, controller):
        controller.shown = Dropdown(stuck=True)
        result = controller.select_combobox_entry(DROPDOWN, "K")
        assert "error" in result and "status" not in result


def test_an_ordinary_text_editor_reads_on_as_well(controller):
    lines = ["one", "two", "three"]
    controller.shown = SimpleNamespace(
        SubType="TextEdit", LineCount=3, Changeable=True, GetLineText=lambda i: lines[i])
    part = controller.read_textedit(EDITOR, max_lines=2)
    assert part["text"] == "one\ntwo" and part["next_start_line"] == 3
    assert part["truncated"] and part["total_lines"] == 3
    assert controller.read_textedit(EDITOR, start_line=3)["text"] == "three"


class TestTheWholeScreen:
    def test_look_shows_what_the_controls_hold(self):
        result = look(main_window(
            Element("GuiShell", "shell[0]", SubType="ComboBox", Text="P  Program"),
            Element("GuiShell", "shell[1]", SubType="Inputfield", Text="ZTEST"),
            Element("GuiShell", "shell[2]", SubType="Inputfield", Text=""),
            Element("GuiShell", "shell[3]", SubType="AbapEditor", Text="SAPGUI.AbapEditor.1",
                    GetLineCount=lambda: 52, IsModified=lambda: False)))
        assert result["controls"] == [
            {"id": "wnd[0]/usr/shell[0]", "kind": "ComboBox", "value": "P Program"},
            {"id": "wnd[0]/usr/shell[1]", "kind": "Inputfield", "value": "ZTEST"},
            {"id": "wnd[0]/usr/shell[2]", "kind": "Inputfield"},
            {"id": "wnd[0]/usr/shell[3]", "kind": "AbapEditor", "lines": 52}]

    def test_the_screen_id_notices_another_entry_and_another_source(self):
        box = Element("GuiShell", "shell[0]", SubType="ComboBox", Text="P  Program")
        editor = Element("GuiShell", "shell[1]", SubType="AbapEditor", Text="SAPGUI.AbapEditor.1",
                         GetLineCount=lambda: 52, IsModified=lambda: False)
        sap = looking(Session(main_window(box, editor)))
        ids = [sap.look()["screen_id"]]
        box.Text = box.props["Text"] = "K  Package"
        ids.append(sap.look()["screen_id"])
        editor.GetLineCount = lambda: 53
        ids.append(sap.look()["screen_id"])
        editor.IsModified = lambda: True
        ids.append(sap.look()["screen_id"])
        assert len(set(ids)) == 4

    def test_a_set_step_takes_the_dropdown(self):
        call, = calls_of([{"set": DROPDOWN, "value": "FF"}])
        assert call.tool == "sap_set_textedit" and call.may_reach_sap


def test_the_screen_id_covers_the_source_that_is_shown():
    """A source that was changed before has the same number of lines and the
    same mark after one more change."""
    lines = ["REPORT z.", "WRITE 'a'.", *["* x"] * 100]
    editor = Editor(lines)
    editor.IsModified, editor.GetFirstVisibleLine = lambda: True, lambda: 2
    editor.Children = editor.ContainerType = None
    shell = Element("GuiShell", "shell", SubType="AbapEditor", Text=editor.Text)
    for name in ("GetLineCount", "GetLineText", "IsModified", "GetFirstVisibleLine"):
        setattr(shell, name, getattr(editor, name))
    ctrl = looking(Session(main_window(shell)))
    first = ctrl.look()["screen_id"]
    assert ctrl.look()["screen_id"] == first
    lines[1] = "DELETE FROM ztab."
    assert ctrl.look()["screen_id"] != first
