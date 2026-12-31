"""
Fields Mixin - field read/write, buttons, checkboxes, combos, textedit.

Provides all field-level operations for the SAP GUI controller.
"""

import logging
import re
from typing import Any, Dict, List, Optional, Tuple

from .controller import acts_on
from .models import WindowCoveredError

logger = logging.getLogger(__name__)

# SAP GUI takes a mark for a checkbox or a radio button that is only shown
# without an error, and does nothing (seen live, SM37 and SCC4).
_CHOICE_CLOSED = {
    "error": "This checkbox or radio button does not take input. Nothing was changed.",
    "error_code": "not_changeable"}

_EDITOR_NOT_WRITTEN = {
    "error": "This is the ABAP editor: its source can be read with "
             "sap_read_textedit, not written. Nothing was changed."}


class FieldsMixin:
    """Mixin for field operations on SAP GUI screens."""

    # A dropdown's ID names its type: .../cmbNAME, or .../cmbNAME[col,row] as
    # a table-control cell. Telling it from the ID costs no COM call per
    # field, which counts in a batch of table cells.
    _COMBOBOX_ID_RE = re.compile(r"/cmb[^/]*$")
    _SHELL_ID_RE = re.compile(r"/shell[^/]*$")

    # Lines of ABAP source in one answer when the caller names no number.
    _SOURCE_LINES = 500

    def _control_kind(self, element, element_id: str) -> str:
        """SubType of a control (GuiShell), "" for any other element."""
        if not self._SHELL_ID_RE.search(element_id):
            return ""
        try:
            kind = element.SubType
        except Exception:
            return ""
        return kind if isinstance(kind, str) else ""

    def _is_dropdown(self, element, element_id: str) -> bool:
        """A dropdown field, or the dropdown control (object type in SE80)."""
        return (self._COMBOBOX_ID_RE.search(element_id) is not None
                or self._control_kind(element, element_id) == "ComboBox")

    @staticmethod
    def _combobox_text(combobox) -> str:
        """The selected entry's text, without SAP's padding."""
        try:
            value = combobox.Value
        except Exception:
            return ""
        return value.strip() if isinstance(value, str) else ""

    def _choose_combobox_entry(self, combobox,
                               wanted: str) -> Optional[Tuple[str, str]]:
        """Select the dropdown entry *wanted* names: (key, text), or None.

        *wanted* may be the key (what sap_read_table shows for a dropdown
        cell), the entry's text, or "key text" (how the dropdown shows it
        with SAP GUI's "show keys" option on). Keys win over texts. Padding
        is ignored: the empty entry's key is a single space.
        """
        wanted = str(wanted)
        try:
            control = combobox.SubType == "ComboBox"
        except Exception:
            control = False
        if not control:
            try:
                # Most callers pass a key: one COM call instead of reading
                # every entry. An unknown key raises.
                combobox.Key = wanted
                return wanted, self._combobox_text(combobox)
            except Exception:
                pass

        entries = combobox.Entries
        pairs = []
        for i in range(entries.Count):
            entry = entries(i)
            pairs.append((str(entry.Key), str(entry.Value)))
        # The dropdown control shows two spaces between key and text.
        target = " ".join(wanted.split()) if control else wanted.strip()
        for matches in (
            lambda key, text: key.strip() == target,
            lambda key, text: text.strip() == target,
            lambda key, text: f"{key.strip()} {text.strip()}" == target,
        ):
            for key, text in pairs:
                if matches(key, text):
                    if control:
                        combobox.Selected = key
                        # It keeps the old entry without an error when it
                        # does not take the new one (seen live, SE80).
                        if str(combobox.Selected) != key:
                            raise RuntimeError("the dropdown did not take the entry")
                    else:
                        combobox.Key = key
                    return key, text.strip()
        return None

    # =========================================================================
    # Field Operations
    # =========================================================================

    def read_field(self, field_id: str) -> Dict[str, Any]:
        """
        Read a field value from the screen.

        Returns the field value plus metadata like required, max_length,
        numerical flag, and associated labels (when available from
        GuiTextField / GuiCTextField).

        Args:
            field_id: SAP GUI element ID (e.g., "wnd[0]/usr/txtMATNR")

        Returns:
            Dict with field value and properties
        """
        self._require_session()

        try:
            element = self._find_element(field_id)

            result: Dict[str, Any] = {
                "field_id": field_id,
                "value": getattr(element, 'Text', ''),
                "type": element.Type,
                "name": getattr(element, 'Name', ''),
                "changeable": getattr(element, 'Changeable', None),
            }
            if result["type"] == "GuiComboBox":
                # Text is padded to 255 characters and may carry the key.
                result["value"] = (self._combobox_text(element)
                                   or str(result["value"]).strip())
                result["key"] = str(getattr(element, 'Key', '')).strip()
            elif result["type"] in self._SELECTABLE_TYPES:
                # Value is only the label text.
                selected = self._selected(element=element)
                if selected is not None:
                    result["selected"] = selected

            # Extended metadata for text fields
            for attr, key in [
                ("Required", "required"),
                ("MaxLength", "max_length"),
                ("Numerical", "numerical"),
                ("Highlighted", "highlighted"),
            ]:
                try:
                    val = getattr(element, attr, None)
                    if val is not None:
                        result[key] = val
                except Exception:
                    pass

            # Associated labels (GuiTextField / GuiCTextField)
            for attr, key in [
                ("LeftLabel", "left_label"),
                ("RightLabel", "right_label"),
            ]:
                try:
                    label = getattr(element, attr, None)
                    if label is not None:
                        result[key] = getattr(label, 'Text', str(label))
                except Exception:
                    pass

            return result
        except Exception as e:
            return self._error_result(
                {"field_id": field_id},
                e,
                "Could not read field",
            )

    @acts_on("field_id")
    def set_field(self, field_id: str, value: str) -> Dict[str, Any]:
        """
        Set a field value on the screen.

        A dropdown (GuiComboBox) has no settable text: *value* picks the
        entry by key, text or "key text" instead.

        Args:
            field_id: SAP GUI element ID
            value: Value to set

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            element = self._find_element(field_id)
            if self._is_dropdown(element, field_id):
                return self._select_entry_result({"field_id": field_id},
                                                 element, value)
            if self._control_kind(element, field_id) == "AbapEditor":
                return {"field_id": field_id, **_EDITOR_NOT_WRITTEN}
            refusal = self._write_refusal(element, field_id, value)
            if refusal is not None:
                # Not written: the field keeps what it had. Never truncate.
                return {"field_id": field_id, **refusal, "status": "rejected"}
            element.text = value

            logger.debug("Set %s = %s", field_id, self._mask_field_value(field_id, value))
            return {
                "field_id": field_id,
                "value": value,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"field_id": field_id},
                e,
                "Could not set field",
            )

    def _write_refusal(self, element, field_id: str,
                       value: Any) -> Optional[Dict[str, Any]]:
        """Why writing *value* into *element* would fail, or None.

        The GUI refuses a value longer than the field's MaxLength, and any
        write to a field that is not Changeable. pywin32 replaces SAP's
        reason with "Property '<unknown>.text' can not be set.", which the
        sanitizer reduces to "Could not set field", so the reason is read
        from the element instead. Each property is read on its own and only
        what could be read is enforced: True or None ("cannot tell") never
        refuses a write.
        """
        try:
            changeable = element.Changeable
        except Exception:
            changeable = None
        if changeable is False:
            return {"error": "field is not changeable"}

        try:
            max_length = element.MaxLength
        except Exception:
            max_length = None
        length = len(str(value))
        if (isinstance(max_length, int) and not isinstance(max_length, bool)
                and 0 < max_length < length):
            if self._is_sensitive_field_id(field_id):
                # Do not echo the length of a password.
                return {"error": f"value is longer than the field takes "
                                 f"({max_length} characters)",
                        "max_length": max_length}
            return {"error": f"value is {length} characters, field takes "
                             f"{max_length}",
                    "max_length": max_length, "value_length": length}
        return None

    @acts_on("button_id")
    def press_button(self, button_id: str) -> Dict[str, Any]:
        """
        Press a button on the screen.

        Args:
            button_id: SAP GUI button ID (e.g., "wnd[0]/tbar[1]/btn[8]").
                A status bar ("wnd[0]/sbar") is clicked like a user clicks
                its message: that opens the message's long text.

        Returns:
            Dict with screen info after button press
        """
        self._require_session()

        try:
            element_id = self._validate_element_id(button_id)
            element = self._find_by_id(element_id)
            if element_id.endswith("/sbar"):
                # GuiStatusbar has no press(); DoubleClick opens the long text
                # (a list popup with Diagnosis / Procedure, or the docked
                # Performance Assistant when F1 is set to it).
                element.DoubleClick()
            else:
                element.press()

            logger.debug(f"Pressed button: {button_id}")
            return {
                "button_id": button_id,
                "status": "pressed",
                "screen": self.get_screen_info(),
            }
        except Exception as e:
            return self._error_result(
                {"button_id": button_id},
                e,
                "Could not press button",
            )

    @acts_on("menu_id")
    def select_menu(self, menu_id: str) -> Dict[str, Any]:
        """
        Select a menu item from the menu bar or a submenu.

        Args:
            menu_id: SAP GUI menu ID (e.g., 'wnd[0]/mbar/menu[3]/menu[0]')

        Returns:
            Dict with screen info after menu selection
        """
        self._require_session()

        try:
            self._find_element(menu_id).Select()

            return {
                "menu_id": menu_id,
                "status": "selected",
                "screen": self.get_screen_info(),
            }
        except Exception as e:
            return self._error_result(
                {"menu_id": menu_id},
                e,
                "Could not select menu item",
            )

    @acts_on("checkbox_id")
    def select_checkbox(self, checkbox_id: str, selected: bool = True) -> Dict[str, Any]:
        """
        Select or deselect a checkbox.

        Args:
            checkbox_id: SAP GUI checkbox ID
            selected: True to select, False to deselect
        """
        self._require_session()

        try:
            element = self._find_element(checkbox_id)
            if getattr(element, "Changeable", None) is False:
                return {"checkbox_id": checkbox_id, "status": "rejected", **_CHOICE_CLOSED}
            element.selected = selected

            return {
                "checkbox_id": checkbox_id,
                "selected": selected,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"checkbox_id": checkbox_id},
                e,
                "Could not change checkbox",
            )

    def _require_kind(self, element_id: str, prefix: str, kind: str) -> None:
        """SAP GUI starts the last part of an ID with the element's type. A
        menu entry has a Select() too, and it runs the entry: it goes through
        select_menu, where it is checked and logged as what it is."""
        name = self._normalize_element_id(element_id).rsplit("/", 1)[-1]
        if not name.startswith(prefix):
            raise ValueError(f"{element_id!r} is no {kind}: its ID does not end in "
                             f"'{prefix}...'. Nothing was selected.")

    @acts_on("radio_id")
    def select_radio_button(self, radio_id: str) -> Dict[str, Any]:
        """
        Select a radio button.

        Args:
            radio_id: SAP GUI radio button ID (e.g., 'wnd[0]/usr/radOPT1')

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            self._require_kind(radio_id, "rad", "radio button")
            element = self._find_element(radio_id)
            if getattr(element, "Changeable", None) is False:
                return {"radio_id": radio_id, "status": "rejected", **_CHOICE_CLOSED}
            element.Select()

            return {
                "radio_id": radio_id,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"radio_id": radio_id},
                e,
                "Could not select radio button",
            )

    @acts_on("combobox_id")
    def select_combobox_entry(self, combobox_id: str, key_or_value: str) -> Dict[str, Any]:
        """
        Select an entry in a combobox/dropdown.

        Args:
            combobox_id: SAP GUI combobox ID (e.g., 'wnd[0]/usr/cmbLANGU')
            key_or_value: Key, display text, or "key text" of the entry

        Returns:
            Dict with result status and selected key/value
        """
        self._require_session()

        try:
            combobox = self._find_element(combobox_id)
            return self._select_entry_result({"combobox_id": combobox_id},
                                             combobox, key_or_value)
        except Exception as e:
            return self._error_result(
                {"combobox_id": combobox_id},
                e,
                "Could not select combobox entry",
            )

    def _select_entry_result(self, result: Dict[str, Any], combobox,
                             wanted: str) -> Dict[str, Any]:
        """Select a dropdown entry and report it in *result*."""
        chosen = self._choose_combobox_entry(combobox, wanted)
        if chosen is None:
            result["error"] = f"Entry '{wanted}' not found in combobox"
            result["hint"] = (
                "sap_get_combobox_entries lists its entries; pass a key or "
                "an entry's text."
            )
            return result
        result["key"] = chosen[0].strip()
        result["value"] = chosen[1]
        result["status"] = "success"
        return result

    @acts_on("tab_id")
    def select_tab(self, tab_id: str) -> Dict[str, Any]:
        """
        Select a tab in a tab strip.

        Args:
            tab_id: SAP GUI tab ID (e.g., 'wnd[0]/usr/tabsTAB/tabpTAB1')

        Returns:
            Dict with result status and screen info after selection
        """
        self._require_session()

        try:
            self._require_kind(tab_id, "tabp", "tab")
            tab = self._find_element(tab_id)
            tab.Select()

            return {
                "tab_id": tab_id,
                "status": "success",
                "screen": self.get_screen_info(),
            }
        except Exception as e:
            return self._error_result(
                {"tab_id": tab_id},
                e,
                "Could not select tab",
            )

    def get_combobox_entries(self, combobox_id: str) -> Dict[str, Any]:
        """
        List all entries in a combobox/dropdown.

        Returns the available key-value pairs so the caller knows which
        values are valid before attempting to set one.

        Args:
            combobox_id: SAP GUI combobox ID

        Returns:
            Dict with list of entries (key, value pairs)
        """
        self._require_session()

        try:
            combo = self._find_element(combobox_id)
            entries = []
            for i in range(combo.Entries.Count):
                entry = combo.Entries(i)
                entries.append({
                    "key": entry.Key,
                    "value": entry.Value,
                })
            if self._control_kind(combo, combobox_id) == "ComboBox":
                current_key = str(combo.Selected)
                current_value = next((str(entry["value"]).strip() for entry in entries
                                      if entry["key"] == current_key), "")
            else:
                current_key = getattr(combo, 'Key', '')
                current_value = self._combobox_text(combo)
            return {
                "combobox_id": combobox_id,
                "current_key": current_key,
                "current_value": current_value,
                "entry_count": len(entries),
                "entries": entries,
            }
        except Exception as e:
            return self._error_result(
                {"combobox_id": combobox_id},
                e,
                "Could not read combobox entries",
            )

    @acts_on("fields")
    def set_batch_fields(
        self,
        fields: Dict[str, str],
        *,
        skip_readonly: bool = False,
        validate: bool = False,
        verbose: bool = False,
        validate_partial: bool = False,
    ) -> Dict[str, Any]:
        """
        Set multiple field values at once.

        More efficient than calling set_field repeatedly -- all values are
        set before a single round-trip return.

        Args:
            fields: Dict mapping field_id -> value
            skip_readonly: When True, silently skip fields whose element
                reports ``Changeable == False`` instead of counting them
                as failures.
            validate: When True, press Enter after setting fields and
                include validation feedback (status bar, highlighted
                fields) in the result. Enter is not pressed when no field
                was set, nor when any field failed (unless
                *validate_partial*): Enter would check a half-filled screen.
                ``validation.performed`` is False when Enter was not
                pressed or SAP refused it (then with ``error``).
            verbose: When True, ``results`` lists every field. By default it
                lists only the fields that did NOT succeed: echoing 71 table
                cells back costs ~9k characters and says nothing the counts
                do not.
            validate_partial: With *validate*, press Enter even when some
                fields failed (the behaviour before this option existed).

        Returns:
            Dict with counts, per-field results and optional validation info
        """
        self._require_session()

        results: Dict[str, str] = {}
        skipped = 0
        # A dropdown with a function code runs the screen's logic when it is
        # set, and that may open a popup: a field after it would be written
        # below the popup and lost, and Enter would go to the popup.
        round_trip = False
        opened: Optional[WindowCoveredError] = None
        for field_id, value in fields.items():
            if round_trip and opened is None:
                try:
                    self._check_still_on_top(field_id)
                except WindowCoveredError as e:
                    opened = e
            if opened is not None:
                results[field_id] = (
                    f"error: not set, the popup {opened.window_on_top} "
                    "opened before it"
                )
                continue
            # Reset per field: a failed lookup must not leave the previous
            # field's element behind for the explanation below.
            element = None
            try:
                element = self._find_element(field_id)
                if skip_readonly and not getattr(element, "Changeable", True):
                    results[field_id] = "skipped: read-only"
                    skipped += 1
                    continue
                if self._is_dropdown(element, field_id):
                    round_trip = True
                    if self._choose_combobox_entry(element, value) is None:
                        results[field_id] = (
                            f"error: no dropdown entry '{value}' "
                            "(sap_get_combobox_entries lists them)"
                        )
                        continue
                else:
                    element.text = value
                results[field_id] = "success"
            except Exception as e:
                # Explain a refused write only after it failed: the success
                # path stays free of extra COM calls.
                refusal = None
                if (element is not None
                        and not self._COMBOBOX_ID_RE.search(field_id)):
                    refusal = self._write_refusal(element, field_id, value)
                if refusal is not None:
                    results[field_id] = "error: " + refusal["error"]
                else:
                    results[field_id] = (
                        "error: "
                        + self._sanitize_error_message(e, "Could not set field")
                    )

        if round_trip and opened is None and fields:
            try:
                self._check_still_on_top(next(iter(fields)))
            except WindowCoveredError as e:
                opened = e

        succeeded = sum(1 for v in results.values() if v == "success")
        failed = len(fields) - succeeded - skipped
        result: Dict[str, Any] = {
            "total": len(fields),
            "succeeded": succeeded,
            "failed": failed,
            "skipped": skipped,
            "results": results if verbose else {
                fid: status for fid, status in results.items()
                if status != "success"
            },
        }

        if opened is not None:
            result["error"] = str(opened)
            result["error_code"] = "window_covered"
            result["window_on_top"] = opened.window_on_top
            if validate:
                result["validation"] = {
                    "performed": False,
                    "reason": f"the popup {opened.window_on_top} opened; "
                              "Enter not pressed",
                }
        elif validate:
            succeeded_ids = [
                fid for fid, status in results.items() if status == "success"
            ]
            result["validation"] = self._validate_batch(
                succeeded_ids, succeeded,
                failed=0 if validate_partial else failed,
            )

        return result

    def _validate_batch(
        self,
        succeeded_ids: List[str],
        succeeded: int,
        failed: int = 0,
    ) -> Dict[str, Any]:
        """Press Enter and gather validation feedback for a batch-set operation.

        *failed* > 0 skips Enter. A refused Enter (send_vkey's ``error``,
        or a COM failure that returns no screen) is reported as not
        performed, with the error, instead of as a clean validation.
        """
        if succeeded == 0:
            return {"performed": False, "reason": "no fields were set"}
        if failed > 0:
            return {
                "performed": False,
                "reason": f"{failed} field(s) were not set; Enter not pressed",
            }

        enter_result = self.press_enter()
        if enter_result.get("error") or "screen" not in enter_result:
            refused: Dict[str, Any] = {
                "performed": False,
                "error": enter_result.get("error")
                or "Enter returned no screen",
            }
            for key in ("error_code", "available_keys"):
                if key in enter_result:
                    refused[key] = enter_result[key]
            if "screen" in enter_result:
                refused["screen"] = enter_result["screen"]
            return refused
        screen_info = enter_result.get("screen", {})

        # Check highlighted fields only among those actually set successfully
        highlighted: List[str] = []
        for field_id in succeeded_ids:
            try:
                element = self._find_element(field_id)
                if getattr(element, "Highlighted", False):
                    highlighted.append(field_id)
            except Exception:
                pass

        validation: Dict[str, Any] = {
            "performed": True,
            "message": screen_info.get("message"),
            "message_type": screen_info.get("message_type", ""),
            "screen": screen_info,
        }
        if highlighted:
            validation["highlighted_fields"] = highlighted
        return validation

    def read_textedit(self, textedit_id: str, max_lines: int = 0,
                      start_line: int = 1) -> Dict[str, Any]:
        """
        Read a multiline text editor (GuiTextedit) or the ABAP editor.

        Args:
            textedit_id: SAP GUI textedit ID
            max_lines: Maximum lines to return (0 = all lines, in the ABAP
                editor _SOURCE_LINES)
            start_line: First line to return, counted from 1

        Returns:
            Dict with the text and the line count. ``next_start_line`` when
            lines follow.
        """
        self._require_session()

        try:
            textedit = self._find_element(textedit_id)
            # The ABAP editor has methods of its own, and its lines start at 1.
            source = self._control_kind(textedit, textedit_id) == "AbapEditor"
            total = int(textedit.GetLineCount()) if source else textedit.LineCount
            first = max(start_line, 1)
            if first > max(total, 1):
                return {"textedit_id": textedit_id, "total_lines": total,
                        "error": f"start_line is {first}, the text has {total} line(s)"}
            if source and max_lines <= 0:
                max_lines = self._SOURCE_LINES
            last = min(total, first + max_lines - 1) if max_lines > 0 else total

            lines = []
            for number in range(first, last + 1):
                if source:
                    # A line that cannot be read fails the call: a gap in a
                    # source would look like an empty line.
                    lines.append(str(textedit.GetLineText(number)))
                    continue
                try:
                    lines.append(textedit.GetLineText(number - 1))
                except Exception:
                    lines.append("")

            result: Dict[str, Any] = {
                "textedit_id": textedit_id,
                "line_count": len(lines),
                "text": "\n".join(lines),
            }
            if not source:
                # The ABAP editor says True in display mode, too (seen live).
                result["changeable"] = getattr(textedit, 'Changeable', None)
            if first > 1:
                result["start_line"] = first
            if source or len(lines) < total:
                result["total_lines"] = total
            if last < total:
                result["truncated"] = True
                result["next_start_line"] = last + 1
            return result
        except Exception as e:
            return self._error_result(
                {"textedit_id": textedit_id},
                e,
                "Could not read text editor",
            )

    @acts_on("textedit_id")
    def set_textedit(self, textedit_id: str, text: str) -> Dict[str, Any]:
        """
        Set the content of a multiline text editor (GuiTextedit).

        Attempts to set via the Text property first, then falls back
        to SetUnprotectedTextPart for protected editors.

        Args:
            textedit_id: SAP GUI textedit ID
            text: Text content to set

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            textedit = self._find_element(textedit_id)
            kind = self._control_kind(textedit, textedit_id)
            if kind == "ComboBox":
                return self._select_entry_result({"textedit_id": textedit_id},
                                                 textedit, text)
            if kind == "AbapEditor":
                return {"textedit_id": textedit_id, **_EDITOR_NOT_WRITTEN}
            try:
                textedit.Text = text
            except Exception:
                # Fallback: set only the unprotected part
                textedit.SetUnprotectedTextPart(text)

            return {
                "textedit_id": textedit_id,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"textedit_id": textedit_id},
                e,
                "Could not set text editor",
            )

    @acts_on("element_id")
    def set_focus(self, element_id: str) -> Dict[str, Any]:
        """
        Set focus to any screen element.

        SetFocus() can return without an error and leave the focus where it
        was (SAP Business Client does while another application is the
        active window), so the focus is read back: see _focus_after_set.

        Args:
            element_id: SAP GUI element ID

        Returns:
            Dict with result status. ``focus`` names the element that has
            the focus when that is not the element itself (a child of it, or
            an element whose focus cannot be judged). When the focus is not
            on an input field, checkbox, radio button, dropdown, label, box
            or button after the call, the result is an error with
            ``error_code: focus_not_set``.
        """
        self._require_session()

        try:
            element = self._find_element(element_id)
            element.SetFocus()
            focus = self._require_focus(element)
            result = {"element_id": element_id, "status": "success"}
            if focus:
                result["focus"] = focus
            return result
        except Exception as e:
            return self._error_result(
                {"element_id": element_id},
                e,
                "Could not set focus",
            )
