"""Tests for sap_assert: field/cell/row-count assertions, normalization, no-scroll, and audit."""

from __future__ import annotations

import json
import logging
from types import SimpleNamespace
from unittest.mock import patch

from fastmcp import Client

from mcp_sap_gui import server
from mcp_sap_gui.audit import _mask_secrets
from mcp_sap_gui.sap_controller import SAPGUIController
from tests.fakes import TABLE_ID, FakeTableControl, check, text


class FakeField:
    def __init__(self, value: str, field_type: str = "GuiTextField", **extra):
        self.Type = field_type
        self.Text = value
        self.Name = extra.get("name", "FIELD")
        self.Changeable = extra.get("changeable", False)
        if "selected" in extra:
            self.Selected = extra["selected"]
        if "key" in extra:
            self.Key = extra["key"]


class FakeGrid:
    Type = "GuiGridView"

    def __init__(self, columns: list[str], rows: list[dict[str, str]],
                 first_visible: int = 0, visible_rows: int = 5):
        self.Id = "/app/con[0]/ses[0]/wnd[0]/usr/cntlGRID/shell"
        self._columns = columns
        self._rows = rows
        self.RowCount = len(rows)
        self.ColumnCount = len(columns)
        self.firstVisibleRow = first_visible
        self.VisibleRowCount = visible_rows

    def ColumnOrder(self, idx: int) -> str:  # noqa: N802
        return self._columns[idx]

    def GetCellValue(self, row: int, col: str) -> str:  # noqa: N802
        return self._rows[row][col]


def _make_controller(elements: dict[str, object]) -> SAPGUIController:
    ctrl = SAPGUIController()
    session = SimpleNamespace(
        findById=lambda eid: _lookup(elements, eid),
        ActiveWindow=SimpleNamespace(Name="wnd[0]"),
    )
    ctrl._session = session
    ctrl._connection = SimpleNamespace(Sessions=[session])
    return ctrl


def _lookup(elements: dict[str, object], eid: str) -> object:
    if eid in elements:
        return elements[eid]
    raise RuntimeError(f"(-2147352567, 'The control could not be found by id.', None, None): {eid}")


class TestTextAndLeadingZeros:
    async def test_whitespace_and_case_options(self):
        ctrl = _make_controller({
            "wnd[0]/usr/txtWAERS": FakeField("  EUR  "),
            "wnd[0]/usr/txtMSG": FakeField("Order Created Successfully"),
        })
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": "wnd[0]/usr/txtWAERS", "expected": "EUR"},
                    {"target": "wnd[0]/usr/txtWAERS", "expected": "EUR", "strip": False},
                    {"target": "wnd[0]/usr/txtWAERS", "expected": "eur", "case_sensitive": False},
                    {"target": "wnd[0]/usr/txtWAERS", "expected": "eur", "case_sensitive": True},
                    {"target": "wnd[0]/usr/txtMSG", "expected": "created",
                     "op": "contains", "case_sensitive": False},
                ]})
        data = res.structured_content
        assert data["total"] == 5
        assert data["passed"] == 3
        assert data["failed"] == 2
        assert data["errors"] == 0
        assert [r["passed"] for r in data["results"]] == [True, False, True, False, True]

    async def test_leading_zeros(self):
        ctrl = _make_controller({
            "wnd[0]/usr/ctxtMATNR": FakeField("0000001234"),
            "wnd[0]/usr/ctxtZERO": FakeField("000"),
        })
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": "wnd[0]/usr/ctxtMATNR", "expected": "1234"},
                    {"target": "wnd[0]/usr/ctxtMATNR", "expected": "1234",
                     "strip_leading_zeros": True},
                    {"target": "wnd[0]/usr/ctxtZERO", "expected": "0",
                     "strip_leading_zeros": True},
                ]})
        data = res.structured_content
        assert [r["passed"] for r in data["results"]] == [False, True, True]

    async def test_checkbox_selected_boolean(self):
        ctrl = _make_controller({
            "wnd[0]/usr/chkACTIVE": FakeField("Active", field_type="GuiCheckBox", selected=True),
        })
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": "wnd[0]/usr/chkACTIVE", "expected": True},
                    {"target": "wnd[0]/usr/chkACTIVE", "expected": False},
                ]})
        data = res.structured_content
        assert [r["passed"] for r in data["results"]] == [True, False]


class TestFormattedNumbers:
    async def test_sap_number_formats_and_tolerance(self):
        ctrl = _make_controller({
            "wnd[0]/usr/txtDE": FakeField("1.234,50"),
            "wnd[0]/usr/txtUS": FakeField("1,234.50"),
            "wnd[0]/usr/txtNEG": FakeField("1.234,50-"),
            "wnd[0]/usr/txtSPACE": FakeField("1 234,50"),
            "wnd[0]/usr/txtBAD": FakeField("N/A"),
            "wnd[0]/usr/txtAMBIG": FakeField("1.23"),
        })
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": "wnd[0]/usr/txtDE", "expected": 1234.5,
                     "op": "number", "decimal_separator": ","},
                    {"target": "wnd[0]/usr/txtUS", "expected": "1234.50",
                     "op": "number", "decimal_separator": "."},
                    {"target": "wnd[0]/usr/txtNEG", "expected": -1234.5,
                     "op": "number", "decimal_separator": ","},
                    {"target": "wnd[0]/usr/txtSPACE", "expected": 1234.55,
                     "op": "number", "decimal_separator": ",", "tolerance": 0.1},
                    {"target": "wnd[0]/usr/txtBAD", "expected": 0,
                     "op": "number", "decimal_separator": ","},
                    {"target": "wnd[0]/usr/txtAMBIG", "expected": 123,
                     "op": "number", "decimal_separator": ","},
                    {"target": "wnd[0]/usr/txtDE", "expected": 1234.5, "op": "number"},
                ]})
        data = res.structured_content
        assert data["passed"] == 4
        assert data["failed"] == 0
        assert data["errors"] == 3
        results = data["results"]
        assert [r["passed"] for r in results] == [True, True, True, True, False, False, False]
        assert "error" in results[4]
        assert "error" in results[5]
        assert "decimal_separator" in results[6]["error"]

    def test_non_finite_tolerance_is_rejected(self):
        ctrl = _make_controller({"wnd[0]/usr/txtDE": FakeField("1.234,50")})
        for bad_tol in (float("nan"), float("inf"), float("-inf")):
            res = server._evaluate_assert_check(ctrl, {
                "target": "wnd[0]/usr/txtDE",
                "expected": 1234.5,
                "op": "number",
                "decimal_separator": ",",
                "tolerance": bad_tol,
            })
            assert res["passed"] is False
            assert "finite" in res["error"]


class TestTablesAndNoScrolling:
    async def test_table_control_cells_and_rows_no_scroll(self):
        table = FakeTableControl(
            names=["MATNR", "MENGE", "FLAG"],
            rows=[
                [text("0001"), text("10,00"), check(True)],
                [text("0002"), text("20,00"), check(False)],
                [text("0003"), text("30,00"), check(True)],
                [text("0004"), text("40,00"), check(False)],
            ],
            visible=2,
            position=1,
        )
        ctrl = _make_controller({TABLE_ID: table})
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": {"id": TABLE_ID, "rows": True}, "expected": 4,
                     "op": "number", "decimal_separator": "."},
                    {"target": {"id": TABLE_ID, "column": "MATNR", "row": 1},
                     "expected": "0002"},
                    {"target": {"id": TABLE_ID, "column": "MENGE", "row": 2},
                     "expected": 30, "op": "number", "decimal_separator": ","},
                    # Row 0 is off-screen (position=1, visible=2 -> 1..2): must not scroll!
                    {"target": {"id": TABLE_ID, "column": "MATNR", "row": 0},
                     "expected": "0001"},
                ]})
        assert table.VerticalScrollbar.Position == 1  # never scrolled
        data = res.structured_content
        assert [r["passed"] for r in data["results"]] == [True, True, True, False]
        assert "not visible" in data["results"][3]["error"]

    async def test_alv_grid_cells_and_rows_no_scroll(self):
        grid_id = "wnd[0]/usr/cntlGRID/shell"
        grid = FakeGrid(
            columns=["EBELN", "NETWR"],
            rows=[
                {"EBELN": "4500000001", "NETWR": "1.234,50"},
                {"EBELN": "4500000002", "NETWR": "500,00"},
                {"EBELN": "4500000003", "NETWR": "99,00"},
            ],
            first_visible=0,
            visible_rows=2,
        )
        ctrl = _make_controller({grid_id: grid})
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": {"id": grid_id, "rows": True}, "expected": 3,
                     "op": "number", "decimal_separator": "."},
                    {"target": {"id": grid_id, "column": "NETWR", "row": 0},
                     "expected": 1234.5, "op": "number", "decimal_separator": ","},
                    # Row 2 is off-screen (visible 0..1): error entry, no scroll
                    {"target": {"id": grid_id, "column": "EBELN", "row": 2},
                     "expected": "4500000003"},
                ]})
        assert grid.firstVisibleRow == 0
        data = res.structured_content
        assert [r["passed"] for r in data["results"]] == [True, True, False]
        assert "not visible" in data["results"][2]["error"]

    async def test_unreadable_target_does_not_abort_batch(self):
        ctrl = _make_controller({"wnd[0]/usr/txtOK": FakeField("YES")})
        with patch.object(server, "_ctrl", return_value=ctrl):
            async with Client(server.mcp) as client:
                res = await client.call_tool("sap_assert", {"checks": [
                    {"target": "wnd[0]/usr/txtMISSING", "expected": "X"},
                    {"target": "wnd[0]/usr/txtOK", "expected": "YES"},
                ]})
        data = res.structured_content
        assert data["all_passed"] is False
        assert data["passed"] == 1
        assert data["errors"] == 1
        assert "error" in data["results"][0]
        assert data["results"][1]["passed"] is True


class TestAuditAndMetadata:
    async def test_tool_is_read_only(self):
        tools = {t.name: t for t in await server.mcp.list_tools()}
        tool = tools["sap_assert"]
        assert "read" in tool.tags
        assert tool.annotations.read_only_hint is True
        assert tool.annotations.destructive_hint is False

    def test_mask_secrets_masks_expected_in_checks(self):
        args = {
            "checks": [
                {"target": "wnd[0]/usr/pwdRSYST-BCODE", "expected": "s3cret"},
                {"target": {"id": "wnd[0]/usr/shell", "column": "PASSWORD", "row": 0},
                 "expected": "s3cret2"},
                {"target": "wnd[0]/usr/txtMATNR", "expected": "MAT-001"},
            ],
        }
        masked = _mask_secrets(args)
        assert masked["checks"][0]["expected"] == "***"
        assert masked["checks"][1]["expected"] == "***"
        assert masked["checks"][2]["expected"] == "MAT-001"

    async def test_audit_log_records_passed_without_actual(self, caplog):
        ctrl = _make_controller({
            "wnd[0]/usr/pwdRSYST-BCODE": FakeField("REAL_SECRET"),
            "wnd[0]/usr/txtMATNR": FakeField("MAT-001"),
        })
        with patch.object(server, "_ctrl", return_value=ctrl), \
                caplog.at_level(logging.INFO, "mcp_sap_gui.audit"):
            async with Client(server.mcp) as client:
                await client.call_tool("sap_assert", {"checks": [
                    {"target": "wnd[0]/usr/pwdRSYST-BCODE", "expected": "guess"},
                    {"target": "wnd[0]/usr/txtMATNR", "expected": "MAT-001"},
                ]})
        lines = [json.loads(r.message) for r in caplog.records if '"tool_call"' in r.message]
        assert len(lines) == 1
        entry = lines[0]
        assert entry["tool"] == "sap_assert"
        assert entry["passed"] == [False, True]
        assert "REAL_SECRET" not in caplog.text
        assert "guess" not in caplog.text
        assert "actual" not in entry
