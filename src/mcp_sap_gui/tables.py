"""
Tables Mixin - ALV grid and GuiTableControl operations.

Provides table reading, row selection, cell operations, and toolbar
interaction for both ALV grids (GuiGridView) and classic table controls
(GuiTableControl).
"""

import logging
import re
from typing import Any, Dict, List, Optional

from .controller import acts_on
from .models import _TOOLBAR_BUTTON_TYPES, VKey

logger = logging.getLogger(__name__)

# A cell selection in Free mode can be a large rectangle: list this many.
_MAX_SELECTED_CELLS = 100

# What SAP GUI takes without an error and without doing it.
CELL_CLOSED = {
    "error": "This cell does not take input. Nothing was written.",
    "error_code": "cell_not_changeable"}
BUTTON_OFF = {
    "error": "This button is not active now. Nothing was pressed.",
    "error_code": "button_not_active"}
ROW_FIXED = {
    "error": ("This row cannot be selected: SAP has no marker for it. A button of "
              "a table without row markers acts on the row with the cursor."),
    "error_code": "row_not_selectable"}

COLUMNS_FIXED = {
    "error": ("The columns of this table cannot be selected all at once: it takes "
              "one column at most. Nothing was changed."),
    "error_code": "columns_not_selectable"}

# ALV cells that raised on GetCellValue: list this many, then only count.
_MAX_UNREADABLE_CELLS = 20


def _label(value: Any) -> str:
    """A column title or tooltip without its padding: SAP GUI pads them to
    the field length (live: "CARRID" plus 114 spaces on an SE16 grid)."""
    return str(value).strip()


def _unknown_columns(col_filter: List[str], available: List[str]) -> List[str]:
    """The requested column names the table does not have, in request order."""
    known = set(available)
    return [name for name in col_filter if name not in known]


def _unknown_warning(unknown: List[str]) -> str:
    return (f"Not in this table, left out: {', '.join(unknown)} "
            "(see unknown_columns).")


def _no_known_columns(table_id: str, table_type: str, unknown: List[str],
                      available: List[str]) -> Dict[str, Any]:
    """A read that names only columns the table does not have.

    Returned instead of rows: before, the names were dropped without a word
    and every row came back holding only its index, which reads like a
    successful read of empty columns.
    """
    shown = ", ".join(available[:30]) + (", ..." if len(available) > 30 else "")
    return {
        "table_id": table_id,
        "table_type": table_type,
        "unknown_columns": unknown,
        "available_columns": available,
        "error": (
            f"None of the requested columns is in this table: "
            f"{', '.join(unknown)}. Column names are technical names, as "
            f"columns_only=true lists them: {shown}"
        ),
    }


def _is_blank_cell(value: Any) -> bool:
    """True for a table-control cell with nothing in it.

    An unchecked checkbox reads False and counts as blank. Padding rows in
    display / change mode have no cells at all, but the blank lines of SM30
    New Entries do, unchecked checkboxes included (seen live, V_TTZZ): with
    False as data every blank line read as an entry. A whitespace-only value
    counts too: the empty entry of a dropdown reads as its key, a single
    space (see _apply_combobox_selection).
    """
    if value is None or value is False:
        return True
    return isinstance(value, str) and not value.strip()


class TablesMixin:
    """Mixin for table/grid operations on SAP GUI screens."""

    # =========================================================================
    # Table/Grid Operations
    # =========================================================================

    # ---- GuiTableControl helpers ----

    def _get_table_control_columns(self, table, with_cell_ids: bool = False) -> list:
        """Get column metadata from a GuiTableControl's Columns collection.

        Each column entry has: index, name, title, tooltip. With
        *with_cell_ids* (schema discovery) it also carries ``cell_type`` and a
        ``cell_id`` template such as ``wnd[0]/usr/tblX/ctxtV-FIELD[0,{row}]``,
        where ``{row}`` is the zero-based VISIBLE row. That is what a caller
        needs to fill cells with set_batch_fields, without guessing the
        txt/ctxt/cmb prefix or dumping every cell through discovery.

        Note: The SAP GUI Scripting API docs state that GuiTableColumn members
        in the Columns collection "do not support properties like id or name".
        Column names are therefore extracted from the first row's cell Name
        property. A table without rows (an empty view in display mode) has no
        cells, so the title is the only name available; such columns are
        flagged ``name_is_title``.
        """
        columns = []
        col_count = table.Columns.Count

        # Get column names from first row's cells (safer than col.Name
        # which is documented as unsupported on GuiTableColumn)
        cell_names = []
        cell_details = []
        for i in range(col_count):
            name = None
            details = {}
            try:
                cell = table.GetCell(0, i)
                name = getattr(cell, 'Name', None)
                if with_cell_ids:
                    cell_id = self._normalize_element_id(cell.Id)
                    details = {
                        "cell_type": cell.Type,
                        "cell_id": re.sub(r",\d+\]$", ",{row}]", cell_id),
                    }
            except Exception:
                pass
            cell_names.append(name)
            cell_details.append(details)

        # Get column titles and tooltips from the Columns collection
        for i in range(col_count):
            info = {"index": i}
            try:
                col = table.Columns(i)
                try:
                    info["title"] = _label(col.Title)
                except Exception:
                    info["title"] = ""
                try:
                    info["tooltip"] = _label(col.Tooltip)
                except Exception:
                    info["tooltip"] = ""
            except Exception:
                info["title"] = ""
                info["tooltip"] = ""

            if cell_names[i]:
                info["name"] = cell_names[i]
                info.update(cell_details[i])
            else:
                info["name"] = info.get("title") or f"col_{i}"
                info["name_is_title"] = True
            columns.append(info)
        return columns

    _TABLE_CELL_RE = re.compile(r"\[(\d+),(\d+)\]$")

    def _table_control_values(self, table_id: str) -> Optional[Dict[tuple, Any]]:
        """{(visible_row, column): value} of a table control's cells in ONE
        GetObjectTree call, or None (SAP GUI before 7.70 PL3).

        A cell's ID ends in [column,visible_row], the indexes GetCell takes;
        values follow _read_cell_value. Reading cell by cell costs about
        three COM calls each instead. A checkbox is still read over COM: the
        tree must not carry Selected (_OBJECT_TREE_UNSAFE_PROPS).
        """
        tree = self._object_tree(
            self._validate_element_id(table_id),
            ["Id", "Type", "Text", "Key"],
            site="table",
        )
        if tree is None:
            return None
        values: Dict[tuple, Any] = {}
        for node in tree.get("children") or []:
            props = node.get("properties") or {}
            match = self._TABLE_CELL_RE.search(props.get("Id", ""))
            if not match:
                continue
            cell_type = props.get("Type", "")
            if cell_type == "GuiCheckBox":
                try:
                    value = self._read_cell_value(
                        self._session.findById(self._normalize_element_id(props["Id"]))
                    )
                except Exception:
                    value = None  # as _read_cell_value gives for an unreadable cell
            elif cell_type == "GuiComboBox":
                value = props.get("Key", "")
            else:
                value = props.get("Text", "")
            values[(int(match.group(2)), int(match.group(1)))] = value
        return values

    def _read_cell_value(self, cell):
        """Read a cell value, handling different element types."""
        try:
            cell_type = getattr(cell, 'Type', '')
            if cell_type == "GuiCheckBox":
                return bool(cell.Selected)
            elif cell_type == "GuiComboBox":
                return getattr(cell, 'Key', cell.Text)
            else:
                return cell.Text
        except Exception:
            return None

    def _scroll_table_control_to_row(self, table, abs_row: int, *,
                                     need_visible: bool = True) -> tuple:
        """Scroll a GuiTableControl so *abs_row* is visible.

        Returns a ``(table, visible_row_offset)`` tuple.  Pass the offset
        to ``GetCell()`` — it uses visible-row indexing (0 = first visible
        row) — and use the returned *table* for all further access: when a
        scroll was needed, it is a freshly re-acquired COM reference.
        Changing ``VerticalScrollbar.Position`` triggers a server
        round-trip that re-renders the control and invalidates existing
        references into it.

        The offset counts from the row SAP actually put at the top, which
        the application may choose differently: live, SE16's multiple
        selection showed row 7 on top after a scroll to 9, and an offset
        from the requested position wrote into the wrong row.  With
        *need_visible*, a row that is still not visible raises ValueError,
        so a caller never sets or focuses another row's cell.
        """
        visible = table.VisibleRowCount
        scrollbar = table.VerticalScrollbar
        current_top = scrollbar.Position

        if current_top <= abs_row < current_top + visible:
            return table, abs_row - current_top  # already visible

        full_id = table.Id  # capture before the reference goes stale
        new_pos = max(scrollbar.Minimum, min(abs_row, scrollbar.Maximum))
        scrollbar.Position = new_pos
        table = self._session.findById(full_id)
        # The scroll ran the screen's logic, which may open a popup: the
        # rest of the call would go to it.
        self._check_still_on_top(full_id)
        top = table.VerticalScrollbar.Position
        visible = table.VisibleRowCount
        if need_visible and not top <= abs_row < top + visible:
            raise ValueError(
                f"Row {abs_row} is not visible after scrolling: the table "
                f"shows rows {top} to {top + visible - 1}. Nothing was changed."
            )
        return table, abs_row - top

    def _resolve_table_control_column(self, table, column) -> int:
        """Resolve a column name/index to a numeric column index for GuiTableControl."""
        if isinstance(column, int):
            return column
        if isinstance(column, str) and column.isdigit():
            return int(column)

        # Search by cell Name (from first row) and column Title
        for i in range(table.Columns.Count):
            # Try cell Name first
            try:
                cell = table.GetCell(0, i)
                if getattr(cell, 'Name', None) == column:
                    return i
            except Exception:
                pass
            # Try column Title
            try:
                col = table.Columns(i)
                if col.Title == column:
                    return i
            except Exception:
                pass

        raise ValueError(f"Column '{column}' not found in table")

    # ---- Table reading ----

    def read_table(self, table_id: str, max_rows: int = 100,
                   columns: str = "", columns_only: bool = False,
                   start_row: Optional[int] = None) -> Dict[str, Any]:
        """
        Read data from an ALV grid or table control.

        Automatically detects GuiGridView (ALV) vs GuiTableControl and
        uses the appropriate API for each.

        Args:
            table_id: SAP GUI table/grid ID
            max_rows: Maximum rows to read (default 100)
            columns: Comma-separated column names to include (empty = all).
                Reduces response size when only a few columns are needed.
            columns_only: If True, return only column metadata with empty
                data (schema discovery mode — very small response).
            start_row: Row index to start reading from. For ALV: skips
                the first N rows (None = 0). For TableControl: scrolls to
                that row first, 0 included; None reads from the current
                scroll position (e.g. after "Position..."). The result's
                ``first_visible_row`` is where the read really started, and
                ``next_start_row`` / ``has_more`` say how to read on.

        Returns:
            Dict with table data and metadata
        """
        self._require_session()

        col_filter = []
        if columns:
            col_filter = [c.strip() for c in columns.split(",") if c.strip()]

        try:
            table = self._find_element(table_id)
            if getattr(table, 'Type', '') == "GuiTableControl":
                return self._read_table_control(
                    table, table_id, max_rows, col_filter, columns_only, start_row,
                )
            return self._read_alv_grid(
                table, table_id, max_rows, col_filter, columns_only,
                start_row or 0,
            )
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not read table",
            )

    def _read_alv_rows(self, grid, columns, start_row, end_row):
        """Read ALV rows in [start_row, end_row), scrolling so every row renders.

        GuiGridView.GetCellValue(row, col) only returns a real value when ``row``
        is inside the grid's currently rendered scroll window; for off-screen rows
        it returns a placeholder (the internal row handle, e.g. "0000000062").
        We advance ``firstVisibleRow`` one visible-window at a time so each row is
        rendered before we read it. Without this, an ALV read past the first
        screenful silently drops or corrupts every off-screen row.

        Returns ``(rows, unread_from, failed)``: unread_from is the first row
        not read because the grid would not scroll to it, else None (read-only
        scripting sets no property, so there only the rows on screen read);
        failed lists the cells whose GetCellValue raised, as {row, column}.
        Such a cell reads None in its row, unlike an empty cell ("").
        """
        try:
            visible = int(grid.VisibleRowCount)
        except Exception:
            visible = 0
        if visible < 1:
            visible = 1

        data = []
        failed: List[Dict[str, Any]] = []
        row = start_row
        while row < end_row:
            try:
                grid.firstVisibleRow = row
                window_end = min(row + visible, end_row)
            except Exception:
                # Rows outside the rendered window would read as row handles.
                try:
                    shown = int(grid.firstVisibleRow)
                except Exception:
                    return data, row, failed
                if not shown <= row < shown + visible:
                    return data, row, failed
                window_end = min(shown + visible, end_row)
            for r in range(row, window_end):
                row_data = {}
                for col in columns:
                    try:
                        row_data[col] = grid.GetCellValue(r, col)
                    except Exception:
                        row_data[col] = None
                        failed.append({"row": r, "column": col})
                row_data["_absolute_row_index"] = r
                data.append(row_data)
            row = window_end
        return data, None, failed

    def _read_alv_grid(self, grid, table_id: str, max_rows: int,
                       col_filter: List[str] = None,
                       columns_only: bool = False,
                       start_row: int = 0) -> Dict[str, Any]:
        """Read data from an ALV grid (GuiGridView)."""
        all_columns = []
        for i in range(grid.ColumnCount):
            all_columns.append(grid.ColumnOrder(i))
        unknown = _unknown_columns(col_filter or [], all_columns)
        if col_filter and len(unknown) == len(col_filter):
            return _no_known_columns(table_id, "GuiGridView", unknown, all_columns)

        all_column_info = []
        for col in all_columns:
            info = {"name": col}
            try:
                info["tooltip"] = _label(grid.GetColumnTooltip(col))
            except Exception:
                info["tooltip"] = ""
            try:
                info["title"] = _label(grid.GetDisplayedColumnTitle(col)) or col
            except Exception:
                info["title"] = col
            all_column_info.append(info)

        # Apply column filter
        if col_filter:
            col_set = set(col_filter)
            columns = [c for c in all_columns if c in col_set]
            column_info = [ci for ci in all_column_info if ci["name"] in col_set]
        else:
            columns = all_columns
            column_info = all_column_info

        data = []
        unread_from = None
        failed: List[Dict[str, Any]] = []
        start_row = max(0, start_row)
        if not columns_only:
            end_row = min(start_row + max_rows, grid.RowCount)
            data, unread_from, failed = self._read_alv_rows(
                grid, columns, start_row, end_row)

        result = {
            "table_id": table_id,
            "table_type": "GuiGridView",
            "total_rows": grid.RowCount,
            "start_row": start_row,
            "rows_returned": len(data),
            "columns": columns,
            "column_info": column_info,
            "data": data,
        }
        try:
            title = str(grid.Title).strip()
        except Exception:
            title = ""
        if title:
            # Which list this is: two grids of /SCWM/MON differ only here.
            result["title"] = title
        result.update(self._alv_selection(grid))
        if columns_only:
            result["columns_only"] = True
        warnings = []
        totals_lines, collapsed = self._alv_totals_lines(grid, data)
        if totals_lines:
            result["totals_lines"] = totals_lines
        if collapsed:
            warnings.append(
                f"{collapsed} subtotal line(s) in this read are collapsed "
                "(_collapsed): their records are not in the grid until the "
                "group is expanded."
            )
        if unknown:
            result["unknown_columns"] = unknown
            warnings.append(_unknown_warning(unknown))
        if failed:
            result["unreadable_cells"] = failed[:_MAX_UNREADABLE_CELLS]
            result["unreadable_cell_count"] = len(failed)
            warnings.append(
                f"{len(failed)} cell(s) could not be read and are null in "
                "their rows (an empty cell reads \"\"): see unreadable_cells."
            )
        if warnings:
            result["warning"] = " ".join(warnings)
        if unread_from is not None:
            result["unread_from_row"] = unread_from
            result["note"] = (
                f"Rows from {unread_from} on were not read: the grid would not "
                "scroll to them (read-only scripting allows no scrolling), and "
                "off-screen rows read as row handles, not values. Only the "
                "rows on screen can be read here."
            )
        return result

    @staticmethod
    def _alv_totals_lines(grid, data: List[Dict[str, Any]]):
        """Mark the totals lines among the rows read.

        A totals line (a total or a subtotal of the ALV layout) counts as a
        row but is a sum, not a record. Returns ``(info, collapsed)``: info
        is None when the grid has no totals line, else ``highest_level`` and
        ``above_entries``; collapsed counts the marked rows whose group is
        closed. Each totals line in *data* gets ``_total_level`` and, when
        its group is closed, ``_collapsed``.

        Whether a grid has totals lines depends on its layout, so a read
        asks two rows first: every record lies between the grid's first row
        and its last, and its group's sums stand below it or, with "totals
        lines above the entries", above it. One of the two rows is therefore
        a totals line, or the grid has none. GetRowTotalLevel is 0 on a
        record, 1 on the innermost subtotal and highest on the overall
        total, and it also answers for rows that are not on screen.

        Seen live: BCALV_GRID_DEMO with a total and two subtotal levels
        (levels 1, 2 and 3; 40 rows for 30 records; a closed group drops its
        records and inner subtotals from the grid) and the counter row of
        /SCWM/MON (level 1).
        """
        def level(row: int) -> int:
            try:
                value = grid.GetRowTotalLevel(row)
            except Exception:
                return 0
            # SAP GUI answers with a number; anything else is no totals line.
            return value if type(value) is int else 0

        try:
            row_count = int(grid.RowCount)
        except Exception:
            return None, 0
        if row_count < 1:
            return None, 0
        first = level(0)
        last = level(row_count - 1) if row_count > 1 else first
        if first < 1 and last < 1:
            return None, 0

        known = {0: first, row_count - 1: last}
        collapsed = 0
        for row in data:
            index = row.get("_absolute_row_index")
            if index is None:
                continue
            row_level = known[index] if index in known else level(index)
            if row_level < 1:
                continue
            row["_total_level"] = row_level
            try:
                expanded = bool(grid.IsTotalRowExpanded(index))
            except Exception:
                expanded = True
            if not expanded:
                row["_collapsed"] = True
                collapsed += 1
        # With every group closed both ends are totals lines: the overall
        # total, the higher level, is on the side the totals stand on.
        info = {"highest_level": max(first, last), "above_entries": first > last}
        return info, collapsed

    @staticmethod
    def _alv_selection(grid) -> Dict[str, Any]:
        """The grid's selection, only the parts that are set.

        Toolbar and menu functions act on the selected rows, so this is
        what they would act on. selected_rows stays in SAP's own form
        ("1,2,4-8,10"): selecting every row of a large grid would otherwise
        list them all.
        """
        selection: Dict[str, Any] = {}
        try:
            rows = str(grid.SelectedRows).strip()
        except Exception:
            rows = ""
        if rows:
            selection["selected_rows"] = rows
            count = 0
            for part in rows.split(","):
                low, _, high = part.strip().partition("-")
                try:
                    count += int(high or low) - int(low) + 1
                except ValueError:
                    count = None
                    break
            if count is not None:
                selection["selected_row_count"] = count
        try:
            cells = grid.SelectedCells
            cell_list = []
            for i in range(min(cells.Count, _MAX_SELECTED_CELLS)):
                row, _, column = str(cells(i)).partition(",")
                cell_list.append({"row": int(row), "column": column})
            if cell_list:
                selection["selected_cells"] = cell_list
                if cells.Count > len(cell_list):
                    selection["selected_cell_count"] = cells.Count
        except Exception:
            pass
        try:
            columns = grid.SelectedColumns
            column_list = [str(columns(i)) for i in range(columns.Count)]
            if column_list:
                selection["selected_columns"] = column_list
        except Exception:
            pass
        return selection

    @staticmethod
    def _start_row_note(start_row: Optional[int], top: int, visible_rows: int,
                        scroll_maximum: Optional[int],
                        scroll_error: Optional[str]) -> Optional[str]:
        """Why a table-control read could not start at the requested row.

        *top* is the row SAP shows first. A requested row anywhere on the
        screen is where the read starts, so it needs no note.
        """
        if start_row is None or top <= start_row < top + visible_rows:
            return None
        if start_row < top:
            if scroll_error is not None:
                return (
                    f"start_row {start_row} was not reached: the scroll failed "
                    f"({scroll_error}), so the rows are read from row {top}. "
                    "Read-only scripting allows no scrolling."
                )
            return (
                f"start_row {start_row} was not reached: the table scrolled "
                f"to row {top}, so the rows are read from there."
            )
        shown = (f"rows {top} to {top + visible_rows - 1}" if visible_rows > 0
                 else "no rows")
        if scroll_error is not None:
            return (
                f"start_row {start_row} was not reached: the scroll failed "
                f"({scroll_error}). The table shows {shown}, so no rows are "
                "returned. Read-only scripting allows no scrolling."
            )
        if scroll_maximum is not None and top >= scroll_maximum:
            return (
                f"start_row {start_row} is past the end of the table: it "
                f"shows {shown} when scrolled to the end. No rows are returned."
            )
        return (
            f"start_row {start_row} is not on the screen after scrolling: "
            f"the table shows {shown}. No rows are returned."
        )

    def _read_table_control(self, table, table_id: str, max_rows: int,
                            col_filter: List[str] = None,
                            columns_only: bool = False,
                            start_row: Optional[int] = None) -> Dict[str, Any]:
        """Read visible rows from a GuiTableControl.

        Reads from the current scroll position without changing it (unless
        start_row is given, 0 included).  This preserves the user's
        navigated position (e.g. after "Position..." in SPRO/SM30) and
        avoids crashing SAP GUI's COM server -- programmatic
        scrollbar.Position changes can destabilize certain table views.

        The read is capped at VisibleRowCount.  GuiTableControl.RowCount often
        includes padding rows (empty rows that fill the visible area beyond
        the actual data), so reading stops early when an all-empty row is
        encountered.  Its absolute index is returned as ``empty_rows_from``:
        the data ends there, whatever RowCount says (SM30: 51 vs 14 entries).

        Paging: the rows start at ``start_row`` wherever SAP put that row
        on the screen. The scrollbar stops at its maximum and the
        application may put another row on top, so ``first_visible_row``
        (the row on top) can be above ``start_row``; counting from the top
        would repeat rows of the previous page, and with max_rows below
        VisibleRowCount never reach the last rows. ``next_start_row`` is
        the start_row of the next page and ``has_more`` whether one may
        exist; a page with ``has_more`` always moves ``next_start_row``
        past the requested row. One read returns at most VisibleRowCount
        rows, so ``start_row += max_rows`` skips rows. ``start_row_note``
        explains a read that could not start at the requested row.

        One blank row at the very bottom of the screen proves nothing while
        the table can still scroll down: it may be a blank line between
        entries. The page then ends before it with ``has_more`` and no
        ``empty_rows_from``, and the next page, which sees what follows,
        decides. Two or more blank rows down to the bottom still count as
        the end of the data.
        """
        all_columns_info = self._get_table_control_columns(
            table, with_cell_ids=columns_only,
        )
        all_column_names = [c["name"] for c in all_columns_info]
        all_col_count = len(all_columns_info)
        unknown = _unknown_columns(col_filter or [], all_column_names)
        if col_filter and len(unknown) == len(col_filter):
            result = _no_known_columns(
                table_id, "GuiTableControl", unknown, all_column_names)
            if any(c.get("name_is_title") for c in all_columns_info):
                result["note"] = (
                    "The table has no rows, so its columns are named by their "
                    "titles until a row exists (e.g. after New Entries)."
                )
            return result

        # Build column filter index mapping
        if col_filter:
            col_set = set(col_filter)
            filtered_col_indices = [
                i for i, name in enumerate(all_column_names) if name in col_set
            ]
            column_names = [all_column_names[i] for i in filtered_col_indices]
            columns_info = [all_columns_info[i] for i in filtered_col_indices]
        else:
            filtered_col_indices = list(range(all_col_count))
            column_names = all_column_names
            columns_info = all_columns_info

        total_rows = table.RowCount
        visible_rows = table.VisibleRowCount

        data = []
        empty_rows_from = None
        unreadable_rows: List[int] = []
        scroll_maximum = None
        scroll_error = None
        rows_to_read = 0
        offset = 0  # of the first row read, counted from the row on top
        undecided = False  # one blank row at the bottom, rows below unseen
        can_scroll_down = False
        start_row_note = None
        if total_rows > 0 and all_col_count > 0:
            scrollbar = table.VerticalScrollbar
            try:
                scroll_maximum = int(scrollbar.Maximum)
            except Exception:
                scroll_maximum = None

            # Scroll to start_row if one was given: 0 means the first row,
            # not "wherever the table is" (that is start_row=None).
            if start_row is not None:
                new_pos = max(scrollbar.Minimum, min(start_row, scrollbar.Maximum))
                if new_pos != scrollbar.Position:
                    # A scroll is a round trip: below a popup it goes to the
                    # popup (live: it closed SAP's Status popup and did not
                    # scroll). Reading in place stays allowed.
                    refusal = self.covered_refusal([table_id], {"table_id": table_id})
                    if refusal is not None:
                        return refusal
                    full_id = table.Id  # capture before the reference goes stale
                    try:
                        scrollbar.Position = new_pos
                        # The scroll round-trip re-renders the control and
                        # invalidates existing references — re-acquire.
                        table = self._session.findById(full_id)
                        scrollbar = table.VerticalScrollbar
                    except Exception as e:
                        # Best-effort scroll; reported in start_row_note.
                        scroll_error = self._sanitize_error_message(
                            e, "Could not scroll the table control",
                        )
            start_position = scrollbar.Position
            # The read starts at the requested row, wherever SAP put it on
            # the screen: the scrollbar stops at its maximum, and the
            # application may put another row on top.
            if start_row is not None and start_row > start_position:
                offset = start_row - start_position
            start_row_note = self._start_row_note(
                start_row, start_position, visible_rows, scroll_maximum,
                scroll_error,
            )
            # By position only. After a failed scroll (read-only scripting)
            # the next page returns no rows and its note says why; has_more
            # false here would read as "the table ends".
            can_scroll_down = (
                scroll_maximum is None or start_position < scroll_maximum
            )

            if not columns_only:
                values = self._table_control_values(table_id)

                def cell_value(row, col):
                    if values is not None:
                        return values.get((row, col))
                    try:
                        return self._read_cell_value(table.GetCell(row, col))
                    except Exception:
                        return None

                def blank_row(vis_idx):
                    return all(_is_blank_cell(cell_value(vis_idx, ci))
                               for ci in range(all_col_count))

                rows_to_read = max(0, min(visible_rows - offset, max_rows))
                for vis_idx in range(offset, offset + rows_to_read):
                    # Padding detection must check ALL columns, not just
                    # filtered ones — a row may have data in unfiltered
                    # columns while filtered columns are blank.
                    all_empty = True
                    if col_filter:
                        for ci in range(all_col_count):
                            if not _is_blank_cell(cell_value(vis_idx, ci)):
                                all_empty = False
                                break
                    row_data = {}
                    for col_idx in filtered_col_indices:
                        value = cell_value(vis_idx, col_idx)
                        col_name = all_column_names[col_idx]
                        row_data[col_name] = value
                        if not col_filter and not _is_blank_cell(value):
                            all_empty = False
                    if all_empty:
                        # The data ends at the first empty row, unless a row
                        # further down the page has data. A padding row has
                        # no cells, so it reads like a row whose cells all
                        # failed: only what follows tells the two apart.
                        if all(blank_row(r) for r in range(vis_idx + 1, visible_rows)):
                            if (vis_idx == visible_rows - 1 and data
                                    and can_scroll_down):
                                # The last row on the screen: nothing below
                                # it was seen. The next page starts here and
                                # decides. With no row returned yet the page
                                # would not move on, so it decides itself.
                                undecided = True
                            else:
                                # A read that starts below the top row can
                                # start inside the empty rows: the data ends
                                # where they begin on the screen.
                                first_blank = vis_idx
                                while first_blank > 0 and blank_row(first_blank - 1):
                                    first_blank -= 1
                                empty_rows_from = start_position + first_blank
                            break
                        if all(cell_value(vis_idx, ci) is None
                               for ci in range(all_col_count)):
                            unreadable_rows.append(start_position + vis_idx)
                        # else a blank line between entries: kept as a row.
                    row_data["_absolute_row_index"] = start_position + vis_idx
                    data.append(row_data)
        else:
            start_position = 0

        result = {
            "table_id": table_id,
            "table_type": "GuiTableControl",
            "table_field_name": getattr(table, 'TableFieldName', ''),
            "total_rows": total_rows,
            "first_visible_row": start_position,
            "visible_rows": visible_rows,
            "rows_returned": len(data),
            "columns": column_names,
            "column_info": columns_info,
            "data": data,
        }
        if start_row is not None:
            result["start_row"] = start_row
        if empty_rows_from is not None:
            result["empty_rows_from"] = empty_rows_from
        warnings = []
        if unknown:
            result["unknown_columns"] = unknown
            warnings.append(_unknown_warning(unknown))
        if unreadable_rows:
            result["unreadable_rows"] = unreadable_rows
            warnings.append(
                "No cell of row(s) " + ", ".join(map(str, unreadable_rows))
                + " could be read, though rows below have data: they are "
                "returned with null values. Read again, or check the screen."
            )
        if warnings:
            result["warning"] = " ".join(warnings)
        if columns_only:
            result["columns_only"] = True
        else:
            result["next_start_row"] = start_position + offset + len(data)
            # Not derived from total_rows: RowCount counts padding rows.
            # More rows follow on the screen (max_rows cut the page), or the
            # table can scroll further down.
            result["has_more"] = bool(
                undecided
                or (
                    rows_to_read > 0
                    and empty_rows_from is None
                    and len(data) == rows_to_read
                    and (offset + rows_to_read < visible_rows or can_scroll_down)
                )
            )
        if start_row_note:
            result["start_row_note"] = start_row_note
        if any(c.get("name_is_title") for c in columns_info):
            result["note"] = (
                "The table has no rows, so technical column names are not "
                "available yet: the names shown are column TITLES. Read the "
                "schema again once a row exists (e.g. after New Entries)."
            )
        return result

    def get_alv_toolbar(self, grid_id: str) -> Dict[str, Any]:
        """
        Get all toolbar buttons from an ALV grid.

        Args:
            grid_id: SAP GUI grid ID

        Returns:
            Dict with list of toolbar buttons (id, text, type)
        """
        self._require_session()

        try:
            grid = self._find_element(grid_id)
            button_count = grid.ToolbarButtonCount

            buttons = []
            for i in range(button_count):
                btn_id = grid.GetToolbarButtonId(i)
                btn_text = grid.GetToolbarButtonText(i)
                btn_type = grid.GetToolbarButtonType(i)

                btn_info = {
                    "index": i,
                    "id": btn_id,
                    "text": btn_text,
                    "type": _TOOLBAR_BUTTON_TYPES.get(btn_type, str(btn_type)),
                }

                # Add tooltip if available
                try:
                    btn_info["tooltip"] = grid.GetToolbarButtonTooltip(i)
                except Exception:
                    btn_info["tooltip"] = ""

                # Add enabled state if available
                try:
                    btn_info["enabled"] = bool(grid.GetToolbarButtonEnabled(i))
                except Exception:
                    btn_info["enabled"] = True

                buttons.append(btn_info)

            # No "open menu" here: CurrentContextMenu keeps the last menu's
            # items after the menu closed (seen live, SAP GUI 8.10), so it
            # cannot tell whether one is open now.
            return {
                "grid_id": grid_id,
                "button_count": button_count,
                "buttons": buttons,
            }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id},
                e,
                "Could not read ALV toolbar",
            )

    @acts_on("grid_id")
    def press_alv_toolbar_button(self, grid_id: str, button_id: str) -> Dict[str, Any]:
        """
        Press a toolbar button on an ALV grid.

        The button's type on the toolbar decides: Menu/ButtonAndMenu use
        PressToolbarContextButton, which opens the menu -- use
        select_alv_context_menu_item() to pick an item. Other buttons use
        PressToolbarButton. Asking the type first matters: on SAP GUI 8.10
        PressToolbarContextButton on a plain button does not fail, it runs
        the button (&FIND opened its popup and was reported as a menu).

        Args:
            grid_id: SAP GUI grid ID
            button_id: Toolbar button ID (from get_alv_toolbar)

        Returns:
            Dict with result status, screen info, and menu items if a menu was opened
        """
        self._require_session()

        try:
            grid = self._find_element(grid_id)

            if self._alv_toolbar_button_off(grid, button_id):
                return {"grid_id": grid_id, "button_id": button_id,
                        "status": "rejected", **BUTTON_OFF}
            btn_type = self._alv_toolbar_button_type(grid, button_id)
            if btn_type in ("Menu", "ButtonAndMenu"):
                grid.PressToolbarContextButton(button_id)
                menu_opened = True
            elif btn_type is not None:
                grid.PressToolbarButton(button_id)
                menu_opened = False
            else:
                # Type unknown (ID not listed on the toolbar): try the menu
                # press first and fall back to a regular press
                menu_opened = False
                try:
                    grid.PressToolbarContextButton(button_id)
                    menu_opened = True
                except Exception:
                    grid.PressToolbarButton(button_id)

            if menu_opened:
                result = {
                    "grid_id": grid_id,
                    "button_id": button_id,
                    "status": "menu_opened",
                    "hint": (
                        "Use select_alv_context_menu_item with an item's "
                        "function_code (select_by='id') to pick it"
                    ),
                }
                items = self._open_context_menu_items(grid)
                if items:
                    result["menu_items"] = items
                result["screen"] = self.get_screen_info()
                return result
            else:
                return {
                    "grid_id": grid_id,
                    "button_id": button_id,
                    "status": "pressed",
                    "screen": self.get_screen_info(),
                }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id, "button_id": button_id},
                e,
                "Could not press ALV toolbar button",
            )

    @staticmethod
    def _alv_toolbar_button_off(grid, button_id: str) -> bool:
        """Whether the toolbar shows the button and it is not active. SAP GUI
        takes a press on it without an error and does nothing (seen live)."""
        try:
            for i in range(grid.ToolbarButtonCount):
                if grid.GetToolbarButtonId(i) == button_id:
                    return grid.GetToolbarButtonEnabled(i) is False
        except Exception:
            pass
        return False

    @staticmethod
    def _alv_toolbar_button_type(grid, button_id: str) -> Optional[str]:
        """Type of the toolbar button with this ID ("Button", "Menu", ...).

        None when the toolbar does not list the ID or cannot be read.
        """
        try:
            for i in range(grid.ToolbarButtonCount):
                if grid.GetToolbarButtonId(i) == button_id:
                    return _TOOLBAR_BUTTON_TYPES.get(grid.GetToolbarButtonType(i))
        except Exception:
            pass
        return None

    def _open_context_menu_items(self, shell, depth: int = 0) -> list:
        """Items of the context menu open on *shell*: text and function code.

        GuiShell.CurrentContextMenu (documented in the 7.60 guide, live on
        8.10) holds the open menu; each item is a GuiContextMenu whose Name
        is the function code. Separators (no text) are left out, submenus
        are nested one level. [] when no menu is open.
        """
        try:
            menu = shell.CurrentContextMenu if depth == 0 else shell
            children = menu.Children
            count = children.Count
        except Exception:
            return []
        items = []
        for i in range(count):
            try:
                child = children(i)
                text = str(child.Text)
                if not text:
                    continue
                item: Dict[str, Any] = {"text": text,
                                        "function_code": str(child.Name)}
                if depth == 0:
                    sub = self._open_context_menu_items(child, depth + 1)
                    if sub:
                        item["items"] = sub
                items.append(item)
            except Exception:
                continue
        return items

    @classmethod
    def _menu_entries(cls, menu, depth: int = 0) -> Dict[str, str]:
        """Every entry of an open context menu, its submenus included: the
        text by function code. {} when no menu is open or it cannot be read."""
        entries: Dict[str, str] = {}
        try:
            for i in range(int(menu.Children.Count)):
                child = menu.Children(i)
                if isinstance(child.Text, str) and child.Text:
                    entries[str(child.Name)] = child.Text
                if depth < 5:
                    entries.update(cls._menu_entries(child, depth + 1))
        except Exception:
            return {} if depth == 0 else entries
        return entries

    @acts_on("grid_id")
    def select_alv_context_menu_item(
        self,
        grid_id: str,
        menu_item_id: str,
        toolbar_button_id: Optional[str] = None,
        select_by: str = "auto",
    ) -> Dict[str, Any]:
        """
        Select an item from an ALV context menu.

        If toolbar_button_id is provided, opens the context menu first and then
        immediately selects the item -- all in a single call to avoid timing issues.

        Args:
            grid_id: SAP GUI grid ID
            menu_item_id: Function code, visible text, or position descriptor
            toolbar_button_id: Optional toolbar button to open the menu first
            select_by: Selection mode:
                - auto: if menu_item_id contains spaces, use text; otherwise try ID first
                - id: function code selection (toolbar or regular context menu API)
                - text: visible text selection
                - position: position descriptor selection

        Returns:
            Dict with result status and screen info
        """
        self._require_session()

        try:
            grid = self._find_element(grid_id)
            select_mode = (select_by or "auto").lower()

            # Open context menu first if toolbar button specified
            if toolbar_button_id:
                if self._alv_toolbar_button_off(grid, toolbar_button_id):
                    return {"grid_id": grid_id, "menu_item_id": menu_item_id,
                            "status": "rejected", **BUTTON_OFF}
                grid.PressToolbarContextButton(toolbar_button_id)

            if select_mode not in {"auto", "id", "text", "position"}:
                raise ValueError(
                    "Invalid select_by value. Use one of: auto, id, text, position"
                )

            def _select_by_id() -> None:
                if toolbar_button_id:
                    grid.SelectToolbarMenuItem(menu_item_id)
                else:
                    try:
                        grid.SelectContextMenuItem(menu_item_id)
                    except Exception:
                        # If menu origin is unknown, try toolbar API as fallback.
                        grid.SelectToolbarMenuItem(menu_item_id)

            entries = (self._menu_entries(grid.CurrentContextMenu)
                       if select_mode in ("auto", "id") else {})
            note = {}
            if entries and menu_item_id not in entries and not (
                    select_mode == "auto" and " " in menu_item_id):
                # SAP GUI takes a function code it does not know without an
                # error and does nothing (seen live).
                if select_mode == "id" or menu_item_id not in entries.values():
                    return {
                        "grid_id": grid_id, "menu_item_id": menu_item_id,
                        "status": "rejected",
                        "error": f"The open menu has no entry {menu_item_id!r}. "
                                 "Nothing was selected.",
                        "error_code": "no_such_menu_item",
                        "menu_items": self._open_context_menu_items(grid),
                    }
                select_mode = "text"
            elif not entries and select_mode in ("auto", "id"):
                note = {"note": "No open menu could be read. SAP GUI runs a function code "
                                "it knows all the same, and says nothing about one it "
                                "does not know: check the screen."}

            if select_mode == "text":
                grid.SelectContextMenuItemByText(menu_item_id)
            elif select_mode == "position":
                grid.SelectContextMenuItemByPosition(menu_item_id)
            elif select_mode == "id":
                _select_by_id()
            elif ' ' in menu_item_id:
                # Auto mode: visible text tends to contain spaces.
                grid.SelectContextMenuItemByText(menu_item_id)
            else:
                # Auto mode: function-code first, with text fallback.
                try:
                    _select_by_id()
                except Exception:
                    grid.SelectContextMenuItemByText(menu_item_id)

            return {
                "grid_id": grid_id,
                "menu_item_id": menu_item_id,
                "status": "selected",
                **note,
                "screen": self.get_screen_info(),
            }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id, "menu_item_id": menu_item_id},
                e,
                "Could not select ALV context menu item",
            )

    @acts_on("table_id")
    def select_table_row(self, table_id: str, row: int) -> Dict[str, Any]:
        """Select a row in a table/grid.

        For GuiTableControl, ``row`` is an **absolute** row index.  The
        table is scrolled if necessary to make the row visible, then
        ``GetAbsoluteRow(row).Selected`` is set.

        Per the SAP GUI Scripting API, ``GetAbsoluteRow`` uses absolute
        indexing (independent of scroll position), unlike ``Rows()``
        which resets after scrolling.  Confirmed via SAP GUI script
        recording which produces ``getAbsoluteRow(N).selected = true``.
        """
        self._require_session()

        try:
            table = self._find_element(table_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                # Scroll is best-effort — GetAbsoluteRow uses absolute
                # indexing and works regardless of scroll position.
                # Some popup tables throw COM errors on scroll.
                try:
                    table, _ = self._scroll_table_control_to_row(
                        table, row, need_visible=False,
                    )
                except Exception:
                    pass
                table_row = table.GetAbsoluteRow(row)
                if self._row_is_fixed(table_row):
                    return {"table_id": table_id, "row": row, "status": "rejected",
                            **ROW_FIXED}
                table_row.Selected = True
            else:
                table.selectedRows = str(row)

            return {
                "table_id": table_id,
                "selected_row": row,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not select table row",
            )

    @acts_on("table_id")
    def double_click_table_cell(self, table_id: str, row: int, column: str) -> Dict[str, Any]:
        """Double-click a cell in a table/grid.

        For GuiTableControl, ``row`` is an **absolute** row index.  The
        table is scrolled if necessary, the row is selected via
        ``GetAbsoluteRow``, focus is set on the target cell via
        ``GetCell`` (visible-row indexing), and F2 is sent to the
        owning window.
        """
        self._require_session()

        try:
            table = self._find_element(table_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                table, vis_row = self._scroll_table_control_to_row(table, row)
                col_idx = self._resolve_table_control_column(table, column)
                table.GetAbsoluteRow(row).Selected = True
                cell = table.GetCell(vis_row, col_idx)
                cell.SetFocus()
                # F2 acts where the cursor is: with the focus elsewhere it
                # would double-click another element.
                self._require_focus(cell, "The double-click (F2) was not sent.")
                # Send F2 to the window that owns this table
                wnd_id = table_id.split("/usr")[0]
                self._find_window(wnd_id).sendVKey(VKey.F2)
            else:
                table.DoubleClick(row, column)

            return {
                "table_id": table_id,
                "row": row,
                "column": column,
                "status": "double_clicked",
                "screen": self.get_screen_info(),
            }
        except Exception as e:
            return self._error_result(
                {"table_id": table_id, "row": row, "column": column},
                e,
                "Could not double-click table cell",
            )

    @acts_on("grid_id")
    def modify_cell(self, grid_id: str, row: int, column: str, value: str) -> Dict[str, Any]:
        """
        Modify the value of a cell in an ALV grid or table control.

        Args:
            grid_id: SAP GUI grid/table ID
            row: Row index (0-based)
            column: Column name (ALV) or column name/index (table control)
            value: New cell value

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            table = self._find_element(grid_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                table, vis_row = self._scroll_table_control_to_row(table, row)
                col_idx = self._resolve_table_control_column(table, column)
                cell = table.GetCell(vis_row, col_idx)
                closed = getattr(cell, "Changeable", None) is False
                if not closed:
                    cell.Text = value
            else:
                closed = self._grid_cell_closed(table, row, column)
                if not closed:
                    table.ModifyCell(row, column, value)
            if closed:
                return {"grid_id": grid_id, "row": row, "column": column,
                        "status": "rejected", **CELL_CLOSED}

            return {
                "grid_id": grid_id,
                "row": row,
                "column": column,
                "value": value,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id, "row": row, "column": column},
                e,
                "Could not modify cell",
            )

    @staticmethod
    def _grid_cell_closed(grid, row: int, column: str) -> bool:
        """Whether a grid cell takes no input. ModifyCell on such a cell
        returns without an error and changes nothing (seen live, SE16)."""

        def closed() -> bool:
            try:
                return grid.GetCellChangeable(row, column) is False
            except Exception:
                return False  # ModifyCell says what is wrong

        if not closed():
            return False
        try:
            first = int(grid.FirstVisibleRow)
            if first <= row < first + int(grid.VisibleRowCount):
                return True
            # A row off the screen may not be loaded, and gives no real
            # values either: ask again where it shows.
            grid.FirstVisibleRow = row
        except Exception:
            return True
        return closed()

    @staticmethod
    def _row_is_fixed(table_row) -> bool:
        """Whether a row of a table control cannot be selected. Setting its
        ``Selected`` raises no error then and selects nothing (seen live in
        SE16's multiple selection, a table without row markers)."""
        return getattr(table_row, "Selectable", None) is False

    @acts_on("grid_id")
    def set_current_cell(self, grid_id: str, row: int, column: str) -> Dict[str, Any]:
        """
        Set the current (focused) cell in an ALV grid or table control.

        Args:
            grid_id: SAP GUI grid/table ID
            row: Row index (0-based)
            column: Column name (ALV) or column name/index (table control)

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            table = self._find_element(grid_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                table, vis_row = self._scroll_table_control_to_row(table, row)
                col_idx = self._resolve_table_control_column(table, column)
                cell = table.GetCell(vis_row, col_idx)
                cell.SetFocus()
                self._require_focus(cell)
            else:
                table.SetCurrentCell(row, column)

            return {
                "grid_id": grid_id,
                "row": row,
                "column": column,
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id, "row": row, "column": column},
                e,
                "Could not set current cell",
            )

    def get_column_info(self, grid_id: str) -> Dict[str, Any]:
        """
        Get detailed column information from an ALV grid or table control.

        Returns column names, displayed titles, tooltips for each column.

        Args:
            grid_id: SAP GUI grid/table ID

        Returns:
            Dict with column details
        """
        self._require_session()

        try:
            table = self._find_element(grid_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                columns = self._get_table_control_columns(table, with_cell_ids=True)
                return {
                    "grid_id": grid_id,
                    "table_type": "GuiTableControl",
                    "column_count": len(columns),
                    "columns": columns,
                }

            # ALV grid
            columns = []
            for i in range(table.ColumnCount):
                col_name = table.ColumnOrder(i)
                col_info = {"name": col_name, "index": i}

                try:
                    col_info["title"] = (
                        _label(table.GetDisplayedColumnTitle(col_name)) or col_name)
                except Exception:
                    col_info["title"] = col_name

                try:
                    col_info["tooltip"] = _label(table.GetColumnTooltip(col_name))
                except Exception:
                    col_info["tooltip"] = ""

                # XML-schema style type (string, date, decimal,
                # nonNegativeInteger, ...) and the key-column flag.
                try:
                    col_info["data_type"] = table.GetColumnDataType(col_name)
                except Exception:
                    pass
                try:
                    col_info["key"] = bool(table.IsColumnKey(col_name))
                except Exception:
                    pass

                columns.append(col_info)

            return {
                "grid_id": grid_id,
                "column_count": len(columns),
                "columns": columns,
            }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id},
                e,
                "Could not read column information",
            )

    # ---- TableControl-specific operations ----

    @acts_on("table_id")
    def scroll_table_control(self, table_id: str, position: int) -> Dict[str, Any]:
        """
        Scroll a GuiTableControl to a specific row position.

        The application may put another row at the top than the one asked
        for (SE16's multiple selection: 7 for 9), so ``position`` in the
        result is read back from the table: cell IDs count visible rows
        from there.  ``requested_position`` appears when the two differ.

        Args:
            table_id: SAP GUI table control ID
            position: Absolute row position to scroll to

        Returns:
            Dict with new scroll position and visible data summary
        """
        self._require_session()

        try:
            table = self._find_element(table_id)
            if getattr(table, 'Type', '') != "GuiTableControl":
                return {
                    "table_id": table_id,
                    "error": "Not a GuiTableControl. Use ALV grid methods.",
                }

            scrollbar = table.VerticalScrollbar
            scroll_max = scrollbar.Maximum
            new_pos = max(scrollbar.Minimum, min(position, scroll_max))
            full_id = table.Id  # capture before the reference goes stale
            try:
                scrollbar.Position = new_pos
            except Exception as scroll_err:
                # Some popup tables throw COM errors on scroll.
                # Return diagnostic info so the caller can use
                # navigation buttons or Position... dialog instead.
                return {
                    "table_id": table_id,
                    "error": self._sanitize_error_message(
                        scroll_err,
                        "Could not scroll table control",
                    ),
                    "requested_position": position,
                    "clamped_position": new_pos,
                    "scroll_max": scroll_max,
                    "total_rows": table.RowCount,
                    "hint": "Scrollbar failed; use navigation buttons or Position dialog.",
                }

            # The scroll round-trip re-renders the control and invalidates
            # existing references — re-acquire before reading row counts.
            try:
                table = self._session.findById(full_id)
            except Exception:
                pass

            top = table.VerticalScrollbar.Position
            result = {
                "table_id": table_id,
                "status": "success",
                "position": top,
                "visible_rows": table.VisibleRowCount,
                "total_rows": table.RowCount,
                "scroll_max": scroll_max,
            }
            if top != position:
                result["requested_position"] = position
            if top != new_pos:
                result["note"] = (
                    f"SAP put row {top} at the top, not {new_pos}: visible "
                    f"row 0 in cell IDs is absolute row {top}."
                )
            return result
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not scroll table control",
            )

    def get_table_control_row_info(self, table_id: str,
                                    rows: Optional[List[int]] = None) -> Dict[str, Any]:
        """
        Get row metadata from a GuiTableControl.

        Returns whether each row is selectable and currently selected,
        using GetAbsoluteRow() for absolute indexing.

        Args:
            table_id: SAP GUI table control ID
            rows: List of absolute row indices to query.
                  If None, queries all currently visible rows.

        Returns:
            Dict with row info list
        """
        self._require_session()

        try:
            table = self._find_element(table_id)
            if getattr(table, 'Type', '') != "GuiTableControl":
                return {"table_id": table_id, "error": "Not a GuiTableControl"}

            if rows is None:
                start = table.VerticalScrollbar.Position
                rows = list(range(start, start + table.VisibleRowCount))

            row_info = []
            for r in rows:
                info: Dict[str, Any] = {"row": r}
                try:
                    abs_row = table.GetAbsoluteRow(r)
                    info["selectable"] = getattr(abs_row, 'Selectable', True)
                    info["selected"] = getattr(abs_row, 'Selected', False)
                except Exception as e:
                    info["error"] = self._sanitize_error_message(
                        e,
                        "Could not inspect table row",
                    )
                row_info.append(info)

            return {
                "table_id": table_id,
                "row_count": len(row_info),
                "rows": row_info,
            }
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not read table row info",
            )

    @acts_on("table_id")
    def select_all_table_control_columns(self, table_id: str,
                                          select: bool = True) -> Dict[str, Any]:
        """
        Select or deselect all columns in a GuiTableControl.

        Args:
            table_id: SAP GUI table control ID
            select: True to select all, False to deselect all

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            table = self._find_element(table_id)
            if getattr(table, 'Type', '') != "GuiTableControl":
                return {"table_id": table_id, "error": "Not a GuiTableControl"}

            # ColSelectMode: 0 no column, 1 one, 2 several. SAP GUI takes both
            # calls below 2 without an error and does nothing (seen live).
            mode = getattr(table, "ColSelectMode", None)
            if mode == 1 or (mode == 0 and select):
                return {"table_id": table_id, "status": "rejected", **COLUMNS_FIXED}
            if select:
                table.SelectAllColumns()
            else:
                table.DeselectAllColumns()

            return {
                "table_id": table_id,
                "status": "all_selected" if select else "all_deselected",
            }
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not change table column selection",
            )

    # ---- ALV-specific operations ----

    def get_cell_info(self, grid_id: str, row: int,
                      column: str) -> Dict[str, Any]:
        """
        Get detailed cell metadata from an ALV grid (GuiGridView).

        Returns whether the cell is editable, what kind of cell it is
        (cell_type: Normal, CheckBox, ValueList, Button, ...), its state
        (Normal, Error, Warning, Info), F4 help, hotspot, colour and tooltip;
        plus the checkbox state or the dropdown position where they apply.

        Args:
            grid_id: SAP GUI grid ID (ALV)
            row: Row index (0-based)
            column: Column name

        Returns:
            Dict with cell properties
        """
        self._require_session()

        try:
            grid = self._find_element(grid_id)
            info: Dict[str, Any] = {
                "grid_id": grid_id,
                "row": row,
                "column": column,
                "value": grid.GetCellValue(row, column),
            }

            def read(method, key):
                # Members newer than the user's SAP GUI (or not meaningful
                # for this cell) raise: leave the key out.
                try:
                    info[key] = getattr(grid, method)(row, column)
                except Exception:
                    pass

            for method, key in [
                ("GetCellType", "cell_type"),
                ("GetCellChangeable", "changeable"),
                ("GetCellState", "state"),
                ("HasCellF4Help", "f4_help"),
                ("IsCellHotspot", "hotspot"),
                ("GetCellColor", "color"),
                ("GetCellTooltip", "tooltip"),
                ("GetCellMaxLength", "max_length"),
            ]:
                read(method, key)

            if info.get("hotspot"):
                read("GetCellHotspotType", "hotspot_type")  # SAP GUI 8.00+
            if info.get("cell_type") == "CheckBox":
                read("GetCellCheckBoxChecked", "checked")
            elif info.get("cell_type") == "ValueList":
                read("GetCellListBoxCount", "list_box_count")      # 8.00+
                # Index and value of the focused entry exist only while the
                # dropdown is open (closed: -1 and ""), so report them then.
                read("GetCellListBoxCurIndex", "list_box_index")   # 8.00+
                if info.get("list_box_index", -1) >= 0:
                    read("GetCellListBoxCurValue", "list_box_value")   # 8.10+
                else:
                    info.pop("list_box_index", None)

            return info
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id, "row": row, "column": column},
                e,
                "Could not read cell information",
            )

    _ALV_CELL_ACTIONS = ("click", "press_button", "set_checkbox", "f4",
                         "enter", "context_menu", "toggle_total")

    @acts_on("grid_id")
    def alv_cell_action(self, grid_id: str, action: str,
                        row: Optional[int] = None, column: str = "",
                        checked: Optional[bool] = None) -> Dict[str, Any]:
        """
        Act on a cell of an ALV grid (GuiGridView).

        click (a hotspot), press_button (a button cell), set_checkbox,
        f4 (value help), enter (send the grid's changes to the application),
        context_menu (open the cell's menu) and toggle_total (open or close
        a subtotal's group). A cell that is not what the action needs is
        refused before anything is sent, with status 'rejected'.

        What the checks are for, each seen live (SAP GUI 8.10):
        - Click on a cell that is no hotspot and PressButton on a cell that
          is no button raise a bare "Exception occurred".
        - ModifyCheckBox on a cell that is no checkbox returns without an
          error and changes nothing.
        - PressF4 on a cell without value help opens an information popup.
        - Click or PressButton on a row that is not on screen only scrolls
          there: the event fires on the second call. So the cell is made
          the current one first, which brings its row on screen.
        - PressTotalRow takes a column that carries a total, or the line's
          own subtotal column; any other column raises, and so does an
          overall total that has no subtotals. On the overall total it
          closes every group at once (40 rows became 5).

        Args:
            grid_id: SAP GUI grid ID (ALV)
            action: One of _ALV_CELL_ACTIONS
            row: Row index (0-based); enter can do without a cell
            column: Column name; toggle_total finds its own
            checked: The state to set, for set_checkbox

        Returns:
            Dict with the status and, where the action reaches the
            application, the screen after it
        """
        self._require_session()

        base: Dict[str, Any] = {"grid_id": grid_id, "action": action}
        if row is not None:
            base["row"] = row
        if column:
            base["column"] = column

        def rejected(error: str, **extra: Any) -> Dict[str, Any]:
            return {**base, **extra, "status": "rejected", "error": error}

        try:
            if action not in self._ALV_CELL_ACTIONS:
                return rejected(
                    f"Unknown action {action!r}. Use one of: "
                    f"{', '.join(self._ALV_CELL_ACTIONS)}."
                )
            grid = self._find_element(grid_id)
            if getattr(grid, "Type", "") == "GuiTableControl":
                return rejected(
                    "This is a table control, not an ALV grid: its cells are "
                    "screen elements (sap_set_field, sap_select_checkbox, "
                    "sap_press_button, sap_double_click_cell)."
                )

            has_cell = row is not None and bool(column)
            if action == "toggle_total":
                if row is None:
                    return rejected("toggle_total needs the row of the totals line.")
            elif not has_cell and (action != "enter" or row is not None or column):
                return rejected(f"{action} needs row and column.")
            columns: List[str] = []
            if row is not None:
                row_count = int(grid.RowCount)
                if not 0 <= row < row_count:
                    return rejected(
                        f"Row {row} is not in the grid: it has rows 0 to "
                        f"{row_count - 1}."
                    )
                columns = [grid.ColumnOrder(i) for i in range(grid.ColumnCount)]
                if column and column not in columns:
                    shown = ", ".join(columns[:30]) + (", ..." if len(columns) > 30 else "")
                    return rejected(
                        f"Column {column!r} is not in the grid. Its columns: {shown}",
                        available_columns=columns,
                    )

            def fact(method: str, *args: Any) -> Any:
                # None = this SAP GUI cannot say: then the action is not held back.
                try:
                    return getattr(grid, method)(*args)
                except Exception:
                    return None

            def make_current():
                # Brings the row on screen; the grid is found again because a
                # grid that reports selection changes makes a round trip here.
                grid.SetCurrentCell(row, column)
                return self._find_element(grid_id)

            result: Dict[str, Any] = dict(base)

            if action == "click":
                if fact("IsCellHotspot", row, column) is False:
                    return rejected(
                        "This cell is not a hotspot, so a click does nothing "
                        "there. sap_get_cell_info says what kind of cell it "
                        "is; sap_double_click_cell sends a double-click.",
                        cell_type=fact("GetCellType", row, column),
                    )
                make_current().Click(row, column)
                result["status"] = "clicked"

            elif action == "press_button":
                cell_type = fact("GetCellType", row, column)
                if cell_type is not None and cell_type != "Button":
                    return rejected(
                        f"This cell is not a button (cell_type {cell_type}).",
                        cell_type=cell_type,
                    )
                make_current().PressButton(row, column)
                result["status"] = "pressed"

            elif action == "set_checkbox":
                if checked is None:
                    return rejected("set_checkbox needs checked (true or false).")
                cell_type = fact("GetCellType", row, column)
                if cell_type is not None and cell_type != "CheckBox":
                    return rejected(
                        f"This cell is not a checkbox (cell_type {cell_type}).",
                        cell_type=cell_type,
                    )
                if fact("GetCellChangeable", row, column) is False:
                    return rejected("This checkbox is not changeable.")
                grid.ModifyCheckBox(row, column, bool(checked))
                now = fact("GetCellCheckBoxChecked", row, column)
                if now is not None and bool(now) != bool(checked):
                    return {**base, "checked": bool(now), "status": "rejected",
                            "error": "The checkbox did not take the value."}
                result["checked"] = bool(checked)
                result["status"] = "success"
                result["note"] = (
                    "The application sees the change with the next round "
                    "trip: action 'enter' sends it for checking."
                )
                return result  # nothing reached the application yet

            elif action == "f4":
                if fact("HasCellF4Help", row, column) is False:
                    return rejected("This cell has no value help (F4).")
                make_current().PressF4()
                result["status"] = "opened"

            elif action == "enter":
                grid.PressEnter()
                result["status"] = "sent"
                if has_cell:
                    grid = self._find_element(grid_id)
                    for method, key in (("GetCellValue", "value"),
                                        ("GetCellState", "state")):
                        value = fact(method, row, column)
                        if value is not None:
                            result[key] = value

            elif action == "context_menu":
                make_current().ContextMenu()
                result["status"] = "menu_opened"
                result["hint"] = (
                    "Use select_alv_context_menu_item with an item's "
                    "function_code (select_by='id') to pick it"
                )
                items = self._open_context_menu_items(self._find_element(grid_id))
                if items:
                    result["menu_items"] = items

            else:  # toggle_total
                level = fact("GetRowTotalLevel", row)
                if type(level) is int and level < 1:
                    return rejected(
                        f"Row {row} is a record, not a total or subtotal "
                        "(sap_read_table marks those with _total_level)."
                    )
                # The press is taken only in a column that carries a total
                # (or in the line's own subtotal column): any other raises.
                column = next(
                    (name for name in columns
                     if fact("GetColumnTotalType", name) == "Total"),
                    column,
                )
                if not column:
                    return rejected(
                        "No column with a total was found: name one in column."
                    )
                rows_before = int(grid.RowCount)
                grid = make_current()
                try:
                    grid.PressTotalRow(row, column)
                except Exception:
                    return rejected(
                        "This totals line has no group to open or close "
                        "(an overall total without subtotals below it)."
                    )
                rows_after = int(self._find_element(grid_id).RowCount)
                result["status"] = "toggled"
                result["rows_before"] = rows_before
                result["rows_after"] = rows_after
                if rows_after != rows_before:
                    result["note"] = (
                        "The grid's rows changed: row numbers are no longer "
                        "the same, read the table again."
                    )

            result["screen"] = self.get_screen_info()
            return result
        except Exception as e:
            return self._error_result(base, e, "Could not perform the cell action")

    @acts_on("grid_id")
    def select_alv_columns(self, grid_id: str, columns: List[str],
                           add: bool = False) -> Dict[str, Any]:
        """
        Select columns of an ALV grid, as a click on their headers does.

        The grid's functions act on the selected columns: Total and Subtotals
        need one, Sort and Filter take it as their column. Without *add* the
        selection is replaced (the selected rows go with it: ClearSelection
        clears both); an empty list just clears it.

        Args:
            grid_id: SAP GUI grid ID (ALV)
            columns: Column names
            add: Keep what is selected and add these

        Returns:
            Dict with the status and the columns selected afterwards
        """
        self._require_session()

        base: Dict[str, Any] = {"grid_id": grid_id}
        try:
            grid = self._find_element(grid_id)
            if getattr(grid, "Type", "") == "GuiTableControl":
                return {**base, "status": "rejected", "error": (
                    "This is a table control, not an ALV grid: use "
                    "sap_select_all_table_control_columns."
                )}
            available = [grid.ColumnOrder(i) for i in range(grid.ColumnCount)]
            unknown = _unknown_columns(columns, available)
            if unknown:
                # Nothing is selected: half a selection would make the next
                # function act on other columns than the caller named.
                return {**base, "status": "rejected",
                        "error": (f"Not in this grid: {', '.join(unknown)}. "
                                  "Nothing was selected."),
                        "unknown_columns": unknown,
                        "available_columns": available}
            if not add:
                grid.ClearSelection()
            for column in columns:
                grid.SelectColumn(column)
            selection = self._alv_selection(self._find_element(grid_id))
            return {**base, "status": "selected",
                    "selected_columns": selection.get("selected_columns", [])}
        except Exception as e:
            return self._error_result(base, e, "Could not select the columns")

    @acts_on("grid_id")
    def press_column_header(self, grid_id: str,
                             column: str) -> Dict[str, Any]:
        """
        Click a column header in an ALV grid (triggers sort/filter).

        Args:
            grid_id: SAP GUI grid ID (ALV)
            column: Column name

        Returns:
            Dict with result status and screen info
        """
        self._require_session()

        try:
            grid = self._find_element(grid_id)
            grid.PressColumnHeader(column)
            return {
                "grid_id": grid_id,
                "column": column,
                "status": "pressed",
                "screen": self.get_screen_info(),
            }
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id, "column": column},
                e,
                "Could not press column header",
            )

    @acts_on("grid_id")
    def select_all_rows(self, grid_id: str) -> Dict[str, Any]:
        """
        Select all rows in an ALV grid.

        Args:
            grid_id: SAP GUI grid ID (ALV)

        Returns:
            Dict with result status
        """
        self._require_session()

        try:
            grid = self._find_element(grid_id)
            grid.SelectAll()
            return {"grid_id": grid_id, "status": "all_selected"}
        except Exception as e:
            return self._error_result(
                {"grid_id": grid_id},
                e,
                "Could not select all rows",
            )

    # ---- Operations for both table types ----

    def get_current_cell(self, table_id: str) -> Dict[str, Any]:
        """
        Get the currently focused cell in an ALV grid or table control.

        Args:
            table_id: SAP GUI grid/table ID

        Returns:
            Dict with current row and column
        """
        self._require_session()

        try:
            table = self._find_element(table_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                return {
                    "table_id": table_id,
                    "table_type": "GuiTableControl",
                    "current_row": getattr(table, 'CurrentRow', -1),
                    "current_col": getattr(table, 'CurrentCol', -1),
                }
            else:
                return {
                    "table_id": table_id,
                    "table_type": "GuiGridView",
                    "current_row": getattr(table, 'CurrentCellRow', -1),
                    "current_column": getattr(table, 'CurrentCellColumn', ''),
                }
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not read current cell",
            )

    # =========================================================================
    # Multi-Row Selection
    # =========================================================================

    @acts_on("table_id")
    def select_multiple_rows(
        self, table_id: str, rows: List[int],
    ) -> Dict[str, Any]:
        """
        Select multiple rows in an ALV grid or table control.

        For ALV grids, uses the SelectedRows property which accepts
        comma-separated row indices (e.g., "0,2,5").

        For GuiTableControl, iterates and sets Selected on each
        absolute row.

        Args:
            table_id: SAP GUI table/grid ID
            rows: List of row indices to select

        Returns:
            Dict with selection result
        """
        self._require_session()

        try:
            table = self._find_element(table_id)

            if getattr(table, 'Type', '') == "GuiTableControl":
                for row in rows:
                    table, _ = self._scroll_table_control_to_row(
                        table, row, need_visible=False,
                    )
                    table_row = table.GetAbsoluteRow(row)
                    if self._row_is_fixed(table_row):
                        return {"table_id": table_id, "row": row, "status": "rejected",
                                **ROW_FIXED}
                    table_row.Selected = True
            else:
                # ALV: comma-separated row list
                table.SelectedRows = ",".join(str(r) for r in rows)

            return {
                "table_id": table_id,
                "selected_rows": rows,
                "count": len(rows),
                "status": "success",
            }
        except Exception as e:
            return self._error_result(
                {"table_id": table_id},
                e,
                "Could not select multiple rows",
            )

    def read_assert_target(
        self, target: Any, *, prefer_selected: bool = False,
    ) -> tuple[Any, Optional[str]]:
        """Read a value for ``sap_assert`` without scrolling or mutating state.

        *target* may be:
        - a field element ID (str)
        - ``{"id": <grid or table id>, "rows": True}`` for RowCount
        - ``{"id": <grid or table id>, "column": <name>, "row": <int>}`` for a
          currently visible cell

        Returns ``(actual, None)`` on success or ``(None, error_message)`` on
        failure.
        """
        self._require_session()

        if isinstance(target, str):
            if not target.strip():
                return None, "Target element ID must not be empty"
            res = self.read_field(target)
            if "error" in res:
                return None, str(res["error"])
            if prefer_selected and "selected" in res:
                return res["selected"], None
            return res.get("value", ""), None

        if not isinstance(target, dict):
            return (
                None,
                "Invalid target: expected element ID string, "
                "{id, column, row}, or {id, rows: true}",
            )

        table_id = target.get("id")
        if not isinstance(table_id, str) or not table_id.strip():
            return None, "Target dict must include a non-empty 'id' string"

        try:
            table = self._find_element(table_id)
        except Exception as e:
            return None, self._sanitize_error_message(e, f"Could not find '{table_id}'")

        table_type = getattr(table, "Type", "")
        if table_type not in ("GuiGridView", "GuiTableControl"):
            return (
                None,
                f"Element '{table_id}' is '{table_type}', expected GuiGridView or GuiTableControl",
            )

        if target.get("rows") is True:
            try:
                return int(table.RowCount), None
            except Exception as e:
                return None, self._sanitize_error_message(e, "Could not read row count")

        column = target.get("column")
        row = target.get("row")
        if not isinstance(column, str) or not column.strip():
            return None, "Cell target must include 'column' (str) or 'rows': true"
        if isinstance(row, bool) or not isinstance(row, int) or row < 0:
            return None, "Cell target 'row' must be a non-negative integer"

        try:
            total_rows = int(table.RowCount)
        except Exception as e:
            return None, self._sanitize_error_message(e, "Could not read row count")

        if row >= total_rows:
            return None, f"Row {row} out of range (total_rows={total_rows})"

        if table_type == "GuiTableControl":
            try:
                visible_rows = int(table.VisibleRowCount)
                first_visible = int(table.VerticalScrollbar.Position)
            except Exception as e:
                return None, self._sanitize_error_message(e, "Could not read table scroll position")
            if not (first_visible <= row < first_visible + visible_rows):
                return (
                    None,
                    f"Row {row} is not visible (visible rows "
                    f"{first_visible}..{first_visible + visible_rows - 1}; no scrolling)",
                )
            cols = self._get_table_control_columns(table)
            col_idx = next(
                (i for i, c in enumerate(cols) if c["name"] == column),
                None,
            )
            if col_idx is None:
                col_idx = next(
                    (i for i, c in enumerate(cols) if c.get("title") == column),
                    None,
                )
            if col_idx is None:
                return None, f"Column '{column}' not found in table '{table_id}'"
            vis_row = row - first_visible
            val = self._read_cell_value(table.GetCell(vis_row, col_idx))
            if val is None:
                return None, f"Could not read cell ({row}, '{column}')"
            return val, None

        # GuiGridView (ALV): never scroll; check rendered window when available.
        try:
            first_visible = int(getattr(table, "firstVisibleRow", 0))
            visible_rows = int(getattr(table, "VisibleRowCount", total_rows))
        except Exception:
            first_visible = 0
            visible_rows = total_rows
        if visible_rows > 0 and not (first_visible <= row < first_visible + visible_rows):
            return (
                None,
                f"Row {row} is not visible (visible rows "
                f"{first_visible}..{first_visible + visible_rows - 1}; no scrolling)",
            )
        try:
            col_count = int(table.ColumnCount)
            all_cols = [table.ColumnOrder(i) for i in range(col_count)]
        except Exception:
            all_cols = []
        if all_cols and column not in all_cols:
            return None, f"Column '{column}' not found in grid '{table_id}'"
        try:
            return table.GetCellValue(row, column), None
        except Exception as e:
            return None, self._sanitize_error_message(e, f"Could not read cell ({row}, '{column}')")
