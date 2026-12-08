"""read_table on a GuiTableControl: dropdown padding, start_row notes, paging keys.

Checkbox padding and empty_rows_from itself are covered in
test_sap_controller.py; these tests add the dropdown's empty key and paging.

Paging is tested by walking a whole table the way the tool description says:
start_row = next_start_row while has_more. A page read in isolation can look
right and still repeat rows of the page before it, or never let the walk end.
"""

import pytest

from tests.fakes import TABLE_ID, FakeTableControl, check, combo, controller_for, text

NAMES = ["KEY", "ACTIVE", "MODE"]


def data_row(i: int, active: bool = True) -> list:
    return [text(f"K{i:03}"), check(active), combo("A")]


def padding_row() -> list:
    # What a padding row's cells read as: an unticked box, the dropdown's
    # empty entry (key " "), an empty text.
    return [text(""), check(False), combo(" ")]


def table(n_data: int, row_count: int, visible: int, **kw) -> FakeTableControl:
    rows = [data_row(i) for i in range(n_data)]
    rows += [padding_row() for _ in range(row_count - n_data)]
    return FakeTableControl(NAMES, rows, visible, **kw)


def keys(n: int) -> list:
    return [f"K{i:03}" for i in range(n)]


def walk(controller, max_rows: int = 100, limit: int = 100) -> list:
    """Every page of the table, read as the tool description says."""
    pages, start = [], 0
    for _ in range(limit):
        page = controller.read_table(TABLE_ID, max_rows=max_rows, start_row=start)
        pages.append(page)
        if not page["has_more"]:
            return pages
        # A page that promises more must move on, or the walk never ends.
        assert page["next_start_row"] > start, page
        start = page["next_start_row"]
    raise AssertionError(f"the walk did not end after {limit} pages")


@pytest.mark.parametrize("object_tree", [False, True])
def test_padding_rows_with_checkbox_and_dropdown_are_not_data(object_tree):
    tc = table(3, row_count=10, visible=10)
    result = controller_for(tc, object_tree).read_table(TABLE_ID)
    assert [r["KEY"] for r in result["data"]] == ["K000", "K001", "K002"]
    assert result["rows_returned"] == 3
    assert result["empty_rows_from"] == 3
    assert result["has_more"] is False
    assert result["next_start_row"] == 3
    # The values of real rows are unchanged.
    assert result["data"][0]["ACTIVE"] is True
    assert result["data"][0]["MODE"] == "A"


def test_full_page_without_padding_has_no_stop_marker():
    tc = table(30, row_count=30, visible=10)
    result = controller_for(tc).read_table(TABLE_ID)
    assert result["rows_returned"] == 10
    assert "empty_rows_from" not in result
    assert result["has_more"] is True
    assert result["next_start_row"] == 10
    assert "start_row" not in result  # none given: the current position
    assert "start_row_note" not in result


def test_paging_with_next_start_row_reads_every_row_once():
    tc = table(30, row_count=30, visible=10)  # scrollbar maximum 20
    pages = walk(controller_for(tc))
    assert [r["KEY"] for p in pages for r in p["data"]] == keys(30)
    assert len(pages) == 3


@pytest.mark.parametrize("object_tree", [False, True])
@pytest.mark.parametrize("max_rows", [10, 100])
def test_last_page_starts_at_the_requested_row_when_the_scrollbar_stops(
        max_rows, object_tree):
    # 25 rows, 10 on the screen: the scrollbar stops at 15, so row 20 is the
    # sixth row on the screen. Reading from the top repeated rows 15 to 19.
    tc = table(25, row_count=25, visible=10)
    pages = walk(controller_for(tc, object_tree), max_rows)
    assert [p["rows_returned"] for p in pages] == [10, 10, 5]
    last = pages[-1]
    assert last["first_visible_row"] == 15
    assert [r["_absolute_row_index"] for r in last["data"]] == [20, 21, 22, 23, 24]
    assert last["next_start_row"] == 25
    assert "start_row_note" not in last


def test_page_size_below_the_visible_rows_reaches_the_last_rows():
    # The same table with pages of 5: start_row 20 came back as rows 15 to 19
    # with next_start_row 20 and has_more, for ever.
    tc = table(25, row_count=25, visible=10)
    pages = walk(controller_for(tc), max_rows=5)
    assert [r["KEY"] for p in pages for r in p["data"]] == keys(25)
    assert len(pages) == 5
    assert pages[-1]["first_visible_row"] == 15


@pytest.mark.parametrize("visible", [1, 3, 10])
@pytest.mark.parametrize("max_rows", [1, 2, 5, 10, 100])
def test_a_walk_returns_every_entry_once_and_ends(visible, max_rows):
    """Page sizes below, at and above the visible rows; entry counts that do
    and do not fill the last screen; with and without padding rows."""
    for n_data in range(27):
        for padding in (0, 1, 2, 7):
            for object_tree in (False, True):
                tc = table(n_data, row_count=n_data + padding, visible=visible)
                pages = walk(controller_for(tc, object_tree), max_rows)
                got = [r["KEY"] for p in pages for r in p["data"]]
                assert got == keys(n_data), (n_data, padding, object_tree)


def test_last_page_with_padding_ends_paging():
    tc = table(25, row_count=30, visible=10)  # maximum 20
    controller = controller_for(tc)
    page = controller.read_table(TABLE_ID, start_row=20)
    assert page["first_visible_row"] == 20
    assert page["rows_returned"] == 5
    assert page["has_more"] is False
    assert page["empty_rows_from"] == 25


def test_max_rows_below_visible_rows_has_more():
    tc = table(30, row_count=30, visible=10, maximum=20, position=20)
    result = controller_for(tc).read_table(TABLE_ID, max_rows=4, start_row=20)
    assert result["rows_returned"] == 4
    assert result["has_more"] is True
    assert result["next_start_row"] == 24


def test_no_start_row_reads_current_position_without_a_note():
    tc = table(30, row_count=30, visible=10, position=5)
    result = controller_for(tc).read_table(TABLE_ID)
    assert result["first_visible_row"] == 5
    assert result["data"][0]["_absolute_row_index"] == 5
    assert result["next_start_row"] == 15
    assert "start_row_note" not in result


def test_start_row_past_the_scrollbar_maximum_starts_at_that_row():
    tc = table(30, row_count=30, visible=10)  # maximum 20
    result = controller_for(tc).read_table(TABLE_ID, start_row=25)
    assert result["start_row"] == 25
    assert result["first_visible_row"] == 20
    assert [r["KEY"] for r in result["data"]] == keys(30)[25:]
    assert result["next_start_row"] == 30
    assert result["has_more"] is False
    assert "start_row_note" not in result


def test_start_row_past_the_end_returns_no_rows_and_says_so():
    tc = table(30, row_count=30, visible=10)
    result = controller_for(tc).read_table(TABLE_ID, start_row=40)
    assert result["data"] == []
    assert result["has_more"] is False
    assert result["next_start_row"] == 40
    assert "past the end of the table" in result["start_row_note"]
    assert "rows 20 to 29" in result["start_row_note"]


def test_failed_scroll_returns_no_rows_of_another_page():
    # Read-only scripting: row 10 is below the screen and cannot be reached.
    # The rows on the screen were not asked for, and returning them made a
    # walk add the first page a second time.
    tc = table(30, row_count=30, visible=10, refuse_scroll=True)
    result = controller_for(tc).read_table(TABLE_ID, start_row=10)
    assert result["first_visible_row"] == 0
    assert result["data"] == []
    assert result["has_more"] is False
    assert "scroll failed" in result["start_row_note"]
    assert "rows 0 to 9" in result["start_row_note"]


def test_a_walk_without_scrolling_reads_the_screen_and_then_says_why_it_stops():
    tc = table(30, row_count=30, visible=10, refuse_scroll=True)
    pages = walk(controller_for(tc), max_rows=5)
    assert [r["KEY"] for p in pages for r in p["data"]] == keys(10)
    assert "start_row_note" not in pages[1]  # row 5 is on the screen
    assert pages[-1]["data"] == []
    assert "scroll failed" in pages[-1]["start_row_note"]


def test_failed_scroll_to_a_row_above_the_screen_reads_from_the_top_row():
    tc = table(30, row_count=30, visible=10, position=7, refuse_scroll=True)
    result = controller_for(tc).read_table(TABLE_ID, start_row=0)
    assert result["first_visible_row"] == 7
    assert result["data"][0]["KEY"] == "K007"
    assert "rows are read from row 7" in result["start_row_note"]


# ---- The shape seen live on the dictionary's field list (SE11) ----
# 45 entries, 34 rows on the screen, RowCount 78: the control has
# VisibleRowCount - 1 padding rows, so the scrollbar stops at 44 with the last
# entry on top.

@pytest.mark.parametrize("max_rows", [5, 9, 34, 100])
def test_walk_over_a_control_that_scrolls_its_last_entry_to_the_top(max_rows):
    tc = table(45, row_count=78, visible=34)
    pages = walk(controller_for(tc), max_rows)
    assert [r["KEY"] for p in pages for r in p["data"]] == keys(45)
    assert pages[-1]["empty_rows_from"] == 45
    assert all("start_row_note" not in p for p in pages)


def test_a_read_that_starts_in_the_empty_rows_says_where_the_data_ends():
    tc = table(45, row_count=78, visible=34)
    result = controller_for(tc).read_table(TABLE_ID, start_row=60)
    assert result["first_visible_row"] == 44
    assert result["data"] == []
    assert result["empty_rows_from"] == 45  # not 60, where the read started
    assert result["has_more"] is False
    assert "start_row_note" not in result  # row 60 is on the screen


# ---- A blank row at the bottom of the screen ----

def blank_between(before: int, after: int) -> list:
    """*before* entries, one blank line, *after* more entries."""
    return ([data_row(i) for i in range(before)] + [padding_row()]
            + [data_row(i) for i in range(before, before + after)])


@pytest.mark.parametrize("object_tree", [False, True])
def test_blank_line_on_the_last_visible_row_does_not_end_the_read(object_tree):
    # Nine entries, a blank line on the tenth and last row of the screen, six
    # more entries below it. The read ended at the blank line.
    tc = FakeTableControl(NAMES, blank_between(9, 6), 10)
    pages = walk(controller_for(tc, object_tree))
    first = pages[0]
    assert first["rows_returned"] == 9
    assert first["has_more"] is True
    assert first["next_start_row"] == 9
    assert "empty_rows_from" not in first
    rows = [r for p in pages for r in p["data"]]
    assert [r["KEY"] for r in rows] == keys(9) + [""] + keys(15)[9:]
    assert rows[9]["_absolute_row_index"] == 9  # the blank line, kept as a row
    assert "empty_rows_from" not in pages[-1]


def test_one_blank_row_at_the_bottom_that_is_the_end_costs_one_more_call():
    # The entries end one row above the bottom of the screen and padding rows
    # follow below it: the next page sees them and says where the data ends.
    tc = table(9, row_count=20, visible=10)
    pages = walk(controller_for(tc))
    assert [p["rows_returned"] for p in pages] == [9, 0]
    assert "empty_rows_from" not in pages[0]
    assert pages[1]["empty_rows_from"] == 9
    assert pages[1]["next_start_row"] == 9


def test_two_blank_rows_at_the_bottom_end_the_read_at_once():
    tc = table(8, row_count=20, visible=10)
    page = controller_for(tc).read_table(TABLE_ID)
    assert page["rows_returned"] == 8
    assert page["empty_rows_from"] == 8
    assert page["has_more"] is False


def test_blank_last_row_ends_the_read_when_the_table_cannot_scroll_down():
    tc = table(9, row_count=10, visible=10)  # maximum 0: nothing below the screen
    page = controller_for(tc).read_table(TABLE_ID)
    assert page["rows_returned"] == 9
    assert page["empty_rows_from"] == 9
    assert page["has_more"] is False


def test_reached_start_row_has_no_note():
    tc = table(30, row_count=30, visible=10)
    result = controller_for(tc).read_table(TABLE_ID, start_row=10)
    assert result["first_visible_row"] == 10
    assert "start_row_note" not in result


def test_columns_only_carries_no_paging_keys():
    tc = table(3, row_count=10, visible=10)
    result = controller_for(tc).read_table(TABLE_ID, columns_only=True)
    assert result["columns_only"] is True
    assert "has_more" not in result
    assert "next_start_row" not in result


@pytest.mark.parametrize("value, blank", [
    (None, True), ("", True), (" ", True), (False, True),
    ("0", False), ("A", False), (True, False), (0, False),
])
def test_blank_cell(value, blank):
    from mcp_sap_gui.tables import _is_blank_cell
    assert _is_blank_cell(value) is blank
