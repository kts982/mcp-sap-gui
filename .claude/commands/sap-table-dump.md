Read ALL rows from the table on the current SAP screen, handling pagination for both ALV grids and TableControls.

The user wants: $ARGUMENTS

Steps:
1. Connect to the existing SAP session using `sap_connect_existing`
2. Get screen info with `sap_get_screen_info` to confirm we're on the right screen
3. Discover screen elements with `sap_get_screen_elements` to find the table element ID
4. Identify the table — look for elements with type containing `GuiGridView` (ALV) or `GuiTableControl`
5. Read the table with `sap_read_table` using a generous `max_rows` (e.g., 500)
6. Check the `table_type` in the response:

**If GuiGridView (ALV):**
- ALV grids handle scrolling internally — one `sap_read_table` call gets all rows up to `max_rows`
- If `total_rows` > `rows_returned`, increase `max_rows` and re-read
- Get column info with `sap_get_column_info` for proper column headers

**If GuiTableControl:**
- One read returns at most the visible rows, so read page by page:
  a. Start with `sap_read_table(table_id, start_row=0)` and collect the rows
  b. While `has_more` is true, read again with `start_row` = the response's `next_start_row`
  c. Stop when `has_more` is false. Do not scroll by hand and do not add `max_rows` to `start_row`: both repeat or skip rows
- `empty_rows_from`, when present, is the row where the data ends. `total_rows` counts empty padding rows too, so it is usually more than the real entries
- A page with a `start_row_note` and no rows could not be reached (for example with read-only scripting, which allows no scrolling): tell the user which rows were not read

After collecting all data:
- Present the data as a well-formatted markdown table
- Include column headers (use titles from `sap_get_column_info` if available)
- Report total row count and any truncation
- If the user provided specific filter criteria, highlight matching rows
