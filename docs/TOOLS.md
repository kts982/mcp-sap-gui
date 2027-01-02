# Tool Catalog

`mcp-sap-gui` currently exposes **64 MCP tools**. This page is the reference for developers and for anyone who wants to know what the assistant can call; how to use the server is in [Getting started](GETTING_STARTED.md).

Two practical rules:

- Start with discovery instead of guessing IDs.
- Start table work with `sap_read_table`, then branch into ALV- or TableControl-specific tools as needed.

ID handling:

- Pass normal SAP GUI IDs such as `wnd[0]/usr/...`, `wnd[0]/tbar[1]/btn[8]`, or `wnd[0]/mbar/menu[3]/menu[0]`.
- Full session paths such as `/app/con[0]/ses[0]/wnd[0]/usr/...` are accepted and normalized automatically.
- Docking containers sit beside the user area, not inside it: the dialog-structure tree of a view cluster (SM34, most IMG activities) is under `wnd[0]/shellcont/...`. `sap_get_screen_elements` lists them as `docking_containers`; pass `container_id="wnd[0]"` with `max_depth=1` to see all top-level areas of a window. Switch views in such a tree with `sap_double_click_tree_item(tree_id, node_key, "Column1")`. The tree reacts only to item double-clicks, so `sap_double_click_tree_node` is sent as one there (`sent_as`).
- Malformed IDs are rejected before they reach SAP GUI scripting.

## Policy Profiles

Every tool is tagged `read` or `write`, and `--profile exploration|operator|full` decides which ones the assistant sees: [Profiles](CONFIGURATION.md#profiles). The profile applies to every chat the server serves; there is no per-chat profile (MCP 2026-07-28 does not allow a tool list that varies per client).

## Confirmation Points

A confirmation point is a category of write operations that waits for the user's approval (MCP elicitation) before the server executes it. The gate is server-side middleware, so it holds regardless of what the agent does, including inside the `--code-mode` sandbox. How the questions work, for users: [Confirmations](CONFIRMATIONS.md).

| Point | Gated tools |
|---|---|
| `save` | `sap_send_key("F11")` / `sap_send_key("Save")` and `sap_press_button` on the Save toolbar button (`wnd[0]/tbar[0]/btn[11]`). On popups (`sap_handle_popup`, or `sap_press_button` on a popup button): a Save button, Yes/OK on a popup about saving, and any answer but Cancel to a popup question the server cannot read. Always on: no option and no tool turns it off. A rule per SAP system can replace the question ([`save`](SYSTEM_RULES.md#save)) |
| `transactions` | `sap_execute_transaction` |
| `batch_fields` | `sap_set_batch_fields`, and `sap_act` with two or more steps that write a field or a cell |
| `field_writes` | `sap_set_field`, `sap_modify_cell`, `sap_set_textedit`, `sap_select_checkbox`, `sap_select_radio_button`, `sap_select_combobox_entry`, and `sap_alv_cell_action` with `set_checkbox` |
| `all_writes` | Every `write`-tagged tool. Deliberately strict and noisy: many write tools only select, scroll or navigate. Under `all_writes`, `sap_send_key("F11")` prompts twice — once for the category, once for the unchanged save gate |
| `attach` | `sap_connect_existing`: the user picks the SAP session in a choice dialog listing every open session (system, session number, client, user, transaction, window title), unless the call names a system with exactly one open session. Declining attaches nothing; a client without dialogs gets an error telling the agent to ask in the chat and pass `system` |

A step of `sap_act` belongs to the same points as the tool it stands for, and `save` counts for its `key`, `press` and `answer` steps too. A question from a point shows the whole list of steps.

Activate points per session with `sap_set_confirmation_points`, or for every session with `--confirm POINT [POINT ...]`. Adding a point is silent; removing a session point asks the user first and a declined removal keeps it. Points set by `--confirm` and the `save` point can never be removed.

An accepted call's result carries `confirmed_by_user: true`, so the agent, which never sees the prompt, can tell an approved write from an ungated one. A save that a script approved under `--client-approves save` carries `confirmed_by_launch: true` instead ([Scripted clients](CONFIRMATIONS.md#scripted-clients)). A save on a system whose rule says that nobody is asked carries `save_question: "not_asked"` and neither of the two ([Saves without a question](SYSTEM_RULES.md#saves-without-a-question)). Declining returns an error and nothing is executed. Clients without elicitation support fail closed: the gated call errors rather than running unconfirmed, and a point activated there cannot be removed again. Which clients show the questions, the rules for answers that come too fast or after the screen changed, and the audit outcomes: [Confirmations](CONFIRMATIONS.md).

Points are scoped to the MCP session, not the SAP connection: they survive `sap_disconnect` and a later reconnect.

A save goes only to the screen it was approved for: the screen, system, client, user and session are read again just before the save is sent, and if they changed the result is `status: cancelled`, `action: changed` (nothing sent).

Known gap: menu paths (Table View → Save), ALV / application-toolbar Save buttons, application functions that post, and function codes typed into the command field are not mapped to the `save` point: the server recognises a save by how it is sent, not by its effect ([Confirmations](CONFIRMATIONS.md#known-gaps)). On a system whose rule says `"save": "deny"` they are refused where their text, icon or function code shows what they do ([What `deny` refuses](SYSTEM_RULES.md#what-deny-refuses)).

## Connection

Preferred usage: use `sap_connect_existing` when the user is already logged in to SAP. Use `sap_connect` mainly for SSO flows or to open the SAP login screen before the user completes manual login.

| Tool | Description |
|------|-------------|
| `sap_connect` | Connect to an SAP system by SAP Logon entry name. The logon data comes from the environment variables `SAP_USER`, `SAP_PASSWORD`, `SAP_CLIENT` and `SAP_LANGUAGE` ([Configuration](CONFIGURATION.md#environment-variables)); a password is never a tool parameter. The response carries `client_declared_dialogs` and, with rules per SAP system, `rules`, as `sap_connect_existing` does |
| `sap_connect_existing` | Attach to an already open SAP session (SAP Logon or SAP Business Client), by `connection_index` / `session_index` or by `system` (`DEV` or `DEV/100`) when the user named it: one open session on it is attached; with several, the indexes pick one of them; otherwise an error lists what is open. The response says how the session was chosen (`chosen_by`) and whether the client declared that it can show the server's questions (`client_declared_dialogs`; `false` comes with `client_dialogs_note`, which tells the agent to tell the user at once that a save will be refused here). With rules per SAP system it also carries `rules` (see `sap_get_session_info`). The audit log records an `attach` event |
| `sap_list_connections` | List all currently open SAP connections and sessions, incl. SAP Business Client; reports `host` and `scripting_disabled`, and per session its system, client, user, transaction, `session_number` and window `title` |
| `sap_get_session_info` | Get current session metadata like system, client, user, transaction, and screen, plus the SAP GUI release (`sap_gui_version`, e.g. `8.10 PL0`) and whether the server allows only read-only scripting (`scripting_read_only`). Where a rules file sets `transactions` or `save` for some system, also `rules`: the system the rules were looked up by, every layer a transaction has to pass there with the file that set it, and the rule for a save. A `deny` comes with a note that tells the agent to leave saves to the user and to say so at once ([What the assistant is told](SYSTEM_RULES.md#what-the-assistant-is-told)) |
| `sap_disconnect` | Disconnect from the current SAP session. Closes only the sessions this server opened (the `sap_connect` session and `/o` windows opened from it); attached sessions are left open |
| `sap_set_confirmation_points` | Choose which write categories need blocking user approval for this session (see [Confirmation Points](#confirmation-points)) |

## Navigation

| Tool | Description |
|------|-------------|
| `sap_execute_transaction` | Execute a transaction code such as `MM03`, `VA01`, or `/SCWM/MON` subject to the active [transaction policy](SECURITY_GUIDE.md#transaction-policy). A bare `/n` leaves the current transaction; on the start screen of a SAP Business Client session it is not sent, because it would close the tab, and the result says so in `note` |
| `sap_send_key` | Send SAP keys such as `Enter`, function keys, `Back`, `Save`, `Shift+F11`, `Shift+F12`, or `Ctrl+F` / `Ctrl+G` / `Ctrl+P`; `F11` / `Save` requires explicit confirmation via elicitation-capable clients, unless a [rule per SAP system](SYSTEM_RULES.md#save) says otherwise. A key the screen does not accept is not sent: the response lists `available_keys`. The key goes to the window on top, a popup when one is open; on a popup that looks like a save prompt or whose question cannot be read, a key that would answer it is refused (`error_code: popup_needs_an_answer`), while `F12`, `F1`, `F4` and a key whose own button on the popup is Cancel or Back are sent |
| `sap_get_screen_info` | Read current screen info including transaction, program, screen number, title, status, and active window. `message_has_long_text` / `message_as_popup` appear when set, and so do `subscreens` (the sub-screens on the window as `program:dynnr`, outer first: an RF step, a tab page or a detail area, which `program` / `screen_number` do not show), `cursor` (the ID of the field the cursor is in; a redisplay without a message, e.g. for an empty required field, moves it) and `buttons` (the pushbuttons with a text in the main window's user area as `{ID: text}`: RF menu pages differ only in these, and an F-key button can change its meaning, "F1 Logoff" or "F1 Save"; left out above 15 buttons). Every action response carries the same screen info |
| `sap_look` | See the whole screen in one read: fields with their labels and values, checkboxes and radio buttons, tabs, enabled buttons, grids, tables and trees, and the keys the screen accepts. With a popup open it shows the popup only. See [One Read Of The Screen](#one-read-of-the-screen) |
| `sap_act` | Do several steps on the screen in one call: fill fields, then one action, and get the next screen back. Each step is checked, asked about and logged like the single tool it stands for. See [Several Steps In One Call](#several-steps-in-one-call) |
| `sap_assert` | *Experimental.* Compare values on the screen with expected ones: `passed`, `failed` or `error` for each. Reads only. See [Checks With A Verdict](#checks-with-a-verdict) |

## Fields And UI Elements

| Tool | Description |
|------|-------------|
| `sap_read_field` | Read a field value with metadata. For a dropdown, `value` is the selected entry's text and `key` its key; for a radio button or checkbox, `selected` says whether it is selected |
| `sap_set_field` | Set a field value. On a dropdown (`cmb`) the value selects the entry by its key or its text |
| `sap_press_button` | Press a button. On the status bar (`wnd[0]/sbar`) it opens the message's long text, which shows as a list popup (`sap_read_list(window_id="wnd[1]")`) |
| `sap_select_menu` | Select a menu item or submenu |
| `sap_select_checkbox` | Select or clear a checkbox. One that is only shown is refused (`not_changeable`) |
| `sap_select_radio_button` | Select a radio button. One that is only shown is refused (`not_changeable`) |
| `sap_select_combobox_entry` | Select a combobox entry by key, visible text, or both as shown with SAP GUI's "show keys" option (`1 DD.MM.YYYY`) |
| `sap_select_tab` | Select a tab strip tab |
| `sap_get_combobox_entries` | List combobox entries, with the current key and text; also of a dropdown control such as the object type in SE80 |
| `sap_set_batch_fields` | Set multiple fields in one call, with optional `validate` and `skip_readonly` support for safer form fill. Returns counts and lists only the fields that did not succeed (`verbose=true` lists all). Works on table-control cells via the `cell_id` templates from `sap_read_table(columns_only=true)`, and on dropdowns (key or text) |
| `sap_read_textedit` | Read a multiline text editor, or the source in the ABAP editor (SE38, SE37, SE24), there 500 lines at a time: go on with `start_line` = `next_start_line` |
| `sap_set_textedit` | Set a multiline text editor. Not the ABAP editor: its source is only read |
| `sap_set_focus` | Set focus to a screen element. The focus is read back: when SAP GUI left it on another element the result is an error with `error_code: focus_not_set` and `focus` (the element that has it), as SAP Business Client does while another application is the active window. A success carries `focus` when another element than the one named has it (a table control passes it to a cell) |

## Tables And Grids

`sap_read_table` auto-detects whether the control is:

- `GuiGridView` for ALV-style grids
- `GuiTableControl` for classic SAP table controls

### Shared Table Tools

| Tool | Description |
|------|-------------|
| `sap_read_table` | Read rows and columns from a table or grid. With `columns_only=true` a TableControl also reports each column's `cell_type` and a `cell_id` template (`{row}` = zero-based visible row). Columns of a table without rows are flagged `name_is_title`: no cell exists yet to read the technical name from. A TableControl's `total_rows` counts its empty lines too (SM30 pads the view): the read stops at the first empty row with no data below it and reports its index as `empty_rows_from`, where the data ends. On a TableControl, `start_row` (0 included) scrolls there first; without it the read starts where the table is scrolled now, e.g. after "Position...". One read returns at most the visible rows: page with `start_row=next_start_row` while `has_more` is true. The rows start at `start_row`, also on the last page, where the table cannot scroll that far and `first_visible_row` (the row on top) is above it; a page that could not start there has no rows and a `start_row_note`. An ALV read that cannot scroll (read-only scripting) stops at the rows on screen and reports `unread_from_row`. An ALV read also reports, when set, the grid's `title` and its selection, which toolbar and menu functions act on: `selected_rows` in SAP's form (`"1,2,4-8,10"`) with `selected_row_count`, `selected_cells`, `selected_columns`. When the grid's layout has totals lines, the read reports `totals_lines` (`highest_level`, `above_entries`) and marks each total or subtotal row with `_total_level` (1 = innermost subtotal, the highest = overall total): such a row is a sum, not a record, and `total_rows` counts it; `_collapsed` marks a subtotal whose group is closed, so its records are not in the grid. What could not be read is said: requested column names the table does not have in `unknown_columns` (none known: an error listing the table's names), cells that could not be read as null values listed in `unreadable_cells` (ALV) or `unreadable_rows` (a whole TableControl row), with a `warning` |
| `sap_select_table_row` | Select a row. A table control without row markers refuses it (`row_not_selectable`) |
| `sap_double_click_cell` | Double-click a cell. In a table control the cell gets the focus and F2 is sent; when SAP GUI left the focus elsewhere, F2 is not sent and the result is an error with `error_code: focus_not_set` |
| `sap_modify_cell` | Modify an editable cell; one that takes no input is refused (`cell_not_changeable`). On a TableControl it scrolls to the row first and refuses if the row is still not visible afterwards, instead of writing another row |
| `sap_set_current_cell` | Set the focused cell. In a table control an error with `error_code: focus_not_set` when SAP GUI left the focus elsewhere |
| `sap_get_column_info` | Get column names, titles, and metadata (ALV: data type and key flag; table control: cell type and cell ID template) |
| `sap_get_current_cell` | Get the current focused cell |
| `sap_select_multiple_rows` | Select multiple rows. A grid has exactly these selected afterwards, a table control these and the ones selected before. A row without a marker is refused (`row_not_selectable`) |

### ALV Grid Tools

| Tool | Description |
|------|-------------|
| `sap_get_alv_toolbar` | List the toolbar buttons of an ALV grid, or of a toolbar that is a control of its own (the form view of the Warehouse Monitor, SE80) |
| `sap_press_alv_toolbar_button` | Press a button of an ALV grid's toolbar, or of a toolbar that is a control of its own. A menu button opens its menu and the response lists `menu_items` (text and function code). One that is not active is refused (`button_not_active`) |
| `sap_select_alv_context_menu_item` | Select an ALV context menu item by function code, text or position. An entry the open menu does not have is refused (`no_such_menu_item`); with no menu open SAP GUI runs a function code it knows and says nothing about one it does not |
| `sap_get_cell_info` | Read detailed ALV cell metadata: editable, cell type (checkbox, dropdown, button), error/warning state, F4 help, hotspot |
| `sap_alv_cell_action` | Act on one cell: `click` a hotspot, `press_button`, `set_checkbox`, `f4` (value help), `enter` (send the grid's changes to the application for checking), `context_menu` (open the cell's menu; the response lists `menu_items`) and `toggle_total` (open or close a subtotal's group). A cell that is not what the action needs is refused before anything is sent (`status: rejected`): a click on a cell that is no hotspot would fail with a bare error, and a checkbox write to a cell that is no checkbox would change nothing without saying so. The cell's row is brought on screen first, because a click on a row that is not on screen only scrolls there. `set_checkbox` falls under the `field_writes` confirmation point |
| `sap_select_alv_columns` | Select columns by name (comma-separated; `""` clears). The grid's Total, Subtotals, Sort and Filter functions act on the selected columns. A name the grid does not have selects nothing |
| `sap_press_column_header` | Send a click on a column header to the application. It neither selects the column nor sorts by it: use `sap_select_alv_columns` and the grid's own function |
| `sap_select_all_rows` | Select all ALV rows |

### TableControl Tools

| Tool | Description |
|------|-------------|
| `sap_scroll_table_control` | Scroll a classic table control to a row position. `position` is the row SAP actually put at the top, which can differ from the one asked for (`requested_position` and a `note` then say so); cell IDs count visible rows from there |
| `sap_get_table_control_row_info` | Read row metadata from a classic table control |
| `sap_select_all_table_control_columns` | Select or clear all column headers in a classic table control. One that takes a single column or none refuses it (`columns_not_selectable`) |

## Popup, Toolbar, And Shell

| Tool | Description |
|------|-------------|
| `sap_get_popup_window` | Read popup title, text, buttons, and classification so the agent can tell confirmation from information, warning, error or input-required dialogs. A popup whose body is a classic list (an F4 hit list, a note, a message's long text) is classified `list`: its lines are not in `texts`, read them with `sap_read_list`. The F4 calendar is `date_picker`, the F4 time picker `time_picker` (with its dropdown IDs and the time shown); none is ever auto-handled. SAP's message popup is only auto-confirmed when its icon shows an information message, so a warning in any logon language is not. Radio buttons and checkboxes in `interactive_elements` carry `selected`. Changeable inputs that already hold a value, and changeable radio buttons and checkboxes that are selected, are listed as `prefilled_inputs` with a notice: confirming accepts them as they are. SAP's confirmation popup draws its question in an HTML viewer: with the Internet Explorer browser control its text is in `texts`; with Edge (the default) the popup says `question_readable: false`, and `sap_screenshot` shows the question |
| `sap_handle_popup` | Read and act on popups in one call, including `confirm`, `cancel`, `press`, and safe `auto` handling with post-action verification. `cancel` presses a Cancel button or F12, never No (on a save prompt No drops the changes). `press` takes the button whose text is exactly `button_text`, else the only one that contains it; where several do, nothing is pressed (`error_code: no_such_button`). When the Enter or F12 fallback leaves the popup as it was, the result is `action: "no_effect"`. After an action the result keeps the popup's title, texts and entered values and drops its now-dead element IDs |
| `sap_get_toolbar_buttons` | List standard SAP toolbar buttons |
| `sap_read_shell_content` | Read content from shell-based controls such as HTML viewers (page text only with the Internet Explorer browser control; the Edge control, e.g. the F1 Performance Assistant, is reported as not readable) |
| `sap_read_list` | Read a classic ABAP list (`WRITE` output, F4 hit lists) as lines of text, with list colours and paging. `with_ids=true` gives each line with the ID to set the focus on (`id`, `text`). One page is ~500 label elements to discovery; this returns the lines |

Every action tool also reports a popup that it opened: `screen.popup` (`look.popup` after `sap_act`) carries the classification, texts, button labels and any `prefilled_inputs`, so the values are visible before the agent decides how to respond.

## Trees

| Tool | Description |
|------|-------------|
| `sap_read_tree` | Read nodes, hierarchy, and values from a tree |
| `sap_expand_tree_node` | Expand a folder node |
| `sap_collapse_tree_node` | Collapse a folder node |
| `sap_select_tree_node` | Select a tree node |
| `sap_double_click_tree_node` | Double-click a tree node |
| `sap_double_click_tree_item` | Double-click a specific item in a tree row |
| `sap_click_tree_link` | Click a hyperlink inside a tree row |
| `sap_find_tree_node_by_path` | Resolve a node key from a path of positions (`2\1\2`), not of node texts |
| `sap_search_tree_nodes` | Search tree nodes by text |
| `sap_get_tree_node_children` | Get direct children of a node, optionally expanding first |

## Discovery

| Tool | Description |
|------|-------------|
| `sap_get_screen_elements` | Enumerate screen elements, optionally by container or filter. Reports `docking_containers` when the window has any, and `depth_limited` (`containers_cut_off`, up to three `examples`; a `note` when the result is empty) when `max_depth` stopped inside containers that still have children: raise `max_depth`, or pass an example as `container_id`. Menus are left out of it unless the scan started in the menu bar. A table control is one element, and a classic list is reported under `lists` without its cells (`expand_tables=true` lists the cells of both); a dropdown reports its selected `key` and the entry's text, a radio button or checkbox `selected`, a shell (type `GuiShell`) its `subtype` (`Tree`, `GridView`, `TextEdit`, ...). `type_filter` finds a shell by its class (`GuiTree`, `GuiGridView`), its bare subtype, or every shell by `GuiShell`; IDs are returned in the short `wnd[0]/...` form |
| `sap_screenshot` | Capture a screenshot of the active SAP window. What to ask for, with examples: [Screenshots](SCREENSHOTS.md). `save_path` also writes a full-resolution PNG (never overwrites an existing file) and returns its path and pixel size; `inline=false` skips the image when only the file is needed. The window is rendered by its handle (needs the `screenshots` extra), so other windows and tabs do not show up, and SAP GUI stays where it is, also behind another window. Without the extra, plain SAP GUI takes the image itself (`HardCopy`): that brings its window to the front, and in a rare case the image showed the application in front of it. In Business Client there is no such second way. A minimized window or a hidden Business Client tab is refused. The result's `capture` is `printwindow` or `hardcopy`. For evidence (needs `save_path`): `highlight` frames targets in red, `mask` blacks them out (nothing is saved if one cannot be found), `caption` adds a strip with your text, `include_context=true` adds system, client, user, transaction and time to it (needs a caption; off by default: it exposes the user ID), `isolate=true` blacks out everything outside the highlighted areas. A target is an element ID, or for an ALV grid `{"id": "<grid id>", "column": "MATNR", "row": 3}` (a visible cell, row 0-based; `row` left out, the visible part of the column). A target needs a size and must lie inside its container (the user area, the grid) and the captured window (the popup, when one is open), or nothing is saved; a cell partly scrolled out of view is masked where it shows and refused for `highlight` and `isolate`; the targets are read again after the capture and the call is refused if they moved or if the image is not the size SAP reports for the window (a maximized window on plain SAP GUI comes without its invisible frame, which is accepted). `mask` blacks out the named elements only: the same value in the title or the status bar stays visible, and the agent can still read the field with the other tools |

## Preview

| Tool | Description |
|------|-------------|
| `sap_preview` | Show the user a read-only preview of the current screen (screenshot, transaction, session, status bar) together with `pending_fields`, the values the agent is about to write. Call it before batch fills or `F11` / Save, or whenever the user asks to see what is about to happen |

`sap_preview` never writes and never saves; it does not replace the `F11` / Save
confirmation, which stays enforced in `sap_send_key`. Every client receives the
written summary plus the screenshot as an image block. Clients that support the
MCP Apps UI extension instead receive a rendered card carrying the screenshot
and the pending-values table (requires the optional `apps` extra; see
[Preview cards](CONFIGURATION.md#preview-cards) for offline deployments). Values whose field name looks sensitive (`PWD`, `BCODE`,
`PASSWORD`) are rendered as `***` in both.

## Workflow Guidance

| Tool | Description |
|------|-------------|
| `sap_get_workflow_guide` | Return structured, step-by-step guidance for a supported workflow such as `search_help`, `table_export`, or `spro_navigate` |

## Transaction Guidance

| Tool | Description |
|------|-------------|
| `sap_get_transaction_guide` | Return a generic, read-first guide for a supported transaction: `/SCWM/MON` (aliases `SCWM/MON`, `warehouse monitor`) or `SM30` for table/view maintenance and view clusters (aliases `SM34`, `table maintenance`, `view cluster`) |

## Recommended Usage Patterns

### New Or Unfamiliar Screen

1. `sap_look`
2. Then read or set fields with the IDs it gives
3. `sap_get_screen_elements` for what it leaves out: the menus (`container_id="wnd[0]/mbar"`), or the rest of a very large screen (`left_out`)

### One Read Of The Screen

`sap_look` returns the keys of `sap_get_screen_info` and these sections. An empty section is left out.

| Section | What it holds |
|---------|---------------|
| `screen_id` | A fingerprint of the screen with its contents. A later look gives the same one only when nothing changed: another value in a field, a scrolled table, a sorted grid, a popup or a new logon gives another. SAP's message does not count |
| `fields` | Input fields and dropdowns: `label`, `value`, `key` (dropdowns), `required`. The value of a password field is `***` |
| `display` | Display-only fields that hold a value |
| `choices` | Checkboxes and radio buttons, with `selected` |
| `tabs` | The tabs of a tab strip; the open one has `selected` |
| `buttons` | Enabled buttons with their text or tooltip. The standard toolbar of the main window is left out except for its page buttons: `keys` says the same |
| `texts` | Labels that name none of the elements above, and frame titles |
| `controls` | Grids, table controls, trees, classic lists, editors: `id`, `kind` and, for a grid or table, `rows`, `first_visible_row`, `selected_rows` when there are any (of a table control: among the rows shown; `null` when it could not be read), `selected_columns` when there are any, and of a grid `columns`; for a tree `nodes` (how many are loaded) and `selected_node`. Read their content with the table, tree, list and shell tools. A checkbox in a cell: `sap_read_table` gives true or false in a table control, `sap_get_cell_info` gives `checked` in a grid; for a toolbar that is a control of its own `toolbar_buttons`, the active ones by ID; for the ABAP editor `lines`; for a dropdown or an input field that is a control of its own (SE80) its `value`, which a `set` step of `sap_act` changes |
| `popup` | With a popup open: its texts, classification and warnings, as in `sap_get_popup_window`, without the labels and the filled inputs that `fields` and `choices` show. `texts` and `display` then hold only what is not in there |
| `keys` | The keys `sap_send_key` can send that the screen accepts |

`fields`, `display`, `choices`, `tabs` and `buttons` are grouped by container, so that a long container ID is said once. The ID of an element is the group, `/` and the name: `"wnd[0]/usr": {"ctxtMATNR": ...}` is `wnd[0]/usr/ctxtMATNR`.

A label is found by its position, left of the field on the same line. A SAP GUI before 7.70 PL3 gives no positions: there a label is found by its name only, and some fields have none. Up to 100 fields, 80 buttons and 60 choices are shown; `left_out` counts the rest. `window_on_top` appears when the window on top is not the active one; the sections then show the one on top.

What the `screen_id` does not notice: a row selected in a table control and scrolled out of sight, the nodes of a tree except the first one shown and the selected one, the cells of a grid beyond the first five rows and six columns shown, a changed line of the ABAP editor beyond the 60 from the first one shown, more than 200 checkboxes and radio buttons in table controls and classic lists, and on a SAP GUI before 7.70 PL3 every cell of those two.

### Several Steps In One Call

`sap_act` takes the `screen_id` of the last look and a list of up to 20 steps:

```json
{"screen_id": "957cf1c75c4f7b64", "steps": [
  {"set": "wnd[0]/usr/ctxtMATNR", "value": "M-01"},
  {"set": "wnd[0]/usr/chkLOCKED", "value": true},
  {"key": "Enter"}]}
```

| Step | Stands for |
|------|------------|
| `set` with `value` | `sap_set_field` (text fields, dropdowns, table cells), `sap_select_checkbox` (true or false), `sap_select_radio_button` (true), `sap_set_textedit` |
| `focus` | `sap_set_focus` |
| `press` | `sap_press_button`, `sap_select_tab` |
| `key`, `menu`, `start` | `sap_send_key`, `sap_select_menu`, `sap_execute_transaction` |
| `answer` | `sap_handle_popup`: `"confirm"`, `"cancel"` (never No), or the text of a button |
| `cell` with `row`, `column` and `value` | `sap_modify_cell`; with true or false the checkbox of a grid cell (`sap_alv_cell_action`) |
| `cell` with `row`, `column` and `do` | `focus` (`sap_set_current_cell`), `double_click` (`sap_double_click_cell`), and in a grid `click`, `press`, `f4`, `context_menu`, `toggle_total`, `enter` (`sap_alv_cell_action`; `enter` can do without a cell) |
| `rows` with `select` | `sap_select_multiple_rows` for a list of row numbers, `sap_select_all_rows` for `"all"`. A grid has exactly these rows selected afterwards (`[]` clears), a table control these and the ones selected before |
| `columns` with `select` | `sap_select_alv_columns` for a list of names, `sap_select_all_table_control_columns` for `"all"` |
| `toolbar` with `button`, `item` or both | `sap_press_alv_toolbar_button`; with `item`, a function code or text of its menu, `sap_select_alv_context_menu_item`. `item` alone chooses from the menu that is open |
| `scroll` with `to` | `sap_scroll_table_control` |
| `node` with `node_key` and `do` | `expand`, `collapse`, `select`, `double_click`, and `click` for a link (`sap_expand_tree_node` and so on). `item` names the column for `double_click` and `click` |

- What goes to SAP is the last step of a list, so a list has one such step at most: `press`, `key`, `menu`, `start`, `answer`, `toolbar`, `scroll`, a `cell` step with a `do` other than `focus`, and a `node` step other than `select`. The answer has the next screen (`look`, with its own `screen_id`).
- When the screen is not the one of the `screen_id` any more, nothing is done and the answer has the screen as it is now.
- The whole list is checked before its first step: a list with a transaction the policy blocks, a target below a popup, an answer the popup does not have, or an element, row, column or tree node that is not there, does nothing at all.
- `rows`, `cell` and their numbers are counted from 0 in the whole table, as `sap_read_table` gives them. In a table control the row has to be on the screen; `scroll` brings it there. Reading or scrolling a grid does not use up the `screen_id`; scrolling a table control does, because the same cell ID is then another record.
- `"expect": {"VBELN": "80001234"}` on a `cell` step, or on `rows` with one row, names what you read in that row. When the row holds something else by then, the step is not done (`row_not_as_expected`), and `found` has what stands there: the table was sorted or read again in the meantime.
- The rules are those of the single tools: read-only mode, transaction policy, rules per SAP system, confirmation points. A confirmation point asks once and shows every step. The audit log has a line for each step under its tool's name, and one for the list.
- A save (`F11`, the Save button, a popup answer that may save) asks the user as its own tool does, so it is sent as the only step. After other steps the list stops before it, with `error_code: asks_the_user`: the fields are filled, and the save is the next call. Where a [rule per SAP system](SYSTEM_RULES.md#save) sends saves without a question, it can end a list.

`outcome` says what came of it, and `steps` has `ok`, `failed` or `not_run` for each step:

| `outcome` | Meaning |
|-----------|---------|
| `done` | Every step ran |
| `sap_error` | Every step ran, and SAP answered with an error message. It is in `look`. A message that stood there before does not count for a step that may have stayed on the PC, such as a checkbox |
| `stopped` | A step was refused, the user said no to it or has to be asked before it, or the screen changed under the list. A checkbox, a radio button or a dropdown can run an action of the program at once. When the screen, its fields, or the cells of a table that the steps act in are different afterwards, the steps after it are not done |
| `refused` | Nothing was done |
| `unknown` | The step that goes to SAP failed, but may have reached it. Read `look` before repeating it |

`stopped`, `refused` and `unknown` are MCP errors, also with `--no-strict-errors`.

With [`--compact-tools`](CONFIGURATION.md#short-tool-list) the tools in the right column of the step table are not in the list; `sap_act` stands for them.

`checks` takes checks in the form of `sap_assert` (next section) and makes them on the screen the steps led to, when every step ran: also after a `sap_error`, which can be what a test expects. The answer then has `checks` and `all_passed`; `outcome` stays what it is. When a step was not done, `checks` is `not_run`. A check that cannot be read as one refuses the whole call before its first step.

### Checks With A Verdict

`sap_assert` compares up to 50 values on the screen with expected ones. It is for test steps and test evidence: the server compares, not the model, so the result is the same every time, and the verdicts stand in the [audit log](SECURITY_GUIDE.md#audit-log). It is experimental: its form can still change.

```json
{"checks": [
  {"field": "wnd[0]/usr/ctxtWAERS", "expected": "EUR"},
  {"field": "wnd[0]/usr/chkLOCKED", "expected": false},
  {"field": "wnd[0]/sbar", "contains": "has been saved"},
  {"cell": "wnd[0]/usr/cntlGRID1/shellcont/shell", "row": 0, "column": "PRICE",
   "expected": 1234.5, "tolerance": 0.01},
  {"row_count": "wnd[0]/usr/cntlGRID1/shellcont/shell", "expected": 3}]}
```

| What is checked | How |
|---|---|
| `field` | A text field, a label, the status bar (`wnd[0]/sbar`), the title of a window (`wnd[0]`), a text editor; a dropdown by the key or the text of its entry; a checkbox or a radio button with `true` or `false` |
| `cell` with `row` and `column` | A cell of an ALV grid (column by its technical name) or of a table control (by its name, or by its title when only one column has it) |
| `row_count` | The rows of a grid, totals lines included, or of a table control, empty lines included |

- **A text** (`"1234"`) is compared exactly, upper and lower case and leading zeros included. Only the blanks around it do not count. `contains` in place of `expected` asks whether the text has this in it.
- **A number** (`1234.5`, without quotes) is compared as a number: `1.234,50`, `1 234,50` and `12,50-` are read as SAP writes them. `1.234` can be one number or the other, depending on the user's settings in SAP: this is never guessed, and the check is an `error` until `decimal_separator` (`"."` or `","`) says which. `tolerance` allows a difference.
- **`row` counts from 0 from the top of the table**, as in `sap_read_table`. A table control is not scrolled: its row has to be on the screen. A grid is scrolled to the row and back.

| `verdict` | Meaning |
|---|---|
| `passed`, `failed` | The value was read and compared; `actual` shows it |
| `error` | It was not compared, and `error` says why: the element is not there or has no value of its own, the value is no number, a checkbox was compared with a text, a key of the check is misspelt. The other checks are made all the same |

`all_passed` is true only when every check passed. A failed check is a result and no MCP error.

**What `passed` says:** the element you named showed this value at this moment. It does not say that the process is right, and a later screen can show something else. Two things to watch for with a message in the status bar: `contains` with a short text also passes on the opposite (*saved* is in "could not be saved"), and the bar keeps its message until the next step that goes to SAP.

### Popup Handling

1. Check `active_window` in tool responses: it is in `screen`, and in `look` after `sap_act`
2. If it is not `wnd[0]`, a popup is open. After `sap_act` and `sap_look` its texts, buttons and classification are in `popup`; otherwise call `sap_get_popup_window`
3. Use the popup `classification` before acting; `input_required` and risky `confirmation` popups should usually stay human- or agent-reviewed
4. Use `sap_handle_popup(action="auto")` only for clearly informational popups you want dismissed safely

### A Session That Opens Beside Yours

A hotspot, a "Navigate to..." function or a menu entry can show a document in a SAP session of its own. The session the agent is in then looks unchanged. The user can open a session too, at any time.

1. Check `new_sessions` in the `screen` of a response (in `look` after `sap_act`): each entry names a session that appeared on the connection (`session_id`, `transaction`, `title`)
2. The agent is still bound to the session it was in: nothing moves on its own. Do not repeat the action, or a further session opens (SAP allows six by default)
3. Tell the user. The report does not say who opened the session, and gives no index to attach with: attach to it only when the user asks, with current indexes from `sap_list_connections`

A session is reported once, with the first response that carries `screen` after it appeared. It shows after the action has returned (0.5 to 0.7 seconds on a local system, 3 to 5 seconds on a remote one), so the action's own response usually does not have it yet. No action waits for it: when an action that should have opened a document seems to have done nothing, call `sap_get_screen_info` before repeating it.

### Table Handling

1. Start with `sap_read_table`
2. Check `table_type`
3. Use ALV-specific or TableControl-specific tools if needed
4. Page through a long table: one call returns at most 500 rows (`max_rows`, 100 by default). A higher value is lowered to 500, and the result says so in `capped_to`. The same limit holds for `max_nodes` of `sap_read_tree` and `max_results` of `sap_search_tree_nodes`

### Form Fill

1. Use `sap_act` to fill the fields and send Enter or press a button in one call, or `sap_set_batch_fields` for the fields alone, instead of repeated single-field writes
2. With `sap_set_batch_fields`: `skip_readonly=true` when the screen may include display-only fields, and `validate=true` when you want SAP to process the input with Enter and return post-validation screen feedback

### SPRO Or Tree Navigation

1. Never `sap_read_tree` the SPRO tree: it has more than 1,000 nodes. `sap_read_tree` suits small trees.
2. Expand the parents with `sap_get_tree_node_children(expand=true)`, then `sap_search_tree_nodes`, which searches expanded nodes only.
3. Run an IMG activity with `sap_click_tree_link(tree_id, node_key, "2")`; column `"1"` opens its documentation. A double-click does not run it.
4. In a view cluster (SM34), switch views with `sap_double_click_tree_item(tree_id, node_key, "Column1")`.
5. `sap_read_tree` and the root listing of `sap_get_tree_node_children` name the tree's `events`: what the application reacts to (`link_click`, `item_double_click`, `node_double_click`, ...). A double-click selects the node first, as a mouse does, and is sent the way the tree expects (`sent_as`). Some trees (SE19's BAdI implementation tree) number their nodes anew after every round trip: `node_keys_changed: true` in a response means read the tree again before the next tree call.

## Workflow Prompts

In addition to tools, the server provides **MCP prompts** — step-by-step workflow
guides that agents can invoke for common multi-tool SAP patterns. The
`sap_get_workflow_guide` tool exposes the same guidance in tool form for agents
that are better at discovering tools than prompts:

| Prompt | Parameter | What it guides |
|---|---|---|
| `sap_search_help` | `field_id` | F4 value help by what opens: hit list, restriction dialog, date picker, time picker, or none; dropdowns take `sap_set_field` instead |
| `sap_table_export` | `table_id` | Read all rows: schema discovery, column selection, pagination |
| `sap_spro_navigate` | `activity_name` | SPRO customizing: open tree, search/expand, execute activity |

Prompts cost zero tool count and reduce agent errors by prescribing the
correct tool sequence for patterns that are easy to get wrong.

## Related

- [What it can do](OVERVIEW.md)
- [Confirmations](CONFIRMATIONS.md)
- [Configuration](CONFIGURATION.md)
- [Clients](CLIENTS.md)
