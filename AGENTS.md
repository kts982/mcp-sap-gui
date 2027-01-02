# AGENTS.md

Guide for coding agents (and people) working on this repository. Process rules (scope, what a pull request should contain, security reports) are in [CONTRIBUTING.md](CONTRIBUTING.md); this file adds the technical ground rules. Keep personal notes in a gitignored place (`.dev/`, `.claude/`). Claude Code users can import this file from their own `CLAUDE.md` with `@AGENTS.md`.

## What this is

An MCP server (FastMCP 4.x, Python 3.11+) that drives SAP GUI for Windows through the SAP GUI Scripting API over COM (pywin32). It runs only on Windows; the test suite runs anywhere, with COM mocked.

## Layout

- `src/mcp_sap_gui/server.py`: the FastMCP app: the tools, the server instructions, the command-line flags and the middleware.
- `src/mcp_sap_gui/sap_controller.py`: `SAPGUIController`, composed from the mixins in `fields.py`, `tables.py`, `trees.py`, `discovery.py`, `look.py` (`sap_look` and its `screen_id`) and `checks.py` (`sap_assert`, and the `checks` of `sap_act`: what cannot be compared for certain is an `error`, never `passed`) on top of `controller.py` (`SAPGUIControllerBase`: connecting, sessions, screen info, GetObjectTree reads).
- `session_manager.py`: the SAP session bound to each MCP session, and the single COM thread.
- `confirmation.py`: confirmation points and the dialog helpers. `act.py`: the steps of `sap_act`: a list turned into calls of the existing tools, and the loop that runs them. Each step goes through the server's `call_tool`, middleware included, so every check is its tool's own; `_refusal_of_steps` in `server.py` checks the whole list first. On MCP 2026-07-28 a call runs again from its start when the user's answer arrives, so a step may ask about a save only when it is the whole list (`only_step` in `confirmation.py`), and no other question may come from a step. `policy.py`: the transaction policy (presets, policy file). `systems.py`: the rules per SAP system (the user's `systems.json` and the machine-wide file a registry value names). `commits.py`: what looks like a save or a post, for a system whose rule says `"save": "deny"`; a controller method that acts either has a reader there or a reason in `NOT_READ` (`tests/test_commits.py`), and nowhere else does the server judge a function by its name. `audit.py`: the JSON audit log. `doctor.py`: the report of `--doctor`. `strict.py`: failed results as MCP errors (`--no-strict-errors` turns it off). `compact.py`: `--compact-tools`, which leaves the tools of `STEP_TOOLS` (`act.py`) out of the list and nothing else: they must stay callable, because a step is a call of one. `preview.py`: `sap_preview`. `prompts.py`: workflow guides.
- `plugin/`: the plugin for Claude Code, Copilot CLI and Codex CLI, with one manifest (`.claude-plugin/plugin.json`; not the Agent Plugins format, with which Codex hides tools) and its skills; `.claude-plugin/marketplace.json` lists it. `scripts/check_plugin.py` keeps it in step with the package.
- `tests/`: pytest, no SAP GUI needed.
- `docs/`: user documentation, one page per task; `docs/TOOLS.md` lists every tool. `README.md` is also the PyPI project page, so it links by absolute GitHub URL (`https://github.com/kts982/mcp-sap-gui/blob/master/...`); `scripts/check_docs.py` checks those links against the local files.

## Setup and checks

The same commands CI runs (Windows, Python 3.11 to 3.14):

```bash
uv sync --extra dev --extra screenshots --extra code-mode --extra apps
uv run ruff check src tests
uv run pytest -q
python scripts/check_docs.py
```

## Ground rules

### Safety

- Never weaken a safety gate to make something work: the transaction policy, read-only mode, the Save confirmation (F11, the Save toolbar button, popup answers that may save) and the confirmation points. They fail closed: when a client cannot show the dialog, the call is refused. There are two exceptions, and both are the user's own setting for `save` alone. The launch option `--client-approves save` (command line only, stdio only, not with `--code-mode`): the program that starts the server answers the save question, and the result says `confirmed_by_launch`, never `confirmed_by_user`. It answers nothing but `save`, and no tool description, refusal text or server instruction names it (`tests/test_client_approves.py`). And `"save": "allow"` in an entry of the user's own `systems.json` with system and client (stdio only, not with `--code-mode`; in the machine-wide file it opens nothing): the save is sent without the question, after the same second read of the screen, and the result says `save_question: not_asked`, never `confirmed_by_*`. `_needs_no_question` in `server.py` is the one place that decides it, and no text for the assistant says how to set it (`tests/test_save_allow.py`).
- A tool that changes SAP state is registered with `annotations=_WRITE` and `tags=_TAGS_WRITE`; a read tool with `_READ_ONLY` and `_TAGS_READ`. The tags drive the policy profiles and the `all_writes` confirmation point.
- Every tool that can write the command field (`wnd[0]/tbar[0]/okcd`) checks the value against the transaction policy. Strip command prefixes such as `/n` with `str.removeprefix`, never `lstrip`.

### SAP GUI Scripting (each of these was seen live)

- Never request `Selected` through `GetObjectTree`: on SAP GUI 8.00 it ends SAP Logon. Read it over COM for each element; `_OBJECT_TREE_UNSAFE_PROPS` in `controller.py` enforces this.
- Setting a table control's `VerticalScrollbar.Position` re-renders it and invalidates COM references: find the element again with `findById` after scrolling.
- Never guess element IDs, in code or in prompts: discover them on the screen.
- `FindNodeKeyByPath` of a tree ends SAP Logon, with every window in it, when one level of the path has 20 or more characters (SAP GUI 8.10 PL1). The controller sends it nothing but numbers of up to nine digits. Before a new call passes free text to a control, try a long one on a test system.
- SAP GUI does not read an ID or a text as it is written. A NUL character ends it (`wnd[0]/tbar[0]/okcd` plus NUL plus anything is the command field; a command-field value is cut there too), and an ID is converted to the PC's ANSI code page with the Windows "best fit" mapping before the lookup: full-width forms of ASCII characters, accented Latin letters the code page lacks and the division slash arrive as their ASCII look-alikes (code page 1252, SAP GUI 8.10). So a check must never decide by an ID as written alone. Patterns for IDs take `[0-9]`, never `\d`, which matches every Unicode digit; an ID from a caller is validated (`_validate_element_id`, `_validate_window_id`: visible ASCII only), and a tool that acts on the element gets it from `_find_element` or `_find_window`, which validate and then, in `_find_by_id`, take only an element that reports the ID asked for (`_require_id`). `_find_by_id` alone does not validate. `ArgumentMiddleware` (`arguments.py`) refuses a NUL character in any tool argument, and an argument that is no JSON value: a script in code mode can pass bytes, which a tool's validation turns into text after the middleware has looked at them. A command-field value is not converted like an ID: SAP looks it up as written (Unicode system), and `_check_okcode_bypass` refuses one that holds a character that cannot be seen.
- An action on a window below the popup on top is carried out by that popup, without an error: a key or a toolbar button (`btn[N]` is key N) runs as the popup's own key, a pushbutton, tab, radio button or grid event goes to the popup's program, a menu entry is refused, and a value written into a field there is lost when the popup closes. So a controller method that acts on the screen carries `@acts_on(<its ID parameters>)` (`controller.py`), which refuses a target below the window on top before anything is looked up; `sap_send_key` sends to the window on top. `tests/test_window_on_top.py` fails for a write tool whose controller method has neither the marker nor a reason in its `NOT_MARKED` list.
- `GetCellLeft`, `GetCellTop`, `GetCellWidth` and `GetCellHeight` of a grid are in the system DPI of SAP's own process, which Windows fixes when the process starts, not always in physical pixels: multiply them by `cell_scale` (`capture.py`: effective DPI of the window's monitor over the process's system DPI; not `GetDpiForWindow`, which gives the system DPI for a system-aware window such as plain SAP GUI). `ScreenLeft`, `ScreenTop`, `Width` and `Height` are not always physical either. When the monitor's scaling is not the one the process started with, they can differ from the image by one factor on every length (2880x1430 for a 1920x953 image on a 100% monitor with SAP started at 150%; 1828x1016 for 3199x1778 in Business Client started at 100% on a display then set to 175%), and on another setup they stayed physical while the cells did not. `_image_origin` takes that factor from the image size over the reported window size, and `_cell_unit` brings the cells to the same units. Seen on SAP GUI 8.10 PL1 and PL2, in Business Client and in plain SAP GUI, on two machines; other versions are not verified. When a value is unknown, refuse instead of drawing.

### Python and FastMCP

- Never `from . import server` in a module that `server.py` imports. Under `python -m mcp_sap_gui.server` the running module is `__main__`, so that import loads a second copy with empty globals, and gates silently stop working. Pass callables in at registration instead. `tests/test_stdio_gate.py` (a real stdio subprocess) guards this.

### Tests

- No test touches SAP GUI. `tests/conftest.py` mocks `win32com` and `pythoncom`; use the fakes in `tests/fakes.py` and `tests/field_fakes.py`, or patch `server._ctrl` and `server._com`.
- For behaviour across the MCP boundary (middleware, confirmation dialogs), use fastmcp's in-memory `Client(server.mcp, elicitation_handler=...)`.
- No test reads the rules of the PC it runs on. `conftest.py` replaces the lookup of the user's folder (`policy._account_appdata`) and of the registry value that names a machine-wide rules file (`systems._machine_values`); the fixtures `user_appdata` and `machine_file` give a test files of its own. A test that starts a real server starts it through `tests/stdio_launcher.py`, which replaces both lookups in the child process.
- Fake dialogs answer at once. `conftest.py` sets `confirmation.NO_DIALOG_MS` to 0 so those answers count as a person's; `tests/test_no_dialog.py` tests the real threshold.
- Most fake elements report no ID. The controller refuses an element that does not report the ID it was asked for, so `conftest.py` lets a fake whose `Id` is no text count as the one asked for; a fake with a text `Id` is checked as in production. The fixture `real_id_check` puts the real check back; `tests/test_ids_as_sap_reads_them.py` tests it against a model of how SAP GUI resolves an ID.

### Docs and data

- The plugin's skills name tools and their parameters: renaming one also changes `plugin/skills/` (`tests/test_plugin.py`). The plugin starts the server in one way only, without options; a skill has no `allowed-tools`, and no text in `plugin/` says how to answer or skip the save question (`scripts/check_plugin.py`). After a version bump, `python scripts/check_plugin.py --write` sets the version in the plugin.
- A user-visible change gets an entry under `## Unreleased` in `CHANGELOG.md`. Adding, removing or renaming a tool also updates `docs/TOOLS.md` and the tool count at its top, the only page that states it.
- No real system IDs, client numbers, user names, host names or customer object names in committed files: code, tests, docs and commit messages. Use `DEV`, `100` and `TESTUSER`, as the tests do.
- Do not bump versions or edit release metadata (`pyproject.toml` version, `server.json`, `__init__.py`); the maintainer releases.

### Live testing

- Only against a test or trial system, never production. Probe scripts and notes belong in `.dev/` (gitignored), not in the repository.
