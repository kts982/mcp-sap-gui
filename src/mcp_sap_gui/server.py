"""
MCP Server for SAP GUI Scripting.

This module implements a Model Context Protocol (MCP) server that exposes
SAP GUI automation capabilities to AI assistants like Claude.

Uses FastMCP from the official MCP Python SDK for decorator-based tool
definitions with automatic JSON schema generation from type hints.

Security Note:
    This server provides powerful automation capabilities. Production deployments
    should implement:
    - Transaction whitelisting
    - Read-only modes
    - Audit logging
    - Rate limiting
    - User confirmation for write operations
"""

import asyncio
import json
import logging
import os
import re
import sys
import time
import weakref
from collections.abc import Mapping
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import List, Literal, NoReturn, Optional

import jsonschema
from dotenv import load_dotenv
from fastmcp import Context, FastMCP
from fastmcp.apps import UI_EXTENSION_ID
from fastmcp.exceptions import ToolError
from fastmcp.server.lifespan import lifespan
from fastmcp.server.middleware import CallNext, Middleware, MiddlewareContext
from fastmcp.tools import InputRequiredToolResult, ToolResult
from mcp.types import CallToolRequestParams, ImageContent, TextContent
from mcp_types import InputRequiredResult
from pydantic import BaseModel, ConfigDict

from . import __version__, doctor
from .act import ACT_TOOL, Call, StepError, calls_of, run_steps, tables_of
from .arguments import ArgumentMiddleware
from .audit import AuditMiddleware
from .checks import CheckError, all_passed, checks_of
from .compact import CompactToolsMiddleware, compact_instructions
from .confirmation import (
    APPROVED_BY_USER,
    APPROVERS,
    ATTACH_POINT,
    CANNOT_ASK,
    LAUNCH_APPROVABLE_POINTS,
    NO_DIALOG_DOCS,
    NOT_ASKED,
    NOT_ASKED_KEY,
    REMEDY_ATTACH,
    REMEDY_POPUP,
    REMEDY_RELAX,
    REMEDY_SAVE,
    SAVE_GATE,
    SAVE_POINT,
    SETTABLE_POINTS,
    Ask,
    ConfirmationMiddleware,
    _local_name,
    answers,
    ask_user,
    build_relax_prompt,
    client_declared_dialogs,
    confirmed_key,
    effective_points,
    is_modern,
    is_save_button,
    log_attach_event,
    log_confirmation_event,
    only_step,
    points_with_provenance,
)
from .controller import (
    _DEAD_SESSION_HRESULTS,
    _HRESULT_DISCONNECTED,
    _HRESULT_SERVER_UNAVAILABLE,
    OBJECT_TREE_DISABLE_ENV,
    OBJECT_TREE_TRACE_ENV,
    object_tree_disabled_sites,
)
from .models import (
    _LEADING_EQUALS_RE,
    NothingSentError,
    SAPGUIError,
    SAPGUINotConnectedError,
    _is_namespaced_code,
    _split_transaction,
)
from .policy import (
    CODE_CHAR,
    DEFAULT_PRESET,
    POLICY_FILE_ENV,
    PRESETS,
    SESSION_COMMANDS,
    SYSTEM_PRESETS,
    PolicyError,
    TransactionPolicy,
    default_policy_path,
    load_policy,
    named_policy_file,
    normalize_pattern,
    resolve_policy_file,
)
from .preview import (
    SCREENSHOT_INCLUDED,
    SCREENSHOT_OMITTED,
    SCREENSHOT_UNAVAILABLE,
    build_preview_card,
    build_preview_text,
    downscale_png_b64,
    prefab_available,
)
from .prompts import (
    WORKFLOW_TARGET_PARAMETERS,
    WorkflowName,
    normalize_transaction,
    register_prompts,
    render_transaction_guide,
    render_workflow_guide,
)
from .sap_controller import VKey
from .session_manager import SessionManager
from .strict import STRICT_ERRORS_ENV, StrictErrorMiddleware, strict_errors_from_env
from .systems import (
    ATTACH_VALUES,
    MACHINE,
    MACHINE_VALUE_SHOWN,
    SAVE_VALUES,
    USER,
    USER_FILE_NAME,
    RuleInForce,
    SystemsFile,
    load_machine_systems_file,
    load_user_systems_file,
)

logger = logging.getLogger(__name__)


# Kept under this name for callers and tests; the presets live in policy.py.
_DEFAULT_BLOCKED_TRANSACTIONS = list(PRESETS[DEFAULT_PRESET]["block"])

# What a rule per system says about a save, from strict to loose:
# refused; asked, and only a person's yes counts; asked as without rules.
SAVE_DENY, SAVE_ASK_USER, SAVE_ASK, SAVE_ALLOW = SAVE_VALUES
ATTACH_ALLOW, ATTACH_DENY = ATTACH_VALUES

# A code starts with a letter, a digit or '_' (a namespace puts /NAME/ in
# front); after that come the characters policy.CODE_CHAR describes: F-02,
# F.13, BRF+, MC=1. A value that starts with another character (%PC, &ALL)
# is a function code.
_TRANSACTION_CODE_RE = re.compile(
    rf"^/?[A-Z0-9_]{CODE_CHAR}*(?:/{CODE_CHAR}+)*$"
)
# /i with an optional session number. Live (SAP GUI 8.10): /i3 closed session
# 3 from session 4, and "/i 2" closed the current session (the number after a
# space is ignored). No transaction code has this shape: a namespaced code
# always has a second slash.
_SESSION_CLOSE_RE = re.compile(r"/I(?:\s*\d+)?")
# One command-field prefix that starts a transaction: /n, /o, /* or a bare *.
# A value without one is a function code (%PC, &ALL, BACK) or a code. SAP
# takes one prefix off and reads the rest as the code.
_OKCODE_ONE_PREFIX_RE = re.compile(r"(?:/(?:N|O|\*)|\*)\s*", re.IGNORECASE)
# Where the first word of a command-field value ends.
_OKCODE_TOKEN_END_RE = re.compile(r"[\s;]")
_COMMAND_FIELD_EXACT_NAMES = {
    "okcd",
    "okcode",
    "okcodefield",
    "okcodeinput",
    "ok_code",
    "tcode",
    "transaction",
    "transactioncode",
    "transaction_code",
    "command",
    "commandcode",
    "command_code",
}
_COMMAND_FIELD_PREFIXES = ("txt", "ctxt", "pwd", "cmb")


def _normalize_transaction_code(raw: str, *, strict: bool = True) -> str | None:
    """Normalize an SAP transaction code for policy checks.

    Strips command prefixes such as ``/n`` or ``/o``, preserves slash-style
    transactions like ``/SCWM/MON``, uppercases the result, and optionally
    validates the remaining shape.
    """
    if not isinstance(raw, str):
        if strict:
            raise ValueError("Transaction code must be a string")
        return None

    value = raw.strip()
    if not value:
        if strict:
            raise ValueError("Transaction code cannot be empty")
        return None

    # The same reading the controller sends (models._split_transaction):
    # prefixes come off one at a time and a code in a namespace is where it
    # stops, so /n/OPT/VIM_WP is /OPT/VIM_WP. Taking every /n and /o off in
    # one go also ate the start of a namespace that begins with N or O (it
    # was checked as PT/VIM_WP). Upper case comes after the split, so the
    # code checked here is the code the controller sends, in capitals.
    value = _split_transaction(value)[1].upper()
    if not value:
        if strict:
            raise ValueError("Transaction code cannot be empty")
        return None

    if _SESSION_CLOSE_RE.fullmatch(value):
        return "/I"
    if not _TRANSACTION_CODE_RE.fullmatch(value):
        if strict:
            raise ValueError(
                f"Invalid SAP transaction code: {raw!r}. "
                "Expected forms like 'MM03', 'F-02' or '/SCWM/MON'."
            )
        return None
    return value


def _normalize_transaction_list(codes: Optional[List[str]]) -> Optional[List[str]]:
    """Normalize and de-duplicate a list of transaction codes."""
    if codes is None:
        return None

    normalized: list[str] = []
    seen: set[str] = set()
    for code in codes:
        canonical = _normalize_transaction_code(code)
        if canonical not in seen:
            seen.add(canonical)
            normalized.append(canonical)
    return normalized


# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

# Profile definitions: which tag sets are visible in each profile.
# Declared here because ServerConfig validates against it at import time.
_PROFILES: dict[str, set[str]] = {
    "exploration": {"read"},
    "operator": {"read", "write"},
    "full": {"read", "write", "destructive"},
}


def _sets_transactions(rules: Optional[SystemsFile]) -> bool:
    """True when some entry of the rules file sets "transactions"."""
    return rules is not None and bool(rules.places_that_set("transactions"))


def _denies_attach(rules: Optional[SystemsFile]) -> bool:
    """True when some entry of the rules file says "attach": "deny". Where
    all of them say "allow", which is what an attach is without rules,
    nothing can be refused."""
    return rules is not None and any(
        rule.attach == ATTACH_DENY
        for rule in (rules.default, *rules.systems.values())
    )


def _denies_save(rules: Optional[SystemsFile]) -> bool:
    """True when some entry of the rules file says "save": "deny"."""
    return rules is not None and any(
        rule.save == SAVE_DENY
        for rule in (rules.default, *rules.systems.values())
    )


def _sets_save(rules: Optional[SystemsFile]) -> bool:
    """True when some entry of the rules file sets "save" to something
    other than "ask", which is what a save is without rules. In the
    machine-wide file "allow" does not count either: it says that this file
    sets no limit there, and a file of it alone changes nothing."""
    if rules is None:
        return False
    nothing = (None, SAVE_ASK, *((SAVE_ALLOW,) if rules.kind == MACHINE else ()))
    return any(
        rule.save not in nothing
        for rule in (rules.default, *rules.systems.values())
    )


@dataclass
class ServerConfig:
    """Configuration for the MCP SAP GUI server."""

    # Security settings
    read_only: bool = False
    allowed_transactions: Optional[List[str]] = None  # None = all allowed
    blocked_transactions: List[str] = field(
        default_factory=lambda: list(_DEFAULT_BLOCKED_TRANSACTIONS)
    )
    # Allow exceptions: codes/patterns that win over blocked_transactions.
    allowed_exceptions: List[str] = field(default_factory=list)
    # Where the two lists came from (--policy-preset / --policy-file); only
    # used to describe the effective policy in logs and error texts.
    policy_preset: str = DEFAULT_PRESET
    policy_source: str = "preset"
    policy_file_sha256: Optional[str] = None
    # True when a launch option named the policy above (--policy-preset,
    # --policy-file or its environment variable). A launch option is never
    # loosened by systems.json: the rules per system then cannot stand in
    # for it. (The lists of the per-user policy.json are added to a preset
    # named at launch, as they always were: load_policy.)
    policy_from_launch: bool = False
    # True when that launch option was --policy-preset alone and the lists
    # of the per-user policy.json were added to it, as they always were.
    # Only used to say so in a refusal.
    policy_lists_from_user_file: bool = False
    # The user's rules per SAP system (systems.json in the user's folder);
    # None when there is no such file.
    user_rules: Optional[SystemsFile] = None
    # The machine-wide rules per SAP system: the file an administrator names
    # in the registry; None when none is named. They can only tighten: a
    # transaction has to pass them as well, and of the two rules for a save
    # the stricter one counts. A key they do not set limits nothing.
    machine_rules: Optional[SystemsFile] = None
    # Server-level policy profile (--profile): the tools every chat can list
    # and call. Modelled on --read-only: no runtime mutator exists.
    profile: str = "full"
    # Server-level confirmation points (--confirm). Always active, never
    # removable by sap_set_confirmation_points.
    confirmation_floor: List[str] = field(default_factory=list)
    # --client-approves: points whose every yes counts as the launching
    # program's (a reviewed script), not a person's. Command line only: no
    # tool sets or clears it.
    client_approves: List[str] = field(default_factory=list)
    # True when "save": "allow" of the user's systems.json counts in this
    # run: over stdio and without --code-mode (main). Else it counts as
    # "ask". Over HTTP the caller need not be the user whose file it is, and
    # in code mode one approved script could hold any number of saves. Off
    # unless the start says otherwise.
    save_allow_counts: bool = False
    # --detach-on-exit: server shutdown never closes a session, not even one
    # this server opened with sap_connect.
    detach_on_exit: bool = False
    # --no-strict-errors / MCP_SAP_GUI_STRICT_ERRORS=0 turns it off: a failed
    # result (strict.result_error) is then no MCP error (isError true).
    strict_errors: bool = True
    # --compact-tools: the tool list has sap_act instead of the single actions.
    compact_tools: bool = False

    # Behavior settings
    auto_connect_existing: bool = True
    default_language: str = "EN"
    max_table_rows: int = 500

    def __post_init__(self):
        # Entries may be glob patterns ("SU*", "*"), so they go through the
        # pattern normalizer; plain codes still get the /n-stripping one.
        self.blocked_transactions = list(dict.fromkeys(
            normalize_pattern(entry, _normalize_transaction_code)
            for entry in self.blocked_transactions
        ))
        self.allowed_exceptions = list(dict.fromkeys(
            normalize_pattern(entry, _normalize_transaction_code)
            for entry in self.allowed_exceptions
        ))
        self.policy = TransactionPolicy(
            block=self.blocked_transactions,
            allow=self.allowed_exceptions,
            preset=self.policy_preset,
            source=self.policy_source,
            file_sha256=self.policy_file_sha256,
        )
        self.allowed_transactions = _normalize_transaction_list(self.allowed_transactions)
        # Only when an entry sets "transactions" does the policy depend on
        # the system of the session, and only then is the system read for a
        # check (_rules_need_system). Either file can make it so.
        self.user_sets_transactions = _sets_transactions(self.user_rules)
        self.machine_sets_transactions = _sets_transactions(self.machine_rules)
        self.transactions_by_system = (
            self.user_sets_transactions or self.machine_sets_transactions)
        # A save depends on the system only when an entry says something
        # other than the built-in "ask": then the system is read for every
        # save (_save_rule). A file of "ask" alone changes nothing.
        self.user_sets_save = _sets_save(self.user_rules)
        self.machine_sets_save = _sets_save(self.machine_rules)
        self.save_by_system = self.user_sets_save or self.machine_sets_save
        # Only where an entry says "deny" is the system read, and then the
        # label of what is pressed, before each action (_commit_guard).
        self.save_denied_somewhere = (
            _denies_save(self.user_rules) or _denies_save(self.machine_rules))
        # An attach can be refused only where an entry says "deny": only
        # then is the system of a session read for it, at the attach and at
        # every later call (_attach_refusal).
        self.user_denies_attach = _denies_attach(self.user_rules)
        self.machine_denies_attach = _denies_attach(self.machine_rules)
        self.attach_by_system = (
            self.user_denies_attach or self.machine_denies_attach)
        unknown = sorted(set(self.confirmation_floor) - set(SETTABLE_POINTS))
        if unknown:
            raise ValueError(
                f"Unknown confirmation point(s): {', '.join(unknown)}. "
                f"Valid points: {', '.join(SETTABLE_POINTS)}"
            )
        self.confirmation_floor = sorted(set(self.confirmation_floor))
        unknown = sorted(set(self.client_approves) - set(LAUNCH_APPROVABLE_POINTS))
        if unknown:
            raise ValueError(
                f"--client-approves: unknown point(s) {', '.join(unknown)}. "
                f"Valid points: {', '.join(LAUNCH_APPROVABLE_POINTS)}"
            )
        self.client_approves = sorted(set(self.client_approves))
        # Validated here: an unrecognised profile must not silently degrade
        # into "no restriction at all".
        if self.profile not in _PROFILES:
            raise ValueError(
                f"Unknown policy profile: {self.profile!r}. "
                f"Valid profiles: {', '.join(sorted(_PROFILES))}"
            )


# ---------------------------------------------------------------------------
# Tool annotation presets
# ---------------------------------------------------------------------------

_READ_ONLY = {"readOnlyHint": True, "destructiveHint": False}
_WRITE = {"readOnlyHint": False, "destructiveHint": False}
_DESTRUCTIVE = {"readOnlyHint": False, "destructiveHint": True}

# Tag sets for policy profiles (fastmcp visibility system)
_TAGS_READ = {"read"}
_TAGS_WRITE = {"write"}
_TAGS_DESTRUCTIVE = {"destructive"}


# ---------------------------------------------------------------------------
# Lifespan
# ---------------------------------------------------------------------------

# Set by main() once the settings are in force: the command-line flags, the
# transaction policy, the rules per SAP system and the machine-wide file.
# A server started another way (``fastmcp run`` on this module, an import
# and ``mcp.run()``) has read none of them, and the lifespan stops it.
_started_by_main = False

NOT_STARTED_BY_MAIN = (
    "mcp-sap-gui was not started by its own command (mcp-sap-gui, or python "
    "-m mcp_sap_gui.server), for example with fastmcp run. Started that "
    "way it reads none of its settings: no command-line options, no "
    "transaction policy file, no rules per SAP system and no machine-wide "
    "rules file. So it does not start. Start it with the command mcp-sap-gui "
    "and its options."
)


@lifespan
async def _lifespan(server: FastMCP):
    """Create the session manager on startup, clean up on shutdown.

    A server not started through main() stops here, before any tool can
    run: it would run without the rules an administrator or the user put
    in force, and without the options it was given."""
    global _session_mgr
    if not _started_by_main:
        logger.error(NOT_STARTED_BY_MAIN)
        raise RuntimeError(NOT_STARTED_BY_MAIN)
    _session_mgr = SessionManager()
    try:
        yield {"session_mgr": _session_mgr}
    finally:
        if _session_mgr is not None:
            try:
                _session_mgr.executor.submit(
                    _session_mgr.release_all, not config.detach_on_exit
                ).result(timeout=10)
            except Exception:
                pass
            _session_mgr.shutdown()
            _session_mgr = None


# ---------------------------------------------------------------------------
# MCP Instructions (injected into every client's system prompt)
# ---------------------------------------------------------------------------

_INSTRUCTIONS = """\
SAP GUI automation server. Controls SAP GUI for Windows via COM scripting.

## Rules (read first)

- **Never guess element IDs.** Discover them on every new screen \
(`sap_look`): IDs differ between systems and customizations.
- **Check `active_window` after every action** (in `screen`; `sap_act`: in `look`). `wnd[1]` \
or higher is a popup: read it before you go on; a window below \
it cannot be acted on (`window_covered`). `new_sessions` there means another \
SAP session opened (a hotspot showing a document, or the user): you stay in \
the old one; tell the user, do not attach unasked. It shows seconds after the action: if an action \
seems to do nothing, call `sap_get_screen_info` before repeating it.
- **Confirmations.** F11 / Save asks the user first, unless a rule per SAP \
system says otherwise; \
`sap_set_confirmation_points` can add `transactions`, `batch_fields`, \
`field_writes`, `all_writes` and `attach`. A "declined" error means the user \
said no: do not retry the call or reach its result another way. Tell the user \
and wait for their next instruction. Offer `sap_preview` before significant \
writes (batch fills, Save) so the user sees the screen and the pending values.

## Getting Started

1. SAP already logged on: `sap_connect_existing`; pass `system` (e.g. 'DEV') \
when the user named the system. SAP Business Client sessions work too \
(experimental).
2. SAP not open: `sap_connect` with the SAP Logon entry.

## Screen Discovery

`sap_look` shows the window on top in one read: fields, buttons, tabs, grids, \
trees, keys. With its `screen_id`, `sap_act` fills fields and does one action \
in one call. `sap_get_screen_elements` filters a large screen (`type_filter`) \
and lists menus. A tree docked beside the \
screen (SM34 view clusters, IMG activities) is under `wnd[0]/shellcont`, not \
`wnd[0]/usr`.

## Popup Handling

Popups often follow button presses, Enter, F8 and double-clicks. `sap_look` and \
`sap_get_popup_window` give the text, the buttons and a classification; \
`sap_handle_popup` acts on it.

## Expected Values

In a test ("check that ..."), do not compare values yourself: `sap_assert` \
gives a verdict for each, `checks` in `sap_act` on the screen after its steps.

## Tables

`sap_read_table` detects the type (`table_type`). Start with \
`columns_only=true`, then fetch only `columns="COL_A,COL_B"`.
- ALV grid (reports): page with `start_row` until `total_rows`; its toolbar is \
`sap_get_alv_toolbar`.
- Table control (SM30, SPRO): one read returns the visible rows; page with \
`start_row=next_start_row` while `has_more` is true. `total_rows` counts empty \
lines; `empty_rows_from` is where the data ends. To jump to an entry use the \
"Position..." toolbar button, not manual scrolling.

## SPRO and Trees

Never `sap_read_tree` SPRO (1000+ nodes). `sap_search_tree_nodes` searches \
expanded nodes only: expand parents with \
`sap_get_tree_node_children(expand=true)`. Run an activity with \
`sap_click_tree_link(tree_id, node_key, "2")`; column "1" opens its \
documentation. In a view cluster (SM34) use `sap_double_click_tree_item` with \
the column name (usually "Column1").

## Keys and Common Mistakes

Enter confirms, F3 goes back, F8 executes, F11 saves, F12 cancels. F4 is value \
help on the focused field (`sap_set_focus` first), and \
`sap_get_workflow_guide("search_help", field_id)` covers what opens. Dropdowns (`cmb`) \
have no F4: `sap_set_field` takes the entry's key or text. In table maintenance \
F5 means "New Entries", not refresh: check the toolbar tooltips first.
"""


# ---------------------------------------------------------------------------
# MCP Resource: detailed SAP GUI reference guide
# ---------------------------------------------------------------------------

_SAP_GUI_GUIDE = """\
# SAP GUI Navigation Reference for AI Agents

Detailed reference guide for automating SAP GUI via MCP tools.

## Element Types and ID Patterns

| Type | Description | Typical ID Pattern |
|------|-------------|-------------------|
| GuiTextField | Text input | `wnd[0]/usr/txtFIELD_NAME` |
| GuiCTextField | Text with search help (F4) | `wnd[0]/usr/ctxtFIELD_NAME` |
| GuiPasswordField | Password input | `wnd[0]/usr/pwdFIELD_NAME` |
| GuiButton | Pushbutton | `wnd[0]/tbar[1]/btn[8]` or `wnd[0]/usr/btnBUTTON_NAME` |
| GuiCheckBox | Checkbox | `wnd[0]/usr/chkFIELD_NAME` |
| GuiRadioButton | Radio button | `wnd[0]/usr/radFIELD_NAME` |
| GuiComboBox | Dropdown | `wnd[0]/usr/cmbFIELD_NAME` |
| GuiTab | Tab in strip | `wnd[0]/usr/tabsTABSTRIP/tabpTAB01` |
| GuiMenu | Menu bar item | `wnd[0]/mbar/menu[0]/menu[1]` |
| GuiGridView | ALV Grid (type GuiShell, subtype GridView) | `wnd[0]/usr/cntlGRID/shellcont/shell` |
| GuiTableControl | Classic table | `wnd[0]/usr/tblSAPLBD41TCTRL_V_TBDLS` |
| GuiTree | Tree control (type GuiShell, subtype Tree) | `wnd[0]/usr/cntlTREE/shellcont/shell` |
| GuiStatusbar | Status bar | `wnd[0]/sbar` |
| GuiOkCodeField | Command/OK-code field | `wnd[0]/tbar[0]/okcd` |

## ID Naming Conventions

- `wnd[0]` = main window, `wnd[1]` = first popup, `wnd[2]` = second popup
- `usr` = user area (screen body)
- `tbar[0]` = system toolbar (top), `tbar[1]` = application toolbar
- `mbar` = menu bar
- `btn[N]` = toolbar button by position
- `shell/shellcont/shell` = container for ALV grids and tree controls
- `txt` prefix = GuiTextField, `ctxt` = GuiCTextField, `chk` = GuiCheckBox
- `rad` = GuiRadioButton, `cmb` = GuiComboBox, `pwd` = GuiPasswordField

## Transaction Code Conventions

- Standard: `MM03` (display material), `VA03` (display sales order)
- With /n prefix: `/nMM03` — closes current transaction, opens new one
- With /o prefix: `/oMM03` — opens in new session (new window)
- In a namespace: `/SCWM/MON` or `/n/SCWM/MON` in `sap_execute_transaction`;
  typed into the command field it needs the prefix (`/n/SCWM/MON`)

## Table Type Comparison

### GuiGridView (ALV)
- Used in: Reports, list displays, transaction results
- ID contains: `shellcont/shell`
- All rows accessible directly (internal scrolling)
- Has built-in toolbar: sort, filter, export, layout
- Use `sap_get_alv_toolbar` for toolbar button discovery
- Use `sap_press_alv_toolbar_button` to execute toolbar actions
- Pagination: `start_row` parameter in `sap_read_table`

### GuiTableControl
- Used in: SPRO customizing, SM30 table maintenance, config screens
- ID starts with: `tbl`
- Only visible rows accessible at a time
- Scrolling via `VerticalScrollbar.Position`
- Pagination: `start_row` in `sap_read_table` (handles scrolling internally)
- "Position..." button for jumping to specific entries
- F5 = "New Entries" (NOT refresh!)

## Reading Status Bar Messages

The status bar (`wnd[0]/sbar`) shows messages after actions:
- **S** (Success): Operation completed successfully
- **E** (Error): Operation failed — read the message for details
- **W** (Warning): Warning that may need acknowledgment
- **I** (Info): Informational message

Every action returns the message; `sap_look` shows it too.

## SPRO Navigation Pattern (Step-by-Step)

SPRO (transaction SPRO) is SAP's customizing tree with 1000+ nodes.

1. Execute transaction: `sap_execute_transaction("SPRO")`
2. Press the "SAP Reference IMG" button (`sap_look` lists it, and the tree after it)
3. Search for your target: `sap_search_tree_nodes(tree_id, "your search text")`
   - **Limitation**: only searches already-expanded/loaded nodes
   - If no results, expand parent nodes with `sap_get_tree_node_children(expand=true)` first
4. Navigate to the node using `sap_get_tree_node_children` with `expand=true`
5. Execute the activity: `sap_click_tree_link(tree_id, node_key, "2")`
   - Column "2" is the execute/activity icon in SPRO trees
   - Do NOT use `sap_double_click_tree_node` — it does not run the activity
   - Column "1" opens the activity's documentation
6. Handle the resulting screen (often a popup selection screen or table maintenance view)

## Table Maintenance Views (SM30-style)

These appear when you execute SPRO activities or use SM30:

1. Usually shows a selection screen first (popup on wnd[1])
2. After execution, shows a GuiTableControl with configuration entries
3. Toolbar has: "New Entries", "Position...", "Delete", "Save"
4. To find specific entries, use "Position..." button (opens search dialog)
5. To read all entries, use `sap_read_table` with `start_row` pagination: \
pass the previous page's `next_start_row` and stop when `has_more` is false
6. `total_rows` counts empty lines too, so it is not the entry count: the data \
ends at `empty_rows_from` when the response has it

## Classic Lists (WRITE Output)

A report that prints a plain list (program `SAPMSSY0`, screen 120) has no table \
object — every word is a `GuiLabel` named `lbl[col,row]`. Discovery leaves \
these cells out and reports the list under `lists` instead:
- Read it with `sap_read_list`: the visible page as lines of text, plus the list \
colour of a line (`negative` = red / error, `positive`, `total`, `heading`)
- Page through a long list with `scroll_to` (see `scroll` in the response)
- F4 hit lists in a popup are the same kind of list: `window_id="wnd[1]"`
- To act on a line, read with `with_ids=true`, `sap_set_focus` the `id` beside its text, then F2 \
(Enter to apply a line of an F4 hit list)

## Web Dynpro Screens

Some newer SAP screens use Web Dynpro technology:
- `sap_look` and `sap_get_screen_elements` may show no elements on wnd[0]/usr
- Use `sap_screenshot` as fallback to see what's displayed
- Element IDs follow different patterns (deeper nesting)
- Try increasing `max_depth` in `sap_get_screen_elements`

## Handling Splitter Layouts

Some transactions use split-screen layouts:
- Elements are nested inside `shellcont[0]`, `shellcont[1]`, etc.
- `sap_look` lists grids and trees at any depth; `sap_get_screen_elements` needs \
`max_depth=3` or higher
- Example: Warehouse Monitor `/SCWM/MON` uses splitter with tree in `shellcont[0]`

## Docking Containers (View Clusters)

A docking container is attached to the window BESIDE the user area, so its ID \
starts with `wnd[0]/shellcont` instead of `wnd[0]/usr`:
- The dialog-structure tree of a view cluster (SM34, most IMG activities) is \
typically `wnd[0]/shellcont/shell`; the tables it opens stay under `wnd[0]/usr`
- `sap_look` lists their trees and grids under `controls`; \
`sap_get_screen_elements` on the user area reports them as `docking_containers`
- `sap_get_screen_elements(container_id="wnd[0]", max_depth=1)` lists every \
top-level area of a window (title, menu bar, toolbars, user area, status bar, \
docking containers)
- Read the structure with `sap_read_tree`; switch to a node's view with \
`sap_double_click_tree_item(tree_id, node_key, "Column1")` (take the column name \
from `column_names`). The tree reacts only to item double-clicks, so \
`sap_double_click_tree_node` is sent as one (`sent_as`); either way check that \
the window title changed
- A dependent node (child level) needs its parent entry selected in the table first

## Known Limits of SAP GUI Scripting

- **Drag and drop cannot be scripted.** Screens that only work by dragging \
(e.g. the RF menu manager `/SCWM/RFMENU`) cannot be driven; stop early and tell the user.
- **A running program keeps its loaded version.** After a program was changed and \
activated elsewhere, leave it (`/n`) and start it again before testing.
"""


# ---------------------------------------------------------------------------
# Module-level state
# ---------------------------------------------------------------------------

# Without version=, FastMCP reports its own version in serverInfo.
mcp = FastMCP("mcp-sap-gui", version=__version__, instructions=_INSTRUCTIONS,
              lifespan=_lifespan)
# The lambda resolves _sap_identity (defined below) in the running module at
# call time, like the config lambda next to it.
mcp.add_middleware(AuditMiddleware(identity=lambda ctx: _sap_identity(ctx)))
# Next to audit, outside the confirmation gate: audit sees what it returns,
# and the gate's confirmed_by_user (added only to a result that is not an
# error) is already in the result it flags. The lambda reads the running
# module's config at call time, because main() rebinds it.
mcp.add_middleware(StrictErrorMiddleware(enabled=lambda: config.strict_errors))
mcp.add_middleware(CompactToolsMiddleware(enabled=lambda: config.compact_tools))
# Inside audit, so that the refusal is logged, and outside the confirmation
# gate, so that nobody is asked about a call that will not run.
mcp.add_middleware(ArgumentMiddleware())
# ConfirmationMiddleware is registered further down, after its injected
# helpers are defined. add_middleware is outermost-first, so audit (added
# here) stays outside the confirmation gate and blocked calls keep their
# audit line.
register_prompts(mcp)
_session_mgr: Optional[SessionManager] = None
config = ServerConfig()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

# COM errors that are safe to retry: the callee refused the call before
# running it, so re-running the tool body cannot repeat any work. Values are
# pywintypes.com_error.hresult, i.e. signed 32-bit.
_TRANSIENT_COM_HRESULTS = frozenset({
    -2147418111,  # 0x80010001 RPC_E_CALL_REJECTED: "Call was rejected by callee."
    -2147417846,  # 0x8001010A RPC_E_SERVERCALL_RETRYLATER: "The message filter
                  # indicated that the application is busy."
})
# Deliberately not retried:
# - -2147417851, 0x80010105 RPC_E_SERVERFAULT ("The server threw an
#   exception."): SAP GUI raises it for an element reference that went stale
#   after a server round trip (live, 8.10: a field found before Enter, read
#   after it, even on the same screen). That fails the same way every time,
#   and the call may have half-run: a retry would re-run the whole tool body,
#   its presses and keys included, only to fail again.
# - _DEAD_SESSION_HRESULTS (0x80010108 RPC_E_DISCONNECTED, 0x800706BA
#   RPC_S_SERVER_UNAVAILABLE): the session object or the whole SAP GUI
#   process is gone and does not come back. Raised at once as
#   SAPGUINotConnectedError instead.

_COM_MAX_RETRIES = 3
_COM_BASE_DELAY = 0.3  # seconds

_DEAD_SESSION_NAMES = {
    _HRESULT_DISCONNECTED: "RPC_E_DISCONNECTED",
    _HRESULT_SERVER_UNAVAILABLE: "RPC_S_SERVER_UNAVAILABLE",
}


def _com_hresult(exc: BaseException) -> int | None:
    """Return the HRESULT a COM exception carries, or None."""
    hresult = getattr(exc, "hresult", None)
    if isinstance(hresult, int):
        return hresult
    # pywintypes.com_error stores hresult in args[0]
    if exc.args and isinstance(exc.args[0], int):
        return exc.args[0]
    return None


def _is_transient_com_error(exc: Exception) -> bool:
    """Check if a COM exception is a known transient error safe to retry."""
    return _com_hresult(exc) in _TRANSIENT_COM_HRESULTS


def _com_with_retry(fn):
    """Run a COM operation with retry for transient errors.

    Runs synchronously in the COM thread. Retries up to _COM_MAX_RETRIES
    times with exponential backoff for known transient COM errors. A COM
    error saying the SAP GUI session or process is gone is raised at once as
    SAPGUINotConnectedError rather than as the raw COM tuple.
    """
    last_exc = None
    for attempt in range(_COM_MAX_RETRIES + 1):
        try:
            return fn()
        except Exception as e:
            hresult = _com_hresult(e)
            if hresult in _DEAD_SESSION_HRESULTS:
                raise SAPGUINotConnectedError(
                    "SAP GUI is no longer reachable "
                    f"({_DEAD_SESSION_NAMES[hresult]} "
                    f"0x{hresult & 0xFFFFFFFF:08X}): the session window was "
                    "closed or SAP Logon exited. Start SAP Logon if needed, "
                    "then reconnect with sap_connect_existing."
                ) from e
            if attempt < _COM_MAX_RETRIES and hresult in _TRANSIENT_COM_HRESULTS:
                delay = _COM_BASE_DELAY * (2 ** attempt)
                logger.warning(
                    "Transient COM error (attempt %d/%d), retrying in %.1fs: %s",
                    attempt + 1, _COM_MAX_RETRIES + 1, delay, e,
                )
                time.sleep(delay)
                last_exc = e
            else:
                raise
    raise last_exc  # pragma: no cover — unreachable, loop always raises


async def _com(fn):
    """Run a synchronous COM operation in the dedicated thread.

    Automatically retries known transient COM errors (RPC_E_CALL_REJECTED,
    RPC_E_SERVERCALL_RETRYLATER) up to 3 times with exponential backoff.
    """
    if _session_mgr is None:
        raise RuntimeError("Server not initialised – lifespan has not started")
    return await asyncio.get_running_loop().run_in_executor(
        _session_mgr.executor, lambda: _com_with_retry(fn)
    )


def _note_cap(result, requested: int, capped: int):
    """Say so when a tool lowered a row/node limit to config.max_table_rows."""
    if isinstance(result, dict) and capped < requested:
        result["capped_to"] = capped
    return result


def _session_key(ctx: Context) -> str:
    """Derive a stable key for the current MCP client.

    - Handshake-era connection: ``ctx.session_id``. Not ``id(ctx.session)``:
      the MCP SDK v2 makes a new ServerSession per request, so ``id()``
      changes on every call and the binding and points silently vanish.
    - MCP 2026-07-28 over stdio (or in memory): ``"process"``. That protocol
      has no sessions, and a stdio server process serves one client (the
      same rule as FastMCP's own session scope, without its private API).
    - MCP 2026-07-28 over HTTP: nothing identifies the client from one
      request to the next, so the call is refused rather than shared.
    """
    if not is_modern(ctx):
        return ctx.session_id
    if ctx.transport in ("sse", "streamable-http"):
        raise ValueError(
            "This request uses MCP 2026-07-28 over HTTP, which carries no "
            "client identity, so the server cannot keep an SAP session per "
            "client. Connect over stdio, or with a client that uses the "
            "older protocol."
        )
    return "process"


# Handshake-era session keys whose end is already watched.
_watched_session_keys: set = set()


def _forget_when_session_ends(ctx: Context, key) -> None:
    """Drop the binding and points of a handshake-era session when it ends.

    FastMCP has no public hook for that. The MCP SDK's connection exit stack
    ("push cleanup from handlers or middleware") closes when a handshake-era
    connection ends: an HTTP client ending its session, an HTTP session that
    expired after 30 idle minutes, stdio at EOF. Before, a vanished HTTP
    client's binding, with any SAP window it opened, stayed until the server
    stopped. On MCP 2026-07-28 the stack closes after every request, so
    nothing is registered there (stdio uses one "process" key; HTTP is
    refused). Reached through the SDK's private ``_connection``, as FastMCP
    itself does; without it nothing is registered and release at shutdown
    still applies.
    """
    if is_modern(ctx) or key in _watched_session_keys:
        return
    connection = getattr(getattr(ctx, "session", None), "_connection", None)
    exit_stack = getattr(connection, "exit_stack", None)
    if exit_stack is None:
        return
    _watched_session_keys.add(key)

    async def session_ended() -> None:
        _watched_session_keys.discard(key)
        manager = _session_mgr
        if manager is None:
            return
        close_owned = not config.detach_on_exit
        try:
            await asyncio.get_running_loop().run_in_executor(
                manager.executor, lambda: manager.forget(key, close_owned))
        except Exception:  # shutting down: release_all covers it
            logger.debug("Releasing ended session %s failed", key, exc_info=True)

    exit_stack.push_async_callback(session_ended)


def _ctrl(ctx: Context):
    """Get the SAPGUIController bound to the current MCP session."""
    key = _session_key(ctx)
    _forget_when_session_ends(ctx, key)
    controller = _session_mgr.get_or_create(key).controller
    controller.commit_guard = _commit_guard
    return controller


def _sap_identity(ctx: Context | None) -> dict:
    """System, client and user of the SAP session bound to this chat, for the
    audit log. Cached values only (the audit runs on the event loop); never
    creates a binding."""
    if _session_mgr is None or ctx is None:
        return {}
    managed = _session_mgr.get_existing(_session_key(ctx))
    return dict(managed.controller.sap_identity) if managed is not None else {}


def _check_write(ctx: Context | None = None):
    """Raise if writes are off: server read-only mode, or an SAP session whose
    server only allows read-only scripting (every set would fail in COM)."""
    if config.read_only:
        raise ValueError("Write operations disabled in read-only mode")
    if ctx is None or _session_mgr is None:
        return
    managed = _session_mgr.get_existing(_session_key(ctx))
    if managed is not None and managed.controller.scripting_read_only:
        raise ValueError(
            "This SAP session only allows read-only scripting (server profile "
            "parameter sapgui/user_scripting_set_readonly, or "
            "sapgui/nwbc_scripting in SAP Business Client): nothing can be "
            "entered, pressed or navigated through scripting. Reading works "
            "for what is on screen; grids and tables cannot be scrolled."
        )


def active_confirmation_points(ctx: Context) -> set[str]:
    """Return the confirmation points active for the calling session.

    Effective set = server floor (``--confirm``) + session-added points +
    the always-on ``save`` point.
    """
    session_points: set[str] = set()
    if _session_mgr is not None:
        try:
            session_points = _session_mgr.get_confirmation_points(_session_key(ctx))
        except Exception:  # pragma: no cover — defensive, never block a call
            session_points = set()
    return effective_points(config.confirmation_floor, session_points)


# The tools whose body checks a value against the transaction policy.
_POLICY_CHECKED_TOOLS = frozenset({
    "sap_execute_transaction", "sap_set_field", "sap_set_batch_fields",
    "sap_set_textedit",
})


def precheck_before_confirmation(tool_name: str, args,
                                 ctx: Context | None = None, *,
                                 system=None, policy: bool = True) -> None:
    """Re-run the cheap in-body policy checks before eliciting.

    The confirmation middleware runs upstream of the tool body, so without
    this a rejected call would still prompt the user first — and a blocked
    transaction would reach the approval dialog. Only called for calls the
    gate is about to block on, which are writes by construction.

    Rejections are re-raised in fastmcp's own "Error calling tool 'x': ..."
    shape so a gated rejection is byte-identical to an ungated one; otherwise
    the error text is an oracle for which points are active.

    *system* is the system of the bound session, for the rules per system
    (precheck_at_gate reads it). *policy* false runs the write check alone.
    """
    get = args.get if hasattr(args, "get") else (lambda _k, _d=None: None)
    try:
        _check_write(ctx)
        if not policy:
            return
        if tool_name == "sap_execute_transaction":
            tcode = get("tcode")
            if isinstance(tcode, str):
                _enforce_transaction_policy(tcode, system=system)
        elif tool_name == "sap_set_field":
            # A value that is no text never reaches the body: the call
            # fails its validation there, and here it is left to that.
            if isinstance(get("value"), str):
                _check_okcode_bypass(
                    get("field_id"), get("value"), system=system)
        elif tool_name == "sap_set_batch_fields":
            fields = get("fields")
            if isinstance(fields, dict):
                for fid, val in fields.items():
                    _check_okcode_bypass(fid, val, system=system)
        elif tool_name == "sap_set_textedit":
            if isinstance(get("text"), str):
                _check_okcode_bypass(
                    get("textedit_id"), get("text"), system=system)
    except ValueError as exc:
        raise ToolError(f"Error calling tool '{tool_name}': {exc}") from exc


async def _policy_at_gate(tool_name: str, args,
                          ctx: Context | None = None) -> None:
    """The policy part of the precheck at the confirmation gate.

    With rules per system the transaction policy depends on the system of
    the bound session, and reading that is a COM call. So the write check
    runs first, as in the tool body, then the system is read, then the
    policy is checked for it. Without a bound session, and when the system
    cannot be read, the policy is not checked here: the tool body refuses
    such a call in its own words, and a check here could only guess them.
    The body is what decides in every case; it reads the system again.
    """
    if not _rules_need_system() or tool_name not in _POLICY_CHECKED_TOOLS:
        precheck_before_confirmation(tool_name, args, ctx)
        return
    precheck_before_confirmation(tool_name, args, ctx, policy=False)
    if ctx is None or _session_mgr is None:
        return
    managed = _session_mgr.get_existing(_session_key(ctx))
    if managed is None or not managed.controller.is_connected:
        return
    try:
        system = await _com(managed.controller.session_system)
    except Exception:  # noqa: BLE001 - the body reports it
        logger.debug("System of the session not readable at the gate",
                     exc_info=True)
        return
    precheck_before_confirmation(tool_name, args, ctx, system=system)


# Each write tool's controller method that checks the window on top
# (``acts_on``), by tool name. The tool's ID arguments carry the method's
# parameter names (tests/test_gate_window_on_top.py pins both).
_GATE_METHODS = {
    "sap_alv_cell_action": "alv_cell_action",
    "sap_click_tree_link": "click_tree_link",
    "sap_collapse_tree_node": "collapse_tree_node",
    "sap_double_click_cell": "double_click_table_cell",
    "sap_double_click_tree_item": "double_click_tree_item",
    "sap_double_click_tree_node": "double_click_tree_node",
    "sap_expand_tree_node": "expand_tree_node",
    "sap_get_tree_node_children": "get_tree_node_children",
    "sap_modify_cell": "modify_cell",
    "sap_press_alv_toolbar_button": "press_alv_toolbar_button",
    "sap_press_button": "press_button",
    "sap_press_column_header": "press_column_header",
    "sap_scroll_table_control": "scroll_table_control",
    "sap_select_all_rows": "select_all_rows",
    "sap_select_all_table_control_columns": "select_all_table_control_columns",
    "sap_select_alv_columns": "select_alv_columns",
    "sap_select_alv_context_menu_item": "select_alv_context_menu_item",
    "sap_select_checkbox": "select_checkbox",
    "sap_select_combobox_entry": "select_combobox_entry",
    "sap_select_menu": "select_menu",
    "sap_select_multiple_rows": "select_multiple_rows",
    "sap_select_radio_button": "select_radio_button",
    "sap_select_tab": "select_tab",
    "sap_select_table_row": "select_table_row",
    "sap_select_tree_node": "select_tree_node",
    "sap_set_batch_fields": "set_batch_fields",
    "sap_set_current_cell": "set_current_cell",
    "sap_set_field": "set_field",
    "sap_set_focus": "set_focus",
    "sap_set_textedit": "set_textedit",
}


# What _window_at_gate returns when it could not read the window on top.
_NOT_CHECKED = object()


async def _refusal_at_gate(tool_name: str, args,
                           ctx: Context | None) -> ToolResult | None:
    """The refusal of ``_window_at_gate``, or None where there is none or
    it could not be worked out."""
    refusal = await _window_at_gate(tool_name, args, ctx)
    return None if refusal is _NOT_CHECKED else refusal


async def _window_at_gate(tool_name: str, args, ctx: Context | None):
    """The result the tool body would refuse the call with because of the
    window on top, else None: a target below an open popup
    (``window_covered``), or a key the popup on top would take unseen or a
    key the screen does not accept (``sap_send_key``, ``check_vkey``).

    Returned by the gate instead of asking: nobody is asked about a call
    that cannot run, and the result is the body's, converted as the tool
    converts it, so the gate cannot be told from it. When the refusal
    cannot be worked out here (no bound session, a COM error), None: the
    question is asked and the body checks again, in the same COM call as
    the action. Never the other way round: a call this check lets through
    is still asked about. A COM error gives ``_NOT_CHECKED`` instead of
    None, so that no later check at the gate (``_save_rule_at_gate``) puts
    its refusal before this one.
    """
    if ctx is None or _session_mgr is None:
        return None
    managed = _session_mgr.get_existing(_session_key(ctx))
    if managed is None or not managed.controller.is_connected:
        return None
    c = managed.controller
    arguments = dict(args) if isinstance(args, Mapping) else {}
    if tool_name == "sap_send_key":
        key = arguments.get("key")
        # Not a text: the tool's own validation error, not one of the gate.
        vkey = _KEY_MAP.get(key) if isinstance(key, str) else None
        if vkey is None:
            return None
        check = lambda: c.check_vkey(vkey)  # noqa: E731
    elif tool_name in _GATE_METHODS:
        method = _GATE_METHODS[tool_name]
        check = lambda: c.covered_refusal_for(method, arguments)  # noqa: E731
    else:
        return None
    try:
        tool = await _gate_tool(tool_name, arguments, ctx)
        if tool is None:
            return None
        refusal = await _com(check)
        if not isinstance(refusal, dict):
            return None
        return tool.convert_result(refusal)
    except Exception:  # noqa: BLE001 - asked, and the body checks again
        logger.debug("Window on top not checked at the gate", exc_info=True)
        return _NOT_CHECKED


#: The controller methods whose call can look like a save or a post, by
#: tool (``commits.py``); those of _GATE_METHODS have the tool's parameters.
_COMMIT_TOOLS = {
    **{method: tool for tool, method in _GATE_METHODS.items()},
    "send_vkey": "sap_send_key",
    "execute_transaction": "sap_execute_transaction",
    "apply_popup_plan": "sap_handle_popup",
}


def _commit_guard(c, method: str, read) -> None:
    """Refuse what looks like a save or a post on a system whose rule says
    ``"save": "deny"``. On the COM thread, right before the action.

    *read* gives the reason (``CommitsMixin.commit_reason``) and is called
    only where the rule says so. A session that reports no system (a logon
    screen) has no rule to look up: there an action that does not look like
    a save goes on, and one that does is refused, as at a save.
    """
    if not config.save_denied_somewhere:
        return
    try:
        rule = _save_rule(c.session_system())
    except ValueError as exc:
        if read():
            raise NothingSentError(str(exc)) from None
        return
    if rule.mode != SAVE_DENY:
        return
    reason = read()
    if reason and isinstance(reason, str):
        raise _save_denied(rule, _COMMIT_TOOLS.get(method, method), looks_like=reason)


def _commit_at_gate(c, tool_name: str, arguments: Mapping) -> None:
    """``_commit_guard`` for a call that has not begun. On the COM thread."""
    if tool_name == "sap_handle_popup":
        method = "apply_popup_plan"
        arguments = {"plan": c.plan_popup_action(arguments.get("action", "read"),
                                                 arguments.get("button_text", ""))}
    elif tool_name == "sap_send_key":
        method, arguments = "send_vkey", {"vkey": _parse_key(arguments["key"])}
    elif tool_name == "sap_execute_transaction":
        method = "execute_transaction"
    else:
        method = _GATE_METHODS.get(tool_name, "")
    if method:
        _commit_guard(c, method, lambda: c.commit_reason(method, dict(arguments)))


#: The tools whose call can be a save the server recognises.
_MAY_SAVE = ("sap_send_key", "sap_press_button", "sap_handle_popup")


def _saves_on(c, tool_name: str, arguments: Mapping) -> tuple | None:
    """On the COM thread: (the system, whether a popup answer) when the call
    is a save the server recognises, else None. Reads what the bodies of
    these tools read: the save target for F11 and the Save button, the popup
    plan for a popup answer that may save."""
    if tool_name == "sap_send_key":
        key = arguments.get("key")
        if not isinstance(key, str) or key not in _SAVE_KEYS:
            return None
    elif tool_name == "sap_press_button":
        button_id = arguments.get("button_id")
        if not isinstance(button_id, str):
            return None
        if not is_save_button(button_id):
            if c.plan_popup_button(button_id) is None:
                return None
            return c.session_system(), True
    elif tool_name == "sap_handle_popup":
        plan = c.plan_popup_action(arguments.get("action", "read"),
                                   arguments.get("button_text", ""))
        return (c.session_system(), True) if plan.get("save_risk") else None
    else:
        return None
    return _system_of_target(c.save_target()), False


async def _gate_tool(tool_name: str, arguments: dict, ctx: Context):
    """The tool *tool_name*, when the gate may work out the body's refusal
    of *arguments*; else None. Arguments the tool would reject get its
    validation error, with a gate or without: not a refusal that only the
    gate gives."""
    tool = await ctx.fastmcp.get_tool(tool_name)
    if tool is None:
        return None
    schema = tool.parameters or {}
    if not jsonschema.validators.validator_for(schema)(schema).is_valid(arguments):
        return None
    return tool


async def _save_rule_at_gate(tool_name: str, args,
                             ctx: Context | None) -> None:
    """A save the body would refuse by the rules per system is refused at
    the gate as well, before the question of a confirmation point
    (``all_writes``): the rule says ``deny``, or the session reports no
    system to look the rule up by. Raised in the body's own words.

    It reads what the body reads: the save target for F11 and the Save
    button, the popup plan for a popup answer that may save. Where it cannot
    work that out (no rule that depends on the system, no bound session, a
    COM error), it lets the question be asked, and the body checks again in
    the same COM job as the save.

    Where a rule says ``deny``, what only looks like a save or a post is
    refused here too (``_commit_guard``).
    """
    if not config.save_by_system or ctx is None or _session_mgr is None:
        return
    managed = _session_mgr.get_existing(_session_key(ctx))
    if managed is None or not managed.controller.is_connected:
        return
    c = managed.controller
    arguments = dict(args) if isinstance(args, Mapping) else {}
    if tool_name not in _MAY_SAVE and not (
            config.save_denied_somewhere and tool_name in _COMMIT_TOOLS.values()):
        return

    def read():
        found = _saves_on(c, tool_name, arguments)
        if found is None:
            _commit_at_gate(c, tool_name, arguments)
        return found

    try:
        if await _gate_tool(tool_name, arguments, ctx) is None:
            return
        found = await _com(read)
    except NothingSentError as exc:  # looks like a save or a post
        raise ToolError(f"Error calling tool '{tool_name}': {exc}") from exc
    except Exception:  # noqa: BLE001 - asked, and the body checks again
        logger.debug("Save rule not checked at the gate", exc_info=True)
        return
    if found is None:
        return
    system, popup = found
    try:
        rule = _save_rule(system)
    except ValueError as exc:  # no system: the body's refusal, too
        raise ToolError(f"Error calling tool '{tool_name}': {exc}") from exc
    if rule.mode == SAVE_DENY:
        exc = _save_denied(rule, tool_name, popup=popup)
        raise ToolError(f"Error calling tool '{tool_name}': {exc}") from exc


async def _refusal_of_steps(args, ctx: Context) -> dict | None:
    """Why a ``sap_act`` with these arguments is refused as a whole, or None.

    The whole list is checked before its first step, each step as the call
    it stands for, with the functions that check that call at the gate: read-only
    mode, the transaction policy and the rules per system, the window on
    top, the save rule. Between them the screen is compared with the one
    the caller has seen (``screen_id``). Each step's own tool makes its
    checks again when the step runs; only what a step on a grid, a table or
    a tree needs to be there (``target_problem``) is looked at here alone.

    The gate and the tool body both call this, so a gated call and one
    without a question get the same refusal.
    """
    get = args.get if hasattr(args, "get") else (lambda _k, _d=None: None)

    def refused(error: object, number: int = 0, **more) -> dict:
        where = {"step": number} if number else {}
        return {"outcome": "refused", **where,
                "error": f"{str(error).rstrip('.')}. Nothing was done.", **more}

    try:
        calls = calls_of(get("steps"))
    except StepError as exc:
        return refused(exc, exc.number)
    try:  # found out now, and not after the steps
        checks = checks_of(get("checks")) if get("checks") else []
    except CheckError as exc:
        return refused(exc, error_code="wrong_check")
    for number, check in enumerate(checks, 1):
        if isinstance(check, CheckError):
            return refused(f"Check {number}: {check}", error_code="wrong_check")
    for call in calls:
        tool = await ctx.fastmcp.get_tool(call.tool)
        if tool is None:
            return refused(f"Step {call.number} ({call}): {call.tool} is not "
                           "available on this server", call.number)
        schema = tool.parameters or {}
        wrong = jsonschema.exceptions.best_match(
            jsonschema.validators.validator_for(schema)(schema).iter_errors(
                dict(call.arguments)))
        if wrong is not None:
            return refused(f"Step {call.number}: {wrong.message}", call.number)
        try:
            await _policy_at_gate(call.tool, call.arguments, ctx)
        except ToolError as exc:
            return refused(_step_error(call, exc), call.number)

    c = _ctrl(ctx)
    same, now = await _com(lambda: c.same_screen(str(get("screen_id") or "")))
    if now.get("error"):
        return refused(f"The screen could not be read: {now['error']}")
    if not same and not await answers(ctx, SAVE_GATE):
        # The answer to a save question does not come back to this check:
        # the screen was compared before it was asked, and the save itself
        # is sent only to the screen or popup the question named. A person
        # who clicks into a field to look before saying yes is no change.
        return refused(
            "The screen is not the one of this screen_id any more: another "
            "screen, other contents, or a popup. 'look' is the screen now: "
            "work out the steps from it again",
            error_code="screen_changed", look=now)

    for call in calls:
        try:
            refusal = await _window_at_gate(call.tool, call.arguments, ctx)
            if refusal is _NOT_CHECKED:
                break  # each step checks again when it runs
            if refusal is not None:
                found = refusal.structured_content or {}
                return refused(
                    f"Step {call.number} ({call}): {found.get('error')}",
                    call.number,
                    **{key: value for key, value in found.items()
                       if key in ("error_code", "available_keys")})
            await _save_rule_at_gate(call.tool, call.arguments, ctx)
        except ToolError as exc:
            return refused(_step_error(call, exc), call.number)
        if call.names_element:
            # An ID that is wrong in a later step stops the first one, too.
            problem = await _com(lambda call=call: (
                c.target_problem(call.target, **call.check) if call.check
                else c.missing_element(call.target)))
            if problem is not None:
                return refused(f"Step {call.number} ({call}): {problem['error']}",
                               call.number, **_code_of(problem))
        if call.tool == "sap_handle_popup":
            try:
                plan = await _com(lambda call=call: c.plan_popup_action(**call.arguments))
            except Exception:  # noqa: BLE001 - checked again when it runs
                logger.debug("Popup answer not checked before the list", exc_info=True)
                break
            found = plan["popup"]
            if not found.get("popup_exists"):
                return refused(f"Step {call.number} ({call}): no popup is open",
                               call.number, error_code="no_popup")
            if plan["done"]:  # nothing to press: no such button, F12 not active
                return refused(f"Step {call.number} ({call}): {found.get('error')}",
                               call.number, error_code=found.get("error_code"))
    return None


def _code_of(result: Mapping) -> dict:
    return {key: result[key] for key in ("error_code", "found") if result.get(key)}


async def _asks_the_user(call: Call, c) -> bool:
    """Whether the step's own tool asks the user before it sends it: a save
    the server recognises, where no rule of the user says it need not. When
    that cannot be worked out, yes."""
    if call.tool not in _MAY_SAVE:
        return False
    try:
        found = await _com(lambda: _saves_on(c, call.tool, call.arguments))
        return found is not None and not _needs_no_question(_save_rule(found[0]))
    except Exception:  # noqa: BLE001 - the step's own tool says what is wrong
        logger.debug("Not known whether the step asks", exc_info=True)
        return True


def _step_error(call: Call, exc: ToolError) -> str:
    """The error of a step's own tool, named by the step."""
    text = str(exc).removeprefix(f"Error calling tool '{call.tool}': ")
    return f"Step {call.number} ({call}): {text}"


async def precheck_at_gate(tool_name: str, args,
                           ctx: Context | None = None) -> ToolResult | None:
    """The precheck as the confirmation gate runs it, in the body's order:
    read-only mode and the transaction policy raise; a call the body would
    refuse because of the window on top returns that refusal, which the
    gate returns without asking (``_refusal_at_gate``); a save the rules
    per system refuse raises (``_save_rule_at_gate``). The steps of
    ``sap_act`` get the same, one by one (``_refusal_of_steps``)."""
    if tool_name == ACT_TOOL:
        try:
            refused = await _refusal_of_steps(args, ctx)
        except Exception as exc:  # no session and the like, in the body's words
            raise ToolError(f"Error calling tool '{tool_name}': {exc}") from exc
        if refused is None:
            return None
        return ToolResult(content=refused, structured_content=refused)
    await _policy_at_gate(tool_name, args, ctx)
    refusal = await _window_at_gate(tool_name, args, ctx)
    if refusal is _NOT_CHECKED:
        # The body's first check could not be made here: asked, and the body
        # makes both, in its own order.
        return None
    if refusal is not None:
        return refusal
    await _save_rule_at_gate(tool_name, args, ctx)
    return None


# The tools the "attach" check at every call lets pass. Those that make or
# drop the binding check it themselves or must always work (a binding must
# always be droppable); the others never act through the binding: a guide,
# the confirmation points, the list of open sessions. Every other tool is
# checked, also one added later.
_PASS_THE_ATTACH_CHECK = frozenset({
    "sap_connect", "sap_connect_existing", "sap_disconnect",
    "sap_get_workflow_guide", "sap_get_transaction_guide",
    "sap_set_confirmation_points", "sap_list_connections",
})


class _AttachRuleMiddleware(Middleware):
    """"attach": "deny" at every call, not only at the attach.

    What a binding points to can move to another client: a session attached
    on the logon screen keeps its binding through the logon (seen on SAP GUI
    8.10). So the system and client of the bound session are read before
    every call, and a call on a denied one is refused, the binding dropped
    and the SAP window left open. Nothing is read without an entry that says
    deny. Inside audit, so that the refusal is logged, and outside the
    confirmation gate, so that nobody is asked about a call that will not
    run. Calls from a code-mode script pass here as well.
    """

    async def on_call_tool(
        self,
        context: MiddlewareContext[CallToolRequestParams],
        call_next: CallNext[CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        ctx = context.fastmcp_context
        name = _local_name(context.message.name)
        if (not config.attach_by_system or ctx is None
                or _session_mgr is None or name in _PASS_THE_ATTACH_CHECK):
            return await call_next(context)
        try:
            key = _session_key(ctx)
        except Exception:  # noqa: BLE001 - the tool refuses as it does
            return await call_next(context)
        managed = _session_mgr.get_existing(key)
        if managed is None:
            return await call_next(context)
        c = managed.controller

        def check():
            if not c.is_connected:
                return None
            refusal = _attach_refusal_of(c)
            if refusal is not None:
                _session_mgr.release(key, close_owned=False)
            return refusal

        try:
            refusal = await _com(check)
        except SAPGUINotConnectedError:
            return await call_next(context)  # gone: the tool says so
        except SAPGUIError as exc:  # busy and the like: not judged, kept
            raise ToolError(f"Error calling tool '{name}': {exc}") from exc
        except Exception as exc:  # noqa: BLE001 - not judged: not run
            logger.debug("System of the session not readable for attach",
                         exc_info=True)
            raise ToolError(
                f"Error calling tool '{name}': the system of the SAP session "
                "could not be read to check the rules per system "
                f"({type(exc).__name__}). Nothing was done; the agent is "
                "still attached. Try again.") from exc
        if refusal is not None:
            raise ToolError(f"Error calling tool '{name}': {refusal}")
        return await call_next(context)


# Before the confirmation gate, so that nobody is asked about a call that
# will not run; and once more behind it (registered after it, below): on the
# handshake-era protocol the question waits inside the call for the answer,
# and a logon made meanwhile would otherwise get this one call through.
mcp.add_middleware(_AttachRuleMiddleware())

# Registered here, not next to AuditMiddleware: the gate needs the RUNNING
# module's helpers injected as callables. Importing the server module by name
# from the middleware instead would load a second module copy under
# `python -m mcp_sap_gui.server` and read empty globals (see
# ConfirmationMiddleware's docstring). Audit was added earlier, so it stays
# outermost.
mcp.add_middleware(ConfirmationMiddleware(
    active_points=active_confirmation_points,
    precheck=precheck_at_gate,
    # Read at call time: main() rebinds config.
    launch_points=lambda: config.client_approves,
))
# The second "attach" check, behind the gate: see _AttachRuleMiddleware.
mcp.add_middleware(_AttachRuleMiddleware())


def _rules_need_system() -> bool:
    """True when a rules file sets "transactions" for some system: the
    user's systems.json or the machine-wide file.

    Only then does the transaction policy depend on the system of the
    session. Without such an entry no check reads the system, and every
    check is the one it was before there were rules per system.
    """
    return config.transactions_by_system


# The machine-wide rules file, as a refusal names it. A refusal goes to the
# assistant: it says which file, never where the file is. The path is in the
# log of the start and in the audit log.
_MACHINE_FILE = "the machine-wide rules file"


def _rule_files(*, user: bool, machine: bool) -> str:
    """The files whose rules a check depends on, for a text."""
    return " and ".join(
        ([USER_FILE_NAME] if user else [])
        + ([_MACHINE_FILE] if machine else [])
    )


def _no_system_text(system) -> str:
    shown = repr(system)
    if len(shown) > 60:
        shown = shown[:57] + "..."
    files = _rule_files(user=config.user_sets_transactions,
                        machine=config.machine_sets_transactions)
    return (
        "The transaction policy depends on the SAP system here (rules per "
        f"system in {files}), and this session reports no system ID "
        f"and client to look the rule up by (got {shown}). Nothing was "
        "started. A session that is not logged on has no client yet, "
        "whatever its logon screen shows: log on first."
    )


def _system_rules(system) -> tuple[Optional[RuleInForce], Optional[RuleInForce]]:
    """The machine-wide rule and the user's rule for the system of the
    session, in that order. None for a file that sets "transactions"
    nowhere, and for both without rules per system.

    *system* is what ``SAPGUIController.session_system`` returned: system ID
    and client as the session reports them, never the name of the SAP Logon
    entry and never a tool argument. With rules per system and no system
    there is nothing to look the rule up by. That is a refusal, never "no
    entry matches": the entry that does match may be the strict one.
    """
    if not _rules_need_system():
        return None, None
    try:
        sid, client = system
        return (
            config.machine_rules.rule_for(sid, client)
            if config.machine_sets_transactions else None,
            config.user_rules.rule_for(sid, client)
            if config.user_sets_transactions else None,
        )
    except (TypeError, ValueError):
        raise ValueError(_no_system_text(system)) from None


@dataclass(frozen=True)
class _SaveRule:
    """What the rules per system say about a save on one system.

    Without rules that depend on the system it is ``ask`` with no system:
    the save is asked about as it always was.
    """

    mode: str = SAVE_ASK
    # The system the rule was looked up by (DEV/100) and the entry of the
    # file that set "save" (DEV/100, DEV or default); empty where none did.
    system: str = ""
    entry: str = ""
    # Whose file that entry is in: the user's or the machine-wide one.
    layer: str = ""
    # True when the entry says "allow" and this run counts it as "ask"
    # (ServerConfig.save_allow_counts). Only used to say so.
    allow_set_aside: bool = False


def _save_rule(system) -> _SaveRule:
    """The rule for a save on the system of the session.

    *system* is system ID and client as the session reports them. With a
    rule that depends on the system and no system there is nothing to look
    the rule up by. That is a refusal, never "no entry matches": the entry
    that does match may be the one that says deny.

    "allow" comes from the user's own file only. In the machine-wide file it
    says that this file sets no limit there, so it is left out before the two
    are compared: it must never be what lets a save go without a question.
    """
    if not config.save_by_system:
        return _SaveRule()
    try:
        sid, client = system
        # The machine-wide rule first: where both files say the same, it is
        # the one the refusal names, because the user's file cannot undo it.
        rules = [
            (layer, file.rule_for(sid, client))
            for layer, file in ((MACHINE, config.machine_rules),
                                (USER, config.user_rules))
            if file is not None
        ]
    except (TypeError, ValueError):
        shown = repr(system)
        if len(shown) > 60:
            shown = shown[:57] + "..."
        files = _rule_files(user=config.user_sets_save,
                            machine=config.machine_sets_save)
        raise ValueError(
            "What happens at a save depends on the SAP system here (rules "
            f"per system in {files}), and this session reports no "
            f"system ID and client to look the rule up by (got {shown}). "
            "Nothing was sent to SAP. A session that is not logged on has "
            "no client yet, whatever its logon screen shows."
        ) from None
    # The stricter of the two counts. SAVE_VALUES runs from strict to
    # loose, and min() keeps the first of two that are equally strict.
    said = []
    for layer, rule in rules:
        mode, set_aside = rule.save, False
        if mode is None or (mode == SAVE_ALLOW and layer == MACHINE):
            continue
        if mode == SAVE_ALLOW and not config.save_allow_counts:
            mode, set_aside = SAVE_ASK, True
        said.append(_SaveRule(mode, rule.system, rule.set_in["save"], layer,
                              set_aside))
    if not said:
        return _SaveRule(system=rules[0][1].system)
    return min(said, key=lambda one: SAVE_VALUES.index(one.mode))


def _needs_no_question(rule: _SaveRule) -> bool:
    """True where a save is sent without a question: "save": "allow" in an
    entry of the user's own file, and in no other case. The one place that
    decides it for F11, the Save button and a popup answer."""
    return rule.mode == SAVE_ALLOW and rule.layer == USER


def _log_save_without_question(rule: _SaveRule, tool: str, target,
                               *, unread_question: bool = False) -> None:
    """The audit line of a save nobody is asked about, written before it is
    sent. ``approved_by`` names the file: no person approved it, and it does
    not read as if one had. *target* (``save_target``) says where it goes;
    the title of the screen is left out, it can hold names."""
    details = {"system": rule.system}
    if isinstance(target, dict):
        details.update({key: target[key]
                        for key in ("transaction", "program", "screen_number")
                        if target.get(key)})
    if unread_question:
        details["unread_question"] = True
    log_confirmation_event(SAVE_POINT, tool, "allowed_by_rule",
                           approved_by=USER_FILE_NAME, details=details)


def _set_by(rule: _SaveRule) -> str:
    if rule.layer == MACHINE:
        return (f"{_MACHINE_FILE} of this PC: \"save\": "
                f"\"{rule.mode}\" in its entry \"{rule.entry}\"")
    return (f"rules per system: \"save\": \"{rule.mode}\" in the entry "
            f"\"{rule.entry}\" of {USER_FILE_NAME}")


def _who_can_change(rule: _SaveRule) -> str:
    """Who can change the rule for a save, as a sentence of a refusal."""
    if rule.layer == MACHINE:
        return ("Only an administrator of this PC can change this, in that "
                "file. The user's own files and the launch options cannot "
                "loosen it.")
    return ("Only the user can change this, in that file, with a restart "
            "of the server.")


def _attach_denied_by(system, *, logon: bool = False
                      ) -> Optional[tuple[str, str, str]]:
    """Which rule denies working in a session on *system*: the layer
    (``MACHINE`` or ``USER``), the entry that says deny and the name looked
    up; None where no rule does. The machine-wide file first: where both say
    deny, it is the one named, because the user's file cannot undo it.

    *system* is system ID and client as the session reports them; the client
    is None for a session that is not logged on, which is then judged by its
    system alone (and again once it is logged on). *logon*: a logon the
    server is about to make, whose client is not known (None). Then an entry
    for one client of the system that says deny refuses it as well: the
    logon may lead to that client, and the password would be sent there.
    Raises TypeError or ValueError when there is no system ID to look the
    rule up by.
    """
    sid, client = system
    files = [(layer, file) for layer, file in ((MACHINE, config.machine_rules),
                                               (USER, config.user_rules))
             if file is not None]
    for layer, file in files:
        value, place, name = file.attach_for(sid, client)
        if value == ATTACH_DENY:
            return layer, place, name
    if logon and client is None:
        for layer, file in files:
            entries = file.clients_that_deny_attach(sid)
            if entries:
                return layer, entries[0], f"{sid}"
    return None


def _attach_where(layer: str, place: str) -> str:
    if layer == MACHINE:
        return (f"{_MACHINE_FILE} of this PC says \"attach\": \"deny\" in "
                f"its entry \"{place}\"")
    return (f"the rules per system say \"attach\": \"deny\" in the entry "
            f"\"{place}\" of {USER_FILE_NAME}")


# How a refusal of "attach" ends: what became of the session.
_ATTACHED_LEFT = ("Nothing was done, and the agent is not attached to any "
                  "SAP session now; the session's window stays open.")
_ATTACHED_BY_A_STEP = ("The steps ran, but the screen they led to is not shown, and the "
                       "agent is not attached to any SAP session now; the session's "
                       "window stays open.")
_OPENED_CLOSED = "The server closes the SAP window it opened for this."


def _attach_refusal(system, *, opened: bool = False) -> Optional[str]:
    """The refusal for working in a session on *system*, else None.

    *opened*: a logon ``sap_connect`` is about to make or has made in a
    window it opened, which it closes on a refusal (``_attach_denied_by``
    with *logon*); else the session is left open and the agent detached.

    *system* is system ID and client as the session reports them now
    (``SAPGUIController.session_system``). "attach" is "deny" when the
    machine-wide file or the user's file says so for that system and client
    (in each file the most specific entry counts). With such a rule and no
    system to look it up by, that is a refusal, never "no entry matches":
    the entry that does match may be the one that says deny.
    """
    if not config.attach_by_system:
        return None
    try:
        denied = _attach_denied_by(system, logon=opened)
    except (TypeError, ValueError):
        shown = repr(system)
        if len(shown) > 60:
            shown = shown[:57] + "..."
        files = _rule_files(user=config.user_denies_attach,
                            machine=config.machine_denies_attach)
        return (
            "Whether the assistant may work in a session depends on the SAP "
            f"system here (rules per system in {files}), and this session "
            f"reports no system ID to look the rule up by (got {shown}). "
            + (_OPENED_CLOSED if opened else _ATTACHED_LEFT)
        )
    if denied is None:
        return None
    layer, place, name = denied
    if opened and system[1] is None and "/" in place:
        # The logon's client is not known, and an entry for one client of
        # the system says deny: it may be the client the logon leads to.
        what = (f"The assistant may not log on to {name} without naming the "
                "client: the client field is empty, so the client the logon "
                f"leads to is not known, and {_attach_where(layer, place)}. "
                f"{_OPENED_CLOSED} Pass the client the user named as `client`.")
    else:
        what = (f"The assistant may not work in a session on {name}: "
                f"{_attach_where(layer, place)}. "
                + (_OPENED_CLOSED if opened else _ATTACHED_LEFT))
    if layer == MACHINE:
        who = ("Only an administrator of this PC can change this, in that "
               "file. The user's own files and the launch options cannot "
               "loosen it.")
    else:
        who = ("Only the user can change this, in that file, with a restart "
               "of the server.")
    return f"{what} Tell the user. {who}"


def _attach_refusal_of(c) -> Optional[str]:
    """``_attach_refusal`` for the session *c* is bound to, read now. Runs
    on the COM thread. A read that fails raises (a busy session, a COM
    error): the call fails without being judged, and ``_com`` retries what
    is transient. Only values that are no system ID and client are judged,
    as no system."""
    if not config.attach_by_system:
        return None
    return _attach_refusal(c.session_system())


def _save_denied(rule: _SaveRule, tool: str, *, popup: bool = False,
                 looks_like: str = "") -> NothingSentError:
    """The refusal of a save on a system whose rule says deny.

    It is a refusal by rule, not a person's no, so it is an error like a
    blocked transaction and has its own audit line. The save question is
    not asked.

    The text says what the rule is and no more: the server refuses the
    saves it recognises (the key, the Save button, a popup answer), so it
    does not say that nothing can be saved there. It tells the assistant
    to leave every save on that system to the user.

    *looks_like*: what makes it look like a save or a post where it is not
    one of those three (``commits.py``).
    """
    log_confirmation_event(SAVE_POINT, tool, "denied_by_rule",
                           details={"looks_like": looks_like} if looks_like else None)
    if looks_like:
        start = (f"Not sent: {looks_like}. What looks like a save or a post is "
                 f"refused on {rule.system}")
        end = (". Nothing was sent. " + _who_can_change(rule)
               + _NOT_FROM_INSIDE
               + " Leave it to the user, who can do it in SAP GUI.")
    elif popup:
        start = ("Popup button not pressed: this press may save, and a "
                 f"save is refused on {rule.system}")
        end = (". Nothing was pressed. " + _who_can_change(rule)
               + _NOT_FROM_INSIDE
               + " The popup is on the screen: leave every save on "
               f"{rule.system} to the user, who can answer it in SAP GUI.")
    else:
        start = f"Save not sent: a save is refused on {rule.system}"
        end = (". Nothing was sent. " + _who_can_change(rule)
               + _NOT_FROM_INSIDE
               + " The entries are on the screen: leave every save on "
               f"{rule.system} to the user, who can press Save in SAP GUI.")
    return NothingSentError(f"{start} ({_set_by(rule)}){end}")


def _person_only(rule: _SaveRule) -> str:
    """The sentence for a save that no person approved where the rule
    says ask-user; empty for every other rule."""
    if rule.mode != SAVE_ASK_USER:
        return ""
    return (f" On {rule.system} only a person's yes counts for a save "
            f"({_set_by(rule)}).")


def _not_a_person(rule: _SaveRule, subject: dict, tool: str, *,
                  popup: bool = False) -> dict:
    """The refusal when a yes that is not a person's reaches a save on a
    system whose rule says ask-user. ask_user has logged the yes as
    accepted, so the refusal gets its own audit line.

    A second line of defence: where the rule says ask-user the question is
    asked without the launch points (_elicit_save), so ask_user itself
    refuses a yes that came too fast for a person and logs it as declined.
    Nothing reaches this refusal unless that changes."""
    log_confirmation_event(SAVE_POINT, tool, "not_a_person")
    return {
        "status": "cancelled",
        "action": "not_a_person",
        **subject,
        "reason": "The approval was not a person's",
        "error": (
            ("Popup button not pressed" if popup else "Save not sent")
            + ": the approval was not a person's." + _person_only(rule)
            + (" Nothing was pressed." if popup else " Nothing was sent.")
        ),
    }


def _system_of_target(target) -> Optional[tuple]:
    """System ID and client of a save target (``save_target``), by the
    rule of ``session_system``: without a user there is no client. A logon
    screen reports one that the logon does not lead to. The target holds
    every value as text, and nothing where SAP gave none."""
    if not isinstance(target, dict):
        return None
    return (target.get("system"),
            target.get("client") if target.get("user") else None)


def _system_for_save(c):
    """On the COM thread: system ID and client of the session, for the
    question about a popup answer that may save (it names the system, as
    the Save question does) and for the rule of a save."""
    return c.session_system()


def _system_text(system) -> str:
    """*system* (``session_system``) in words: ``DEV/100``, ``DEV`` without
    a client, nothing where nothing was read."""
    if not isinstance(system, (tuple, list)):
        return ""
    return "/".join(str(v) for v in system if v)


def _system_moved(c, system) -> Optional[str]:
    """On the COM thread, in the job that presses: why the press must not
    go out, or None. The question named *system* and the rule for a save
    was looked up by it; a session that reports another one now is not the
    one the user said yes for, and may be under another rule."""
    now = c.session_system()
    if now == system:
        return None
    return ("The session reports another SAP system now than when the "
            "press was checked. Nothing was pressed; read the popup again.")


@dataclass(frozen=True)
class _Refusal:
    """Why a transaction does not start: the layer that said no.

    ``machine``: the "transactions" of the machine-wide rule for the
    system.
    ``general``: the general policy (the per-user policy.json, else the
    preset "default"), where no rule per system stands in for it.
    ``launch``: the general policy, named by a launch option.
    ``system``: the "transactions" of the user's rule for the system.
    ``allowlist``: --allowed-transactions.
    """

    layer: str
    policy: Optional[TransactionPolicy] = None
    # The user's rule for the system; None where the user's file sets
    # "transactions" for no system.
    rule: Optional[RuleInForce] = None
    # The machine-wide rule for the system, for the layer ``machine``.
    machine: Optional[RuleInForce] = None


def _transaction_refusal(canonical: str, system=None) -> Optional[_Refusal]:
    """None when *canonical* may start on *system*, else the refusal.

    Every layer has to permit the code. Without rules per system that is
    the general policy and --allowed-transactions, as it always was. A rule
    per system that sets "transactions" in the user's file stands in for
    the general policy on that system, as one unit. It does not when a
    launch option named the general policy: a launch option is never
    loosened by systems.json, so the code then has to pass both.
    --allowed-transactions counts on every system.

    The machine-wide rule stands in for nothing: where it sets
    "transactions" for the system the code has to pass that too, whatever
    the other layers say. It is asked first, so that a code it refuses is
    reported as its refusal: nothing the user changes would open that code.
    """
    machine, rule = _system_rules(system)
    by_machine = machine.transactions if machine is not None else None
    if by_machine is not None and not by_machine.permits(canonical):
        return _Refusal("machine", by_machine, rule, machine)
    by_system = rule.transactions if rule is not None else None
    if by_system is None or config.policy_from_launch:
        if not config.policy.permits(canonical):
            return _Refusal(
                "launch" if config.policy_from_launch else "general",
                config.policy, rule)
    if by_system is not None and not by_system.permits(canonical):
        return _Refusal("system", by_system, rule)
    if (config.allowed_transactions is not None
            and canonical not in config.allowed_transactions):
        return _Refusal("allowlist", None, rule)
    return None


_NOT_FROM_INSIDE = (
    " It cannot be changed from inside the session - tell the user instead "
    "of looking for another way in."
)


def _how_to_allow(canonical: str, refusal: _Refusal) -> str:
    """Text for a 'blocked' error: which layer blocked, and what the USER
    can do about it. Without rules per system it is the text it always was."""
    policy, rule = refusal.policy, refusal.rule
    if refusal.layer == "machine":
        machine = refusal.machine
        return (
            f" on {machine.system} ({_MACHINE_FILE} of this PC: "
            f"\"transactions\" of its entry "
            f"\"{machine.set_in['transactions']}\", "
            f"preset '{policy.preset}'). Only an administrator of this PC "
            "can change this, in that file. The user's own files and the "
            "launch options cannot loosen it."
            + _NOT_FROM_INSIDE
        )
    if rule is None:
        return policy.how_to_allow(canonical)
    by_system = rule.transactions is not None
    if refusal.layer == "system":
        entry = rule.set_in["transactions"]
        how = (
            f"name {canonical} in the allow list of that entry (a wildcard "
            "does not open a session command)"
            if canonical in SESSION_COMMANDS
            else f"allow {canonical} in that entry"
        )
        return (
            f" on {rule.system} (rules per system: \"transactions\" of the "
            f"entry \"{entry}\" in {USER_FILE_NAME}, preset "
            f"'{policy.preset}'). Only the user can change this: {how}, "
            "then restart the server." + _NOT_FROM_INSIDE
        )
    if refusal.layer == "launch":
        return (
            " (the transaction policy of the server's launch options, "
            f"preset '{policy.preset}'; it counts on every system"
            + (
                f". {USER_FILE_NAME} sets \"transactions\" for "
                f"{rule.system}, but a launch option is never loosened by "
                f"{USER_FILE_NAME}: a transaction has to pass both"
                if by_system else ""
            )
            + "). Only the user can change this: in the launch options of "
            f"the server entry (--policy-preset, --policy-file or "
            f"{POLICY_FILE_ENV})"
            + (
                ", or in the per-user policy.json, whose lists are added to "
                "--policy-preset"
                if config.policy_lists_from_user_file else ""
            )
            + ", then restart the server." + _NOT_FROM_INSIDE
        )
    # Not a launch option here: with rules per system it would count on
    # every system, also on those with an entry of their own.
    return (
        f" (transaction policy preset '{policy.preset}'; {USER_FILE_NAME} "
        f"sets no \"transactions\" for {rule.system}, the system of this "
        "session, so the general policy counts there). Only the user can "
        f"change this: allow {canonical} in the per-user policy.json, or "
        f"set \"transactions\" for {rule.system} in {USER_FILE_NAME}, then "
        "restart the server." + _NOT_FROM_INSIDE
    )


def _second_reading_reason(refusal: _Refusal) -> str:
    """Which layer does not permit the second reading of a command-field
    value, as the start of "... <code>". Without rules per system it is the
    text it always was."""
    rule = refusal.rule
    if refusal.layer == "allowlist":
        return "the allowed transaction list does not have"
    if refusal.layer == "machine":
        machine = refusal.machine
        return (
            f"the machine-wide rule for {machine.system} (\"transactions\" "
            f"of the entry \"{machine.set_in['transactions']}\" in "
            f"{_MACHINE_FILE} of this PC) does not permit"
        )
    if rule is None:
        return "the transaction policy does not permit"
    if refusal.layer == "system":
        return (
            f"the rule for {rule.system} (\"transactions\" of the entry "
            f"\"{rule.set_in['transactions']}\" in {USER_FILE_NAME}) does "
            "not permit"
        )
    if refusal.layer == "launch":
        return ("the transaction policy of the server's launch options "
                "does not permit")
    return (f"the general transaction policy, which counts on {rule.system}, "
            "does not permit")


def _refusal_text(canonical: str, refusal: _Refusal, source: str) -> str:
    via = f" (attempted via {source})" if source != "transaction" else ""
    if refusal.layer == "allowlist":
        text = f"Transaction {canonical} is not in the allowed transaction list{via}"
        rule = refusal.rule
        if rule is not None and rule.transactions is not None:
            text += (
                " (--allowed-transactions, a launch option: it counts on "
                f"every system, also on {rule.system}, where "
                f"{USER_FILE_NAME} sets \"transactions\")"
            )
        return text
    what = (
        f"{canonical} is a session command, not a transaction "
        f"({SESSION_COMMANDS[canonical]}). It"
        if canonical in SESSION_COMMANDS
        else f"Transaction {canonical}"
    )
    return (
        f"{what} is blocked by security policy{via}"
        f"{_how_to_allow(canonical, refusal)}"
    )


def _is_transaction_allowed(tcode: str, system=None) -> tuple[bool, str]:
    """Return allow/deny decision plus the canonical transaction code.

    *system*: see ``_system_rules``. Raises ValueError when the rules per
    system need one and it is not given or not a system.
    """
    canonical = _normalize_transaction_code(tcode)
    return _transaction_refusal(canonical, system) is None, canonical


def _is_leave_transaction_command(tcode: object) -> bool:
    """Return True for a bare ``/n``: leave the current transaction."""
    return isinstance(tcode, str) and tcode.strip().upper() == "/N"


def _enforce_transaction_policy(tcode: str, *, source: str = "transaction",
                                system=None) -> str:
    """Raise when a transaction is not permitted by the active policy.

    *system* is the system of the bound session, for the rules per system
    (``_system_rules``); without such rules it is not looked at.
    """
    # A bare /n starts nothing, so there is no code to check against the
    # block/allow lists; it returns to the session's start screen.
    if _is_leave_transaction_command(tcode):
        return "/N"

    canonical = _normalize_transaction_code(tcode)
    refusal = _transaction_refusal(canonical, system)
    if refusal is None:
        return canonical
    raise ValueError(_refusal_text(canonical, refusal, source))


def _compact_command_field_name(field_id: str) -> str:
    """Return a normalized field leaf name for OK-code detection."""
    if not isinstance(field_id, str):
        return ""

    normalized = field_id.replace("\\", "/").strip()
    if "wnd[" in normalized:
        normalized = "wnd[" + normalized.split("wnd[", 1)[1]
    leaf = normalized.rsplit("/", 1)[-1].lower()
    for prefix in _COMMAND_FIELD_PREFIXES:
        if leaf.startswith(prefix) and len(leaf) > len(prefix):
            leaf = leaf[len(prefix):]
            break
    return re.sub(r"[^a-z0-9]", "", leaf)


def _is_okcode_field(field_id: str) -> bool:
    """Return True when a field ID likely targets an SAP command field."""
    compact = _compact_command_field_name(field_id)
    if not compact:
        return False
    if compact in {name.replace("_", "") for name in _COMMAND_FIELD_EXACT_NAMES}:
        return True
    return (
        compact.endswith("okcd")
        or compact.endswith("okcode")
        or compact.endswith("tcode")
        or "commandcode" in compact
        or "transactioncode" in compact
    )


def _okcode_start_token(value: object) -> str | None:
    """Return the code a command-field value tries to start, or None.

    Only for values the normalizer could not parse as a whole. The code is
    the first word of the value: SAP ends it at the first space, with a
    prefix and without one (seen on SAP GUI 8.10: ``SE11 X`` and
    ``/nSE11 X`` start SE11; what follows the space does not count).

    - A value that starts with /n, /o, /* or * (after any leading '=')
      starts a transaction. The word behind the prefixes is returned
      whatever it is, so that the caller can refuse what it cannot check.
      Where that word is empty and text follows (``/n;SU01``), the text up
      to the next space is returned, which is the name SAP looks up; it is
      no code, so the caller refuses it. Only a bare prefix returns None.
    - A value without a prefix (``SU01 X``) returns its first word when that
      is a transaction code. Anything else (``%PC X``, ``&ALL``) is a
      function code and returns None.

    The word ends at whitespace or ';'. SAP ends it at a space only and
    reads ``SU01;X`` as one name, which it does not know. Ending it in more
    places checks more than SAP starts, never less.
    """
    if not isinstance(value, str):
        return None
    text = value.strip()
    lead = _LEADING_EQUALS_RE.match(text)
    pos = lead.end() if lead else 0
    has_prefix = _OKCODE_ONE_PREFIX_RE.match(text, pos) is not None
    # Prefixes come off one at a time, and a code in a namespace is where it
    # stops, also when the namespace starts with N or O
    # (/*/OPT/VIM_WP FIELD=VALUE names /OPT/VIM_WP, not PT/VIM_WP). By
    # position, without copying the text: a value can be long.
    end = -1
    while True:
        if end < pos:
            stop = _OKCODE_TOKEN_END_RE.search(text, pos)
            end = stop.start() if stop else len(text)
        if _is_namespaced_code(text, pos, end):
            break
        one = _OKCODE_ONE_PREFIX_RE.match(text, pos)
        if not one:
            break
        pos = one.end()
    token = text[pos:end]
    if has_prefix:
        return token or text[pos:].split(" ", 1)[0] or None
    if _normalize_transaction_code(token, strict=False) is None:
        return None
    return token


def _command_field_code(value: object) -> str | None:
    """The code SAP starts for a value typed into the command field, or None.

    The command field takes one prefix off whatever follows, also off a code
    in a namespace that was typed without a prefix: there ``/OPT/VIM_WP`` is
    ``/o`` and the code ``PT/VIM_WP`` (seen on SAP GUI 8.10: it opens a
    session that answers "Transaction PT/XX01 is unknown"). The code is the
    first word of what is left (``/*XD03 KUNNR=1``, ``SE11 X``). None when
    that word is not a code.

    Behind a leading ``=`` no prefix comes off: ``=/OPT/VIM_WP`` is the code
    ``/OPT/VIM_WP``, and ``=/nSE11`` is the name ``/NSE11``, which SAP does
    not know (both seen on SAP GUI 8.10).
    """
    if not isinstance(value, str):
        return None
    text = value.strip().upper()
    lead = _LEADING_EQUALS_RE.match(text)
    if lead:
        rest = text[lead.end():]
    else:
        match = _OKCODE_ONE_PREFIX_RE.match(text)
        rest = text[match.end():].strip() if match else text
    if _SESSION_CLOSE_RE.fullmatch(rest):
        return "/I"
    token = _OKCODE_TOKEN_END_RE.split(rest, maxsplit=1)[0]
    return token if _TRANSACTION_CODE_RE.fullmatch(token) else None


def _check_okcode_bypass(field_id: str, value: str, system=None):
    """Block attempts to execute blocked transactions via the OK-code field.

    *system*: the system of the bound session (``_system_rules``).
    """
    if not _is_okcode_field(field_id):
        return
    if not isinstance(value, str):
        # sap_set_batch_fields takes any JSON value. SAP GUI converts one
        # that is no text its own way (100.0 arrives as 100, 1.5 as 1,5,
        # true as -1), so the text checked here would not be the text SAP
        # reads.
        raise ValueError(
            f"The value for the command field {field_id!r} is no text "
            f"({type(value).__name__}). SAP GUI would convert it its own "
            "way, and the security policy could not check what SAP then "
            "reads; refused. Send the value as text."
        )
    if not value.isprintable():
        # The second layer behind ArgumentMiddleware, which refuses a NUL
        # in any argument: SAP GUI stops reading a text there, so SU01 with
        # a NUL and anything behind it is SU01 for SAP and a function code
        # for a check that reads the whole text. No command needs a
        # character that cannot be seen (a control character, a tab, a line
        # break, a zero-width or no-break space), so none gets through:
        # what SAP makes of each of them is not something to find out one
        # by one. Visible characters outside ASCII pass. SAP looks a code
        # up as it is written (seen on SAP GUI 8.10 with a Unicode system:
        # full-width "SU01" is an unknown transaction, not SU01).
        raise ValueError(
            f"The value for the command field {field_id!r} holds a "
            "character that cannot be seen (a control character, a tab, a "
            "line break, or a space other than the plain one). SAP GUI may "
            "read such a text another way than it is written, and the "
            "security policy could not check what SAP then reads; refused. "
            "Send the text without it."
        )
    candidate = _normalize_transaction_code(value, strict=False)
    if candidate is None:
        # A value that does not parse as a whole (/*SU01 FIELD=VALUE,
        # SU01 X, *SU01): check the code it names, its first word. Fail
        # closed when a prefix says that a transaction starts and there is
        # no code the policy can check.
        token = _okcode_start_token(value)
        if token is None:
            return
        candidate = _normalize_transaction_code(token, strict=False)
        if candidate is None:
            raise ValueError(
                f"Command field value {value!r} starts a transaction, but "
                f"{token!r} is not a transaction code the security policy "
                "can check; refused"
            )
    _enforce_transaction_policy(
        candidate, source="command field", system=system)
    # The normalizer reads a code in a namespace as that code. The command
    # field does not when the namespace starts with N or O and no prefix
    # stands in front: the policy has to permit what SAP would start, too.
    typed = _normalize_transaction_code(
        _command_field_code(value) or "", strict=False)
    if typed is None or typed == candidate:
        return
    refusal = _transaction_refusal(typed, system)
    if refusal is not None:
        reason = _second_reading_reason(refusal)
        raise ValueError(
            f"Command field value {value.strip()!r} is blocked by security "
            f"policy: SAP reads it as a prefix and the code {typed}, not as "
            f"{candidate}, and {reason} "
            f"{typed}. Write /n{candidate} to start {candidate}."
        )


def _is_transaction_blocked(tcode: str, system=None) -> bool:
    """Check if a transaction is blocked by security policy."""
    allowed, _ = _is_transaction_allowed(tcode, system)
    return not allowed


async def _under_policy(ctx: Context, check, action, *,
                        can_start: bool = True):
    """Run *action(controller)* on the COM thread once *check(system)* passed.

    *check* raises when the transaction policy refuses the call. Without
    rules per system it runs here, before the controller is looked up, as
    it always did, and gets no system. With them the policy depends on the
    system of the bound session. The system is then read on the COM thread
    and the check runs there, in the same call as the action: between a
    check and an action in two calls, another call of the same client could
    bind another session. *can_start* false: the call names no command
    field and can start nothing, so the system is not read for it.
    """
    if not (can_start and _rules_need_system()):
        check(None)
        c = _ctrl(ctx)
        return await _com(lambda: action(c))
    c = _ctrl(ctx)

    def checked():
        check(c.session_system())
        return action(c)

    return await _com(checked)


_KEY_MAP = {
    "Enter": VKey.ENTER,
    "F1": VKey.F1, "F2": VKey.F2, "F3": VKey.F3, "Back": VKey.F3,
    "F4": VKey.F4, "F5": VKey.F5, "Refresh": VKey.F5,
    "F6": VKey.F6, "F7": VKey.F7, "F8": VKey.F8, "Execute": VKey.F8,
    "F9": VKey.F9, "F10": VKey.F10, "F11": VKey.F11, "Save": VKey.F11,
    "F12": VKey.F12, "Cancel": VKey.F12,
    # Shift+F keys (common in SAP: Shift+F1=WhereUsed, Shift+F4=CloseAll, etc.)
    "Shift+F1": VKey.SHIFT_F1, "Shift+F2": VKey.SHIFT_F2,
    "Shift+F3": VKey.SHIFT_F3, "Shift+F4": VKey.SHIFT_F4,
    "Shift+F5": VKey.SHIFT_F5, "Shift+F6": VKey.SHIFT_F6,
    "Shift+F7": VKey.SHIFT_F7, "Shift+F8": VKey.SHIFT_F8,
    "Shift+F9": VKey.SHIFT_F9,
    "Shift+F11": VKey.SHIFT_F11,
    "Shift+F12": VKey.SHIFT_F12,
    # Ctrl combinations
    "Ctrl+F": VKey.CTRL_F, "Ctrl+G": VKey.CTRL_G, "Ctrl+P": VKey.CTRL_P,
}


def _parse_key(key: str) -> int:
    """Parse key name to VKey code."""
    if key not in _KEY_MAP:
        raise ValueError(
            f"Unknown key: '{key}'. Valid keys: {', '.join(_KEY_MAP.keys())}"
        )
    return _KEY_MAP[key]


# Keys that trigger a save confirmation via elicitation
_SAVE_KEYS = {"F11", "Save"}


async def _elicit_save(ctx: Context, message: str,
                       tool: str = "sap_send_key",
                       shown: object = None,
                       title: str = "Yes, save",
                       remedy: str = REMEDY_SAVE,
                       *, rule: _SaveRule) -> tuple[str, str] | Ask | str:
    """Ask the user to confirm a save. *title* labels the yes box, and
    *remedy* says what the user can do when no person saw the question.
    *rule* is the rule for a save on the system of the session: only where
    it says ``ask`` can the launch option answer. It has no default: a
    caller that forgot it would ask as if no rule stood.

    Returns who approved (``user``, or ``launch`` under
    ``--client-approves save``) if the save may go ahead, an ``Ask`` to
    return on MCP 2026-07-28, else the action (``decline`` / ``cancel`` /
    ``changed``, or ``CANNOT_ASK`` where no question could be asked) and a
    note that is empty when a person answered (confirmation.ask_user).
    """
    # Shown as a checkbox (CLI): tick it and Accept to save.
    answer = await ask_user(ctx, points=SAVE_POINT, tool=tool,
                            message=message, response_title=title,
                            gate=SAVE_GATE, can_ask=True, shown=shown,
                            launch_points=(config.client_approves
                                           if rule.mode == SAVE_ASK else ()),
                            remedy=remedy)
    if isinstance(answer, Ask):
        return answer
    if answer.yes:
        return answer.approved_by  # proceed
    note = answer.note
    if (note and answer.action != "changed" and rule.mode == SAVE_ASK_USER
            and SAVE_POINT in config.client_approves):
        # No person answered, on a system where only a person's yes counts,
        # under a launch option that answers a save elsewhere: the text
        # says why the yes did nothing here. ("changed" has a note too, and
        # there a person may well have answered.)
        note += _person_only(rule)
    return answer.action, note


def _where(target: object) -> str:
    """The save target in words, for the question and a refusal."""
    if not isinstance(target, dict):
        return ""
    screen = target.get("title") or ""
    detail = ", ".join(str(target[k]) for k in ("transaction", "program", "screen_number")
                       if target.get(k))
    if detail:
        screen = f"{screen} ({detail})" if screen else detail
    system = "/".join(str(target[k]) for k in ("system", "client") if target.get(k))
    parts = [f"screen '{screen}'" if screen else "", f"system {system}" if system else ""]
    return " on ".join(p for p in parts if p)


async def _confirm_save(ctx: Context, what: str, target: object = None, *,
                        tool: str = "sap_send_key",
                        subject: dict | None = None,
                        rule: _SaveRule) -> dict | Ask | str:
    """Ask the user before a save; *what* says what is about to be sent and
    *target* (``save_target``) where.

    Returns who approved (``user`` or ``launch``) if the save may go ahead,
    an ``Ask`` to return on MCP 2026-07-28, or a cancellation dict that
    carries *subject* (the key or button).
    Raises ``ValueError`` where the user could not be asked (a client that
    cannot show the question, a call from a script): an error, not a decline.
    """
    where = _where(target)
    declined = await _elicit_save(ctx, (
        f"You are about to {what} in SAP. This can persist changes to the "
        "database."
        + (f" It goes to {where}." if where else "")
        + " Do you want to proceed?"
    ), tool, shown=target, rule=rule)
    if isinstance(declined, (str, Ask)):
        return declined
    action, note = declined
    if action == CANNOT_ASK:
        raise NothingSentError(
            "Save not sent: the user could not be asked. Nothing was sent to "
            f"SAP.{note}"
        )
    if action == "changed":
        # MCP 2026-07-28: the answer round found another screen. The person
        # may well have said yes: it is not a decline.
        return {
            "status": "cancelled",
            "action": "changed",
            **(subject or {}),
            "reason": "The SAP screen changed before the answer arrived",
            "error": f"Save not sent.{note}",
        }
    return {
        "status": "cancelled",
        "action": action,
        **(subject or {}),
        "reason": f"User did not confirm save ({action})",
        # Same wording as a decline at a confirmation point, which the
        # instructions tell agents to stop on.
        "error": f"Save declined by user ({action}). Nothing was sent.{note}",
    }


def _no_approver(subject: dict, tool: str, *, popup: bool = False) -> dict:
    """The refusal when a yes names no known approver (``APPROVERS``): a
    save or a save-shaped popup press goes ahead only for a person's yes or,
    under ``--client-approves save``, the launcher's. Every other value is
    refused, an empty ``approved_by`` included.

    ask_user has already logged the yes as accepted, so the refusal gets its
    own audit line. *popup* words it for a button press on a popup.
    """
    log_confirmation_event(SAVE_POINT, tool, "no_approver")
    return {
        "status": "cancelled",
        "action": "no_approver",
        **subject,
        "reason": "The approval named no approver",
        "error": (
            "Popup button not pressed: the approval named no approver. "
            "Nothing was pressed." if popup else
            "Save not sent: the approval named no approver. Nothing was sent."
        ),
    }


def _save_target_changed(subject: dict, asked: object, now: object,
                         *, without_question: bool = False) -> dict:
    """The refusal when the screen changed between the approval and the save,
    or, *without_question*, between the check and the save."""
    since = ("while it was being checked" if without_question
             else "after the save was approved")
    changed = ([k for k in asked if asked.get(k) != now.get(k)]
               if isinstance(asked, dict) and isinstance(now, dict) else [])
    where = _where(now)
    return {
        "status": "cancelled",
        "action": "changed",
        **subject,
        "changed": changed,
        "reason": f"The SAP screen changed {since}",
        "error": (
            f"Save not sent: the SAP screen changed {since}"
            + (f" (now {where})" if where else "")
            + ". Nothing was sent. Read the screen again and repeat the call "
            "if the save is still wanted."
        ),
    }


async def _gated_save(ctx: Context, c, *, tool: str, what: str,
                      subject: dict, send) -> dict | InputRequiredResult:
    """A save (F11, the Save button): ask the user, then send it only to the
    screen the question was about.

    The screen, system, client, user and session (``save_target``) are read
    for the question and again in the same COM job as the save, so a person
    who moves on in SAP GUI while the dialog is open, a popup that opens or
    another call in between keeps the save from reaching another screen. On
    MCP 2026-07-28 the answer round also compares with the question round
    (``ask_user``'s ``shown``).

    With rules per system the rule is looked up by the system and client of
    that same read, so the save can only reach the system whose rule was
    applied: where it says ``deny`` the save question is not asked and
    nothing is sent, where it says ``ask-user`` only a person's yes sends it.
    Where the user's file says ``allow`` nobody is asked: the save is logged
    and sent, after the same second read.
    """
    target = await _com(c.save_target)
    rule = _save_rule(_system_of_target(target))
    if rule.mode == SAVE_DENY:
        raise _save_denied(rule, tool)
    not_asked = _needs_no_question(rule) and not await answers(ctx, SAVE_GATE)
    if not_asked:
        _log_save_without_question(rule, tool, target)
    else:
        approved = await _confirm_save(ctx, what, target, tool=tool,
                                       subject=subject, rule=rule)
        if isinstance(approved, Ask):
            return approved.result
        if approved not in APPROVERS:  # only a known approver sends the save
            return approved if isinstance(approved, dict) else _no_approver(subject, tool)
        if rule.mode == SAVE_ASK_USER and approved != APPROVED_BY_USER:
            return _not_a_person(rule, subject, tool)

    def recheck_and_send():
        now = c.save_target()
        if now != target:
            return None, now
        return send(), None

    result, now = await _com(recheck_and_send)
    if result is None:
        log_confirmation_event(SAVE_POINT, tool, "changed")
        return _save_target_changed(subject, target, now,
                                    without_question=not_asked)
    if not_asked:
        result[NOT_ASKED_KEY] = NOT_ASKED
    else:
        result[confirmed_key(approved)] = True
    return result


def _popup_shown(plan: dict) -> dict:
    """What a popup question shows: the window, its text and the button.
    On MCP 2026-07-28 the answer counts only if the popup still reads so."""
    popup = plan.get("popup") or {}
    btn = plan.get("button") or {}
    return {
        "window": popup.get("window_id"),
        "title": popup.get("title"),
        "texts": popup.get("texts"),
        "button": [btn.get("id"), btn.get("text"), btn.get("tooltip")],
        "unread_question": bool(plan.get("unread_question")),
    }


async def _confirm_popup_save(ctx: Context, plan: dict,
                              tool: str = "sap_handle_popup",
                              *, rule: _SaveRule,
                              system=None) -> dict | Ask | str:
    """The Save key's confirmation, for a press on a save-shaped popup or
    an answer to a popup question the tool cannot read.

    *system* is the system read with the popup, which the question names
    as the Save question does; *rule* is the rule for a save on it. On MCP
    2026-07-28 the answer round reads both again and looks the rule up
    anew: the yes was given for the system of the question round, so it
    counts only if the session still reports that one.

    Returns who approved (``user`` or ``launch``) if the press may go
    ahead, an ``Ask`` to return on MCP 2026-07-28, else the popup read with
    ``status: cancelled`` (nothing was pressed).
    Raises ``ValueError`` where the user could not be asked.
    """
    popup = plan["popup"]
    btn = plan.get("button") or {}
    label = btn.get("text") or btn.get("tooltip") or "?"
    title = popup.get("title") or popup.get("window_id", "")
    question = " ".join(popup.get("texts", []))[:200]
    where = _system_text(system)
    on = f" on system {where}" if where else ""
    if plan.get("unread_question"):
        message = (
            f"You are about to answer the SAP popup '{title}'{on} with '{label}'. "
            "Its question is shown in a browser control the tool cannot "
            "read, so this answer may save, delete or discard data. Check "
            "the question in the SAP window. Do you want to proceed?"
        )
    else:
        message = (
            f"You are about to press '{label}' on the SAP popup '{title}'"
            + (f" ({question})" if question else "")
            + on
            + ", which may save changes to the database. "
            "Do you want to proceed?"
        )
    shown = _popup_shown(plan)
    shown["system"] = system
    # The box names the button: "Yes, save" would be wrong for No.
    declined = await _elicit_save(ctx, message, tool, shown=shown,
                                  title=f"Yes, press '{label[:40]}'",
                                  remedy=REMEDY_POPUP, rule=rule)
    if isinstance(declined, (str, Ask)):
        return declined
    action, note = declined
    if action == CANNOT_ASK:
        raise NothingSentError(
            "Popup button not pressed: the user could not be asked. Nothing "
            f"was pressed.{note}"
        )
    if action == "changed":
        # MCP 2026-07-28: the answer round found another popup, or another
        # text or button on it. The person may well have said yes: it is not
        # a decline (as in _confirm_save), which the instructions tell agents
        # to stop on. The read is of the popup that is open now.
        popup.update({
            "status": "cancelled",
            "action": "changed",
            "button": label,
            "reason": "The popup changed before the answer arrived",
            "error": f"Popup button not pressed.{note}",
        })
        return popup
    # The popup is still open and unchanged: keep its buttons for the next
    # step (e.g. press "No").
    what = "the answer" if plan.get("unread_question") else "save"
    popup.update({
        "status": "cancelled",
        "action": "none",
        "button": label,
        "reason": f"User did not confirm {what} ({action})",
        "error": (f"Popup answer declined by user ({action}). "
                  f"Nothing was pressed.{note}"),
    })
    return popup


def _to_dict(obj):
    """Convert dataclass to dict, pass dicts through unchanged."""
    return obj.__dict__ if hasattr(obj, '__dict__') and not isinstance(obj, dict) else obj


# ===========================================================================
# Connection tools
# ===========================================================================

# Not read-only (it opens a connection and logs on), but kept in the read tier
# so the exploration profile can still log on.
@mcp.tool(annotations=_WRITE, tags=_TAGS_READ)
async def sap_connect(
    system_description: str,
    ctx: Context,
    client: str | None = None,
    user: str | None = None,
    language: str | None = None,
) -> dict:
    """Connect to an SAP system by its name in SAP Logon Pad.

    Credentials are resolved from a .env file (SAP_USER, SAP_PASSWORD,
    SAP_CLIENT, SAP_LANGUAGE) so passwords never appear in MCP tool calls.
    Parameters provided here override the .env values (except password).
    If SAP is already open and logged in, use sap_connect_existing instead."""
    c = _ctrl(ctx)
    kwargs: dict[str, str] = {"system_description": system_description}
    # Resolve credentials: explicit param > env var > omit
    kwargs["user"] = user or os.environ.get("SAP_USER") or None
    kwargs["client"] = client or os.environ.get("SAP_CLIENT") or None
    kwargs["language"] = language or os.environ.get("SAP_LANGUAGE") or None
    kwargs["password"] = os.environ.get("SAP_PASSWORD") or None
    # Strip None values so controller uses its own defaults
    kwargs = {k: v for k, v in kwargs.items() if v is not None}
    if config.attach_by_system:
        # Checked on the logon screen before the password is typed, and
        # again after the logon; a refused connection is closed.
        kwargs["check"] = lambda system, client: _attach_refusal(
            (system, client), opened=True)
    info = _to_dict(await _com(lambda: c.connect(**kwargs)))
    rules = await _rules_notice(c)
    return {**info, **_dialog_notice(ctx, rules), **rules}


# "DEV(2)/100 " in front of a window title: the system, session number and
# client, which the attach dialog shows in their own columns already.
_TITLE_PREFIX_RE = re.compile(r"^\S+\(\d+\)/\d+\s+")
_SYSTEM_ID_RE = re.compile(r"^[A-Z0-9]{3}$")
_CLIENT_RE = re.compile(r"^\d{3}$")


def _dialog_notice(ctx: Context, rules: dict) -> dict:
    """For the result of an attach: what this client declared about the
    server's questions, so that the user hears at the start, not at the last
    step of a task, that a save will be refused here.

    Nothing when the connection does not say. A client can declare the
    capability and still answer without showing anything (the Claude desktop
    app's Code tab did), so ``True`` is reported as what was declared, with
    no promise; only ``False`` carries a note.

    *rules* is what the same result says about the rules (``_rules_notice``):
    where a save needs no question on the system of the session, the note
    does not say that a save is refused there.
    """
    declared = client_declared_dialogs(ctx)
    if declared is None:
        return {}
    if declared:
        return {"client_declared_dialogs": True}
    in_force = rules.get("rules") or {}
    if (in_force.get("save") or {}).get("rule") == SAVE_ALLOW:
        return {
            "client_declared_dialogs": False,
            "client_dialogs_note": (
                "This client did not declare that it can show the server's "
                "questions. A call at a confirmation point will be refused "
                f"here. A save on {in_force.get('system')} needs no question "
                "(rules.save); on a system where it needs one it will be "
                f"refused as well. Tell the user now. More: {NO_DIALOG_DOCS}"
            ),
        }
    return {
        "client_declared_dialogs": False,
        "client_dialogs_note": (
            "This client did not declare that it can show the server's "
            "questions. A save (F11, the Save button, a popup answer that may "
            "save) will be refused here, and so will a call at a confirmation "
            "point. Entries stay on the screen, and the user can press Save "
            f"in SAP GUI. Tell the user now. More: {NO_DIALOG_DOCS}"
        ),
    }


def _parse_system(system: str) -> tuple[str, str | None]:
    """'DEV' or 'DEV/100' -> ('DEV', None) or ('DEV', '100')."""
    sid, _, client = str(system).strip().upper().partition("/")
    sid, client = sid.strip(), client.strip()
    if not _SYSTEM_ID_RE.fullmatch(sid) or (client and not _CLIENT_RE.fullmatch(client)):
        raise ValueError(
            f"system={system!r}: expected a system ID such as 'DEV', or "
            "system and client such as 'DEV/100'"
        )
    return sid, client or None


def _attach_candidates(connections: list) -> list[dict]:
    """Every open session that can be attached, with its connection index."""
    candidates = []
    for conn in connections:
        if conn.get("scripting_disabled"):
            continue
        for sess in conn.get("sessions", []):
            if "error" in sess or not sess.get("system"):
                continue
            candidates.append({**sess, "connection_index": conn["index"]})
    return candidates


def _attach_label(sess: dict) -> str:
    """'DEV (2) / 100 / TESTUSER - SE16 - Data Browser: Initial Screen'."""
    number = sess.get("session_number")
    head = f"{sess.get('system', '')}" + (f" ({number})" if number else "")
    title = _TITLE_PREFIX_RE.sub("", str(sess.get("title") or "")).strip()
    parts = [f"{head} / {sess.get('client', '')} / {sess.get('user', '')}",
             str(sess.get("transaction") or ""), title]
    return " - ".join(part for part in parts if part)


def _candidate_summary(candidates: list[dict]) -> str:
    return "; ".join(
        f"{_attach_label(s)} (connection_index={s['connection_index']}, "
        f"session_index={s['index']})"
        for s in candidates
    ) or "no session that can be attached"


_NOT_AN_OPTION = (
    "The answer to the session picker was not one of the listed sessions. "
    "Nothing was attached. Ask the user which system to use, then call "
    "sap_connect_existing(system='SID') (or system='SID/client')."
)


async def _pick_session(ctx: Context, candidates: list[dict],
                        message: str) -> dict | Ask:
    """Ask the user which session to attach to (the 'attach' point).

    On MCP 2026-07-28 the first round returns an ``Ask``; the answer counts
    only if the sessions listed in the answer round are the ones shown.

    Raises ValueError when the user declines, gives an answer that is not
    one of the sessions, or could not be asked (fail closed: where the
    client cannot show the dialog, the agent asks in the chat instead).

    The options go out as titled values (oneOf const/title): the user sees
    the label, the answer is the session's "connection/session" index pair.
    A plain enum of labels was shown as a free-text box by the Claude Code
    CLI (2.1.302), so only an exact retyped label could match.
    """
    options: dict[str, dict[str, str]] = {}
    titles: set[str] = set()
    for sess in candidates:
        title = _attach_label(sess)
        if title in titles:  # same system and number on two connections
            title += f" [connection {sess['connection_index']}]"
        titles.add(title)
        options[f"{sess['connection_index']}/{sess['index']}"] = {"title": title}
    def is_option(choice) -> bool:
        return choice in options

    try:
        # A client that shows the options as a text box lets the user type
        # anything, and fastmcp passes it through for titled options: an
        # accepted answer that is no option is refused, not taken as a no.
        answer = await ask_user(
            ctx, points=ATTACH_POINT, tool="sap_connect_existing",
            message=message, response_type=options,
            response_title="SAP session", is_yes=is_option, is_valid=is_option,
            gate="attach", can_ask=True, shown=options,
            remedy=REMEDY_ATTACH,
        )
    except ToolError:  # an approval already used: ask_user logged it
        raise
    except Exception as exc:  # an answer the schema rejects (pydantic)
        log_confirmation_event(ATTACH_POINT, "sap_connect_existing",
                               "invalid_answer")
        raise ValueError(_NOT_AN_OPTION) from exc
    if isinstance(answer, Ask):
        return answer
    if answer.action == CANNOT_ASK:
        raise ValueError(
            "Nothing was attached: the 'attach' confirmation point is on and "
            f"the user could not be asked.{answer.note}"
        )
    if answer.action == "invalid":
        raise ValueError(_NOT_AN_OPTION)
    if answer.action == "changed":
        raise ValueError(f"Nothing was attached.{answer.note}")
    if not answer.yes:
        raise ValueError(
            f"Attach declined by user ({answer.action}). Nothing was "
            f"attached.{answer.note}"
        )
    return candidates[list(options).index(answer.data)]


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_connect_existing(
    ctx: Context,
    connection_index: int | None = None,
    session_index: int | None = None,
    system: str | None = None,
) -> dict | InputRequiredResult:
    """Connect to an already open SAP session. Use this when SAP is already logged in.

    This is the most common starting point. Without arguments it attaches to
    the first open session (connection_index=0, session_index=0). Also
    attaches to SAP Business Client / embedded SAP GUI sessions. Indexes come
    from sap_list_connections; a connection with scripting_disabled=true
    cannot be attached.

    system: pass it only when the user named the SAP system, as 'DEV' or
    'DEV/100' (system/client). One open session on it is attached, whatever
    the indexes say. With several, the indexes pick one of them; without
    indexes, or when none is open, an error lists what is open.

    With the 'attach' confirmation point on, the user picks the session in a
    dialog unless `system` names exactly one open session. The response
    says how it was chosen (`chosen_by`: named, dialog or index), and with
    rules per SAP system the `rules` of this one (see sap_get_session_info)."""
    c = _ctrl(ctx)
    # Asked in an earlier round of this call: the answer counts, also when one
    # session is left meanwhile or the point is off.
    answered = await answers(ctx, "attach")
    attach_point = answered or ATTACH_POINT in active_confirmation_points(ctx)
    index_given = not (connection_index is None and session_index is None)
    connection_index, session_index = connection_index or 0, session_index or 0

    if system is None and not attach_point:
        def attach_by_index():
            info = c.connect_to_existing_session(connection_index,
                                                 session_index)
            # In the same COM call, so that nothing runs on the session
            # before it is checked.
            try:
                refusal = _attach_refusal_of(c)
            except Exception:
                c.disconnect()  # not judged: not attached
                raise
            if refusal is not None:
                c.disconnect()  # attached, not opened: nothing is closed
            return info, refusal

        info, refusal = await _com(attach_by_index)
        if refusal is not None:
            raise ValueError(refusal)
        info = _to_dict(info)
        session_id = await _com(lambda: getattr(getattr(c, "_session", None),
                                                "Id", None))
        chosen = {"system": info.get("system_name"), "client": info.get("client"),
                  "user": info.get("user"), "id": session_id}
        log_attach_event(chosen, "index")
        rules = await _rules_notice(c)
        return {**info, "chosen_by": "index", **_dialog_notice(ctx, rules),
                **rules}

    candidates = _attach_candidates(await _com(c.list_connections))
    chosen_by = "dialog"
    if system is not None:
        sid, client = _parse_system(system)
        matches = [s for s in candidates
                   if str(s.get("system", "")).upper() == sid
                   and (client is None or str(s.get("client", "")) == client)]
        if not matches:
            raise ValueError(
                f"No open session on {system}. Open sessions: "
                f"{_candidate_summary(candidates)}"
            )
        if len(matches) == 1 and not answered:
            pick, chosen_by = matches[0], "named"
        elif attach_point:
            pick = await _pick_session(
                ctx, matches,
                f"Several sessions are open on {system}. Attach the agent to "
                "which one?",
            )
            if isinstance(pick, Ask):
                return pick.result
        else:
            pick = next((s for s in matches if index_given
                         and s["connection_index"] == connection_index
                         and s["index"] == session_index), None)
            if pick is None:
                wrong = (f"connection_index={connection_index}, session_index="
                         f"{session_index} is not a session on {system}. "
                         if index_given else "")
                raise ValueError(
                    f"{wrong}{len(matches)} sessions are open on {system}: "
                    f"{_candidate_summary(matches)}. Ask the user which one, then "
                    "call sap_connect_existing with its connection_index and "
                    "session_index."
                )
            chosen_by = "index"
    else:
        if not candidates:
            raise ValueError(
                "No SAP session is open that can be attached (none open, or "
                "SAP GUI Scripting is disabled on the server)."
            )
        pick = await _pick_session(
            ctx, candidates, "Attach the agent to which SAP session?",
        )
        if isinstance(pick, Ask):
            return pick.result

    # The pick is a position from the listing made before the dialog (or the
    # name lookup). If sessions opened or closed meanwhile, that position can
    # now hold another session: check what was attached before using it.
    # Attaching, the check and the detach are one COM call, so no other tool
    # call (a parallel one) can run on the session before it is checked.
    def attach_checked():
        info = _to_dict(c.connect_to_existing_session(pick["connection_index"],
                                                      pick["index"]))
        attached = {
            "id": getattr(getattr(c, "_session", None), "Id", None),
            "system": info.get("system_name"),
            "client": info.get("client"),
            "user": info.get("user"),
            "session_number": info.get("session_number"),
        }
        changed = [
            key for key in ("id", "system", "client", "user", "session_number")
            if pick.get(key) is not None and attached.get(key) is not None
            and str(pick[key]) != str(attached[key])
        ]
        refusal = None
        if not changed:
            try:
                refusal = _attach_refusal_of(c)
            except Exception:
                c.disconnect()  # not judged: not attached
                raise
        if changed or refusal is not None:
            c.disconnect()  # attached, not opened: nothing is closed
        return info, attached, changed, refusal

    info, attached, changed, refusal = await _com(attach_checked)
    if refusal is not None:
        raise ValueError(refusal)
    if changed:
        raise ValueError(
            "The open SAP sessions changed while the session was being chosen: "
            f"{_attach_label(pick)} was picked, but that position now holds "
            f"{_attach_label({**pick, **attached})}. Nothing was attached; "
            "call sap_connect_existing again."
        )
    log_attach_event(attached, chosen_by)
    rules = await _rules_notice(c)
    return {**info, "chosen_by": chosen_by, **_dialog_notice(ctx, rules),
            **rules}


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_list_connections(ctx: Context) -> dict:
    """List all open SAP connections and sessions.

    Covers SAP Logon plus SAP Business Client / embedded SAP GUI sessions
    (`host`: saplogon | sapguiserver). A connection with no sessions and
    `scripting_disabled: true` means the server parameter sapgui/user_scripting
    is off, so no session can be read. Each session has its system, client,
    user, transaction, `session_number` (the "(2)" in "DEV(2)") and window
    `title`."""
    c = _ctrl(ctx)
    connections = await _com(c.list_connections)
    return {"connections": connections}


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_session_info(ctx: Context) -> dict:
    """Get information about the current SAP session (system, client, user, transaction, screen).

    Also the SAP GUI release (sap_gui_version) and scripting_read_only: when
    true, the SAP server allows read-only scripting and write tools refuse.

    `rules` is there when the user's rules differ by SAP system: a
    transaction starts only when every entry of `transactions` permits it,
    and `save.rule` is deny (refused: leave saves to the user), ask-user or
    ask."""
    c = _ctrl(ctx)
    info = _to_dict(await _com(c.get_session_info))
    return {**info, **await _rules_notice(c)}


# ===========================================================================
# Navigation tools
# ===========================================================================

@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_execute_transaction(tcode: str, ctx: Context) -> dict:
    """Execute (start/run) an SAP transaction code (tcode), e.g. MM03, VA01, SM30.

    Navigates to the transaction's initial screen. Always check the
    screen info in the response to understand what screen you landed on.
    A code in a namespace works with or without /n (/SCWM/MON, /n/SCWM/MON).
    A bare /n leaves the current transaction (unsaved data is lost).

    Subject to transaction blocklist/allowlist. Use sap_get_session_info
    to see the current transaction before navigating away."""
    _check_write(ctx)
    return await _under_policy(
        ctx,
        lambda system: _enforce_transaction_policy(tcode, system=system),
        lambda c: c.execute_transaction(tcode),
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_send_key(
    key: Literal[
        "Enter", "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8",
        "F9", "F10", "F11", "F12", "Back", "Save", "Cancel",
        "Execute", "Refresh",
        "Shift+F1", "Shift+F2", "Shift+F3", "Shift+F4", "Shift+F5",
        "Shift+F6", "Shift+F7", "Shift+F8", "Shift+F9",
        "Shift+F11", "Shift+F12",
        "Ctrl+F", "Ctrl+G", "Ctrl+P",
    ],
    ctx: Context,
) -> dict | InputRequiredResult:
    """Press a keyboard key / function key in the SAP window (sendVKey).

    Common keys: Enter (confirm), F1 (Help), F3 (Back), F4 (search help /
    value help), F5 (Refresh), F8 (Execute), F11 (Save), F12 (Cancel/Escape).
    Also supports Shift+F1..F9, Shift+F11, Shift+F12, and Ctrl+F, Ctrl+G, Ctrl+P.

    A key that is not active on the screen is not sent: the response has an
    error and available_keys, the keys this screen accepts.

    The key goes to the window on top, a popup when one is open. On a popup
    that looks like a save prompt or whose question cannot be read, a key
    that would answer it is refused (error_code popup_needs_an_answer);
    F12, F1 and F4 are sent. Answer it with sap_handle_popup.

    F11 / Save requires user confirmation via elicitation before proceeding;
    the response then has confirmed_by_user: true. A declined save
    returns status 'cancelled' with an error, as does a save whose screen
    changed after the approval (action 'changed'): nothing was sent. A rule
    for the SAP system (rules.save in the session info) can replace the
    question: F11 / Save is then refused with an error (leave the save to
    the user) or sent unasked (save_question: not_asked)."""
    _check_write(ctx)
    vkey = _parse_key(key)
    c = _ctrl(ctx)
    if key in _SAVE_KEYS:
        # A key the screen refuses is never sent: do not ask the user to
        # approve a save that cannot happen.
        refusal = await _com(lambda: c.check_vkey(vkey))
        if refusal is not None:
            return refusal
        return await _gated_save(
            ctx, c, tool="sap_send_key",
            what=f"send '{key}' which triggers Save (F11)",
            subject={"key": key}, send=lambda: c.send_vkey(vkey),
        )
    return await _com(lambda: c.send_vkey(vkey))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_screen_info(ctx: Context) -> dict:
    """Get current SAP screen info: transaction, program, screen number, window
    title, and status bar message (success/error/warning text).

    Reads from ``session.ActiveWindow`` so the response always reflects
    what the user sees.  The ``active_window`` field tells you which
    window is in focus (e.g. ``wnd[0]`` for the main screen, ``wnd[1]``
    for a popup).  The ``title`` comes from the active window.

    Every action tool (press_button, send_key, select_menu, etc.) returns
    this same screen info, so you always know when a popup appears.
    Use sap_get_popup_window for full popup content (texts, buttons).

    Present only when true: message_has_long_text (sap_press_button on
    'wnd[0]/sbar' opens it) and message_as_popup (the message also sits in a
    popup that must be closed first).

    Present only when set: subscreens, the sub-screens on the active window
    as "program:dynnr", outer first (program / screen_number name only the
    main screen, so an RF step, a tab page or a detail area that changes
    shows only here), cursor, the ID of the field the cursor is in (a
    screen redisplayed without a message, e.g. for an empty required
    field, still moves the cursor to that field), and buttons, the
    pushbuttons with a text in the main window's user area as {ID: text}
    (RF menu pages differ only in these; left out above 15 buttons)."""
    c = _ctrl(ctx)
    return await _com(c.get_screen_info)


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_look(ctx: Context) -> dict:
    """See the whole current SAP screen in one read: its fields with labels
    and values, buttons, tabs, grids and trees, and the keys it accepts.

    Start here on a screen you do not know. It covers the window on top:
    with a popup open, the popup and nothing below it.

    fields (inputs), display (display-only values), choices (checkboxes,
    radio buttons), tabs and buttons are grouped by container. An element's
    ID is the group's key, "/" and the entry's key: the entry "ctxtMATNR"
    under "wnd[0]/usr" is wnd[0]/usr/ctxtMATNR. Pass the full ID to the
    other tools.

    screen_id names this screen with these contents, for sap_act: a later
    look gives the same one only when nothing of it changed (SAP's message
    does not count).

    controls has one entry per grid, table, tree, list or text editor, with
    selected_rows when rows are selected (buttons act on those), by
    kind. Read what it holds with sap_read_table (GridView, TableControl),
    sap_search_tree_nodes or sap_get_tree_node_children (Tree),
    sap_read_list (List), sap_read_textedit (TextEdit, AbapEditor) or
    sap_read_shell_content (others). A Toolbar lists its toolbar_buttons, for
    a toolbar step or sap_press_alv_toolbar_button. A ComboBox or Inputfield
    shows its value; set it like a field.

    keys are the keys sap_send_key can send here (F11 saves). The standard
    toolbar is not listed again as buttons. Empty sections, empty values,
    disabled buttons and the menu bar are left out; sap_get_screen_elements
    with container_id='wnd[0]/mbar' lists the menus. An enabled button or key
    is possible, not harmless: a button can post or save."""
    c = _ctrl(ctx)
    return await _com(c.look)


#: One ``sap_act`` at a time per client: a model can send two calls in one
#: turn, and the second must not run between the steps of the first. It
#: waits, finds another screen_id and is refused.
_act_locks: "weakref.WeakValueDictionary[str, asyncio.Lock]" = weakref.WeakValueDictionary()

#: What the result of the last step says and a look cannot.
_KEPT_OF_A_STEP = ("note", "new_session_bound", "confirmed_by_user",
                   "confirmed_by_launch", NOT_ASKED_KEY, "menu_items", "state",
                   "node_keys_changed", "sent_as", "warning")


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_act(screen_id: str, steps: list[dict], ctx: Context,
                  checks: list[dict] | None = None) -> dict | InputRequiredResult:
    """Do several steps on the current SAP screen in one call: fill fields,
    then one action. Returns the next screen, as sap_look shows it.

    screen_id: from the last sap_look or sap_act. When the screen is not the
    same any more, nothing is done and the answer has the new look.

    steps, up to 20, in order, each with one verb and full element IDs:
      {"set": "wnd[0]/usr/ctxtMATNR", "value": "M-01"}  field, dropdown,
        table cell, editor; a checkbox takes true/false, a radio button true
      {"focus": ID} {"press": ID} (button, tab) {"key": "F8"} {"menu": ID}
      {"start": "MM03"}
      {"answer": "cancel"}  popup: confirm, cancel (never No), a button's text
      {"cell": GRID, "row": 3, "column": "MENGE", "value": "5"}  or "do":
        focus, double_click, click, press, f4, context_menu, enter
      {"rows": GRID, "select": [1, 4]} {"columns": GRID, "select": ["WERKS"]}
      {"toolbar": GRID, "button": "&MB_FILTER", "item": "&FILTER"}
      {"scroll": TABLE, "to": 40}
      {"node": TREE, "node_key": "   5", "do": "expand"}  or select,
        collapse, double_click, click
    GRID can be a table control for cell and rows, for rows on the screen.
    "expect": {"VBELN": "123"} on a cell or one row: go on only if that row
    has it. What goes to SAP can only be the last step.

    The list is checked as a whole first; every step obeys the rules of its
    own tool. A save, or an answer that may save, asks the user: send it as
    the only step, else the list stops before it (asks_the_user).

    outcome: done; sap_error (all ran, SAP answered with an error); stopped
    (a step was refused, or the screen changed under the list); refused
    (nothing was done); unknown (it may have reached SAP: read look before
    you repeat it). steps has ok, failed or not_run for each.

    checks, in the form of sap_assert, compare values on the screen after the
    steps: use them when you know its IDs already. They run when all steps
    ran, change no outcome, and give checks and all_passed."""
    key = _session_key(ctx)
    lock = _act_locks.get(key)
    if lock is None:
        lock = _act_locks[key] = asyncio.Lock()
    async with lock:
        refused = await _refusal_of_steps(
            {"screen_id": screen_id, "steps": steps, "checks": checks}, ctx)
        if refused is not None:
            return refused
        c = _ctrl(ctx)
        calls = calls_of(steps)
        alone = len(calls) == 1
        asks_apart = not alone and await _asks_the_user(calls[-1], c)
        question: list[InputRequiredResult] = []
        results: list[Mapping] = []

        async def run(call: Call) -> Mapping:
            # Through the server, middleware included: the step gets every
            # check of its tool and its own line in the audit log.
            if call.check:
                # The steps before it can have moved or changed the rows, and
                # the check of the whole list can have broken off before them.
                problem = await _com(lambda: c.target_problem(call.target, **call.check))
                if problem is not None:
                    return {**problem, "status": "rejected"}
            try:
                with only_step(call.tool if alone else None):
                    result = await ctx.fastmcp.call_tool(call.tool, dict(call.arguments))
            except ToolError as exc:
                text = str(exc).removeprefix(f"Error calling tool '{call.tool}': ")
                if isinstance(exc.__cause__, NothingSentError):
                    return {"error": text, "status": "rejected"}
                raise ToolError(text) from exc
            if isinstance(result, InputRequiredToolResult):
                question.append(result.input_required)
                return {"error": "The user is asked first", "status": "cancelled"}
            found = result.structured_content
            if not isinstance(found, Mapping):
                return {"error": f"{call.tool} gave no result"}
            results.append(found)
            if found.get("action") == "no_effect":  # Enter or F12 on a popup
                return {"error": f"{found['button_pressed'].split()[0]} changed nothing, the "
                                 "popup is still open. Name the answer you mean by the text "
                                 "of its button", "status": "rejected"}
            return found

        tables = tables_of(calls)

        async def frame(elements: bool) -> Mapping:
            return await _com(lambda: c.step_frame(elements, tables))

        def last_look() -> dict:
            # A step can log on (Enter on the logon screen), to a client where
            # the assistant may not work. The next call would be refused there;
            # what is on that screen must not come with this one.
            refusal = _attach_refusal_of(c)
            if refusal is None:
                look = c.look()
                if checks and result["outcome"] == "done":
                    checked.update(_checked(c, checks))
                return look
            _session_mgr.release(key, close_owned=False)
            return {"error": refusal.replace(_ATTACHED_LEFT, _ATTACHED_BY_A_STEP)}

        result, last, before = await run_steps(calls, run=run, frame=frame,
                                               asks_apart=asks_apart)
        if question:  # MCP 2026-07-28: the client asks and calls again
            return question[0]
        checked = {"checks": "not_run"} if checks else {}
        try:
            look = await _com(last_look)
        except Exception as exc:  # noqa: BLE001 - what was done is still told
            look = {"error": f"The screen could not be read: {exc}"}
    for one in reversed(results):  # a step in the middle can have used it up
        _keep_new_sessions(one, look)
    if result["outcome"] == "done":
        if _sap_answered_with_an_error(before, look, calls):
            result["outcome"] = "sap_error"
        elif last.get("status") == "menu_opened":
            result["note"] = ("A menu is open. Choose from it with the next call: "
                              '{"toolbar": the grid, "item": a function_code}.')
        elif not calls[-1].may_reach_sap or calls[-1].verb == "cell" and calls[-1].writes:
            result["note"] = ("Filled in on the screen. SAP checks it with the "
                              "next key or button.")
    return {**result, **{k: last[k] for k in _KEPT_OF_A_STEP if last.get(k)}, **checked,
            "look": look}


def _sap_answered_with_an_error(before: Mapping, look: Mapping, calls: list[Call]) -> bool:
    """Whether the message in *look* is an error SAP gave to *calls*, which
    all ran. The one that stood there before is given again only to a step
    that reaches SAP for certain (Enter on the same screen): not to one that
    may stay on the PC (a checkbox), nor where a popup opened (a value help,
    a question)."""
    if look.get("message_type") not in ("E", "A"):
        return False
    if before["error"] != look.get("message"):
        return any(call.may_reach_sap for call in calls)
    window = look.get("window_on_top") or look.get("active_window")
    return any(call.reaches_sap for call in calls) and before["window"] == window


def _keep_new_sessions(result: Mapping, look: dict) -> None:
    """The notice of a new SAP session is given once: when the step's own
    result used it up, it goes into *look*, which is what the caller reads."""
    screen = result.get("screen")
    for found in (result, screen if isinstance(screen, Mapping) else {}):
        if found.get("new_sessions"):
            look["new_sessions"] = [*found["new_sessions"], *look.get("new_sessions", ())]
            if found.get("new_sessions_note"):
                look["new_sessions_note"] = found["new_sessions_note"]


def _checked(c, checks: list[dict]) -> dict:
    """The checks made on the screen as it is now. On the COM thread."""
    results = c.run_checks(checks_of(checks))
    return {"all_passed": all_passed(results), "checks": results}


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_assert(checks: list[dict], ctx: Context) -> dict:
    """Compare values on the SAP screen with expected ones and get a verdict
    for each: for test steps and evidence. Experimental. Reads only.

    checks, up to 50, each with one of these and full element IDs:
      {"field": "wnd[0]/usr/ctxtWAERS", "expected": "EUR"}  field, label,
        dropdown (key or text), text editor, status bar (wnd[0]/sbar),
        window title (wnd[0])
      {"field": "wnd[0]/usr/chkLOCKED", "expected": false}  checkbox, radio
        button: true or false
      {"cell": GRID, "row": 0, "column": "PRICE", "expected": 1234.5}
      {"row_count": GRID, "expected": 3}
    "contains" in place of "expected": the text has this in it.

    A text is compared exactly, upper and lower case included, without the
    blanks around it. A number (1234.5, no quotes) is compared as a number,
    as SAP writes it ("1.234,50", "12,50-"), and can have a "tolerance".
    "1.234" can be two numbers: only for that give "decimal_separator", "."
    or ",", as this screen uses it. GRID is an ALV grid or a table control; row counts from 0 from
    its top, not from the first row shown. A table control is not scrolled,
    and its row count includes empty lines; a grid's includes total lines.

    verdict: passed, failed, or error (it could not be compared; the others
    still are). passed says that the element you named showed this value at
    this moment, not that the process is right."""
    c = _ctrl(ctx)
    try:
        return await _com(lambda: _checked(c, checks))
    except CheckError as exc:
        return {"error": str(exc)}


# ===========================================================================
# Field tools
# ===========================================================================

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_read_field(field_id: str, ctx: Context) -> dict:
    """Read the value of a field on the current SAP screen.

    Returns value, type, changeable status, and labels (left/right).
    For a dropdown, value is the selected entry's text and key its key.
    For a radio button or checkbox, value is its label and selected says
    whether it is selected.
    Use sap_get_screen_elements to discover field IDs on unknown screens."""
    c = _ctrl(ctx)
    return await _com(lambda: c.read_field(field_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_set_field(field_id: str, value: str, ctx: Context) -> dict:
    """Set (type/enter) a value into an input field on the current SAP screen.

    Works on GuiTextField and GuiCTextField input fields, and on dropdowns
    (GuiComboBox, ID prefix cmb; also the ComboBox control of SE80): there
    value picks the entry by its key or its text, and the response reports
    the key and text selected. For
    filling in multiple fields of a form at once, use sap_set_batch_fields
    instead. After setting a field, you may need to press Enter to trigger
    validation.

    A value longer than the field (MaxLength) or a field that is not
    changeable is refused before writing: status 'rejected' and an error
    that says which, and the field keeps its content."""
    _check_write(ctx)
    return await _under_policy(
        ctx,
        lambda system: _check_okcode_bypass(field_id, value, system=system),
        lambda c: c.set_field(field_id, value),
        can_start=_is_okcode_field(field_id),
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_press_button(button_id: str, ctx: Context) -> dict | InputRequiredResult:
    """Press (click) a pushbutton or toolbar button on the current SAP screen.

    Returns screen info after the press so you can detect navigation or popups.
    Use sap_get_toolbar_buttons to discover toolbar button IDs.
    Use sap_get_screen_elements to find on-screen button IDs.
    When screen info has message_has_long_text, pressing 'wnd[0]/sbar' opens
    that long text (Diagnosis / Procedure), usually as a list popup: read it
    with sap_read_list(window_id='wnd[1]').

    The Save button (tbar[0]/btn[11]) asks the user first, as F11 does, and
    is pressed only on the screen that was approved: confirmed_by_user: true
    when accepted, else status 'cancelled' with an error (nothing pressed).
    A popup button is checked like sap_handle_popup's press: a press that
    may save, or any answer but Cancel to a popup question the tool cannot
    read, asks the user first (confirmed_by_user: true when accepted).
    A rule for the SAP system (rules.save) can replace the question: such
    a press is then refused with an error (leave it to the user) or sent
    unasked (save_question: not_asked)."""
    _check_write(ctx)
    c = _ctrl(ctx)
    if is_save_button(button_id):
        # A Save button below a popup would reach the popup, not this
        # screen: refused before the user is asked about it.
        covered = await _com(
            lambda: c.covered_refusal([button_id], {"button_id": button_id}))
        if covered is not None:
            return covered
        return await _gated_save(
            ctx, c, tool="sap_press_button",
            what=f"press the Save button '{button_id}', which triggers Save",
            subject={"button_id": button_id},
            send=lambda: c.press_button(button_id),
        )

    answered = await answers(ctx, SAVE_GATE)

    def plan_or_press():
        # One COM job, as before, unless the button answers a popup that
        # needs the user: then stop after the read. With a rule for saves
        # per system, the system is read in the same job.
        plan = c.plan_popup_button(button_id)
        if plan is None and answered:
            # The popup the user was asked about is gone. The answer was not
            # about the one that is open now, whether it needs the user or not.
            plan = {"popup": c.get_popup_window(), "button": None}
        if plan is not None:
            return plan, None, _system_for_save(c)
        return None, c.press_button(button_id), None

    plan, result, system = await _com(plan_or_press)
    if result is not None:
        return result
    rule = _save_rule(system)
    if rule.mode == SAVE_DENY:
        raise _save_denied(rule, "sap_press_button", popup=True)
    not_asked = _needs_no_question(rule) and not answered
    if not_asked:
        _log_save_without_question(
            rule, "sap_press_button", await _com(c.save_target),
            unread_question=bool(plan.get("unread_question")))
    else:
        approved = await _confirm_popup_save(ctx, plan, "sap_press_button",
                                             rule=rule, system=system)
        if isinstance(approved, Ask):
            return approved.result
        if approved not in APPROVERS:  # only a known approver presses
            return (approved if isinstance(approved, dict)
                    else _no_approver({"button_id": button_id},
                                      "sap_press_button", popup=True))
        if rule.mode == SAVE_ASK_USER and approved != APPROVED_BY_USER:
            return _not_a_person(rule, {"button_id": button_id},
                                 "sap_press_button", popup=True)

    def recheck_and_press():
        # Another system, or another popup than the one asked about.
        changed = _system_moved(c, system) or c.popup_changed(plan["popup"])
        if changed is not None:
            return {"button_id": button_id, "error": changed,
                    "error_code": "popup_changed"}, True
        return c.press_button(button_id), False

    result, changed = await _com(recheck_and_press)
    if changed:
        # The log says accepted (or allowed_by_rule): say what became of it.
        log_confirmation_event(SAVE_POINT, "sap_press_button", "changed")
    if "error" not in result:
        if not_asked:
            result[NOT_ASKED_KEY] = NOT_ASKED
        else:
            result[confirmed_key(approved)] = True
    return result


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_menu(menu_id: str, ctx: Context) -> dict:
    """Select a menu item from the menu bar or a submenu.

    Example: 'wnd[0]/mbar/menu[1]/menu[0]'.
    Use sap_get_screen_elements on 'wnd[0]/mbar' to discover menu structure.
    Returns screen info after selection so you can detect navigation."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_menu(menu_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_checkbox(checkbox_id: str, ctx: Context, selected: bool = True) -> dict:
    """Select or deselect a checkbox on the current SAP screen.

    Set selected=false to uncheck. Use sap_get_screen_elements with
    type_filter='GuiCheckBox' to find checkbox IDs."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_checkbox(checkbox_id, selected))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_radio_button(radio_id: str, ctx: Context) -> dict:
    """Select a radio button on the current SAP screen.

    Use sap_get_screen_elements with type_filter='GuiRadioButton'
    to find radio button IDs on the current screen."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_radio_button(radio_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_combobox_entry(combobox_id: str, key_or_value: str, ctx: Context) -> dict:
    """Select an entry in a combobox/dropdown by its key or display value text.

    Accepts either the technical key or the visible display text.
    Use sap_get_combobox_entries first to see all valid options.
    F4 opens nothing on a dropdown; sap_set_field selects entries the same
    way."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_combobox_entry(combobox_id, key_or_value))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_tab(tab_id: str, ctx: Context) -> dict:
    """Select a tab in a tab strip control.

    Returns screen info after selection (tab content changes).
    Tab IDs typically look like 'wnd[0]/usr/tabsTABSTRIP/tabpTAB01'."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_tab(tab_id))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_combobox_entries(combobox_id: str, ctx: Context) -> dict:
    """List all entries in a combobox/dropdown.

    Returns key-value pairs so you know which values are valid."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_combobox_entries(combobox_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_set_batch_fields(
    fields: dict,
    ctx: Context,
    validate: bool = False,
    skip_readonly: bool = False,
    verbose: bool = False,
    validate_partial: bool = False,
) -> dict:
    """Fill in multiple input fields at once (dict of field_id to value).

    Use this to fill a form or selection screen in one call — more
    efficient than repeated sap_set_field calls. Table-control cells work
    too: take the cell_id template of each column from
    sap_read_table(columns_only=true) and replace {row}. A dropdown (cmb)
    takes an entry's key or text, as in sap_set_field.

    The result gives counts; `results` lists only the fields that did NOT
    succeed (all of them with verbose=true). Check failed == 0: a field
    that was not set does not stop the others. Such a batch is returned as an
    error, although the other fields are set.

    Args:
        fields: Dict mapping field_id -> value.
        validate: Press Enter after setting fields and return status-bar
            feedback. Skipped when no fields were actually set, and when
            any field failed (`failed` > 0) unless validate_partial=true.
            `validation.performed` is false when Enter was not pressed or
            SAP refused it (then with `error`).
        skip_readonly: Silently skip fields whose element reports
            Changeable == False instead of counting them as failures.
        verbose: List every field in `results`, not only the failures.
        validate_partial: With validate=true, press Enter even when some
            fields failed.
    """
    _check_write(ctx)

    def check(system):
        for fid, val in fields.items():
            _check_okcode_bypass(fid, val, system=system)

    return await _under_policy(
        ctx,
        check,
        lambda c: c.set_batch_fields(
            fields, skip_readonly=skip_readonly, validate=validate,
            verbose=verbose, validate_partial=validate_partial,
        ),
        can_start=any(_is_okcode_field(fid) for fid in fields),
    )


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_read_textedit(textedit_id: str, ctx: Context, max_lines: int = 0,
                            start_line: int = 1) -> dict:
    """Read the content of a multiline text editor (GuiTextedit) — long
    texts, notes, comments, document text — or the source in the ABAP
    editor (SE38, SE37, SE24; subtype AbapEditor).

    Returns the text and the line count. max_lines caps the output (0 = all
    lines; 500 in the ABAP editor). When lines follow, go on with
    start_line = next_start_line."""
    c = _ctrl(ctx)
    return await _com(lambda: c.read_textedit(textedit_id, max_lines, start_line))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_set_textedit(textedit_id: str, text: str, ctx: Context) -> dict:
    """Write text into a multiline text editor (GuiTextedit) —
    long texts, notes, comments, document text."""
    _check_write(ctx)
    # set_textedit writes .Text on any element Id, the command field included.
    return await _under_policy(
        ctx,
        lambda system: _check_okcode_bypass(textedit_id, text, system=system),
        lambda c: c.set_textedit(textedit_id, text),
        can_start=_is_okcode_field(textedit_id),
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_set_focus(element_id: str, ctx: Context) -> dict:
    """Set focus to any screen element by its ID.

    Some SAP actions require focus on a specific element before they work
    (e.g., F4 search help on a field). Use this to set focus before
    sending keys with sap_send_key.

    The focus is read back. If SAP GUI left it elsewhere, the result is an
    error with error_code `focus_not_set` and `focus` names the element that
    has it: do not send the key then, it would act there. On success `focus`
    is given only when another element than the one named has the focus (a
    table control passes it to a cell, a toolbar to a button)."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.set_focus(element_id))


# ===========================================================================
# Table tools
# ===========================================================================

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_read_table(
    table_id: str,
    ctx: Context,
    max_rows: int = 100,
    columns: str = "",
    columns_only: bool = False,
    start_row: Optional[int] = None,
) -> dict:
    """Read rows from a table on the current screen — ALV grid (report/list
    output) or TableControl (SM30 maintenance view, customizing screens).

    Auto-detects the table type. The response includes a 'table_type' field
    ('GuiGridView' for ALV or 'GuiTableControl') so you know which
    type-specific tools to use next (e.g., sap_get_alv_toolbar for ALV,
    sap_scroll_table_control for TableControl).

    Use columns_only=true for schema discovery (returns column metadata
    only, no data). For a TableControl it also gives each column's cell_type
    and a cell_id template ({row} = zero-based visible row) for
    sap_set_batch_fields. Use columns to fetch only specific columns (CSV).
    Use start_row to paginate through large tables. On a TableControl a
    start_row (0 included) scrolls there first; without one the read starts
    where the table is scrolled now (e.g. after Position...).
    first_visible_row says which row is on top.

    A TableControl read returns at most the visible rows: page with
    start_row=next_start_row while has_more is true. The rows start at
    start_row, also where the table cannot scroll that far (the last page:
    first_visible_row is then above start_row). start_row_note says why a
    page could not start there, and that page has no rows. total_rows
    counts its empty lines too (SM30 pads the view). When the read reaches
    the first empty row with no data below it, the response has
    empty_rows_from, that row's absolute index: the data ends there.

    What could not be read is said, never dropped: a column name the table
    does not have is listed in unknown_columns (no known name at all: an
    error with the table's column names); a cell that could not be read is
    null (an empty cell is ""), listed in unreadable_cells (ALV) or, for a
    whole table-control row, unreadable_rows; warning sums it up.

    An ALV grid read also gives, when set: title (which list this is) and
    the selection that toolbar and menu functions act on: selected_rows in
    SAP's form ("1,2,4-8,10") with selected_row_count, selected_cells,
    selected_columns.

    An ALV grid whose layout has totals lines (totals, subtotals) has
    totals_lines, and each such row carries _total_level: 1 is the
    innermost subtotal, totals_lines.highest_level the overall total. It
    is a sum, not a record, and total_rows counts it. _collapsed: true
    marks a subtotal whose group is closed: its records are not in the
    grid."""
    c = _ctrl(ctx)
    capped = min(max_rows, config.max_table_rows)
    return _note_cap(await _com(lambda: c.read_table(
        table_id, capped, columns=columns,
        columns_only=columns_only, start_row=start_row,
    )), max_rows, capped)


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_alv_toolbar(grid_id: str, ctx: Context) -> dict:
    """Get all toolbar buttons from an ALV grid, or from a toolbar that is a
    control of its own (kind Toolbar in sap_look).

    Returns button IDs, texts, and types. Use this to discover available
    actions (sort, filter, export, etc.) before pressing them with
    sap_press_alv_toolbar_button. Not for a GuiTableControl."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_alv_toolbar(grid_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_press_alv_toolbar_button(grid_id: str, button_id: str, ctx: Context) -> dict:
    """Press a toolbar button on an ALV grid (e.g., sort, filter, export), or
    on a toolbar that is a control of its own.

    Use sap_get_alv_toolbar to find button IDs. A menu button (Menu /
    ButtonAndMenu) opens its menu and the response lists menu_items (text and
    function_code); pick one with sap_select_alv_context_menu_item."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.press_alv_toolbar_button(grid_id, button_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_alv_context_menu_item(
    grid_id: str,
    menu_item_id: str,
    ctx: Context,
    toolbar_button_id: str | None = None,
    select_by: Literal["auto", "id", "text", "position"] = "auto",
) -> dict:
    """Select an item from an opened ALV context menu.

    First use sap_press_alv_toolbar_button on a Menu button to open it,
    then use this to select an item. Alternatively, pass toolbar_button_id
    to open the menu and select in one atomic call (recommended).

    `menu_item_id` can be a technical function code (for example `@M00006`),
    visible menu text (for example `Confirm WT in Foreground`), or a position
    descriptor. You can pass human-readable menu text directly. The
    menu_items of sap_press_alv_toolbar_button list what a menu offers.

    `select_by` controls how selection is performed:
    - `auto` (default): heuristic based on whether `menu_item_id` has spaces
    - `id`: function code
    - `text`: visible menu text
    - `position`: position descriptor
    """
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(
        lambda: c.select_alv_context_menu_item(
            grid_id, menu_item_id, toolbar_button_id, select_by
        )
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_table_row(table_id: str, row: int, ctx: Context) -> dict:
    """Select a row in a table/grid.

    Works on both ALV grids and table controls. Row index is zero-based.
    For ALV: uses absolute row index. For TableControl: scrolls to make
    the row visible first if needed."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_table_row(table_id, row))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_double_click_cell(table_id: str, row: int, column: str, ctx: Context) -> dict:
    """Double-click a cell in a table/grid (often opens details or drills down).

    Row is zero-based. Column is the column name (from sap_read_table
    or sap_get_column_info). Works on both ALV and TableControl.

    In a table control the cell gets the focus and F2 is sent. If SAP GUI
    left the focus elsewhere, F2 is not sent and the result is an error with
    error_code `focus_not_set`."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(
        lambda: c.double_click_table_cell(table_id, row, column)
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_modify_cell(grid_id: str, row: int, column: str, value: str, ctx: Context) -> dict:
    """Modify the value of a cell in an ALV grid or table control.

    Only works on editable cells. Use sap_get_cell_info to check if
    a cell is changeable before attempting to modify it."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.modify_cell(grid_id, row, column, value))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_set_current_cell(grid_id: str, row: int, column: str, ctx: Context) -> dict:
    """Set the current (focused) cell in an ALV grid or table control.

    Useful before pressing toolbar buttons that act on the current cell.
    In a table control the result is an error with error_code
    `focus_not_set` when SAP GUI left the focus elsewhere."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.set_current_cell(grid_id, row, column))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_column_info(grid_id: str, ctx: Context) -> dict:
    """Get detailed column info from an ALV grid or table control.

    Returns column names, titles and tooltips; for an ALV grid also each
    column's data_type (string, date, decimal, ...) and key flag, for a table
    control each column's cell_type and cell_id template. For a lighter
    alternative, use sap_read_table with columns_only=true."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_column_info(grid_id))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_current_cell(table_id: str, ctx: Context) -> dict:
    """Get the currently focused cell position in an ALV grid or table control."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_current_cell(table_id))


# ---- TableControl-specific tools ----

@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_scroll_table_control(table_id: str, position: int, ctx: Context) -> dict:
    """Scroll a GuiTableControl to a specific row position.

    Does NOT work on ALV grids (they handle scrolling internally).
    For reading data at a specific offset, prefer sap_read_table with
    start_row parameter — it handles scrolling automatically.

    position in the response is the row SAP actually put at the top, which
    can differ from the one asked for (then requested_position and a note
    say so). Cell IDs ([col,row]) count visible rows from that row."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.scroll_table_control(table_id, position))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_table_control_row_info(
    table_id: str,
    ctx: Context,
    rows: list[int] | None = None,
) -> dict:
    """Get row metadata (selectable, selected) from a GuiTableControl.

    If rows is omitted, queries all visible rows.
    Does NOT work on ALV grids."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_table_control_row_info(table_id, rows))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_all_table_control_columns(
    table_id: str,
    ctx: Context,
    select: bool = True,
) -> dict:
    """Select or deselect all columns in a GuiTableControl. Does NOT work on ALV grids."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_all_table_control_columns(table_id, select))


# ---- ALV-specific tools ----

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_cell_info(grid_id: str, row: int, column: str, ctx: Context) -> dict:
    """Get detailed cell metadata from an ALV grid.

    Returns value, changeable, cell_type (Normal, CheckBox, ValueList,
    Button, ...), state (Normal, Error, Warning, Info: why a cell was
    rejected), f4_help, hotspot, color, tooltip, max_length; plus checked
    for a checkbox and list_box_count (entries) for a dropdown cell.
    Does NOT work on GuiTableControl."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_cell_info(grid_id, row, column))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_alv_cell_action(
    grid_id: str,
    action: Literal["click", "press_button", "set_checkbox", "f4", "enter",
                    "context_menu", "toggle_total"],
    ctx: Context,
    row: Optional[int] = None,
    column: str = "",
    checked: Optional[bool] = None,
) -> dict:
    """Act on a cell of an ALV grid. Does NOT work on GuiTableControl.

    Actions (row and column name the cell):
    - click: click a hotspot, as a single mouse click on it does
    - press_button: press the button shown in the cell
    - set_checkbox: set a checkbox cell to `checked` (true/false)
    - f4: open the cell's value help
    - enter: send the grid's changes to the application for checking. The
      cell is optional; when given, the response has its value and state
      afterwards (state 'Error': the entry was not accepted)
    - context_menu: open the cell's context menu. The response lists
      menu_items; pick one with sap_select_alv_context_menu_item
    - toggle_total: open or close the group of a subtotal row (a row that
      sap_read_table marks with _total_level); needs only the row. On the
      overall total it closes or opens every group. Row numbers change:
      read the table again

    A cell that is not what the action needs (no hotspot, no button, no
    changeable checkbox, no value help) is refused before anything is
    sent: status 'rejected' with an error. sap_get_cell_info shows what
    kind of cell it is; sap_double_click_cell sends a double-click.

    A hotspot or a button runs an application function: it can open a
    popup (screen.active_window), post, or open a document in another SAP
    session, which shows seconds later (screen.new_sessions of a later
    response; sap_get_screen_info asks)."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.alv_cell_action(
        grid_id, action, row=row, column=column, checked=checked))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_alv_columns(
    grid_id: str, columns: str, ctx: Context, add: bool = False,
) -> dict:
    """Select columns of an ALV grid, as a click on their headers does.
    Does NOT work on GuiTableControl.

    columns: comma-separated column names ("" clears the selection). The
    grid's functions act on the selected columns: Total and Subtotals need
    one, Sort and Filter take it as their column
    (sap_press_alv_toolbar_button). The selection is replaced, selected
    rows included, unless add=true. A name the grid does not have selects
    nothing: status 'rejected' with unknown_columns."""
    _check_write(ctx)
    c = _ctrl(ctx)
    names = [name.strip() for name in columns.split(",") if name.strip()]
    return await _com(lambda: c.select_alv_columns(grid_id, names, add=add))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_press_column_header(grid_id: str, column: str, ctx: Context) -> dict:
    """Send a click on a column header of an ALV grid to the application.
    Does NOT work on GuiTableControl.

    This does not select the column and does not sort by it: select it
    with sap_select_alv_columns, then press the grid's sort, total or
    filter function with sap_press_alv_toolbar_button. Only a grid whose
    application reacts to header clicks does something here."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.press_column_header(grid_id, column))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_all_rows(grid_id: str, ctx: Context) -> dict:
    """Select all rows in an ALV grid. Does NOT work on GuiTableControl."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_all_rows(grid_id))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_multiple_rows(table_id: str, rows: list[int], ctx: Context) -> dict:
    """Select multiple rows at once in an ALV grid or table control.

    Pass a list of row indices (e.g., [0, 2, 5])."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_multiple_rows(table_id, rows))


# ---- Popup & dialog tools ----

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_popup_window(ctx: Context) -> dict:
    """Check if a popup/modal dialog is open (wnd[1], wnd[2], etc.).

    Returns the popup's title, text content, and available buttons so
    you know how to respond. Also classifies the popup and suggests a
    safe next action. Returns {popup_exists: false} if no popup.

    The popup's text is in `texts`: labels and display-only fields (a
    message popup's lines). A popup whose body is a classic list (an F4
    hit list, a note, a message's long text) has `list` (`cells`, `rows`,
    `hint`) instead: its lines are never in `texts` or
    `interactive_elements`; read them with sap_read_list. Radio buttons
    and checkboxes in interactive_elements carry selected. `texts`,
    `buttons` and `interactive_elements` are left out when empty."""
    c = _ctrl(ctx)
    return await _com(c.get_popup_window)


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_handle_popup(
    ctx: Context,
    action: Literal["read", "confirm", "cancel", "press", "auto"] = "read",
    button_text: str = "",
) -> dict | InputRequiredResult:
    """Read and optionally act on the current popup/modal dialog.

    Use when active_window shows wnd[1] or higher. Combines popup
    inspection and response in a single call.

    Actions:
    - read: return popup content without acting (default)
    - confirm: press OK/Yes/Continue/Enter on the popup
    - cancel: press Cancel (or F12) on the popup; never No, which on a
      save prompt drops the changes
    - press: press a specific button by its text or tooltip
    - auto: take only a clearly safe action; otherwise return the popup read-only

    A press that may save (a Save button, or Yes/OK on a popup about saving,
    e.g. "Save the changes first?") asks the user first, like F11 in
    sap_send_key. So does any answer but Cancel when the popup's question
    cannot be read (question_readable: false; SAP GUI's Edge browser
    control). On such a popup, confirm never falls back to Enter, and auto
    only reads. An accepted press reports confirmed_by_user: true. A rule
    for the SAP system (rules.save) can replace the question: such a press
    is then refused with an error (leave it to the user) or sent unasked
    (save_question: not_asked).

    Returns the popup contents plus classification, requested action,
    and post-action screen/popup state when something was pressed."""
    _check_write(ctx)
    c = _ctrl(ctx)

    answered = await answers(ctx, SAVE_GATE)

    def plan_or_handle():
        # One COM job, as before, unless the press may save: then stop
        # after the read and ask the user before pressing. An answer that is
        # already there is compared with the popup that is open now: it does
        # not count for another one, whether that needs the user or not.
        plan = c.plan_popup_action(action, button_text)
        if plan.get("save_risk") or answered:
            # With a rule for saves per system, the system is read in the
            # same job as the popup.
            return plan, None, _system_for_save(c)
        return plan, c.apply_popup_plan(plan), None

    plan, result, system = await _com(plan_or_handle)
    if result is not None:
        return result
    rule = _save_rule(system)
    if rule.mode == SAVE_DENY:
        raise _save_denied(rule, "sap_handle_popup", popup=True)
    not_asked = _needs_no_question(rule) and not answered
    if not_asked:
        _log_save_without_question(
            rule, "sap_handle_popup", await _com(c.save_target),
            unread_question=bool(plan.get("unread_question")))
    else:
        approved = await _confirm_popup_save(ctx, plan, rule=rule, system=system)
        if isinstance(approved, Ask):
            return approved.result
        button = {"button": (plan.get("button") or {}).get("text")}
        if approved not in APPROVERS:  # only a known approver presses
            return (approved if isinstance(approved, dict)
                    else _no_approver(button, "sap_handle_popup", popup=True))
        if rule.mode == SAVE_ASK_USER and approved != APPROVED_BY_USER:
            return _not_a_person(rule, button, "sap_handle_popup", popup=True)

    def recheck_and_apply():
        # Another system, or another popup than the one asked about.
        changed = _system_moved(c, system) or c.popup_changed(plan["popup"])
        if changed is not None:
            popup = plan["popup"]
            popup["action"] = "error"
            popup["error_code"] = "popup_changed"
            popup["error"] = changed
            return popup, True
        return c.apply_popup_plan(plan, recheck=True), False

    result, changed = await _com(recheck_and_apply)
    if changed:
        # The log says accepted (or allowed_by_rule): say what became of it.
        log_confirmation_event(SAVE_POINT, "sap_handle_popup", "changed")
    if result.get("action") != "error":
        if not_asked:
            result[NOT_ASKED_KEY] = NOT_ASKED
        else:
            result[confirmed_key(approved)] = True
    return result


# ---- Toolbar discovery ----

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_toolbar_buttons(ctx: Context, window_id: str = "wnd[0]") -> dict:
    """List all buttons on the system toolbar (tbar[0]) and app toolbar (tbar[1]).

    Returns button IDs, text, tooltip, and enabled state. This is for
    standard SAP toolbars, NOT ALV (use sap_get_alv_toolbar for ALV)."""
    c = _ctrl(ctx)
    return await _com(lambda: c.get_toolbar_buttons(window_id))


# ---- Shell content ----

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_read_shell_content(shell_id: str, ctx: Context) -> dict:
    """Read content from a GuiShell subtype (e.g., HTMLViewer).

    An HTML viewer's page text and URL are readable only with the Internet
    Explorer browser control; with the Edge control (SAP GUI 7.70+ default,
    e.g. the F1 Performance Assistant) the response says so in `note`.
    Use sap_get_screen_elements first to find shell element IDs."""
    c = _ctrl(ctx)
    return await _com(lambda: c.read_shell_content(shell_id))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_read_list(
    ctx: Context,
    window_id: str = "wnd[0]",
    max_lines: int = 200,
    scroll_to: int = -1,
    with_ids: bool = False,
) -> dict:
    """Read a classic ABAP list (WRITE output of a report) as lines of text.

    Use it when a report shows a plain list rather than an ALV grid (program
    SAPMSSY0, screen 120), and for F4 hit lists in a popup (window_id=
    'wnd[1]'). Such a list has no table object: every word is its own label,
    so sap_get_screen_elements leaves the cells out and reports it under
    'lists'. This returns the page as the lines the user sees, with no
    screenshot needed.

    - colors: rows whose text has a semantic list colour, e.g. 'negative'
      (red, errors), 'positive' (green), 'total', 'heading'
    - scroll: present when the list is longer than the page; pass
      scroll_to=position+page_size to read the next page
    - with_ids=true gives each line as {"id", "text"}: to act on a line, set
      the focus on the id beside its text (sap_set_focus) before F2 /
      double-click, or Enter in an F4 hit list
    - is_list=false means this screen has no list: use sap_read_table"""
    c = _ctrl(ctx)
    return await _com(
        lambda: c.read_list(
            window_id, max_lines=max_lines, scroll_to=scroll_to, with_ids=with_ids,
        )
    )


# ===========================================================================
# Tree tools
# ===========================================================================

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_read_tree(tree_id: str, ctx: Context, max_nodes: int = 200) -> dict:
    """Read data from a tree control (TableTreeControl, ColumnTreeControl, etc.).

    Returns node hierarchy with texts and column values. For large trees
    (e.g., SPRO with 1000+ nodes), use sap_get_tree_node_children for
    step-by-step navigation instead. Use sap_search_tree_nodes to find
    specific nodes by text.

    total_nodes is the number of nodes read; truncated=true means the tree
    has more loaded nodes (available_nodes) than max_nodes allowed.
    events lists what the application reacts to on this tree (e.g.
    link_click, item_double_click, node_double_click): other clicks do
    nothing there."""
    c = _ctrl(ctx)
    capped = min(max_nodes, config.max_table_rows)
    return _note_cap(
        await _com(lambda: c.read_tree(tree_id, capped)), max_nodes, capped,
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_expand_tree_node(tree_id: str, node_key: str, ctx: Context) -> dict:
    """Expand a folder node in a tree control to reveal its children.

    After expanding, use sap_get_tree_node_children or sap_read_tree
    to see the newly visible child nodes."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.expand_tree_node(tree_id, node_key))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_collapse_tree_node(tree_id: str, node_key: str, ctx: Context) -> dict:
    """Collapse a folder node in a tree control (e.g. SPRO/customizing tree)."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.collapse_tree_node(tree_id, node_key))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_select_tree_node(tree_id: str, node_key: str, ctx: Context) -> dict:
    """Select a node in a tree control.

    Highlights the node without opening it. For SPRO-style trees,
    use sap_click_tree_link on the execute icon column instead."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.select_tree_node(tree_id, node_key))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_double_click_tree_node(tree_id: str, node_key: str, ctx: Context) -> dict:
    """Double-click a node in a tree control (often opens details or drills down).

    Selects the node first, as a mouse double-click does. A tree that
    reacts only to item double-clicks (SM34 view clusters) gets one on the
    node's text (sent_as: item_double_click); a warning says when the tree
    reacts to no double-click at all. node_keys_changed=true means the tree
    numbered its nodes anew: read it again before the next tree call.

    It does not run an SPRO activity: use sap_click_tree_link on the
    execute column (typically column '2')."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.double_click_tree_node(tree_id, node_key))


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_double_click_tree_item(
    tree_id: str, node_key: str, item_name: str, ctx: Context,
) -> dict:
    """Double-click a specific item (column cell) in a tree node row.

    item_name is the column name (e.g., 'Column1', 'Column2').
    Use sap_read_tree to discover column names for the tree.
    Selects the item first, as a mouse double-click does. A tree that
    reacts only to node double-clicks gets one (sent_as:
    node_double_click). node_keys_changed=true means the tree numbered its
    nodes anew: read it again before the next tree call."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(
        lambda: c.double_click_tree_item(tree_id, node_key, item_name)
    )


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_click_tree_link(tree_id: str, node_key: str, item_name: str, ctx: Context) -> dict:
    """Click a hyperlink in a tree node item.

    For SPRO/customizing trees, click on the execute icon column
    (typically item_name='2') to run an activity; '1' opens its
    documentation. Use sap_read_tree to see which columns have link-type
    items. node_keys_changed=true means the tree numbered its nodes anew."""
    _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(
        lambda: c.click_tree_link(tree_id, node_key, item_name)
    )


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_find_tree_node_by_path(tree_id: str, path: str, ctx: Context) -> dict:
    """Find a tree node key by its path of positions, not of node texts.

    E.g., '2\\1\\2' = 2nd child of root, then 1st child, then 2nd. To find
    a node by its text use sap_search_tree_nodes."""
    c = _ctrl(ctx)
    return await _com(lambda: c.find_tree_node_by_path(tree_id, path))


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_search_tree_nodes(tree_id: str, search_text: str, ctx: Context,
                                column: str = "", max_results: int = 20) -> dict:
    """Search for tree nodes by text. Returns matches with full ancestor paths.

    Useful for finding nodes in deep trees where the same label appears
    in multiple branches. Case-insensitive substring match.
    Optionally pass column to search in a specific column instead of node text.

    **Important limitation**: Only searches nodes that are already loaded
    (expanded) in the tree. Collapsed subtrees are not searched. If you
    don't find what you expect, expand parent nodes first using
    sap_get_tree_node_children with expand=true, then search again.

    total_matches counts the matches returned. stopped_early=true means the
    search reached max_results before the last loaded node, so more
    matches are possible."""
    c = _ctrl(ctx)
    capped = min(max_results, config.max_table_rows)
    return _note_cap(await _com(lambda: c.search_tree_nodes(
        tree_id, search_text, column, capped
    )), max_results, capped)


@mcp.tool(annotations=_WRITE, tags=_TAGS_WRITE)
async def sap_get_tree_node_children(tree_id: str, ctx: Context, node_key: str = "",
                                     expand: bool = False) -> dict:
    """Get direct children of a tree node. Much faster than read_tree for
    step-by-step navigation of deep trees (e.g., SPRO).

    Omit node_key or pass empty string for root-level nodes; that answer
    also lists the tree's events (what the application reacts to).
    Set expand=true to expand the node first (requires write permission)."""
    if expand:
        _check_write(ctx)
    c = _ctrl(ctx)
    return await _com(lambda: c.get_tree_node_children(
        tree_id, node_key, expand
    ))


# ===========================================================================
# Discovery tools
# ===========================================================================

_LIST_DISCOVERY_NOTE = (
    "Classic ABAP list: every word is its own cell, so the cells are left "
    "out. Read it with sap_read_list (window_id = the window in 'container'; "
    "with_ids=true gives each line with its first cell's id). Any cell's ID is "
    "<container>/lbl[col,row] (chk[..] for a checkbox, txt[..] for an input "
    "field): row = first_row + line index, col = character offset in the "
    "line. expand_tables=true lists every cell."
)


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_screen_elements(
    ctx: Context,
    container_id: str = "wnd[0]/usr",
    max_depth: int = 2,
    type_filter: str = "",
    changeable_only: bool = False,
    expand_tables: bool = False,
) -> dict:
    """Discover all elements on the current SAP screen.

    Useful for finding field IDs when working with a new screen.

    Use type_filter and changeable_only to reduce response size on
    complex screens (e.g. type_filter="GuiTextField,GuiCTextField"
    to find only input fields).

    Trees, ALV grids, text editors and HTML viewers report type GuiShell
    and a subtype (Tree, GridView, TextEdit, HTMLViewer, Toolbar, ...).
    type_filter finds them by their class (GuiTree, GuiGridView, ...), by
    the bare subtype, or all of them by GuiShell. They can sit deep (16
    levels were seen): scan from container_id='wnd[0]' with a large
    max_depth such as 30, together with a type_filter.

    max_depth controls how deep to recurse into containers (default 2).
    Use max_depth=1 for a quick overview, max_depth=3+ for deeply nested
    layouts (splitter containers, tab strips with sub-containers). When
    max_depth stopped inside containers that still have children, the
    response carries depth_limited (also when the result is empty): raise
    max_depth, or pass one of its examples as container_id.

    Pass container_id='wnd[0]/mbar' to discover the menu bar structure.

    Radio buttons and checkboxes report selected (true/false); a dropdown
    reports its selected key.

    A table control (SM30-style) is ONE element here, not one per cell: use
    sap_read_table(columns_only=true) for its columns and cell_id templates.
    A classic list (report WRITE output, SE16 standard list, F4 hit list) is
    left out and reported under 'lists': read it with sap_read_list.
    expand_tables=true lists every visible cell of both (large).

    Docking containers sit BESIDE the user area, not inside it: the
    dialog-structure tree of a view cluster (SM34, most IMG activities) and
    the SE80 tree are under 'wnd[0]/shellcont'. When the window has any, the
    response lists them as docking_containers; discover them with that id,
    or pass container_id='wnd[0]' (max_depth=1) for all top-level areas."""
    c = _ctrl(ctx)
    usr_window = re.search(r"(wnd\[[0-9]+\])/usr$", container_id.strip())

    def _discover():
        lists: list = []
        cut_off: list = []
        found = c.get_screen_elements(
            container_id, max_depth=max_depth,
            type_filter=type_filter,
            changeable_only=changeable_only,
            expand_tables=expand_tables,
            lists=lists,
            cut_off=cut_off,
        )
        docking = c.get_docking_containers(usr_window.group(1)) if usr_window else []
        return found, docking, lists, cut_off

    elements, docking, lists, cut_off = await _com(_discover)
    result = {
        "element_count": len(elements),
        "elements": [
            {k: v for k, v in e.__dict__.items() if v is not None}
            for e in elements
        ],
    }
    if "/mbar" not in container_id:
        # A scan from wnd[0] always stops inside the menus; they hold no
        # tree or grid and would crowd out the examples that matter.
        cut_off = [i for i in cut_off if "/mbar" not in i]
    if cut_off:
        # An empty or short result may only mean max_depth stopped too early.
        result["depth_limited"] = {
            "containers_cut_off": len(cut_off),
            "examples": cut_off[:3],
        }
        if not elements:
            result["depth_limited"]["note"] = (
                "max_depth stopped inside these containers; raise it, or "
                "pass one as container_id, to see what they hold.")
    if docking:
        result["docking_containers"] = docking
    if lists:
        result["lists"] = lists
        result["note"] = _LIST_DISCOVERY_NOTE
    return result


class CellTarget(BaseModel):
    """An ALV cell, or with `row` left out the visible part of a column."""

    model_config = ConfigDict(extra="forbid")
    id: str
    column: str
    row: int | None = None


def _targets(items) -> list | None:
    """Element IDs stay strings; a CellTarget goes on as a plain dict."""
    if not items:
        return None
    return [i if isinstance(i, str) else i.model_dump(exclude_none=True) for i in items]


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_screenshot(
    ctx: Context,
    save_path: str = "",
    inline: bool = True,
    highlight: list[str | CellTarget] | None = None,
    mask: list[str | CellTarget] | None = None,
    caption: str = "",
    include_context: bool = False,
    isolate: bool = False,
) -> ToolResult:
    """Take a screenshot of the current SAP window: a fallback when the
    structured tools return nothing useful (e.g. Web Dynpro screens).

    save_path (.png, a new file in an existing directory) also writes the
    full-resolution file; inline=False skips the image. A minimized window or
    a hidden Business Client tab is refused.

    Evidence options, with save_path: highlight=[targets] frames, mask=[targets]
    blacks out (nothing is saved if one is not found), isolate=True keeps only
    the highlighted areas, caption="..." adds a strip, include_context=True
    adds system, client, user and time to it (needs a caption; shows the user
    ID). A target is an element id, or {"id": <grid id>, "column": "MATNR",
    "row": 3} for an ALV cell (row left out: the visible part of the column).
    It needs a size and must lie inside its container and in the captured
    window (the popup, when one is open), or nothing is saved. A cell partly
    scrolled out of view is masked where it shows; for highlight and isolate it
    is refused (scroll first). mask blacks out the named elements only: the
    same value in the title or status bar stays visible."""
    c = _ctrl(ctx)
    if not save_path.strip():
        if highlight or mask or caption.strip() or isolate or include_context:
            raise ValueError(
                "highlight, mask, caption, isolate and include_context need save_path"
            )
        result = await _com(c.take_screenshot)
        if "error" in result:
            raise ValueError(result["error"])
        return ToolResult(content=[
            ImageContent(type="image", data=result["data"], mimeType="image/png"),
        ])

    result = await _com(lambda: c.save_screenshot(
        save_path, inline=inline, highlight=_targets(highlight), mask=_targets(mask),
        caption=caption,
        include_context=include_context, isolate=isolate,
    ))
    if "error" in result:
        raise ValueError(result["error"])
    png_b64 = result.pop("data", None)
    content: list = [TextContent(type="text", text=json.dumps(result))]
    if png_b64:
        content.append(
            ImageContent(type="image", data=png_b64, mimeType="image/png")
        )
    return ToolResult(content=content)


# ===========================================================================
# Preview / approval card
# ===========================================================================

def _client_supports_ui(ctx: Context) -> bool:
    """Report whether the calling host negotiated the MCP Apps UI extension.

    Returns False outside a request context and for every SDK/in-memory
    client (the Python client cannot advertise the extension).
    """
    try:
        return bool(ctx.client_supports_extension(UI_EXTENSION_ID))
    except Exception:
        return False


_prefab_hint_logged = False


def _hint_missing_prefab_once() -> None:
    """Tell the operator once that the card would render if the extra existed."""
    global _prefab_hint_logged
    if not _prefab_hint_logged:
        _prefab_hint_logged = True
        logger.info(
            "client supports MCP Apps UI but prefab-ui is not installed; "
            "install the apps extra to enable the card"
        )


async def _preview_screenshot_b64(c) -> str | None:
    """Capture the current window as base64 PNG, or None on failure.

    A preview must never fail because the screenshot did; capture problems
    (no pillow, HardCopy error) degrade to a preview without the image.
    """
    try:
        result = await _com(c.take_screenshot)
    except Exception as exc:
        logger.warning("Preview screenshot unavailable: %s", exc)
        return None
    if not isinstance(result, dict) or result.get("error"):
        return None
    data = result.get("data")
    return data if isinstance(data, str) and data else None


# fastmcp stamps its internal prefab marker (_meta.ui = true) when app=True is
# used without prefab-ui installed, an untested shape for hosts that expect
# _meta.ui to be an object. Only claim app support when a card can be built.
_APP_KWARGS = {"app": True} if prefab_available() else {}


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ, **_APP_KWARGS)
async def sap_preview(
    ctx: Context,
    note: str = "",
    pending_fields: dict[str, str] | None = None,
    include_screenshot: bool = True,
) -> ToolResult:
    """Render a preview card of the current SAP screen for the user:
    screenshot, session/transaction info, status bar, and the values the
    agent is about to write (pending_fields). Call before significant
    writes (batch fills, F11 save) or whenever the user asks to see
    what's about to happen. Read-only: nothing is written or saved."""
    c = _ctrl(ctx)
    screen = await _com(c.get_screen_info)
    session = _to_dict(await _com(c.get_session_info))

    png_b64 = await _preview_screenshot_b64(c) if include_screenshot else None
    if not include_screenshot:
        screenshot_state = SCREENSHOT_OMITTED
    elif png_b64:
        screenshot_state = SCREENSHOT_INCLUDED
    else:
        screenshot_state = SCREENSHOT_UNAVAILABLE

    # Authored first and unconditionally: it is the result whenever the card
    # cannot be built. content must always be passed explicitly, else
    # ToolResult serializes the raw card dump as model-visible text.
    text = build_preview_text(
        screen=screen,
        session=session,
        note=note,
        pending_fields=pending_fields,
        screenshot=screenshot_state,
    )
    content: list = [TextContent(type="text", text=text)]

    wants_card = _client_supports_ui(ctx)
    if wants_card and not prefab_available():
        _hint_missing_prefab_once()
    if wants_card and prefab_available():
        try:
            card = build_preview_card(
                screen=screen,
                session=session,
                note=note,
                pending_fields=pending_fields,
                # Card copy only: sap_screenshot and the text branch's image
                # block keep full resolution.
                image_data_uri=(
                    "data:image/png;base64," + downscale_png_b64(png_b64)
                    if png_b64 else None
                ),
            )
        except Exception as exc:
            logger.warning("Preview card unavailable, falling back to text: %s", exc)
        else:
            # The card carries the image; a second copy as an ImageContent
            # block would double a ~300 KB payload.
            return ToolResult(content=content, structured_content=card)

    if png_b64:
        content.append(
            ImageContent(type="image", data=png_b64, mimeType="image/png")
        )
    return ToolResult(content=content)


# ===========================================================================
# Confirmation point tools
# ===========================================================================

#: The points hold on every SAP system, so "save: always on" alone is wrong
#: where a rule refuses a save or sends it without a question.
SAVE_BY_RULE_NOTE = (
    "What happens at a save depends on the SAP system here: a rule per system "
    "decides instead of the save point. rules.save in the result of "
    "sap_get_session_info says it for the system you are attached to."
)


@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_set_confirmation_points(
    points: list[Literal["batch_fields", "field_writes", "transactions",
                         "all_writes", "attach"]],
    ctx: Context,
) -> dict | InputRequiredResult:
    """Choose which SAP operations need the user's explicit approval first.

    Replaces this session's set of confirmation points. When a point is
    active, every matching tool call pauses and asks the user to approve it
    (MCP elicitation) before anything reaches SAP; declining returns an error
    and nothing is executed.

    Points:
    - transactions: sap_execute_transaction
    - batch_fields: sap_set_batch_fields
    - field_writes: sap_set_field, sap_modify_cell, sap_set_textedit,
      sap_select_checkbox, sap_select_radio_button, sap_select_combobox_entry
    - all_writes: every write-tagged tool. Strict and noisy — many write tools
      only select, scroll or navigate, and they will all prompt. Under
      all_writes, sap_send_key("F11") asks twice: once for the category and
      once for the unchanged save gate.
    - attach: sap_connect_existing lets the user pick the SAP session in a
      dialog, unless the call names a system with exactly one open session.

    'save' (F11 / Save key, Save toolbar button) is always on and cannot be
    turned off; where a rule per SAP system decides instead, the result has
    save_note. Points set by the server's --confirm flag cannot be removed
    either. Adding a point is silent; *removing* one asks the user first, and
    a declined removal keeps the point.

    Confirmation prompts block until the user answers, and on clients without
    elicitation support the gated call fails instead of running unconfirmed
    (same fail-closed rule as the save gate). On such a client points also
    cannot be removed, so activating one there blocks that whole category for
    the rest of the session. Call sap_preview before a gated action so the
    user can see the screen and pending values first."""
    if _session_mgr is None:
        # Fail loudly: reporting success for points that are not stored
        # anywhere would be a silent safety failure.
        raise RuntimeError("Server not initialised – lifespan has not started")

    requested = set()
    for point in points:
        if point not in SETTABLE_POINTS:
            raise ValueError(
                f"Unknown confirmation point '{point}'. "
                f"Valid points: {', '.join(SETTABLE_POINTS)}"
            )
        requested.add(point)

    key = _session_key(ctx)
    _forget_when_session_ends(ctx, key)
    floor = set(config.confirmation_floor)
    current = _session_mgr.get_confirmation_points(key)
    # Dropping a floor point (or 'save') is a no-op, not a relaxation, so it
    # never reaches the user.
    removals = sorted((current - requested) - floor)

    declined: list[str] = []
    note = ""
    changed = False
    if removals:
        answer = await ask_user(
            ctx,
            points=removals,
            tool="sap_set_confirmation_points",
            message=build_relax_prompt(removals),
            response_title="Yes, turn it off",
            gate="relax", can_ask=True, shown=removals,
            remedy=REMEDY_RELAX,
        )
        if isinstance(answer, Ask):
            return answer.result
        if answer.action == CANNOT_ASK:
            # Fail closed: the points stay active. Going on here would make
            # a client that cannot ask the easiest way to disable the gate.
            raise ValueError(
                "Turning a confirmation point off asks the user, who could "
                f"not be asked. The points stay on: {', '.join(removals)}."
                f"{answer.note}"
            )
        if not answer.yes:
            declined = removals
            note = answer.note
            # An out-of-date answer is no decline (CHANGED_NOTE says why).
            changed = answer.action == "changed"

    stored = (requested | set(declined)) - floor
    _session_mgr.set_confirmation_points(key, stored)

    active = sorted(effective_points(floor, stored))
    if declined:
        lead = "Not disabled" if changed else "User declined to disable"
        message = (
            f"{lead}: {', '.join(declined)}. "
            f"Active confirmation points: {', '.join(active)}"
            + (f".{note}" if note else "")
        )
    else:
        message = f"Active confirmation points: {', '.join(active)}"
    result = {
        "points": points_with_provenance(floor, stored),
        "active": active,
        "removal_declined": declined,
        "always_on": [SAVE_POINT],
        "settable": list(SETTABLE_POINTS),
        "message": message,
    }
    if config.save_by_system:
        result["save_note"] = SAVE_BY_RULE_NOTE
    return result


# ===========================================================================
# Workflow guidance tool
# ===========================================================================

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_workflow_guide(
    workflow: WorkflowName,
    target: str,
) -> dict:
    """Return step-by-step guidance for a common SAP workflow.

    Available workflows:
    - **search_help**: F4 search help on a field. `target` = field ID.
    - **table_export**: Paginated table export. `target` = table element ID.
    - **spro_navigate**: SPRO customizing navigation. `target` = activity name.
    """
    guide_text = render_workflow_guide(workflow, target)
    return {
        "workflow": workflow,
        "target_parameter": WORKFLOW_TARGET_PARAMETERS[workflow],
        "target": target,
        "guide": guide_text,
    }


# ===========================================================================
# Transaction guidance tool
# ===========================================================================

@mcp.tool(annotations=_READ_ONLY, tags=_TAGS_READ)
async def sap_get_transaction_guide(
    transaction: str,
    task: str = "",
) -> dict:
    """Return a generic, read-first guide for a supported SAP transaction.

    Available transactions:
    - **/SCWM/MON**: EWM Warehouse Monitor with tree navigation and ALV results.
    - **SM30**: table/view maintenance and view clusters (SM34) - also what
      most IMG activities open: reading the table, the docked dialog-structure
      tree, new entries, saving and the customizing request prompt.

    Aliases accepted: `SCWM/MON`, `warehouse monitor`, `ewm warehouse monitor`,
    `SM34`, `table maintenance`, `view maintenance`, `view cluster`.
    """
    canonical = normalize_transaction(transaction)
    guide_text = render_transaction_guide(canonical, task)
    return {
        "transaction": canonical,
        "task": task,
        "mode": "read-first",
        "guide": guide_text,
    }


# ===========================================================================
# Session lifecycle tools
# ===========================================================================

# Read tier, so every profile can detach; but it closes the sessions this
# server opened, so it does not claim to be read-only.
@mcp.tool(annotations=_DESTRUCTIVE, tags=_TAGS_READ)
async def sap_disconnect(ctx: Context) -> dict:
    """Disconnect from the current SAP session and release the binding.

    Closes only the sessions this MCP session opened: the one sap_connect
    logged on in and any /o window opened from it. Sessions that were
    attached (via sap_connect_existing), and /o windows opened from them, are
    detached but left open so the user can continue working manually."""
    key = _session_key(ctx)
    return await _com(lambda: _session_mgr.release(key))


@mcp.resource("docs://sap-gui-guide")
def sap_gui_guide() -> str:
    """Detailed SAP GUI navigation reference for AI agents.

    Covers element types, ID patterns, transaction conventions,
    table type comparison, SPRO navigation, and troubleshooting."""
    return _SAP_GUI_GUIDE


# ===========================================================================
# Code mode (experimental, opt-in via --code-mode)
# ===========================================================================

_CODE_MODE_EXECUTE_DESCRIPTION = """\
Run a Python script that chains SAP GUI tools via `await call_tool(name, params)`.
Only the script's `return` value enters the conversation — use it for the final answer
(print output is discarded; every call_tool MUST be awaited).

SAP-specific rules:
- After every state-changing call (set_field, press_button, send_key,
  execute_transaction, cell/tree writes), check the returned
  screen.active_window: if it is not "wnd[0]", a popup appeared — call
  sap_get_popup_window and handle it before continuing.
- A failed call raises and ends the script; the error names the call. What ran
  before it stays done: read the screen before you go on. Catch the error only
  when the script can do without that call.
- Read large tables in pages: loop sap_read_table with start_row until
  total_rows is reached (ALV) or has_more is false (TableControl, with
  start_row=next_start_row); aggregate locally and return only the aggregate.
- Never call sap_screenshot inside a script: an image result is unusable in
  the sandbox, and in code mode it is not in the tool list either. Describe
  the screen with sap_get_screen_elements or sap_get_popup_window; for a
  picture the user needs a server without --code-mode.
- Sandbox limits: plain async code only; no classes; imports restricted to
  sys, os, typing, asyncio, re, datetime, json.
"""


def _build_code_mode_transform():
    """Construct the CodeMode transform with SAP-tuned settings.

    Kept as a separate function so tests can attach the identical transform
    to a test server. Imports lazily: fastmcp's code-mode extra
    (pydantic-monty) is an optional dependency group.
    """
    from fastmcp.experimental.transforms.code_mode import (
        CodeMode,
        GetSchemas,
        GetTags,
        MontySandboxProvider,
        Search,
    )

    return CodeMode(
        sandbox_provider=MontySandboxProvider(
            # Defaults (30 s / 50 calls) are too tight for table pagination
            # loops over slow SAP screens.
            limits={"max_feed_duration_secs": 120, "max_memory": 100_000_000},
        ),
        discovery_tools=[GetTags(), Search(default_detail="detailed"), GetSchemas()],
        max_tool_calls=200,
        execute_description=_CODE_MODE_EXECUTE_DESCRIPTION,
    )


# ===========================================================================
# Main entry point
# ===========================================================================

def _object_tree_settings() -> dict:
    """The GetObjectTree switch and trace file, as read from the environment.

    Raises ValueError for an unknown site in MCP_SAP_GUI_DISABLE_OBJECT_TREE
    or a MCP_SAP_GUI_TRACE_FILE that cannot be opened for appending.
    """
    disabled = object_tree_disabled_sites()
    trace_file = os.environ.get(OBJECT_TREE_TRACE_ENV, "").strip() or None
    if trace_file:
        try:
            with open(trace_file, "a", encoding="utf-8"):
                pass
        except OSError as exc:
            raise ValueError(
                f"{OBJECT_TREE_TRACE_ENV}: cannot write {trace_file}: {exc}"
            ) from exc
    return {"disabled_sites": sorted(disabled), "trace_file": trace_file}


def _settings_event(args, config: "ServerConfig", ts: str) -> dict:
    """What this run was started with, as the first line of the audit log.

    The transaction policy and the GetObjectTree switch have their own events
    (``policy``, ``object_tree``); this one holds the other settings that
    decide what the assistant may do. The values are the ones that apply, not
    the command line: ``strict_errors`` is false when the option or its
    environment variable turned it off. The HTTP keys are written only for that
    transport. ``ts`` is the start time, shared by the start-up lines.
    """
    event = {
        "event": "settings",
        "ts": ts,
        "version": __version__,
        "read_only": config.read_only,
        "profile": config.profile,
        "confirm": list(config.confirmation_floor),
        "client_approves": list(config.client_approves),
        "compact_tools": config.compact_tools,
        "code_mode": bool(args.code_mode),
        "strict_errors": config.strict_errors,
        "detach_on_exit": config.detach_on_exit,
        "transport": args.transport,
    }
    if args.transport == "http":
        event["host"] = args.host
        event["port"] = args.port
        event["allowed_hosts"] = list(args.allowed_host)
        event["allowed_origins"] = list(args.allowed_origin)
    return event


def machine_rules_at_start() -> Optional[SystemsFile]:
    """The machine-wide rules file as this run may use it; None when the
    registry names none.

    Raises PolicyError, which stops the start, when the registry value does
    not name one readable rules file. This server enforces every key of the
    format; the reader refuses any other.
    """
    return load_machine_systems_file(_normalize_transaction_code)


def user_rules_at_start() -> Optional[SystemsFile]:
    """The user's systems.json as this run may use it; None without a file.

    Raises PolicyError, which stops the start, for a file that cannot be
    read as intended, and when "default" sets "transactions" while a
    policy.json stands in the user's folder as well: both would be the
    policy for every system, and one of the two block lists would be
    dropped without notice.
    """
    rules = load_user_systems_file(_normalize_transaction_code)
    if rules is None:
        return None
    if rules.default.transactions is not None:
        general = default_policy_path()
        if os.path.isfile(general):
            raise PolicyError(
                f"{rules.path}, line {rules.default.line}: \"default\" sets "
                f"\"transactions\", and {general} exists as well. Both "
                "are the user's policy for the systems without an entry of "
                "their own, and one of the two would be dropped without "
                "notice. Keep one: take \"transactions\" out of "
                "\"default\", or write the entries of policy.json into "
                "\"default\" and remove policy.json. An allow entry made of "
                "wildcards only cannot move: \"default\" does not take it."
            )
    return rules


def _rules_file_event(rules: SystemsFile) -> dict:
    """A rules file for the ``policy`` line of the audit log: the file and
    its hash, so that a changed file shows after the fact, where it sets
    the keys that are enforced, and the rules as they were read, entry by
    entry, so that the log says what was in force without the file."""
    entries = {}
    for name, rule in [("default", rules.default), *rules.systems.items()]:
        said = {}
        if rule.transactions is not None:
            said["transactions"] = {
                "preset": rule.transactions.preset,
                "block": list(rule.transactions.block),
                "allow": list(rule.transactions.allow),
            }
        if rule.save is not None:
            said["save"] = rule.save
        if rule.attach is not None:
            said["attach"] = rule.attach
        if said:
            entries[name] = said
    return {
        "path": rules.path,
        "sha256": rules.sha256,
        "rules": entries,
        "transactions_set_in": [
            name for name, _ in rules.places_that_set("transactions")],
        "save_set_in": {
            name: rule.save
            for name, rule in [("default", rules.default),
                               *rules.systems.items()]
            if rule.save is not None
        },
        "attach_set_in": {
            name: rule.attach
            for name, rule in [("default", rules.default),
                               *rules.systems.items()]
            if rule.attach is not None
        },
    }


# ---------------------------------------------------------------------------
# The rules of a start, as a report (--show-policy)
# ---------------------------------------------------------------------------

def _transaction_layers(system) -> list[dict]:
    """Every layer a transaction has to pass on *system*, in the order
    ``_transaction_refusal`` asks them. For the report only: the check is
    ``_transaction_refusal``, and a test holds the two together."""
    machine, rule = _system_rules(system)
    layers: list[dict] = []
    if machine is not None and machine.transactions is not None:
        layers.append({"layer": "machine", "policy": machine.transactions,
                       "entry": machine.set_in["transactions"]})
    by_system = rule.transactions if rule is not None else None
    if by_system is None or config.policy_from_launch:
        layers.append({
            "layer": "launch" if config.policy_from_launch else "general",
            "policy": config.policy})
    if by_system is not None:
        layers.append({"layer": "system", "policy": by_system,
                       "entry": rule.set_in["transactions"]})
    if config.allowed_transactions is not None:
        layers.append({"layer": "allowlist",
                       "codes": list(config.allowed_transactions)})
    return layers


def _policy_words(policy: TransactionPolicy) -> str:
    """A policy in a line: its preset, and what its lists add to it."""
    preset = SYSTEM_PRESETS.get(policy.preset, {"block": [], "allow": []})
    more_block = [code for code in policy.block if code not in preset["block"]]
    more_allow = [code for code in policy.allow if code not in preset["allow"]]
    words = f"preset '{policy.preset}'"
    if more_block:
        words += ", also blocks " + ", ".join(more_block)
    if more_allow:
        words += ", also allows " + ", ".join(more_allow)
    return words


_SAVE_WORDS = {
    SAVE_DENY: "refused",
    SAVE_ASK_USER: "asked about, and only a person's yes counts",
    SAVE_ASK: "asked about",
    SAVE_ALLOW: "sent without a question",
}

# Why an "allow" of the user's file counts as "ask" in this run
# (ServerConfig.save_allow_counts).
_ALLOW_SET_ASIDE = "\"allow\" does not count over HTTP or with --code-mode"


def _rules_file_lines(title: str, rules: Optional[SystemsFile],
                      none: str) -> list[str]:
    if rules is None:
        return [f"{title}: none ({none})"]
    lines = [f"{title}: {rules.path}", f"  SHA-256 {rules.sha256}"]
    entries = [("default", rules.default), *rules.systems.items()]
    said = False
    for name, rule in entries:
        parts = []
        if rule.transactions is not None:
            parts.append(f"transactions {_policy_words(rule.transactions)}")
        if rule.save is not None:
            parts.append(f"save {rule.save}")
        if rule.attach is not None:
            parts.append(f"attach {rule.attach}")
        if parts:
            said = True
            lines.append(f"  \"{name}\": " + "; ".join(parts))
    if not said:
        lines.append("  It sets nothing.")
    return lines


def _policy_report(system: Optional[str]) -> str:
    """What ``--show-policy`` prints: the policy and the rules files of this
    start, and for *system* (``DEV/100``) what counts there.

    It reads the configuration in force, so it says what the checks would
    do. It is for the person at the command line: it shows where the files
    are, which no refusal does.
    """
    lines = [
        f"mcp-sap-gui {__version__}: the rules a start with these options "
        "and files runs with. Nothing was started.",
        "",
        "Transaction policy: " + _policy_words(config.policy)
        + (" (built in, no policy file)" if config.policy.source == "preset"
           else f" (from {config.policy.source})")
        + (". A launch option names it: it counts on every system"
           if config.policy_from_launch else ""),
    ]
    if config.allowed_transactions is not None:
        lines.append(
            "--allowed-transactions: only "
            + (", ".join(config.allowed_transactions) or "nothing") + " may start")
    lines += _rules_file_lines(
        "Machine-wide rules file", config.machine_rules,
        f"nothing names one in the registry: {MACHINE_VALUE_SHOWN}")
    lines += _rules_file_lines(
        "The user's rules file", config.user_rules,
        f"no {USER_FILE_NAME} beside the per-user policy.json, in "
        f"{os.path.dirname(default_policy_path())}")
    if system is None:
        lines += ["", "Name a system to see what counts there: "
                      "--show-policy DEV/100"]
        return "\n".join(lines)

    sid, client = _parse_system(system)
    if client is None:
        raise ValueError(
            f"{system!r} names no client. A rule is looked up by system ID "
            "and client: write both, such as DEV/100")
    name = f"{sid}/{client}"
    denied = _attach_denied_by((sid, client))
    lines += ["", (
        # The rest of the report still says what would count there, for
        # when the rule is changed.
        f"On {name}, the assistant may not attach to a session or work in "
        f"one: {_attach_where(*denied[:2])}."
        if denied else
        f"On {name}, the assistant may attach to a session (no rule per "
        "system says \"attach\": \"deny\" for it).")]
    lines.append(f"On {name}, a transaction starts when each of these "
                 "permits it:")
    for layer in _transaction_layers((sid, client)):
        if layer["layer"] == "allowlist":
            lines.append("  - --allowed-transactions: "
                         + (", ".join(layer["codes"]) or "nothing"))
            continue
        where = {
            "machine": lambda: "the machine-wide rules file, entry "
                               f"\"{layer['entry']}\"",
            "system": lambda: f"{USER_FILE_NAME}, entry \"{layer['entry']}\"",
            "launch": lambda: "the policy of the launch options",
            "general": lambda: "the general policy (no entry of "
                               f"{USER_FILE_NAME} stands in for it there)"
                               if config.user_sets_transactions
                               else "the general policy",
        }[layer["layer"]]()
        lines.append(f"  - {where}: {_policy_words(layer['policy'])}")
    rule = _save_rule((sid, client))
    by = {
        MACHINE: f"set by the machine-wide rules file, entry \"{rule.entry}\"",
        USER: f"set by {USER_FILE_NAME}, entry \"{rule.entry}\"",
    }.get(rule.layer, "no rule sets it")
    lines.append(f"On {name}, a save is {_SAVE_WORDS[rule.mode]} "
                 f"(\"{rule.mode}\", {by}"
                 + (f"; {_ALLOW_SET_ASIDE}" if rule.allow_set_aside else "")
                 + ").")
    lines.append(
        # What the rule reaches, so that "refused" does not read as a lock.
        "A save is what the server recognises as one: F11, the Save button "
        "and a popup answer that may save."
        + (" There it also refuses what looks like a save or a post by its "
           "text, icon or function code." if rule.mode == SAVE_DENY else ""))
    lines.append(
        "The session commands (/nex, /nend, /i) start only where a policy "
        "names them in its allow list.")
    return "\n".join(lines)


def _doctor_rules() -> str:
    """The rules of this start in a line, for ``--doctor``."""
    files = [name for name, rules in (
        ("the machine-wide rules file", config.machine_rules),
        (USER_FILE_NAME, config.user_rules)) if rules is not None]
    return (f"Rules: transaction policy {_policy_words(config.policy)}"
            + (", with " + " and ".join(files) if files
               else ", no rules per SAP system")
            + (", read-only mode" if config.read_only else "")
            + ". --show-policy prints them")


def _doctor_rules_on(sid: str, client: str) -> tuple[bool, str]:
    """For ``--doctor``: whether the rules keep the assistant out of a
    system, and what becomes of a save there."""
    try:
        if _attach_denied_by((sid, client)) is not None:
            return True, ""
        save = _save_rule((sid, client))
    except (TypeError, ValueError):
        return False, ""
    if config.read_only:
        return False, "A save is refused (read-only mode)."
    return False, f"A save is {_SAVE_WORDS[save.mode]}."


# ---------------------------------------------------------------------------
# The rules of a session, in the result of an attach and of
# sap_get_session_info
# ---------------------------------------------------------------------------

# Who set a part of the rules, as a result names it: the file, never where
# the file is (a result goes to the assistant, like a refusal).
_SET_BY_MACHINE = "machine-wide file"
_SET_BY_LAUNCH = "launch options"
_SET_BY_BUILT_IN = "built-in"
_SET_BY_POLICY_FILE = "policy.json"


def _rules_in_force(system) -> dict:
    """What counts on the system of a session, for the assistant: every
    layer a transaction has to pass, in the order the check asks them, and
    the rule for a save, each with the file that set it.

    *system* is what ``SAPGUIController.session_system`` returned. The
    layers and the rule come from ``_transaction_layers`` and ``_save_rule``,
    so this says what the checks do; it decides nothing. Where the checks
    would refuse because the session reports no system and client, the
    result says that instead of a rule.
    """
    refused = []
    try:
        layers = _transaction_layers(system)
    except ValueError:
        layers = []
        refused.append("no transaction is started")
    try:
        save = _save_rule(system)
    except ValueError:
        save = None
        refused.append("no save is sent")
    if refused:
        return {
            "system": None,
            "note": (
                "This session reports no system ID and client to look the "
                "rules per system up by: a session that is not logged on has "
                "no client yet. While that is so, " + " and ".join(refused)
                + "."
            ),
        }

    name = None
    for file in (config.machine_rules, config.user_rules):
        if file is None:
            continue
        try:
            name = file.rule_for(*system).system
        except (TypeError, ValueError):
            pass
        break

    transactions = []
    for layer in layers:
        if layer["layer"] == "allowlist":
            transactions.append({"set_by": _SET_BY_LAUNCH,
                                 "only": list(layer["codes"])})
            continue
        one = {"set_by": {
            "machine": _SET_BY_MACHINE,
            "system": USER_FILE_NAME,
            "launch": _SET_BY_LAUNCH,
            "general": (_SET_BY_BUILT_IN if layer["policy"].source == "preset"
                        else _SET_BY_POLICY_FILE),
        }[layer["layer"]]}
        if "entry" in layer:
            one["entry"] = layer["entry"]
        one["policy"] = _policy_words(layer["policy"])
        transactions.append(one)

    said = {"rule": save.mode,
            "set_by": {MACHINE: _SET_BY_MACHINE,
                       USER: USER_FILE_NAME}.get(save.layer, _SET_BY_BUILT_IN)}
    if save.entry:
        said["entry"] = save.entry
    if save.mode == SAVE_DENY:
        # At the start, not at the last step of a task: as for a client
        # that cannot show the save question.
        said["note"] = (
            "A save (F11, the Save button, a popup answer that may save) is "
            f"refused on {save.system}, and so is what looks like a save or a "
            "post (a menu entry, a button such as Post or Activate). Leave "
            "every save there to the user, who can save in SAP GUI. Tell the "
            "user now."
        )
    elif _needs_no_question(save):
        said["note"] = (
            "A save (F11, the Save button, a popup answer that may save) is "
            f"sent on {save.system} without a question: the server asks "
            "nobody. Save only what the user asked for, and where that is "
            "not clear, ask in the chat first."
        )
    return {"system": name, "transactions": transactions, "save": said}


async def _rules_notice(c) -> dict:
    """For the result of an attach and of ``sap_get_session_info``: the
    rules that count on the system of the session.

    Nothing without rules that depend on the system: then no result changes
    and the system is not read for it. It never fails the call. A session
    whose system cannot be read gets the note the checks would refuse with.
    """
    if not (config.transactions_by_system or config.save_by_system):
        return {}
    try:
        system = await _com(c.session_system)
    except Exception:  # noqa: BLE001 - the call's own result stands
        logger.debug("System of the session not readable for the rules",
                     exc_info=True)
        system = None
    try:
        return {"rules": _rules_in_force(system)}
    except Exception:  # noqa: BLE001 - a report must not take the tool down
        # The checks do not go through here: a fault in the report leaves
        # them as they are, and an attach that worked stays usable.
        logger.warning("The rules in force could not be reported",
                       exc_info=True)
        return {"rules": {
            "system": None,
            "note": ("The rules for this system could not be shown here. "
                     "They are in force all the same."),
        }}


def http_guard_kwargs(allowed_hosts=(), allowed_origins=()) -> dict:
    """Host and Origin checks for the HTTP transport (DNS rebinding).

    FastMCP leaves its own guard off by default and turns the MCP SDK's off,
    so a web page could point its own name at 127.0.0.1 and use this server
    as an MCP client: read the bound SAP session, drive it, and answer the
    confirmation prompts itself. Strict mode: the Host header must be
    localhost, 127.0.0.1, ::1, the bound address or an allowed host (else
    421), and a browser's Origin must be this server's own or an allowed
    origin (else 403). MCP clients send no Origin and pass.
    """
    return {
        "host_origin_protection": True,
        "allowed_hosts": list(allowed_hosts) or None,
        "allowed_origins": list(allowed_origins) or None,
    }


def main():
    """Main entry point."""
    import argparse
    global config, _started_by_main

    # Load .env file (SAP_USER, SAP_PASSWORD, SAP_CLIENT, SAP_LANGUAGE)
    load_dotenv()

    parser = argparse.ArgumentParser(description="MCP Server for SAP GUI")
    parser.add_argument("--read-only", action="store_true",
                        help="Run in read-only mode (no write operations)")
    parser.add_argument("--allowed-transactions", nargs="*",
                        help="Whitelist of allowed transaction codes")
    parser.add_argument("--policy-preset", choices=sorted(PRESETS),
                        help="Transaction policy preset: 'default' blocks "
                             "basis, security and development transactions; "
                             "'abap-dev' additionally allows SA38, SE11 and "
                             "SE80; 'strict' blocks everything that the "
                             "policy file does not allow (default: the "
                             "preset named in the policy file, else 'default')")
    parser.add_argument("--policy-file", metavar="FILE",
                        help="JSON transaction policy (keys: preset, block, "
                             "allow; glob patterns such as SU*). Also read "
                             f"from ${POLICY_FILE_ENV}, else from "
                             "the per-user policy.json if it exists. Keep it "
                             "outside the agent's workspace")
    parser.add_argument("--transport", choices=["stdio", "http"],
                        default="stdio",
                        help="Transport mode (default: stdio)")
    parser.add_argument("--host", default="127.0.0.1",
                        help="HTTP bind address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8000,
                        help="HTTP port (default: 8000)")
    parser.add_argument("--allowed-host", action="append", default=[],
                        metavar="HOST",
                        help="HTTP: a further name clients may use in the Host "
                             "header, e.g. this machine's name when bound to "
                             "0.0.0.0 (repeatable; localhost and 127.0.0.1 "
                             "are always allowed)")
    parser.add_argument("--allowed-origin", action="append", default=[],
                        metavar="ORIGIN",
                        help="HTTP: a browser origin allowed to call the "
                             "server, e.g. https://tools.example (repeatable)")
    parser.add_argument("--profile", choices=["exploration", "operator", "full"],
                        default="full",
                        help="Default policy profile (default: full)")
    parser.add_argument("--compact-tools", action="store_true",
                        help="Leave the tools for single actions out of the "
                             "tool list: sap_act does them all as its steps. "
                             "For clients that load every tool into the "
                             "model's context. This limits nothing; see "
                             "--profile and --read-only for that")
    parser.add_argument("--confirm", nargs="+", metavar="POINT",
                        choices=list(SETTABLE_POINTS), default=[],
                        help="Require blocking user confirmation for these "
                             "operation categories in every session "
                             f"(choices: {', '.join(SETTABLE_POINTS)}). "
                             "Sessions can add points but never remove these")
    parser.add_argument("--client-approves", nargs="+", metavar="POINT",
                        choices=list(LAUNCH_APPROVABLE_POINTS), default=[],
                        help="For a reviewed script that starts the server "
                             "over stdio, never for a chat client: every yes "
                             "the client gives to these points' questions "
                             "counts as the launching program's approval "
                             "(confirmed_by_launch), fast or slow. "
                             "The question is still asked and a no still "
                             "counts (choices: "
                             f"{', '.join(LAUNCH_APPROVABLE_POINTS)}). Not "
                             "with --transport http or --code-mode")
    parser.add_argument("--detach-on-exit", action="store_true",
                        help="On shutdown, detach from every SAP session and "
                             "close none, not even sessions this server "
                             "opened with sap_connect")
    parser.add_argument("--strict-errors", action=argparse.BooleanOptionalAction,
                        help="Return a failed tool result (an 'error' key, "
                             "or a batch with fields that were not set) as "
                             "an MCP error (isError true), keeping its "
                             "structured content. On by default; turned off "
                             "by --no-strict-errors or "
                             f"${STRICT_ERRORS_ENV}=0. Under --code-mode a "
                             "failed call then ends the script, unless the "
                             "script catches it")
    parser.add_argument("--audit-log", metavar="FILE",
                        help="Write audit log to FILE (JSON lines)")
    reports = parser.add_mutually_exclusive_group()
    reports.add_argument("--doctor", action="store_true",
                         help="Check this PC and SAP GUI, print what is "
                              "missing and what to do about it, and exit "
                              "without starting the server. Exit code 1 when "
                              "there is a problem")
    reports.add_argument("--show-policy", nargs="?", const="", metavar="SYSTEM",
                         help="Print the rules this start would run with and "
                              "exit without starting the server: the "
                              "transaction policy, the rules files read, and "
                              "for SYSTEM (system ID and client, such as "
                              "DEV/100) what counts there. A file that cannot "
                              "be used stops it with the message a start "
                              "gives: the way to test a file before a restart")
    parser.add_argument("--code-mode", action="store_true",
                        help="EXPERIMENTAL: replace the tool catalog with "
                             "search/get_schema/tags/execute meta-tools; agents "
                             "script SAP flows in a sandbox (requires the "
                             "'code-mode' extra)")
    parser.add_argument("--debug", action="store_true",
                        help="Enable debug logging")
    args = parser.parse_args()

    def stop(message: str) -> NoReturn:
        """End with the reason this start cannot be made. --doctor reports
        it as one of its lines and goes on to look at the PC and SAP GUI."""
        if args.doctor:
            sys.exit(0 if doctor.run(
                __version__, doctor.checks(start_problem=message)) else 1)
        parser.error(message)

    # The launch option is for a script that starts this server as its own
    # child process. Over HTTP the launcher is not the client; in code mode
    # the script comes from the model.
    if args.client_approves and args.transport == "http":
        stop("--client-approves works over stdio only, not with "
             "--transport http")
    if args.client_approves and args.code_mode:
        stop("--client-approves cannot be used with --code-mode")
    if args.compact_tools and args.code_mode:
        stop("--compact-tools cannot be used with --code-mode, which has a "
             "tool list of its own")
    if args.code_mode:
        try:
            import pydantic_monty  # noqa: F401  # fail fast, not on first execute
        except ImportError:
            stop("--code-mode requires the Monty sandbox. Install the extra: "
                 "uv sync --extra code-mode  "
                 "(or: pip install 'mcp-sap-gui[code-mode]')")

    if args.debug:
        logging.basicConfig(level=logging.DEBUG)
    else:
        logging.basicConfig(level=logging.INFO)

    # Set up audit log file if requested
    if args.audit_log:
        audit_logger = logging.getLogger("mcp_sap_gui.audit")
        handler = logging.FileHandler(args.audit_log, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(message)s"))
        audit_logger.addHandler(handler)
        audit_logger.setLevel(logging.INFO)
        logger.info("Audit log: %s", args.audit_log)

    # Fail closed: a policy that cannot be read stops the server instead of
    # silently falling back to a more permissive default.
    try:
        policy = load_policy(
            _normalize_transaction_code,
            preset=args.policy_preset,
            policy_file=resolve_policy_file(args.policy_file),
        )
    except PolicyError as exc:
        stop(f"transaction policy: {exc}")
    # The same for the rules per SAP system. Their files have no option and
    # no variable: the machine-wide file is the one the registry names, the
    # user's is systems.json in the user's own folder, or there is none.
    try:
        machine_rules = machine_rules_at_start()
    except PolicyError as exc:
        stop(f"machine-wide rules: {exc}")
    try:
        user_rules = user_rules_at_start()
    except PolicyError as exc:
        stop(f"rules per system: {exc}")

    # Same for the GetObjectTree switch: a mistyped site name would leave on
    # the very call it was meant to turn off.
    try:
        object_tree = _object_tree_settings()
    except ValueError as exc:
        stop(str(exc))

    # --allowed-transactions takes exact codes. An entry such as SU* is refused
    # here with the way to say it; left to ServerConfig it ended in a traceback.
    try:
        allowed_transactions = _normalize_transaction_list(args.allowed_transactions)
    except ValueError as exc:
        reason = str(exc).rstrip()
        stop(
            f"--allowed-transactions: {reason}{'' if reason.endswith('.') else '.'} "
            "The option takes exact transaction "
            "codes. A pattern such as SU* goes in the allow list of a policy "
            "file (--policy-file) with --policy-preset strict."
        )

    config = ServerConfig(
        read_only=args.read_only,
        allowed_transactions=allowed_transactions,
        blocked_transactions=policy.block,
        allowed_exceptions=policy.allow,
        policy_preset=policy.preset,
        policy_source=policy.source,
        policy_file_sha256=policy.file_sha256,
        policy_from_launch=bool(
            args.policy_preset or named_policy_file(args.policy_file)),
        policy_lists_from_user_file=bool(
            args.policy_preset
            and not named_policy_file(args.policy_file)
            and policy.source != "preset"),
        user_rules=user_rules,
        machine_rules=machine_rules,
        profile=args.profile,
        confirmation_floor=list(args.confirm or []),
        client_approves=list(args.client_approves or []),
        save_allow_counts=args.transport == "stdio" and not args.code_mode,
        detach_on_exit=args.detach_on_exit,
        strict_errors=(strict_errors_from_env(os.environ)
                       if args.strict_errors is None else args.strict_errors),
        compact_tools=args.compact_tools,
    )
    if args.doctor:
        # Like --show-policy: nothing is started, nothing is audited.
        sys.exit(0 if doctor.run(__version__, doctor.checks(
            rules=_doctor_rules(), rules_on=_doctor_rules_on)) else 1)
    if args.show_policy is not None:
        # A check, not a run: nothing is started and nothing goes to the
        # audit log. The files were read as at a start, so a file that
        # cannot be used has stopped it above with its message.
        try:
            print(_policy_report(args.show_policy or None))
        except ValueError as exc:
            parser.error(f"--show-policy: {exc}")
        return
    if not config.strict_errors:
        logger.info("Strict errors are off: a failed result is returned "
                    "without isError")

    # The audit log of a run starts with what it was started with: without
    # this line it does not say whether the run was read-only or which points
    # asked. The policy and the GetObjectTree switch follow as their own
    # events, with the same time: the three lines are one start.
    started = datetime.now(timezone.utc).isoformat()
    logging.getLogger("mcp_sap_gui.audit").info(
        json.dumps(_settings_event(args, config, started))
    )

    # The effective policy goes to the log and, as its own event, to the audit
    # log: a changed policy file is then visible after the fact.
    logger.info("Transaction policy: preset '%s' from %s (%d block, %d allow)",
                policy.preset, policy.source, len(policy.block), len(policy.allow))
    policy_event = {"event": "policy", "ts": started, **config.policy.describe()}
    if config.allowed_transactions is not None:
        # The older allowlist restricts on top of the policy, so the policy
        # alone does not say what may start.
        policy_event["allowed_transactions"] = list(config.allowed_transactions)
        if config.allowed_transactions:
            logger.info("Allowed transactions (--allowed-transactions): only %s",
                        ", ".join(config.allowed_transactions))
        else:
            logger.warning("--allowed-transactions was given without a code: "
                           "every transaction is refused")
    if machine_rules is not None:
        described = _rules_file_event(machine_rules)
        policy_event["machine_systems_file"] = described
        logger.info(
            "Machine-wide rules: %s, named by the registry. They can only "
            "tighten: a transaction has to pass them as well, and of two "
            "rules for a save the stricter counts",
            machine_rules.path)
        if described["transactions_set_in"]:
            logger.info("Machine-wide rules: transactions set in %s",
                        ", ".join(described["transactions_set_in"]))
        if described["save_set_in"]:
            logger.info(
                "Machine-wide rules: save set in %s",
                ", ".join(f"{name} {value}" for name, value
                          in described["save_set_in"].items()))
        if described["attach_set_in"]:
            logger.info(
                "Machine-wide rules: attach set in %s",
                ", ".join(f"{name} {value}" for name, value
                          in described["attach_set_in"].items()))
    if user_rules is not None:
        described = _rules_file_event(user_rules)
        by_system = described["transactions_set_in"]
        save_by = described["save_set_in"]
        policy_event["systems_file"] = described
        policy_event["policy_from_launch"] = config.policy_from_launch
        if by_system:
            logger.info(
                "Rules per system: %s sets transactions in %s; %s",
                user_rules.path, ", ".join(by_system),
                "the policy of the launch options counts there as well"
                if config.policy_from_launch
                else "there they stand in for the general policy")
        else:
            logger.info("Rules per system: %s sets no transactions",
                        user_rules.path)
        if save_by:
            logger.info(
                "Rules per system: %s sets save: %s. Where no entry sets it "
                "a save is asked about as before",
                user_rules.path,
                ", ".join(f"{name} {value}" for name, value in save_by.items()))
        said_allow = [name for name, value in save_by.items()
                      if value == SAVE_ALLOW]
        if said_allow:
            # An entry with "allow" always names system and client.
            in_force = {name: _save_rule(tuple(name.split("/")))
                        for name in said_allow}
            # Read-only mode refuses every save, whatever its rule says.
            unasked = [name for name, rule in in_force.items()
                       if _needs_no_question(rule) and not config.read_only]
            policy_event["save_without_question"] = unasked
            if unasked:
                logger.warning(
                    "Rules per system: a save on %s is sent WITHOUT a "
                    "question, from every client that uses this server%s",
                    ", ".join(unasked),
                    "" if args.audit_log else
                    ". Without --audit-log no file records these saves")
            set_aside = [name for name in said_allow if name not in unasked]
            if set_aside:
                logger.warning(
                    "Rules per system: \"save\": \"allow\" does not count "
                    "in this run for %s (%s)", ", ".join(set_aside),
                    "read-only mode refuses every save" if config.read_only else
                    _ALLOW_SET_ASIDE if not config.save_allow_counts else
                    "the machine-wide rules are stricter there")
        if described["attach_set_in"]:
            logger.info(
                "Rules per system: %s sets attach: %s. Checked at the attach "
                "and at every later call",
                user_rules.path,
                ", ".join(f"{name} {value}" for name, value
                          in described["attach_set_in"].items()))
    if config.save_by_system and config.client_approves:
        logger.warning(
            "--client-approves counts only where the rule for a save is "
            "'ask': on a system whose rule is 'ask-user' only a person's "
            "yes sends a save, on one whose rule is 'deny' nothing does, "
            "and on one whose rule is 'allow' nothing is asked.")
    logging.getLogger("mcp_sap_gui.audit").info(json.dumps(policy_event))
    if object_tree["disabled_sites"] or object_tree["trace_file"]:
        logger.info("GetObjectTree: disabled for %s (%s); trace file %s",
                    ", ".join(object_tree["disabled_sites"]) or "no site",
                    OBJECT_TREE_DISABLE_ENV, object_tree["trace_file"] or "off")
        logging.getLogger("mcp_sap_gui.audit").info(
            json.dumps({"event": "object_tree", "ts": started, **object_tree})
        )

    if config.confirmation_floor:
        logger.info("Confirmation floor: %s (plus always-on '%s')",
                    ", ".join(config.confirmation_floor), SAVE_POINT)
    if config.client_approves:
        logger.warning(
            "--client-approves %s: the program that started this server "
            "approves these points. Every yes to their questions counts as "
            "its approval, not a person's (confirmed_by_launch, approved_by "
            "'launch' in the audit log). For a reviewed script only, never "
            "in a chat client's configuration.",
            " ".join(config.client_approves),
        )

    # Apply server-level policy profile (hides tools globally)
    if args.profile != "full":
        allowed_tags = _PROFILES[args.profile]
        all_tags = {"read", "write", "destructive"}
        for tag in all_tags - allowed_tags:
            mcp.disable(tags={tag})
        logger.info("Server profile: %s (enabled tags: %s)",
                     args.profile, ", ".join(sorted(allowed_tags)))

    if config.compact_tools:
        mcp.instructions = compact_instructions(_INSTRUCTIONS)

    if args.code_mode:
        mcp.add_transform(_build_code_mode_transform())
        logger.info("Code mode: tool catalog replaced with meta-tools "
                    "(search/get_schema/tags/execute)")

    # Every setting is in force: the lifespan may start the server.
    _started_by_main = True
    # show_banner=False: FastMCP's banner asks PyPI for a newer FastMCP, which
    # holds the start up for 2 seconds where PyPI cannot be reached.
    if args.transport == "http":
        logger.info("Starting HTTP transport on %s:%d", args.host, args.port)
        if args.host not in ("127.0.0.1", "localhost", "::1") and not args.allowed_host:
            logger.warning(
                "HTTP is bound to %s, but only requests addressed to "
                "localhost or 127.0.0.1 are accepted. Pass --allowed-host "
                "with the name clients use for this machine.", args.host,
            )
        mcp.run(transport="http", host=args.host, port=args.port, show_banner=False,
                **http_guard_kwargs(args.allowed_host, args.allowed_origin))
    else:
        # Named, not left to FastMCP: without a transport mcp.run() takes
        # FASTMCP_TRANSPORT (environment or a .env file in the working
        # directory), and HTTP would start without the checks above.
        mcp.run(transport="stdio", show_banner=False)


if __name__ == "__main__":
    main()
