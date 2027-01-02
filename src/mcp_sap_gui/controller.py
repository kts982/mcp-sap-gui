"""
SAP GUI Controller Base - connection, navigation, and screen info.

This module provides the core controller class with connection management,
transaction execution, and screen information retrieval.
"""

import functools
import inspect
import json
import logging
import os
import re
import time
from datetime import datetime
from functools import lru_cache
from typing import (
    Any,
    Callable,
    Dict,
    FrozenSet,
    Iterable,
    Iterator,
    List,
    Optional,
    Tuple,
)

from .models import (
    FocusNotSetError,
    SAPGUIError,
    SAPGUINotAvailableError,
    SAPGUINotConnectedError,
    SessionInfo,
    VKey,
    WindowCoveredError,
    _is_namespaced_code,
    _split_transaction,
    _strip_tcode_prefix,
)

logger = logging.getLogger(__name__)
# GetObjectTree calls and their failures, on a logger of their own so that
# they can be raised to DEBUG (or silenced) without the rest of the package.
_tree_logger = logging.getLogger("mcp_sap_gui.object_tree")


# The ID patterns take ASCII only: [0-9], never \d, which in Python matches
# every Unicode digit. SAP GUI converts an ID to the PC's ANSI code page
# before it looks the element up, with the Windows "best fit" mapping, so on
# code page 1252 'wnd[0]/tbar[\uff10]/btn[11]', with a full-width zero, is
# the Save button, and 'okcd' in full-width letters is the command field
# (seen on SAP GUI 8.10). A check that reads the ID as written would take
# them for some other element.
_WINDOW_ID_RE = re.compile(r"^wnd\[([0-9]+)\]$")
# DOTALL: the first "wnd[n]" takes the rest of the text, line breaks
# included, and the grammar then refuses such a rest. Without it the search
# went on to every later "wnd[n]" of a text with a line break in it, each
# time to the end: 45 seconds for 400 KB, on the one COM thread.
_NORMALIZED_WND_PATH_RE = re.compile(r"(?:^|/)(wnd\[[0-9]+\].*)$", re.DOTALL)
# The window a short element ID lies in.
_WINDOW_OF_ID_RE = re.compile(r"wnd\[([0-9]+)\](?:/|$)")
# SAP GUI 8.x runs sessions in sapguiserver.exe processes. Each registers a
# process-specific ROT entry "SAPGUISERVER-<hexPID>" (SAP Business Client,
# ABAP in Eclipse, direct sapgui.exe) plus an unsuffixed "SAPGUISERVER" that
# only ever resolves to the first process. SAP Logon registers "SAPGUI".
_SAPGUISERVER_ROT_RE = re.compile(r"^SAPGUISERVER-[0-9A-F]+$", re.IGNORECASE)

_NOT_AVAILABLE_MESSAGE = (
    "Cannot connect to SAP GUI. Ensure SAP Logon Pad, SAP Business Client "
    "or another SAP GUI session is running"
)
_SCRIPTING_DISABLED_NOTE = (
    "SAP GUI Scripting is disabled on this server (profile parameter "
    "sapgui/user_scripting); no session can be read."
)
# RPC_E_DISCONNECTED: the session window/tab was closed under us.
_HRESULT_DISCONNECTED = -2147417848
# RPC_S_SERVER_UNAVAILABLE: the whole GUI server process is gone.
_HRESULT_SERVER_UNAVAILABLE = -2147023174
_DEAD_SESSION_HRESULTS = frozenset({_HRESULT_DISCONNECTED, _HRESULT_SERVER_UNAVAILABLE})
# COM errors that are safe to retry: the callee refused the call before
# running it, so re-running the tool body cannot repeat any work. Values are
# pywintypes.com_error.hresult, i.e. signed 32-bit.
_TRANSIENT_COM_HRESULTS = frozenset({
    -2147418111,  # 0x80010001 RPC_E_CALL_REJECTED: "Call was rejected by callee."
    -2147417846,  # 0x8001010A RPC_E_SERVERCALL_RETRYLATER: "The message filter
                  # indicated that the application is busy."
})

# Top-level window children: user area, menu/status/title bars, toolbars and
# docking containers. The latter (wnd[0]/shellcont, wnd[0]/shellcont[1]) sit
# BESIDE usr and hold the dialog-structure tree of view clusters (SM34, most
# IMG activities) and the SE80 repository tree.
# Below them, a path segment is a type prefix plus the element's screen name,
# and a screen name is not just letters and digits: %#AUTOTEXT001 (unnamed
# elements, e.g. SO23's btn%#AUTOTEXT005), *DY_1000-CLIF (SE24),
# DYNPROLOGIC=>DYNPFIELDS-SELECTED_CHECKS (SLIN), <FILTER>-FIELD_LABEL, and
# + & ' ! ? " ( ) { in other standard screens. So a segment is any visible
# ASCII character but the separators / [ ]; discovery returns the IDs as
# they are. Nothing outside visible ASCII: no control character (SAP GUI
# stops reading an ID at a NUL character, so 'wnd[0]/tbar[0]/okcd\x00x' is
# the command field) and no other script (see _WINDOW_ID_RE).
_ID_NAME_CHAR = r"[!-.0-Z\\^-~]"  # '!' to '~' without / [ ]
_ID_PREFIX_RE = re.compile(r"/?(?:app/)?(?:con\[[0-9]+\]/)?(?:ses\[[0-9]+\]/)?")
_ELEMENT_ID_RE = re.compile(
    r"^wnd\[([0-9]+)\]"
    r"(?:/(?:usr|mbar|sbar|titl|tbar\[[0-9]+\]|shellcont(?:\[[0-9]+\])?)"
    r"(?:/" + _ID_NAME_CHAR + r"+(?:\[[A-Za-z0-9_,]+\])*)*)$"
)

# The callers of GuiSession.GetObjectTree, as named in
# MCP_SAP_GUI_DISABLE_OBJECT_TREE: table control cells (sap_read_table),
# popup windows (sap_get_popup_window and the popup digest of every action
# response), classic list screens (sap_read_list), sap_get_screen_elements,
# the sub-screen IDs in the screen info of every action response, and sap_look.
OBJECT_TREE_SITES = ("table", "popup", "list", "elements", "subscreens", "look")
OBJECT_TREE_DISABLE_ENV = "MCP_SAP_GUI_DISABLE_OBJECT_TREE"
OBJECT_TREE_TRACE_ENV = "MCP_SAP_GUI_TRACE_FILE"
_ALL_SITES_VALUES = frozenset({"1", "true", "yes", "on", "all"})
# GetObjectTree is missing (SAP GUI before 7.70 PL3): the walk is by design.
_DISP_E_UNKNOWNNAME = -2147352570
_DISP_E_MEMBERNOTFOUND = -2147352573
_NOT_SUPPORTED_HRESULTS = frozenset({_DISP_E_UNKNOWNNAME, _DISP_E_MEMBERNOTFOUND})
_DISP_E_EXCEPTION = -2147352567  # 0x80020009

# SAP GUI Scripting API, section 1.4.2 (GuiErrorType).
_GUI_ERR_FIND_BY_ID = 619
# The element types that name themselves in ActiveWindow.GuiFocus or
# SystemFocus after SetFocus(): input fields, checkboxes, radio buttons,
# dropdowns, labels and boxes in both, buttons in GuiFocus only. Seen on SAP
# GUI 8.10 PL1, in SAP GUI for Windows and in Business Client. For these a
# focus that is elsewhere after the call means the call did not take
# (issue #79: Business Client ignores it while another application is the
# active window, and raises no error). Left out on purpose, because their
# focus cannot be judged: a status bar, a tab that is not selected and the
# user area do not name themselves although nothing is wrong, a toolbar, a
# tab strip and a table control pass the focus to a child, the command field
# is hidden in Business Client, and of the shells only one grid and one tree
# were looked at.
_FOCUS_TAKING_TYPES = frozenset({
    "GuiTextField", "GuiCTextField", "GuiCheckBox", "GuiRadioButton",
    "GuiComboBox", "GuiLabel", "GuiBox", "GuiButton",
})
_FOCUS_NOT_SET_HINT = (
    "A key sent now (F2, F4) would act where the cursor is, not on this "
    "element. "
)
# Business Client loses the keyboard focus inside its own thread when the
# user clicks into another application, and ignores a focus call on a field
# from then on. A focus call on the status bar gives the SAP screen that
# focus back; the focus call on the field worked after it in 7 of 7 runs
# (SAP GUI 8.10 PL1, issue #79). In four of them Business Client stayed
# behind, in three it also became the active window, and what decides that
# is not known, so the hint says that it can. One machine and one patch
# level, and a window that may come to the front while the user types: a
# hint for the agent, not a silent retry here.
_FOCUS_NOT_SET_HINT_EMBEDDED = (
    "SAP Business Client does not set the focus on a field while another "
    "application is the active window. Call sap_set_focus on the status bar "
    "(wnd[0]/sbar), then repeat this call; that can bring Business Client "
    "to the front. If the focus is still not set, the user can click into "
    "the SAP screen and leave it in front."
)
_FOCUS_NOT_SET_HINT_OTHER = (
    "Use sap_get_screen_info to check which window is active, then repeat "
    "the call."
)
# The transaction SAP Easy Access reports after logon. In SAP Business
# Client a bare /n sent from there takes the session to S000, and Business
# Client takes that as the end of the tab: "Do you want to exit?" came within
# half a second, Cancel leads to a new logon and the old session stays alive
# behind it. From inside a transaction /n lands on SESSION_MANAGER and does
# no harm. Seen on SAP GUI 8.10 PL1. Not looked at: a start screen that
# reports S000 (SAP Easy Access switched off). S000 is also what a session
# reports that a hotspot opened inside an application, so it is no sign of a
# start screen by itself.
_EASY_ACCESS_TRANSACTION = "SESSION_MANAGER"
# Codes that lead to that screen.
_START_MENU_CODES = frozenset({_EASY_ACCESS_TRANSACTION, "SMEN", "S000"})
_LEAVE_NOT_SENT_NOTE = (
    "/n was not sent: the session is already on the SAP Easy Access start "
    "screen. In SAP Business Client a /n sent there ends the tab (Business "
    "Client asks \"Do you want to exit?\")."
)
_NOT_STARTED_NOTE = (
    "SAP shows the SAP Easy Access start screen and gave no message: {code} did "
    "not start, or ended at once."
)
# Never asked of GetObjectTree. On SAP GUI 8.00 (PL14 and PL16 seen) a call
# that requests Selected fails, and SAP Logon often dies with every session
# in it (issue #22); every other property read fine on the same screens.
# Read Selected over COM, on the checkboxes that have it.
_OBJECT_TREE_UNSAFE_PROPS = frozenset({"Selected"})


@lru_cache(maxsize=8)
def _parse_disabled_sites(value: str) -> FrozenSet[str]:
    value = value.strip().lower()
    if not value:
        return frozenset()
    if value in _ALL_SITES_VALUES:
        return frozenset(OBJECT_TREE_SITES)
    sites = {part.strip() for part in value.split(",") if part.strip()}
    unknown = sorted(sites - set(OBJECT_TREE_SITES))
    if unknown:
        raise ValueError(
            f"{OBJECT_TREE_DISABLE_ENV}: unknown site(s) {', '.join(unknown)}; "
            f"use 'all' or a comma list of {', '.join(OBJECT_TREE_SITES)}"
        )
    return frozenset(sites)


def object_tree_disabled_sites(value: Optional[str] = None) -> FrozenSet[str]:
    """The GetObjectTree call sites turned off by MCP_SAP_GUI_DISABLE_OBJECT_TREE.

    Unset or empty: none. ``all`` (or ``1``/``true``/``yes``/``on``): every
    site. Otherwise a comma list of OBJECT_TREE_SITES, e.g. ``table,popup``.
    A disabled site reads its elements one by one over COM, as on SAP GUI
    before 7.70 PL3. Raises ValueError for an unknown site name; the server
    checks this at start-up and refuses to run.
    """
    if value is None:
        value = os.environ.get(OBJECT_TREE_DISABLE_ENV, "")
    return _parse_disabled_sites(value)


def _hresult(exc: BaseException) -> Optional[int]:
    """The HRESULT of a pywin32 com_error, else None."""
    hresult = getattr(exc, "hresult", None)
    if isinstance(hresult, int):
        return hresult
    args = getattr(exc, "args", ())
    if args and isinstance(args[0], int):
        return args[0]
    return None


def _sap_error_code(exc: BaseException) -> Optional[int]:
    """Return the SAP GUI error code from COM exception info, else None."""
    if _hresult(exc) != _DISP_E_EXCEPTION:
        return None

    excepinfo = getattr(exc, "excepinfo", None)
    args = getattr(exc, "args", ())

    if excepinfo is None and len(args) >= 3:
        excepinfo = args[2]

    if (
        isinstance(excepinfo, tuple)
        and len(excepinfo) == 6
        and type(excepinfo[0]) is int
    ):
        return excepinfo[0]

    return None


def _trace_object_tree(phase: str, site: str, root_id: str, detail: str = "") -> None:
    """Append one line to MCP_SAP_GUI_TRACE_FILE and fsync it.

    The ``start`` line is on disk before the COM call is made. If SAP GUI
    dies inside the call, the last ``start`` with no ``done`` or ``failed``
    after it names the call that was in flight. Timestamps are local time
    with the UTC offset, to line up with the Windows event log.
    """
    path = os.environ.get(OBJECT_TREE_TRACE_ENV, "").strip()
    if not path:
        return
    stamp = datetime.now().astimezone().isoformat(timespec="milliseconds")
    line = f"{stamp} {os.getpid()} {phase} {site} {root_id}"
    if detail:
        line += f" {detail}"
    try:
        with open(path, "a", encoding="utf-8") as handle:
            handle.write(line + "\n")
            handle.flush()
            os.fsync(handle.fileno())
    except OSError as e:
        _tree_logger.debug("Cannot write %s %s: %s", OBJECT_TREE_TRACE_ENV, path, e)


# A sub-screen container: sub<area>:<program>:<dynnr>, ssub inside a tab strip.
# A namespaced program brings its slashes along: subX:/SCWM/SAPLRF_SSCR:0001.
_SUBSCREEN_ID_RE = re.compile(
    r"/s?sub[A-Za-z0-9_]*:((?:/[A-Za-z0-9_]+/)?[A-Za-z0-9_]+):(\d{4})$"
)
# A pushbutton, its name namespaced or not (btn/SCWM/S_RF_SCRELM-MENU1);
# not a button cell of a table control ([column,row]).
_BUTTON_ID_RE = re.compile(r"/btn(?:/[A-Za-z0-9_]+/)?[^/\[]*$")
# Buttons with a text in the main window's user area, by ID: RF menu pages
# differ only in these, and an F-key button changes meaning ("F1 Logoff",
# "F1 Save"). A screen with more (a busy form) leaves them out: discover.
_MAX_SCREEN_BUTTONS = 15


def acts_on(*params: str,
            when: Optional[Callable[[Dict[str, Any]], bool]] = None):
    """Mark a controller method that acts on the screen.

    Before the method runs, every element ID it is given in *params* must
    lie in the window on top (``covered_refusal``); otherwise the method
    returns that refusal and does nothing. A parameter that holds a dict
    names its elements by its keys (``set_batch_fields``). *when* takes the
    method's arguments by name: the check runs only when it returns true
    (``get_tree_node_children`` acts only with ``expand``).

    The marker ``acts_on`` on the method lets a test find every write tool
    whose controller method lacks the check; ``covered_refusal_for`` runs
    the same check without the method (the confirmation gate does, before
    it asks).
    """
    def decorate(method):
        signature = inspect.signature(method)

        @functools.wraps(method)
        def guarded(self, *args, **kwargs):
            try:
                bound = signature.bind(self, *args, **kwargs)
            except TypeError:
                return method(self, *args, **kwargs)  # its own TypeError
            bound.apply_defaults()
            arguments = bound.arguments
            if when is None or when(arguments):
                refusal = self.covered_refusal(*_acts_on_targets(params, arguments))
                if refusal is not None:
                    return refusal
            self._refuse_commit(method.__name__, arguments)
            return method(self, *args, **kwargs)

        guarded.acts_on = params
        guarded.acts_on_when = when
        return guarded
    return decorate


def before_sending(method):
    """Mark a controller method that decides, before anything is sent, whether
    it may be. While it runs, a read that failed because SAP GUI was busy is
    raised (``_not_read``), so that the call is tried again from its start.
    Elsewhere such a read counts as nothing there: after an action, a second
    try would repeat the action."""
    @functools.wraps(method)
    def deciding(self, *args, **kwargs):
        outer, self._deciding = self._deciding, True
        try:
            return method(self, *args, **kwargs)
        finally:
            self._deciding = outer
    return deciding


def may_commit(method):
    """Mark a controller method that can save or post and is not marked
    ``acts_on``: the rule ``"save": "deny"`` is applied before it runs
    (``commits.py``). A method marked ``acts_on`` has that check already."""
    signature = inspect.signature(method)

    @functools.wraps(method)
    def guarded(self, *args, **kwargs):
        self._refuse_commit(method.__name__, signature.bind(self, *args, **kwargs).arguments)
        return method(self, *args, **kwargs)

    guarded.may_commit = True
    return guarded


def _acts_on_targets(params: Iterable[str], arguments: Dict[str, Any]):
    """The targets and the result context of an ``acts_on`` check: the
    values of *params* in *arguments*; a dict names its elements by its
    keys, and the context holds those keys only (the values can be
    passwords)."""
    targets: List[Any] = []
    context: Dict[str, Any] = {}
    for name in params:
        value = arguments.get(name)
        if isinstance(value, dict):
            targets.extend(value)
            context[name] = list(value)
        else:
            targets.append(value)
            context[name] = value
    return targets, context


def _identity_dict(system: Any, client: Any, user: Any) -> Dict[str, str]:
    """System, client and user as the audit log records them; empty ones
    (a logon screen has no user yet) are left out."""
    values = {"system": system, "client": client, "user": user}
    return {key: str(value) for key, value in values.items() if value}


class SAPGUIControllerBase:
    """
    Base controller for SAP GUI Scripting API via COM automation.

    Provides connection management, transaction navigation, and screen
    information retrieval.  Extended by mixins for fields, tables, trees,
    and discovery operations.
    """

    def __init__(self):
        """Initialize the SAP GUI controller."""
        self._win32com = None
        # Scripting engine per ROT entry, reused across discoveries: every
        # GetScriptingEngine call raises the "allow scripting" dialog on each
        # connection whose server sets
        # sapgui/user_scripting_force_notification (SAP GUI Scripting
        # Security Guide), so it is called once per entry, not per tool call.
        self._rot_engines: Dict[str, Any] = {}
        # Scripting engine the bound connection came from (SAP Logon or a
        # SAP GUI server process); session-lookup helpers walk this one.
        self._application = None
        self._connection = None
        self._session = None
        # True when the bound session is one this controller opened.
        self._owns_session = False
        # What disconnect() may close: the connection connect() opened, and
        # every session this controller opened on it (the logon session plus
        # any /o window opened from an owned session). Sessions attached with
        # connect_to_existing_session() are never in this list.
        self._owned_connection = None
        self._owned_sessions: List[Any] = []
        # Session Ids seen on the bound connection at the last look (None =
        # not looked yet), and the new ones found since that no response
        # has reported yet. See _check_sessions().
        self._known_sessions: Optional[set] = None
        self._pending_new_sessions: List[Dict[str, Any]] = []
        # Kept only so that SAP GUI does not build them anew: _sessions_of().
        self._held_sessions: List[Any] = []
        # Read once per bind (_read_session_traits): the server's write gate
        # checks scripting_read_only on the event loop, where COM is off limits.
        self.sap_gui_version = ""
        self.scripting_read_only = False
        # System, client and user of the bound session, for the audit log
        # (also on the event loop). Read per bind and refreshed by
        # get_session_info, since a sap_connect session logs on after binding.
        self.sap_identity: Dict[str, str] = {}
        self._check_dependencies()

    def _check_dependencies(self):
        """Check if required dependencies are available."""
        try:
            import win32com.client
            self._win32com = win32com.client
        except ImportError:
            raise SAPGUINotAvailableError(
                "pywin32 is required but not installed. "
                "Install with: pip install pywin32"
            )

    @property
    def is_connected(self) -> bool:
        """Check if connected to an SAP system."""
        return self._session is not None

    def _ensure_com_initialized(self):
        """Ensure COM is initialized on the current thread (needed for thread pool workers)."""
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass  # Already initialized or not needed

    def _get_saplogon_engine(self):
        """Get the SAP Logon scripting engine (needed for OpenConnection).

        Shares discovery's cache and its check (_get_engine_from_rot): after a
        SAP Logon restart the dead engine is dropped and the new SAP Logon
        looked up, where a kept engine made every sap_connect fail until the
        server restarted.
        """
        self._ensure_com_initialized()
        engine = self._get_engine_from_rot("SAPGUI")
        if engine is None:
            raise SAPGUINotAvailableError(_NOT_AVAILABLE_MESSAGE + ".")
        return engine

    def _get_application(self):
        """Get the scripting engine of the bound session.

        Falls back to the SAP Logon engine when nothing is bound yet.
        """
        if self._application is None:
            self._application = self._get_saplogon_engine()
        return self._application

    def _list_rot_names(self) -> List[str]:
        """Return the display names of all COM Running Object Table entries.

        Other applications register there too: one whose name cannot be read
        is skipped, so it cannot hide the SAP entries.
        """
        import pythoncom

        rot = pythoncom.GetRunningObjectTable()
        bind_ctx = pythoncom.CreateBindCtx(0)
        names = []
        for moniker in rot.EnumRunning():
            try:
                names.append(str(moniker.GetDisplayName(bind_ctx, None)))
            except Exception as e:
                logger.debug("Skipping unreadable ROT entry: %s", e)
        return names

    def _get_engine_from_rot(self, rot_name: str):
        """Resolve a ROT entry to its scripting engine, or None on failure.

        A cached engine is reused while it still answers; one that does not
        (SAP Logon or the GUI server process restarted) is dropped and the
        entry resolved again.
        """
        cached = self._rot_engines.get(rot_name)
        if cached is not None:
            try:
                cached.Children.Count
                return cached
            except Exception as e:
                logger.debug("Cached scripting engine %s is gone: %s", rot_name, e)
                del self._rot_engines[rot_name]
        try:
            gui = self._win32com.GetObject(rot_name)
            # Property, not a method: calling it raises "Member not found".
            engine = gui.GetScriptingEngine
        except Exception as e:
            logger.debug(
                "Skipping scripting engine %s: %s",
                rot_name,
                e,
                exc_info=logger.isEnabledFor(logging.DEBUG),
            )
            return None
        if engine is None:
            logger.debug("ROT entry %s returned no scripting engine", rot_name)
        else:
            self._rot_engines[rot_name] = engine
        return engine

    def _iter_scripting_engines(self) -> Iterator[Tuple[str, str, Any]]:
        """Yield ``(host, rot_name, engine)`` for every reachable SAP GUI.

        Order: SAP Logon (``SAPGUI``) first, then every process-specific
        ``SAPGUISERVER-<hexPID>`` entry sorted by name. The unsuffixed
        ``SAPGUISERVER`` is used only when no suffixed entry exists, since
        it always points at the first GUI server process. Failures on single
        entries are skipped; if the ROT cannot be enumerated, only SAP Logon
        is tried.
        """
        self._ensure_com_initialized()

        engine = self._get_engine_from_rot("SAPGUI")
        if engine is not None:
            yield "saplogon", "SAPGUI", engine

        try:
            names = self._list_rot_names()
        except Exception as e:
            logger.debug(
                "ROT enumeration failed, using SAP Logon only: %s",
                e,
                exc_info=logger.isEnabledFor(logging.DEBUG),
            )
            return

        server_names = sorted({n for n in names if _SAPGUISERVER_ROT_RE.fullmatch(n)})
        if not server_names and "SAPGUISERVER" in names:
            server_names = ["SAPGUISERVER"]
        # A GUI server process that ended leaves its entry; forget its engine.
        for stale in set(self._rot_engines) - set(server_names) - {"SAPGUI"}:
            del self._rot_engines[stale]

        for rot_name in server_names:
            engine = self._get_engine_from_rot(rot_name)
            if engine is not None:
                yield "sapguiserver", rot_name, engine

    def _discover_connections(self) -> List[Tuple[str, str, Any, Any]]:
        """Return ``(host, rot_name, engine, connection)`` across all engines.

        The list position is the global connection index used by
        list_connections() and connect_to_existing_session().

        Raises:
            SAPGUINotAvailableError: If no scripting engine is reachable.
        """
        engines = list(self._iter_scripting_engines())
        if not engines:
            raise SAPGUINotAvailableError(_NOT_AVAILABLE_MESSAGE + ".")

        found: List[Tuple[str, str, Any, Any]] = []
        for host, rot_name, engine in engines:
            try:
                for i in range(engine.Children.Count):
                    found.append((host, rot_name, engine, engine.Children(i)))
            except Exception as e:
                logger.warning(
                    "Could not list connections of %s: %s",
                    rot_name,
                    e,
                    exc_info=logger.isEnabledFor(logging.DEBUG),
                )
        return found

    @staticmethod
    def _is_scripting_disabled(conn) -> bool:
        """Return True when the server disabled scripting for this connection."""
        try:
            value = conn.DisabledByServer
        except Exception:
            return False
        return isinstance(value, (bool, int)) and bool(value)

    def _normalize_window_id(self, window_id: Any) -> str:
        """Normalize SAP window IDs to the short form used by findById()."""
        if not isinstance(window_id, str):
            raise ValueError("SAP window ID must be a string like 'wnd[0]'")
        window_id = window_id.strip()
        match = _NORMALIZED_WND_PATH_RE.search(window_id)
        if match:
            return match.group(1)
        return window_id

    def _normalize_element_id(self, element_id: Any) -> str:
        """Normalize SAP element IDs to the short form used by findById()."""
        if not isinstance(element_id, str):
            raise ValueError("SAP element ID must be a string like 'wnd[0]/usr/...'")
        element_id = element_id.strip()
        match = _NORMALIZED_WND_PATH_RE.search(element_id)
        if match:
            return match.group(1)
        return element_id

    def _validate_window_id(self, window_id: Any) -> str:
        """Validate a user-supplied SAP window ID."""
        normalized = self._normalize_window_id(window_id)
        if not _WINDOW_ID_RE.fullmatch(normalized):
            raise ValueError(
                f"Invalid SAP window ID: {window_id!r}. Expected format like 'wnd[0]'."
            )
        return normalized

    def _validate_element_id(self, element_id: Any) -> str:
        """Validate a user-supplied SAP element/container ID."""
        normalized = self._normalize_element_id(element_id)
        # Before the window only what SAP GUI itself puts there. Any other
        # text would be dropped here and shown to the user in a question.
        before = str(element_id).strip()[:-len(normalized) or None]
        if not (_ELEMENT_ID_RE.fullmatch(normalized)
                and _ID_PREFIX_RE.fullmatch(before)):
            raise ValueError(
                "Invalid SAP element ID: "
                f"{element_id!r}. Expected format like 'wnd[0]/usr/...', "
                "'wnd[0]/mbar/...', 'wnd[0]/sbar', 'wnd[0]/tbar[0]/...', "
                "or 'wnd[0]/shellcont/...' (docking container)."
            )
        return normalized

    def _validate_container_id(self, container_id: Any) -> str:
        """Validate a discovery container: an element ID or a bare window.

        A bare ``wnd[n]`` is accepted here only, so the window's top-level
        children (incl. docking containers) can be listed; every other tool
        keeps the stricter element grammar.
        """
        normalized = self._normalize_element_id(container_id)
        if _WINDOW_ID_RE.fullmatch(normalized):
            return normalized
        return self._validate_element_id(container_id)

    def _find_by_id(self, short_id: str):
        """findById for a validated ID: the element with exactly that ID.

        The Save question, the transaction policy and the popup checks
        decide by the ID a caller wrote, before the element is looked up.
        That holds only while SAP GUI finds the element the ID names. It
        has been seen to find another one (a NUL character ends the ID,
        look-alike characters are mapped to ASCII), and the validation
        refuses those spellings. This is the check behind it, for a
        spelling nobody has seen yet: the element found must report the ID
        that was asked for, or nothing is done with it.
        """
        element = self._session.findById(short_id)
        self._require_id(element, short_id)
        return element

    def _require_id(self, element: Any, short_id: str) -> None:
        """Raise unless *element* reports *short_id* as its own ID.

        An ID that cannot be read, or is no text, counts as another one.
        """
        try:
            found = element.Id
        except Exception as exc:
            # Not the COM error's own text: it can carry paths of the PC.
            raise ValueError(
                f"SAP GUI found an element for {short_id!r} that does not "
                "report its ID, so it cannot be checked that it is the one "
                "asked for. Nothing was done."
            ) from exc
        if isinstance(found, str):
            found = self._normalize_element_id(found)  # the short form
        if not isinstance(found, str) or found != short_id:
            raise ValueError(
                f"SAP GUI resolved the ID {short_id!r} to another element, "
                f"{found!r}. Nothing was done. Use the ID as "
                "sap_get_screen_elements or sap_get_toolbar_buttons returns it."
            )

    def _find_window(self, window_id: Any):
        """Validate and resolve an SAP window by short ID."""
        normalized = self._validate_window_id(window_id)
        return self._find_by_id(normalized)

    def _find_element(self, element_id: Any):
        """Validate and resolve an SAP element by short ID."""
        normalized = self._validate_element_id(element_id)
        return self._find_by_id(normalized)

    def _top_window_id(self) -> str:
        """The window on top: the highest ``wnd[n]`` of the session, or
        ``wnd[0]`` when no popup is open. No tree read.

        A window counts when SAP GUI finds it and it reports that window's
        own ID, as SAP GUI's windows do (a fake that returns one element
        for every ID is no popup). SAP GUI's "not found" (619) means no such
        window; any other COM error (busy, call rejected, session gone) says
        nothing about the popup and is raised: the call is retried or
        refused, never taken for one without a popup.
        """
        top = 0
        for index in range(1, 10):
            window_id = f"wnd[{index}]"
            try:
                found = self._session.findById(window_id).Id
            except Exception as exc:
                if (_hresult(exc) is not None
                        and _sap_error_code(exc) != _GUI_ERR_FIND_BY_ID):
                    raise
                break
            if not (isinstance(found, str)
                    and self._normalize_window_id(found) == window_id):
                break
            top = index
        return f"wnd[{top}]"

    def _window_index(self, element_id: Any) -> Optional[int]:
        """The window number an element ID starts with, or None."""
        try:
            match = _WINDOW_OF_ID_RE.match(self._normalize_element_id(element_id))
        except ValueError:
            return None  # no text: the method refuses the ID itself
        return int(match.group(1)) if match else None

    def covered_refusal(
        self, targets: Iterable[Any], context: Dict[str, Any],
    ) -> Optional[Dict[str, Any]]:
        """The error result when a target lies in a window below the window
        on top, else None. Acts on nothing.

        SAP GUI hands an action on a window below a popup to the popup on
        top, without an error (seen on SAP GUI 8.10): a key or a toolbar
        button runs as the popup's own key, a pushbutton, tab, radio button
        or grid event goes to the popup's program (which may close the
        popup, ignore the event or take it as its answer), a menu entry is
        refused, and a value written into a field there is lost when the
        popup closes. So nothing is done to a window below the one on top.
        A target in the window on top, or in a window that is not there
        (the method reports that), passes.
        """
        indices = [i for i in map(self._window_index, targets) if i is not None]
        if not indices:
            return None
        self._require_session()
        top_id = self._top_window_id()
        top = int(top_id[4:-1])
        lowest = min(indices)
        if lowest >= top:
            return None
        covered = f"wnd[{lowest}]"
        logger.info("Refused an action on %s: %s is on top", covered, top_id)
        result = dict(context)
        result["error"] = (
            f"A popup is open: {top_id} is on top of {covered}. SAP GUI hands "
            f"an action on {covered} to the popup, where it runs with another "
            "meaning, does nothing or is lost. Nothing was done. Read the "
            "popup with sap_get_popup_window and answer it with "
            f"sap_handle_popup, or act on {top_id}."
        )
        result["error_code"] = "window_covered"
        result["window_on_top"] = top_id
        result["screen"] = self.get_screen_info()
        return result

    #: Set while a method marked ``before_sending`` runs.
    _deciding = False

    def _not_read(self, exc: Exception) -> None:
        """For a read that failed with *exc*: raises it again where a save or
        a post could pass unseen because of it (``before_sending``)."""
        if self._deciding and _hresult(exc) in _TRANSIENT_COM_HRESULTS:
            raise exc

    def _refuse_commit(self, method_name: str, arguments: Dict[str, Any]) -> None:
        """Raises where the call looks like a save or a post and a rule
        forbids one (``CommitsMixin``); the base class has no such rule."""

    def covered_refusal_for(
        self, method_name: str, arguments: Dict[str, Any],
    ) -> Optional[Dict[str, Any]]:
        """The refusal the ``acts_on`` method *method_name* would return for
        *arguments* (by parameter name), without running it; None when it
        would run. Acts on nothing."""
        method = getattr(type(self), method_name)
        when = method.acts_on_when
        if when is not None and not when(arguments):
            return None
        return self.covered_refusal(*_acts_on_targets(method.acts_on, arguments))

    def _check_still_on_top(self, element_id: Any) -> None:
        """Raise WindowCoveredError when a popup now lies above the window
        of *element_id*: a step of the call (a scroll, a dropdown with a
        function code) ran the screen's logic, and that opened it."""
        index = self._window_index(element_id)
        if index is None:
            return
        top_id = self._top_window_id()
        if int(top_id[4:-1]) > index:
            raise WindowCoveredError(top_id, f"wnd[{index}]")

    def _object_tree(self, root_id: str, props: List[str], *,
                     site: str) -> Optional[Dict[str, Any]]:
        """An element and all its descendants in ONE call, or None.

        GuiSession.GetObjectTree (SAP GUI 7.70 PL3+) returns the subtree as
        JSON nodes ``{"properties": {...}, "children": [...]}`` holding the
        requested properties, every value a string ("" where the element
        lacks the property). Reading each element over COM instead costs one
        round trip per property: 4.7 s against 0.2 s for a 1,139-cell list.
        None on an older SAP GUI or any failure, so callers walk instead.

        *props* must not include Selected (_OBJECT_TREE_UNSAFE_PROPS).
        *site* names the caller (one of OBJECT_TREE_SITES). A site listed in
        MCP_SAP_GUI_DISABLE_OBJECT_TREE returns None without making the call,
        and MCP_SAP_GUI_TRACE_FILE records each call before it is made.
        """
        if site not in OBJECT_TREE_SITES:
            raise ValueError(f"unknown GetObjectTree site {site!r}")
        unsafe = _OBJECT_TREE_UNSAFE_PROPS.intersection(props)
        if unsafe:
            raise ValueError(
                f"GetObjectTree must not read {', '.join(sorted(unsafe))}: "
                "it crashes SAP GUI 8.00 (issue #22)"
            )
        if site in object_tree_disabled_sites():
            return None
        _tree_logger.debug("GetObjectTree start site=%s root=%s props=%d",
                           site, root_id, len(props))
        _trace_object_tree("start", site, root_id, f"props={len(props)}")
        started = time.perf_counter()
        try:
            raw = self._session.GetObjectTree(root_id, props)
            ms = (time.perf_counter() - started) * 1000
            size = len(raw) if isinstance(raw, str) else -1
            _trace_object_tree("done", site, root_id, f"ms={ms:.0f} bytes={size}")
            _tree_logger.debug("GetObjectTree done site=%s root=%s ms=%.0f bytes=%d",
                               site, root_id, ms, size)
            if not isinstance(raw, str):
                return None
            nodes = json.loads(raw).get("children") or []
            return nodes[0] if nodes else None
        except Exception as e:
            ms = (time.perf_counter() - started) * 1000
            hresult = _hresult(e)
            _trace_object_tree("failed", site, root_id,
                               f"ms={ms:.0f} error={type(e).__name__} hresult={hresult}")
            if isinstance(e, AttributeError) or hresult in _NOT_SUPPORTED_HRESULTS:
                _tree_logger.debug("GetObjectTree(%s) not available: %s", root_id, e)
            else:
                _tree_logger.warning(
                    "GetObjectTree failed site=%s root=%s props=%d hresult=%s "
                    "error=%s: %s; reading element by element instead",
                    site, root_id, len(props), hresult, type(e).__name__, e,
                )
            return None

    # The elements whose Selected state the read tools report.
    _SELECTABLE_TYPES = ("GuiRadioButton", "GuiCheckBox")

    def _selected(self, element_id: str = "", element=None) -> Optional[bool]:
        """Selected of one radio button or checkbox over COM, or None.

        GetObjectTree must not be asked for it (_OBJECT_TREE_UNSAFE_PROPS),
        so a tree read looks the element up by *element_id*; a walk passes
        the *element* it holds. None when it cannot be read.
        """
        try:
            if element is None:
                element = self._session.findById(self._normalize_element_id(element_id))
            return bool(element.Selected)
        except Exception:
            return None

    def _is_sensitive_field_id(self, field_id: str) -> bool:
        """Return True when a field ID likely refers to a secret input."""
        normalized = (field_id or "").upper()
        return any(token in normalized for token in ("PWD", "BCODE", "PASSWORD"))

    def _mask_field_value(self, field_id: str, value: Any) -> str:
        """Mask sensitive field values before logging them."""
        if self._is_sensitive_field_id(field_id):
            return "***"
        return str(value)

    def _sanitize_error_message(self, exc: Exception, fallback: str) -> str:
        """Return a client-safe error message without raw COM details."""
        if _sap_error_code(exc) == _GUI_ERR_FIND_BY_ID:
            return f"{fallback}: no element with this ID on the current screen"

        message = str(exc).strip()
        if isinstance(exc, SAPGUINotAvailableError):
            return _NOT_AVAILABLE_MESSAGE + " and SAP GUI Scripting is enabled."
        if isinstance(exc, (SAPGUINotConnectedError, SAPGUIError, ValueError)):
            return message or fallback
        if message:
            lower = message.lower()
            blocked_tokens = (
                "host=",
                "server=",
                "path=",
                "traceback",
                "clsid",
                "progid",
                "c:\\",
                "\\",
                "/app/",
                "/con[",
                "/ses[",
                ".dll",
                ".exe",
                "0x",
            )
            if not any(token in lower for token in blocked_tokens):
                if re.fullmatch(r"[A-Za-z0-9 _.,'()/-]{1,120}", message):
                    return message
        return fallback

    def _error_result(
        self, context: Dict[str, Any], exc: Exception, fallback: str,
        *, include_hint: bool = True,
    ) -> Dict[str, Any]:
        """Log full error details server-side and return a safe client payload."""
        logger.warning(
            "%s: %s",
            fallback,
            exc,
            exc_info=logger.isEnabledFor(logging.DEBUG),
        )
        result = dict(context)
        result["error"] = self._sanitize_error_message(exc, fallback)

        if _sap_error_code(exc) == _GUI_ERR_FIND_BY_ID:
            result["error_code"] = "element_not_found"
            if include_hint:
                result["hint"] = (
                    "Use sap_look to see which window is on top and to "
                    "rediscover element IDs. "
                    "Do not retry the same ID."
                )
        elif isinstance(exc, WindowCoveredError):
            result["error_code"] = "window_covered"
            result["window_on_top"] = exc.window_on_top
        elif isinstance(exc, FocusNotSetError):
            result["error_code"] = "focus_not_set"
            result["focus"] = exc.focus
            if include_hint:
                result["hint"] = _FOCUS_NOT_SET_HINT + (
                    _FOCUS_NOT_SET_HINT_EMBEDDED if self._in_gui_server()
                    else _FOCUS_NOT_SET_HINT_OTHER
                )

        return result

    def _in_gui_server(self) -> bool:
        """True when the bound session runs in a GUI server process.

        That is a session embedded in another program, SAP Business Client
        above all (``host: "sapguiserver"`` in list_connections()), not one
        SAP Logon started. False when it cannot be told.
        """
        application = self._application
        if application is None:
            return False
        return any(
            engine is application and rot_name != "SAPGUI"
            for rot_name, engine in self._rot_engines.items()
        )

    def _on_embedded_start_screen(self) -> bool:
        """True when a bare /n would end the tab the session runs in.

        That is a session in a GUI server process (SAP Business Client) that
        is on SAP Easy Access as the logon left it. False for a session of
        SAP Logon, inside a transaction, and when it cannot be told.
        """
        if not self._in_gui_server():
            return False
        try:
            transaction = self._session.Info.Transaction
        except Exception:
            return False
        return transaction == _EASY_ACCESS_TRANSACTION

    def _focus_after_set(self, element) -> Tuple[Optional[bool], Optional[str]]:
        """Whether SetFocus() on *element* took, and where the focus is.

        SetFocus() can return without an error and leave the focus where it
        was, so the active window is asked: GuiFocus is the element with the
        focus on the frontend, SystemFocus the one the SAP system sees.

        Returns ``(taken, focus)``. *taken* is True when either property
        names the element or a child of it (a table control passes the focus
        to a cell, a toolbar to a button), False when neither does and the
        element is of a type that names itself (_FOCUS_TAKING_TYPES), and
        None when it cannot be told: another type, or nothing was readable.
        *focus* is the short ID of the element that has the focus, and None
        when that is the element itself or no element has it.
        """
        try:
            element_id = element.Id
            element_type = element.Type
        except Exception:
            return None, None
        if not isinstance(element_id, str) or not element_id:
            return None, None

        try:
            window = self._session.ActiveWindow
        except Exception:
            return None, None
        focused: List[str] = []
        readable = False
        for name in ("GuiFocus", "SystemFocus"):
            try:
                holder = getattr(window, name)
                holder_id = None if holder is None else holder.Id
            except Exception:
                continue
            if holder_id is None:
                readable = True
            elif isinstance(holder_id, str):
                readable = True
                focused.append(holder_id)
        if not readable:
            return None, None

        if element_id in focused:
            return True, None
        inside = next((i for i in focused if i.startswith(element_id + "/")), None)
        if inside:
            return True, self._normalize_element_id(inside)
        where = self._normalize_element_id(focused[0]) if focused else None
        if isinstance(element_type, str) and element_type in _FOCUS_TAKING_TYPES:
            return False, where
        return None, where

    def _require_focus(self, element, not_done: str = "") -> Optional[str]:
        """Raise FocusNotSetError when SetFocus() on *element* did not take.

        Returns the short ID of the element that has the focus when that is
        not *element* itself (a child of it, or an element whose focus cannot
        be judged), else None.
        """
        taken, focus = self._focus_after_set(element)
        if taken is False:
            raise FocusNotSetError(focus, not_done)
        return focus

    def _require_session(self):
        """Ensure we have an active session that is not busy."""
        if not self.is_connected:
            raise SAPGUINotConnectedError(
                "Not connected to SAP. Call connect() first."
            )
        try:
            if self._session.Busy:
                raise SAPGUIError(
                    "SAP session is busy processing a previous request. "
                    "Wait for it to complete before sending another command."
                )
        except AttributeError:
            # Busy unavailable: either an older GUI version, or the session
            # window/tab was closed (dynamic dispatch then loses type info
            # and Busy raises AttributeError). Probe liveness via Id.
            self._check_session_alive()

    def _check_session_alive(self) -> None:
        """Raise SAPGUINotConnectedError if the bound session was closed.

        Only the "disconnected" and "server unavailable" HRESULTs count as a
        dead session (pywintypes.com_error carries them as ``hresult``); any
        other failure keeps the binding so a transient error never forces a
        reconnect.
        """
        try:
            self._session.Id
        except Exception as e:
            if getattr(e, "hresult", None) not in _DEAD_SESSION_HRESULTS:
                return  # Id also unavailable, but not a dead session
            logger.info("Bound SAP session was closed: %s", e)
            self._session = None
            self._connection = None
            self._forget_sessions()
            raise SAPGUINotConnectedError(
                "SAP session was closed (window or tab closed). "
                "Reconnect with sap_connect_existing."
            )

    # =========================================================================
    # Connection Management
    # =========================================================================

    def connect(self, system_description: str,
                client: str = None,
                user: str = None,
                password: str = None,
                language: str = None,
                check: Optional[Callable[[Any, Any], Optional[str]]] = None,
                ) -> SessionInfo:
        """
        Connect to an SAP system.

        Opens a connection exactly like double-clicking in SAP Logon Pad.
        Optionally fills login credentials.

        Args:
            system_description: Exact system name as shown in SAP Logon
            client: SAP client number (optional)
            user: SAP username (optional)
            password: SAP password (optional)
            language: Login language (optional, e.g., "EN")
            check: Called with system ID and client; a text it returns is a
                refusal. It is called before anything is typed, with the
                system the new session reports and the client the logon
                leads to (the one given here, else the one in the client
                field, else None; a session that is logged on already gives
                its own), and again after the logon with what the session
                then reports (its client, else the one the logon led to).
                A system that cannot be read is passed as None. On a
                refusal the connection opened here is closed and the text
                raised.

        Returns:
            SessionInfo with connection details

        Raises:
            SAPGUIError: If connection fails
        """
        try:
            # OpenConnection only exists on the SAP Logon engine.
            app = self._get_saplogon_engine()

            logger.info("Opening connection to: %s", system_description)
            self._connection = app.OpenConnection(system_description, True)
            self._application = app
            self._owns_session = True

            if self._connection is None:
                raise SAPGUIError(f"Failed to open connection to '{system_description}'")

            self._session = self._connection.Children(0)
            self._forget_sessions()

            if self._session is None:
                raise SAPGUIError("No session available on the connection")
            self._owned_connection = self._connection
            self._owned_sessions = [self._session]

            # Before the password is typed: the system is the one the logon
            # screen reports, the client the one the logon leads to. The
            # session's own client is no guide there (it reports 000), unless
            # it is logged on already (single sign-on): then it is its own.
            logon_client = None
            on_logon_screen = False
            if check is not None:
                try:
                    info = self._session.Info
                    system, own_user, own = (info.SystemName, info.User,
                                             info.Client)
                except Exception:  # noqa: BLE001 - not readable: no system
                    system, own_user, own = None, "", None
                on_logon_screen = not (own_user and own)
                logon_client = (str(own) if own_user and own
                                else self._logon_client(client))
                self._refuse_logon(check(system, logon_client))

            # Fill login credentials if provided
            if client:
                self._safe_set_field("wnd[0]/usr/txtRSYST-MANDT", str(client))
                if on_logon_screen:
                    # The check went by the client given here. The logon
                    # leads to the client the field shows: a field that did
                    # not take it (display only, no such field, a write that
                    # was ignored) would send the password to a client that
                    # was not checked.
                    shown = self._logon_client(None)
                    if shown != str(client):
                        self._refuse_logon(
                            "The logon screen did not take the client "
                            f"{client}: its client field "
                            + (f"shows {shown}" if shown
                               else "is empty or cannot be read")
                            + ". The rules per SAP system were checked for "
                            f"client {client}, so no user name and no "
                            "password were typed. The server closes the SAP "
                            "window it opened for this."
                        )
            if user:
                self._safe_set_field("wnd[0]/usr/txtRSYST-BNAME", user)
            if password:
                self._safe_set_field("wnd[0]/usr/pwdRSYST-BCODE", password)
            if language:
                self._safe_set_field("wnd[0]/usr/txtRSYST-LANGU", language)

            # Press Enter to login if credentials were provided
            has_credentials = password is not None
            if has_credentials:
                self.send_vkey(VKey.ENTER)
            # After the logon, by what the session reports now. A logon held
            # up by a popup (several logons, a new password) reports no
            # client yet: it leads to the client it was made in.
            if check is not None:
                try:
                    system, own = self.session_system()
                except Exception:  # noqa: BLE001 - not readable: no system
                    system, own = None, None
                self._refuse_logon(check(system, own or logon_client))

            logger.info("Connected successfully to %s as %s",
                         system_description, user or "(existing credentials)")
            self._read_session_traits()
            return self.get_session_info()

        except SAPGUIError:
            raise
        except Exception as e:
            logger.warning(
                "Connection failed for '%s': %s",
                system_description,
                e,
                exc_info=logger.isEnabledFor(logging.DEBUG),
            )
            raise SAPGUIError(
                "Connection failed. Verify the SAP Logon entry and login screen state."
            )

    def _logon_client(self, client: Optional[str]) -> Optional[str]:
        """The client a logon from this logon screen leads to: *client* when
        one is about to be typed, else the client field's text, else None
        (an empty field: the system's default client, unknown here)."""
        if client:
            return str(client)
        try:
            shown = self._session.findById("wnd[0]/usr/txtRSYST-MANDT").Text
        except Exception:  # noqa: BLE001 - no field: no client known
            return None
        shown = str(shown or "").strip()
        return shown or None

    def _refuse_logon(self, refusal: Optional[str]) -> None:
        """Close the connection connect() opened and raise *refusal*, if
        there is one."""
        if refusal is None:
            return
        try:
            closed = self.disconnect()
        except Exception:  # noqa: BLE001 - the refusal is what counts
            logger.warning("Closing the refused connection failed",
                           exc_info=True)
            closed = []
        if not closed:
            refusal += (" Closing that window failed: it may still be open; "
                        "the user can close it in SAP GUI.")
        raise SAPGUIError(refusal)

    def connect_to_existing_session(self, connection_index: int = 0,
                                     session_index: int = 0) -> SessionInfo:
        """
        Connect to an already open SAP session.

        Args:
            connection_index: Index of the connection (0 = first)
            session_index: Index of the session within the connection (0 = first)

        Returns:
            SessionInfo with session details
        """
        try:
            found = self._discover_connections()

            if not found:
                raise SAPGUIError("No SAP connections found")

            if connection_index < 0 or connection_index >= len(found):
                summary = "; ".join(
                    f"{i}: {self._connection_label(conn, host)}"
                    for i, (host, _rot, _engine, conn) in enumerate(found)
                )
                raise SAPGUIError(
                    f"Connection index {connection_index} out of range. "
                    f"Found {len(found)} connection(s): {summary}"
                )

            _host, rot_name, engine, connection = found[connection_index]

            if self._is_scripting_disabled(connection):
                raise SAPGUIError(
                    f"Connection {connection_index}: SAP GUI Scripting is disabled "
                    "on this server (profile parameter sapgui/user_scripting). "
                    "No session can be attached."
                )

            children = connection.Children  # once: see _sessions_of
            session_count = children.Count
            if session_count == 0:
                raise SAPGUIError(
                    f"Connection {connection_index} has no open sessions."
                )
            if session_index < 0 or session_index >= session_count:
                raise SAPGUIError(
                    f"Session index {session_index} out of range. "
                    f"Available: 0-{session_count - 1}"
                )

            self._connection = connection
            self._application = engine
            self._session = children(session_index)
            self._forget_sessions()
            self._owns_session = False
            self._owned_connection = None
            self._owned_sessions = []

            logger.info(
                "Connected to existing session %s/%s via %s",
                connection_index, session_index, rot_name,
            )
            self._read_session_traits()
            return self.get_session_info()

        except SAPGUIError:
            raise
        except Exception as e:
            logger.warning(
                "Failed to connect to existing session %s/%s: %s",
                connection_index,
                session_index,
                e,
                exc_info=logger.isEnabledFor(logging.DEBUG),
            )
            raise SAPGUIError("Failed to connect to the requested SAP session.")

    def disconnect(self, close_owned: bool = True) -> List[str]:
        """Detach from the current SAP session.

        With ``close_owned`` (the default), the sessions this controller
        opened are closed: the one connect() logged on in and any /o window
        opened from it. A session attached via connect_to_existing_session()
        is never closed, and neither is a session this controller did not
        open. With ``close_owned=False`` nothing is closed at all.

        Returns the Ids of the sessions that were closed.
        """
        closed: List[str] = []
        if close_owned and self._owned_connection is not None:
            # Newest first, so the logon session (whose close also ends the
            # connection) goes last.
            for session in reversed(self._owned_sessions):
                try:
                    # A session the user already closed raises here; its Id
                    # may since belong to a new session, so it is skipped.
                    session_id = session.Id
                except Exception:
                    continue
                try:
                    self._owned_connection.CloseSession(session_id)
                    closed.append(session_id)
                except Exception:
                    pass
        elif self._owned_sessions:
            logger.info("Detached; %d session(s) this server opened left open",
                        len(self._owned_sessions))
        self._session = None
        self._connection = None
        self._application = None
        self._owns_session = False
        self._owned_connection = None
        self._owned_sessions = []
        self._held_sessions = []
        self._forget_sessions()
        self.sap_gui_version = ""
        self.scripting_read_only = False
        self.sap_identity = {}
        logger.info("Disconnected")
        return closed

    @staticmethod
    def _engine_version(engine: Any) -> str:
        """The SAP GUI release of an engine, such as "8.10 PL1"; "" when it
        cannot be read."""
        try:
            major = int(engine.MajorVersion)
            patch = int(engine.Patchlevel)
        except Exception as e:
            logger.debug("SAP GUI version not readable: %s", e)
            return ""
        release = (f"{major // 1000}.{major % 1000 // 10:02d}"
                   if major >= 1000 else str(major))
        return f"{release} PL{patch}"

    def _read_session_traits(self) -> None:
        """Cache the SAP GUI release and the server's scripting mode.

        Both are fixed for a bound session (a /o rebind stays on the same
        server and engine). MajorVersion is a number: 8100 for 8.10, 7700
        for 7.70.
        """
        self.sap_gui_version = self._engine_version(self._application)
        try:
            self.scripting_read_only = bool(
                self._session.Info.ScriptingModeReadOnly
            )
        except Exception as e:
            logger.debug("Scripting mode not readable: %s", e)
            self.scripting_read_only = False
        try:
            info = self._session.Info
            self.sap_identity = _identity_dict(info.SystemName, info.Client, info.User)
        except Exception as e:
            logger.debug("Session identity not readable: %s", e)
            self.sap_identity = {}

    # How long a /o command may take to show its new session.
    _NEW_SESSION_WAIT_S = 2.0
    _NEW_SESSION_POLL_S = 0.1

    def _sessions_of(self, connection) -> List[Any]:
        """The sessions open on *connection*; a reference to each is kept.

        Each access to ``connection.Children`` costs 62.5 ms for every open
        session nobody holds a reference to (SAP GUI 8.10): with four windows
        open, a loop over ``Children(index)`` that holds only the bound one
        took 0.94 s, and it runs for every response that reads the screen.
        So the collection is read once, and the sessions stay referenced
        until the next call. A session that opens later is in the next
        collection all the same, and one that is closed is not.
        """
        children = connection.Children
        sessions = [children(index) for index in range(children.Count)]
        self._held_sessions = sessions
        return sessions

    def _session_ids(self, connection) -> set:
        """Ids of the sessions currently open on *connection*."""
        ids = (getattr(session, "Id", None) for session in self._sessions_of(connection))
        return {session_id for session_id in ids if session_id}

    def _rebind_after_new_session(self, sessions_before: set) -> bool:
        """Bind to the session a /o command just opened on the bound connection.

        Only a session that was not on this connection before the command
        counts. GuiApplication.ActiveSession is not used: it can be a session
        on another connection, such as the window the user is working in.
        The last child is not used either: a new session takes the lowest
        free ses[n], so the last index can be an existing session.

        The new session is owned only if the session it was opened from was
        owned. Returns True when the binding moved; otherwise it is unchanged.
        """
        connection = self._connection
        if connection is None:
            return False
        deadline = time.monotonic() + self._NEW_SESSION_WAIT_S
        while True:
            try:
                for session in self._sessions_of(connection):
                    session_id = getattr(session, "Id", None)
                    if session_id and session_id not in sessions_before:
                        if self._owns_session:
                            self._owned_sessions.append(session)
                        self._session = session
                        self._forget_sessions()
                        return True
            except Exception:
                pass
            if time.monotonic() >= deadline:
                logger.info("No new session appeared after /o; binding unchanged")
                return False
            time.sleep(self._NEW_SESSION_POLL_S)

    # How long a session that just appeared may take to answer for its screen.
    _NEW_SESSION_READY_S = 0.5

    _NEW_SESSIONS_NOTE = (
        "Another SAP session opened on this connection (new_sessions): by "
        "an action of yours, or by the user. You are still in the session "
        "you were in and nothing was bound. Do not repeat the action. Tell "
        "the user; attach to that session only if they ask for it."
    )

    def _forget_sessions(self) -> None:
        """The binding moved: start the list of known sessions afresh."""
        self._known_sessions = None
        self._pending_new_sessions = []

    def _check_sessions(self) -> None:
        """Note sessions that appeared on the bound connection since the last look.

        An action can open a session of its own accord: a hotspot that shows
        a document in a new window, a "Navigate to..." function, the System
        menu's New GUI Window. The bound session's screen then looks as
        before. What is found waits in _pending_new_sessions until a
        response reports it (get_screen_info). The binding never moves here:
        only /o and the connect tools bind.

        Nothing waits for such a session. It shows after the action's call
        has returned (0.5 to 0.7 s on a local system, 3 to 5 s on a remote
        one), and the session the action ran in gives no sign meanwhile
        (Busy stays False). "The screen did not change" is no sign either:
        a sort, a page down or an RF step changes only what is inside the
        screen. So the report comes with whichever response reads the
        screen once the session is there.
        """
        connection = getattr(self, "_connection", None)
        if connection is None:
            return
        try:
            current = {sid for sid in self._session_ids(connection)
                       if isinstance(sid, str)}
        except Exception:
            return
        known = getattr(self, "_known_sessions", None)
        new_ids = current - known if known is not None else set()
        if new_ids:
            try:
                described = self._describe_new_sessions(connection, new_ids)
            except Exception as e:
                # A session that is still starting can refuse to answer (seen
                # live: "data ... not yet available" on its Id). Leave the
                # known Ids as they are, so the next look finds it again.
                logger.debug("New session(s) %s not readable yet: %s",
                             sorted(new_ids), e)
                return
            pending = getattr(self, "_pending_new_sessions", None)
            if pending is None:
                pending = self._pending_new_sessions = []
            pending.extend(described)
        self._known_sessions = current

    def _describe_new_sessions(self, connection, new_ids: set) -> List[Dict[str, Any]]:
        """Id, transaction and title of each new session.

        No index to attach with: the report is information, not an
        invitation. It cannot tell whose session this is (the user may have
        opened it), and a position among the connection's sessions goes
        stale as soon as another one closes. An agent that is asked to work
        there gets current indexes from sap_list_connections.
        """
        found = []
        for session in self._sessions_of(connection):
            session_id = getattr(session, "Id", None)
            if session_id not in new_ids:
                continue
            entry: Dict[str, Any] = {"session_id": session_id}
            entry.update(self._new_session_screen(session))
            found.append(entry)
        return found

    def _new_session_screen(self, session) -> Dict[str, Any]:
        """Transaction and title of a session that may still be starting."""
        deadline = time.monotonic() + self._NEW_SESSION_READY_S
        while True:
            try:
                transaction = str(session.Info.Transaction or "")
                title = str(session.findById("wnd[0]").Text or "")
                if transaction or title:
                    return {"transaction": transaction, "title": title}
            except Exception:
                pass
            if time.monotonic() >= deadline:
                return {}
            time.sleep(self._NEW_SESSION_POLL_S)

    def _take_new_sessions(self) -> List[Dict[str, Any]]:
        """The new sessions no response has reported yet, still open ones only."""
        self._check_sessions()
        pending = getattr(self, "_pending_new_sessions", None)
        if not pending:
            return []
        self._pending_new_sessions = []
        known = getattr(self, "_known_sessions", None) or set()
        return [entry for entry in pending if entry.get("session_id") in known]

    def session_system(self) -> Tuple[Any, Any]:
        """System ID and client as the bound session reports them now; the
        client is None for a session that is not logged on.

        Read over COM at each call and not taken from what was read at
        attach: the rules per SAP system are looked up by this, and what a
        binding points to can change between two calls. The values come back
        as SAP gives them. The caller decides what to do with values that are
        not a system ID and a client.

        A session on the logon screen reports a client as well, and it is
        not the client the logon leads to. Seen on SAP GUI 8.10: it reported
        000 while the client field showed another number, and it did not
        follow what was typed into that field. Such a session reports no
        user. So without a user there is no client here: a rule is never
        looked up by a client the session is not in, and a command typed on
        the logon screen is never checked against the wrong entry.

        What was read becomes the identity the audit log records as well, so
        that the line of a call names the system its check went by.
        """
        self._require_session()
        info = self._session.Info
        system, client, user = info.SystemName, info.Client, info.User
        self.sap_identity = _identity_dict(system, client, user)
        return system, (client if user else None)

    def get_session_info(self) -> SessionInfo:
        """Get information about the current session."""
        self._require_session()

        info = self._session.Info
        system, client, user = info.SystemName, info.Client, info.User
        self.sap_identity = _identity_dict(system, client, user)
        return SessionInfo(
            system_name=system,
            system_number=str(info.SystemNumber),
            client=client,
            user=user,
            language=info.Language,
            transaction=info.Transaction,
            program=info.Program,
            screen_number=info.ScreenNumber,
            session_number=info.SessionNumber,
            sap_gui_version=self.sap_gui_version,
            scripting_read_only=self.scripting_read_only,
        )

    def _connection_label(self, conn, host: str) -> str:
        """Short human label for a connection, used in error messages."""
        description = ""
        try:
            description = str(conn.Description or "")
        except Exception:
            pass
        if not description:
            try:
                description = str(conn.Children(0).Info.SystemName or "")
            except Exception:
                description = ""
        return f"{description or '(no description)'} [{host}]"

    def list_connections(self) -> List[Dict[str, Any]]:
        """List open SAP connections and sessions across all SAP GUI engines.

        Covers SAP Logon as well as SAP GUI server processes (SAP Business
        Client, embedded SAP GUI). ``index`` is the global connection index
        accepted by connect_to_existing_session().
        """
        connections = []
        for i, (host, rot_name, _engine, conn) in enumerate(
            self._discover_connections()
        ):
            sessions = []

            conn_desc = ""
            try:
                conn_desc = str(conn.Description or "")
            except Exception:
                conn_desc = ""

            scripting_disabled = self._is_scripting_disabled(conn)

            try:
                children = conn.Children  # once: see _sessions_of
                session_count = children.Count
            except Exception:
                session_count = 0

            for j in range(session_count):
                try:
                    sess = children(j)
                    info = sess.Info
                    entry_s: Dict[str, Any] = {
                        "index": j,
                        "id": sess.Id,
                        "user": info.User,
                        "transaction": info.Transaction,
                        "system": info.SystemName,
                        "client": info.Client,
                    }
                    # The number SAP shows in the title, "DEV(2)", and the
                    # window title: together they tell several sessions on
                    # one system apart.
                    try:
                        entry_s["session_number"] = int(info.SessionNumber)
                    except Exception:
                        pass
                    try:
                        entry_s["title"] = str(sess.findById("wnd[0]").Text)
                    except Exception:
                        pass
                    sessions.append(entry_s)
                except Exception as e:
                    sessions.append(
                        self._error_result(
                            {"index": j},
                            e,
                            "Could not inspect SAP session",
                        )
                    )

            if not conn_desc:
                # Business Client connections have an empty Description.
                first = next((x for x in sessions if x.get("system")), None)
                if first:
                    conn_desc = str(first["system"])
                    if first.get("client"):
                        conn_desc += f" ({first['client']})"

            entry: Dict[str, Any] = {
                "index": i,
                "id": getattr(conn, 'Id', f"conn_{i}"),
                "description": conn_desc,
                "session_count": session_count,
                "sessions": sessions,
                "host": host,
                "rot_entry": rot_name,
                "scripting_disabled": scripting_disabled,
            }
            if scripting_disabled:
                entry["note"] = _SCRIPTING_DISABLED_NOTE
            connections.append(entry)

        return connections

    def survey(self) -> Dict[str, List[Dict[str, Any]]]:
        """What ``--doctor`` reports: every SAP GUI that answers, and for
        each connection whether its sessions can be used.

        Found the way every other call finds them (``_discover_connections``).
        It binds nothing. A session that cannot be read has an empty system.

        Raises:
            SAPGUINotAvailableError: If no scripting engine is reachable.
        """
        found = self._discover_connections()
        engines = [{"host": host, "version": self._engine_version(engine)}
                   for host, _name, engine in self._iter_scripting_engines()]
        connections = []
        for _host, _name, _engine, conn in found:
            try:
                name = str(conn.Description or "")
            except Exception:
                name = ""
            sessions = []
            disabled = self._is_scripting_disabled(conn)
            try:
                children = None if disabled else conn.Children  # once: see _sessions_of
                count = 0 if disabled else int(children.Count)
            except Exception:
                count = 0
            for i in range(count):
                session: Dict[str, Any] = {
                    "system": "", "client": "", "logged_on": False,
                    "read_only": False}
                try:
                    info = children(i).Info
                    session.update(system=str(info.SystemName or ""),
                                   client=str(info.Client or ""),
                                   logged_on=bool(info.User))
                    session["read_only"] = bool(info.ScriptingModeReadOnly)
                except Exception as e:
                    logger.debug("Session not readable in full: %s", e)
                sessions.append(session)
            connections.append({"name": name, "scripting_disabled": disabled,
                                "sessions": sessions})
        return {"engines": engines, "connections": connections}

    def saplogon_answers(self) -> bool:
        """Whether SAP Logon can be reached at all, with or without scripting."""
        self._ensure_com_initialized()
        try:
            return self._win32com.GetObject("SAPGUI") is not None
        except Exception as e:
            logger.debug("SAP Logon not reachable: %s", e)
            return False

    # =========================================================================
    # Transaction & Navigation
    # =========================================================================

    @may_commit
    def execute_transaction(self, tcode: str) -> Dict[str, Any]:
        """
        Execute a transaction code.

        Reads the text once (models._split_transaction) and sends SAP the
        code it found: with Session.StartTransaction(), or through the
        command field with one prefix in front of it for /o (new session),
        /* (skip the first screen) and when StartTransaction fails.

        Args:
            tcode: Transaction code (e.g. "MM03", "/SCWM/MON"), with or
                   without a command prefix (/n, /o, /*)

        Returns:
            Dict with transaction and screen info
        """
        self._require_session()
        try:
            tcode = tcode.strip()
            logger.info("Executing transaction: %s", tcode)

            # One reading of the text, the same one the transaction policy
            # checks (_split_transaction): what is sent below is this prefix
            # and this code, never the text as it came. A code in a namespace
            # that starts with N or O (/OPT/VIM_WP) has no prefix.
            prefix, code = _split_transaction(tcode)
            if not prefix and not code:
                prefix = "/n"  # nothing named: leave the transaction, as before
            kind = prefix.upper()

            # /o and /* must go through the command field: StartTransaction
            # takes a code and nothing else.
            opens_new_session = kind == "/O"
            sessions_before = None
            if opens_new_session and self._connection is not None:
                try:
                    sessions_before = self._session_ids(self._connection)
                except Exception:
                    sessions_before = None
            new_session_bound = False

            # A bare /n leaves the current transaction; StartTransaction("")
            # has nothing to start, so it goes through the command field too.
            leaves_transaction = kind == "/N" and not code

            # In Business Client a /n on the start screen ends the tab
            # (_EASY_ACCESS_TRANSACTION). There is no transaction to leave
            # there, so nothing is sent and the result says so.
            if leaves_transaction and self._on_embedded_start_screen():
                logger.info("Bare /n not sent: the embedded session is on its start screen")
                return {
                    "transaction": code,
                    "screen": self.get_screen_info(),
                    "note": _LEAVE_NOT_SENT_NOTE,
                }

            if not code or opens_new_session or kind == "/*":
                self._session.findById("wnd[0]/tbar[0]/okcd").text = f"{prefix}{code}"
                self._session.findById("wnd[0]").sendVKey(VKey.ENTER)
                if sessions_before is not None:
                    new_session_bound = self._rebind_after_new_session(
                        sessions_before,
                    )
            else:
                # StartTransaction (preferred API) takes its argument as the
                # code, letter for letter.
                try:
                    self._session.StartTransaction(code)
                except Exception:
                    # Fallback: the command field, which takes one prefix off
                    # and reads the rest as the code. So /n goes in front,
                    # also of a code in a namespace (/SCWM/MON as it is does
                    # not start, /OPT/VIM_WP is read as /o and PT/VIM_WP).
                    # Only a text that came with a slash, without a prefix
                    # and without a namespace (/i) is typed as it came.
                    as_it_came = (not prefix and code.startswith("/")
                                  and not _is_namespaced_code(code))
                    self._session.findById("wnd[0]/tbar[0]/okcd").text = (
                        code if as_it_came else f"/n{code}"
                    )
                    self._session.findById("wnd[0]").sendVKey(VKey.ENTER)

            result = {
                "transaction": code,
                "screen": self.get_screen_info(),
            }
            if opens_new_session:
                result["new_session_bound"] = new_session_bound
            elif (code and code.upper() not in _START_MENU_CODES
                    and result["screen"].get("transaction") == _EASY_ACCESS_TRANSACTION
                    and result["screen"].get("active_window") == "wnd[0]"
                    and not result["screen"].get("message")):
                result["note"] = _NOT_STARTED_NOTE.format(code=code)
            return result
        except Exception as e:
            return self._error_result(
                {"transaction": _strip_tcode_prefix(tcode)},
                e,
                "Could not execute transaction",
            )

    @may_commit
    def send_vkey(self, vkey: int, window: Optional[str] = None) -> Dict[str, Any]:
        """
        Send a virtual key to SAP.

        Args:
            vkey: Virtual key code (use VKey enum)
            window: Target window ID; None (the default) is the window on
                top, a popup when one is open. SAP GUI runs a key sent to a
                window below a popup as the popup's own key, so the key is
                sent to, and judged by, the window on top; a window below it
                is refused (``covered_refusal``).

        Returns:
            Dict with screen info after key press
        """
        self._require_session()

        try:
            window, target, refusal = self._key_target(vkey, window)
            if refusal is not None:
                return refusal
            logger.debug("Sending VKey %s to %s", vkey, window)
            target.sendVKey(vkey)
            return {"vkey": vkey, "screen": self.get_screen_info()}
        except Exception as e:
            return self._error_result(
                {"vkey": vkey, "window": window},
                e,
                "Could not send SAP key",
            )

    def check_vkey(self, vkey: int, window: Optional[str] = None) -> Optional[Dict[str, Any]]:
        """Return send_vkey's refusal for *vkey*, or None if it would be sent.

        Sends nothing. Lets a caller that asks the user first (the Save key)
        skip the question for a key the screen would refuse anyway.
        """
        self._require_session()

        try:
            return self._key_target(vkey, window)[2]
        except Exception as e:
            return self._error_result(
                {"vkey": vkey, "window": window},
                e,
                "Could not send SAP key",
            )

    def _key_target(self, vkey: int, window: Optional[str]):
        """(window ID, window, refusal or None) for a key send_vkey sends."""
        if window is None:
            window = self._top_window_id()
        else:
            window = self._validate_window_id(window)
            covered = self.covered_refusal([window], {"vkey": vkey, "window": window})
            if covered is not None:
                return window, None, covered
        target = self._find_window(window)
        return window, target, self._vkey_refusal(target, window, vkey)

    def _popup_key_refusal(self, window: str, vkey: int) -> Optional[Dict[str, Any]]:
        """The refusal of *vkey* on the popup *window*, else None.

        The discovery mixin judges a key on a popup like sap_handle_popup
        judges an answer; the base class alone has no popup reader.
        """
        return None

    def _vkey_refusal(self, target, window: str, vkey: int) -> Optional[Dict[str, Any]]:
        """The error result for a key *target* does not accept, else None."""
        if self._vkey_allowed(target, vkey):
            return self._popup_key_refusal(window, vkey)
        # Sending it would raise COM error 617 "The virtual key is
        # not enabled": say so, and which keys the screen does take.
        return {
            "vkey": vkey,
            "window": window,
            "error": f"{self._vkey_name(vkey)} is not active on this screen",
            "available_keys": [
                self._vkey_name(key) for key in self._SENDABLE_VKEYS
                if self._vkey_allowed(target, key)
            ],
            "screen": self.get_screen_info(),
        }

    # The keys sap_send_key offers: Enter, F1-F12,
    # Shift+F1-F9, Shift+F11/F12, Ctrl+F/G/P.
    _SENDABLE_VKEYS = (*range(0, 22), 23, 24, 71, 84, 86)

    @staticmethod
    def _vkey_allowed(window, vkey: int) -> bool:
        """GuiFrameWindow.IsVKeyAllowed; True when it cannot be asked."""
        try:
            return bool(window.IsVKeyAllowed(vkey))
        except Exception:
            return True

    @staticmethod
    def _vkey_name(vkey: int) -> str:
        """The sap_send_key name of a virtual key code."""
        if vkey == 0:
            return "Enter"
        if 1 <= vkey <= 12:
            return f"F{vkey}"
        if 13 <= vkey <= 21 or vkey in (23, 24):
            return f"Shift+F{vkey - 12}"
        return {71: "Ctrl+F", 84: "Ctrl+G", 86: "Ctrl+P"}.get(vkey, str(vkey))

    def press_enter(self) -> Dict[str, Any]:
        """Press Enter key."""
        return self.send_vkey(VKey.ENTER)

    def press_back(self) -> Dict[str, Any]:
        """Press Back (F3)."""
        return self.send_vkey(VKey.F3)

    def press_cancel(self) -> Dict[str, Any]:
        """Press Cancel (F12/ESC)."""
        return self.send_vkey(VKey.F12)

    def press_save(self) -> Dict[str, Any]:
        """Press Save (Ctrl+S/F11)."""
        return self.send_vkey(VKey.F11)

    def press_execute(self) -> Dict[str, Any]:
        """Press Execute (F8)."""
        return self.send_vkey(VKey.F8)

    def save_target(self) -> Dict[str, Any]:
        """What a save question is about: the active window and its screen,
        on which system, client, user and session.

        Read when the question is asked and again just before the save is
        sent: a save goes only to the screen that was approved. Kept to
        plain reads (no status bar, buttons or popup digest) so the second
        read sits as close to the save as possible.
        """
        self._require_session()
        session = self._session

        def read(get):
            # A value SAP gives as None is no value. As text it would read
            # as one: a user "None" on a session that has none.
            try:
                value = get()
            except Exception:
                return ""
            return "" if value is None else str(value)

        window = "wnd[0]"
        try:
            active = session.ActiveWindow
            if active is not None:
                window = self._normalize_window_id(active.Id)
        except Exception:
            pass
        info = session.Info
        return {
            "active_window": window,
            "transaction": read(lambda: info.Transaction),
            "program": read(lambda: info.Program),
            "screen_number": read(lambda: info.ScreenNumber),
            "title": read(lambda: session.findById(window).Text),
            "system": read(lambda: info.SystemName),
            "client": read(lambda: info.Client),
            "user": read(lambda: info.User),
            "session": read(lambda: session.Id),
        }

    def get_screen_info(self, include_popup: bool = True) -> Dict[str, Any]:
        """Get information about the current screen.

        When a popup is open the result carries a compact ``popup`` digest
        (classification, texts, button labels and any pre-filled inputs with a
        notice), unless *include_popup* is False.

        Reads from ``session.ActiveWindow`` so the title always reflects
        what the user actually sees.  When ActiveWindow is a popup
        (wnd[1], wnd[2], ...) the response ``active_window`` field tells
        the caller which window is in focus -- no separate tool call
        needed.

        ``session.Info`` (transaction, program, screen_number) already
        reflects the active screen regardless of which window is focused.
        """
        self._require_session()

        try:
            info = self._session.Info

            # Determine the active window -- use ActiveWindow when
            # available, fall back to wnd[0].
            active_wnd_id = "wnd[0]"
            active = None
            try:
                active = self._session.ActiveWindow
                if active is not None:
                    active_wnd_id = self._normalize_window_id(active.Id)
            except Exception:
                pass

            # Read title from the active window
            try:
                title = self._session.findById(active_wnd_id).Text
            except Exception:
                title = ""

            # Status bar -- try active window first, fall back to wnd[0]
            status = self._get_status_bar_info(active_wnd_id)

            result: Dict[str, Any] = {
                "active_window": active_wnd_id,
                "transaction": info.Transaction,
                "program": info.Program,
                "screen_number": info.ScreenNumber,
                "title": title,
                "message": status.get("text"),
                "message_type": status.get("message_type", ""),
                "message_id": status.get("message_id", ""),
                "message_number": status.get("message_number", ""),
            }
            # Only when set: screen info rides on every action response.
            if status.get("has_long_text"):
                result["message_has_long_text"] = True
            if status.get("as_popup"):
                result["message_as_popup"] = True
            subscreens, button_ids = self._user_area_ids(active_wnd_id)
            if subscreens:
                result["subscreens"] = subscreens
            cursor = self._cursor_field(active)
            if cursor:
                result["cursor"] = cursor
            # A popup's buttons are in its digest below.
            if active_wnd_id == "wnd[0]":
                buttons = self._button_texts(button_ids)
                if buttons:
                    result["buttons"] = buttons

            # A popup opened: say what it is in THIS response, so the caller
            # sees pre-filled values before deciding to confirm it.
            if include_popup and active_wnd_id != "wnd[0]":
                digest = getattr(self, "_popup_digest", lambda: {})()
                if digest:
                    result["popup"] = digest

            # A session that opened beside this one: the screen above does
            # not show it, so say it here.
            new_sessions = self._take_new_sessions()
            if new_sessions:
                result["new_sessions"] = new_sessions
                result["new_sessions_note"] = self._NEW_SESSIONS_NOTE

            return result
        except Exception as e:
            return self._error_result(
                {}, e, "Could not read screen information",
                include_hint=False,
            )

    def _user_area_ids(self, window_id: str) -> Tuple[List[str], List[str]]:
        """The window's sub-screens and pushbutton IDs, in one walk.

        Sub-screens come outer first, as ``program:dynnr``: Info.Program /
        ScreenNumber name only the main screen, and an RF step, a tab page
        or a header/item area is a sub-screen, so when only it changes the
        screen info looks the same. One Id-only GetObjectTree call (1-9 ms
        live, against up to 180 ms walking the elements over COM); an older
        SAP GUI without it reports neither.
        """
        tree = self._object_tree(f"{window_id}/usr", ["Id"], site="subscreens")
        if tree is None:
            return [], []
        found: List[str] = []
        buttons: List[str] = []
        stack = [tree]
        while stack:
            node = stack.pop()
            node_id = (node.get("properties") or {}).get("Id", "")
            match = _SUBSCREEN_ID_RE.search(node_id)
            if match:
                found.append(f"{match.group(1)}:{match.group(2)}")
            elif _BUTTON_ID_RE.search(node_id):
                buttons.append(node_id)
            stack.extend(reversed(node.get("children") or []))
        return list(dict.fromkeys(found)), buttons

    def _button_texts(self, button_ids: List[str]) -> Dict[str, str]:
        """``{short ID: text}`` of the buttons that have a text.

        Read only for these buttons, over COM: asking GetObjectTree for
        Text would read every field on the screen. Icon-only buttons (a
        selection screen's multiple-selection arrows) have none.
        """
        if not button_ids or len(button_ids) > _MAX_SCREEN_BUTTONS:
            return {}
        texts: Dict[str, str] = {}
        for button_id in button_ids:
            short_id = self._normalize_element_id(button_id)
            try:
                text = str(self._session.findById(short_id).Text).strip()
            except Exception:
                continue
            if text:
                texts[short_id] = text
        return texts

    def _cursor_field(self, window) -> str:
        """ID of the field the cursor is in, '' when there is none.

        SystemFocus is where the application put the cursor. GuiFocus is
        not: after a transaction start it stays on the command field while
        the cursor sits in the first input field. A redisplay that moves the
        cursor to a required field without a message is visible only here.
        """
        try:
            return self._normalize_element_id(window.SystemFocus.Id)
        except Exception:
            return ""

    def _get_status_bar_info(
        self, window_id: str = "wnd[0]",
    ) -> Dict[str, Any]:
        """Get structured information from the status bar.

        Tries the given *window_id*'s status bar first (e.g. a popup's
        ``wnd[1]/sbar``).  Falls back to ``wnd[0]/sbar`` when the
        active window doesn't have one.

        Returns a dict with:
        - text: The full message text
        - message_type: S=Success, W=Warning, E=Error, A=Abort, I=Info
        - message_id: SAP message class (e.g., 'MM', 'SD')
        - message_number: Three-digit message number
        - message_parameters: List of up to 4 message parameters
        """
        sbar = None
        for wnd in dict.fromkeys([window_id, "wnd[0]"]):
            try:
                sbar = self._session.findById(f"{wnd}/sbar")
                break
            except Exception:
                continue
        if sbar is None:
            return {"text": None}
        try:
            info: Dict[str, Any] = {"text": sbar.Text}
            for attr, key in [
                ("MessageType", "message_type"),
                ("MessageId", "message_id"),
                ("MessageNumber", "message_number"),
            ]:
                try:
                    value = getattr(sbar, attr)
                    # SAP pads MessageId to 20 characters ("00          ...")
                    info[key] = value.strip() if isinstance(value, str) else value
                except Exception:
                    info[key] = ""
            # Message parameters (up to 4)
            params = []
            for attr in ["MessageParameter", "MessageParameter1",
                         "MessageParameter2", "MessageParameter3"]:
                try:
                    val = getattr(sbar, attr, None)
                    if val is not None:
                        params.append(str(val))
                except Exception:
                    pass
            if params:
                info["message_parameters"] = params
            # MessageHasLongText (7.60 PL2+): -1 no message, 0 no, 1 yes.
            # MessageAsPopup: the message also sits in a popup that must be
            # closed before anything else works.
            try:
                if int(sbar.MessageHasLongText) == 1:
                    info["has_long_text"] = True
            except Exception:
                pass
            try:
                if sbar.MessageAsPopup:
                    info["as_popup"] = True
            except Exception:
                pass
            return info
        except Exception:
            return {"text": None}

    def _get_status_bar_message(self) -> Optional[str]:
        """Get the message text from the status bar (legacy helper)."""
        return self._get_status_bar_info().get("text")

    def _safe_set_field(self, field_id: str, value: str) -> bool:
        """Set field value, returning False on error instead of raising."""
        try:
            self._session.findById(field_id).text = value
            return True
        except Exception:
            return False
