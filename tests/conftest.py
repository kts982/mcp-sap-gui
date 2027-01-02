"""Shared test fixtures."""

import os
import time
from unittest.mock import MagicMock, patch

import fastmcp
import pytest

# MCP_TEST_ERA=legacy runs every in-memory and stdio Client on the handshake
# protocol (2025-11-25); unset, Client negotiates MCP 2026-07-28 (FastMCP 4's
# default). CI runs the suite once per era.
MCP_TEST_ERA = os.environ.get("MCP_TEST_ERA", "modern")
if MCP_TEST_ERA == "legacy":
    _client_init = fastmcp.Client.__init__

    def _legacy_client_init(self, *args, mode="legacy", **kwargs):
        _client_init(self, *args, mode=mode, **kwargs)

    fastmcp.Client.__init__ = _legacy_client_init


# The patch.dict(sys.modules) below drops every module a test imported.
# FastMCP 4 caches the prefab classes, so a prefab_ui imported again in a
# later test no longer matches the cache and preview cards serialize as plain
# dumps. Loaded once here, it stays. Not installed without the apps extra.
try:
    import prefab_ui.app  # noqa: F401
    import prefab_ui.components.base  # noqa: F401
except ImportError:
    pass

# The same patch.dict drops mcp_sap_gui.policy when a test is the first to
# import it, while the package keeps the dropped module as an attribute. A
# server imported after that gets a second policy module, and the fixture
# below (no_policy_file_of_this_pc) would replace the lookup in the first one
# only: that server would read the policy file of the PC the suite runs on.
# Loaded once here, it stays one module. The same holds for
# mcp_sap_gui.systems and the fixture no_machine_wide_file_of_this_pc: a
# server with a second systems module would read the registry of the PC.
import mcp_sap_gui.discovery  # noqa: E402, F401
import mcp_sap_gui.policy  # noqa: E402, F401
import mcp_sap_gui.systems  # noqa: E402, F401


@pytest.fixture(autouse=True)
def mock_windows_com_modules():
    """Mock Windows-only COM modules so unit tests can run on non-Windows CI."""
    win32com = MagicMock()
    pythoncom = MagicMock()
    with patch.dict(
        "sys.modules",
        {
            "win32com": win32com,
            "win32com.client": win32com.client,
            "pythoncom": pythoncom,
        },
    ):
        yield


@pytest.fixture(scope="session")
def empty_appdata(tmp_path_factory) -> str:
    """An AppData folder with no file of the server in it, for the whole run."""
    return str(tmp_path_factory.mktemp("appdata"))


@pytest.fixture(autouse=True)
def no_policy_file_of_this_pc(monkeypatch, empty_appdata):
    """Keep the rules of the PC the suite runs on out of the tests.

    The server reads ``policy.json`` from the user's own folder when it
    exists, and ``$MCP_SAP_GUI_POLICY_FILE``. A test that calls
    ``server.main()`` or starts the server would otherwise run with that
    policy and pass or fail by machine.

    The folder comes from the Windows account (``policy._account_appdata``),
    not from a variable, so the lookup itself is replaced here: every test
    sees an empty folder. A test that wants a per-user file replaces the
    lookup again (``user_appdata``). A child process has the real lookup,
    whatever its environment: a test that starts the server over stdio
    starts it through ``tests/stdio_launcher.py``, which replaces the lookup
    in the child.

    The variable is set empty, not removed: the server loads a ``.env`` file
    from the folders above it, which does not replace a variable that is
    there, and an empty one names no file.
    """
    from mcp_sap_gui import policy

    monkeypatch.setattr(policy, "_account_appdata", lambda: empty_appdata)
    monkeypatch.setenv("MCP_SAP_GUI_POLICY_FILE", "")


@pytest.fixture(autouse=True)
def no_machine_wide_file_of_this_pc(monkeypatch):
    """Keep the registry of the PC the suite runs on out of the tests.

    The server reads one registry value that names a machine-wide rules
    file (``systems._machine_values``). On a PC where an administrator set
    it, a test that calls ``server.main()`` would run under those rules. So
    every test sees a registry that names no file; a test that wants one
    replaces the lookup again (``machine_file``). A child process has the
    real lookup: ``tests/stdio_launcher.py`` replaces it there as well.
    """
    from mcp_sap_gui import systems

    monkeypatch.setattr(systems, "_machine_values", lambda: [])


@pytest.fixture(autouse=True)
def no_window_of_this_pc(monkeypatch):
    """Keep the windows of the PC the suite runs on out of the tests.

    A fake window with a number as its handle would otherwise be rendered by
    that handle, which can belong to a real window here. As on a PC without
    Pillow, the capture falls back to the fake's ``HardCopy``; a test of the
    render replaces this again.
    """
    from mcp_sap_gui import discovery
    from mcp_sap_gui.models import SAPGUIError

    def no_render(hwnd, path):
        raise SAPGUIError("no window is rendered in the tests")

    monkeypatch.setattr(discovery, "print_plain_window_png", no_render)


@pytest.fixture(autouse=True)
def started_by_main(monkeypatch):
    """The server starts only when main() set the flag that it read its
    settings (``server._started_by_main``). The tests drive ``server.mcp``
    without main(), with the settings they put in force themselves, so the
    flag is set for them; ``tests/test_started_by_main.py`` tests the
    refusal."""
    from mcp_sap_gui import server

    monkeypatch.setattr(server, "_started_by_main", True)


@pytest.fixture
def machine_file(monkeypatch, tmp_path):
    """A machine-wide rules file for this test: call it with the JSON text,
    it writes the file, makes the registry name it and returns its path."""
    from mcp_sap_gui import systems

    def write(text: str, name: str = "machine-systems.json") -> str:
        path = tmp_path / "machine" / name
        path.parent.mkdir(exist_ok=True)
        # As bytes: the file is then what the test wrote, on every system.
        path.write_bytes(text.encode("utf-8"))
        monkeypatch.setattr(
            systems, "_machine_values",
            lambda: [("64-bit", str(path), 1), ("32-bit", str(path), 1)])
        return str(path)

    return write


@pytest.fixture
def user_appdata(monkeypatch, tmp_path):
    """An AppData folder of this test's own, as the user's: what the test
    puts under ``mcp-sap-gui`` in it is what the server finds."""
    from mcp_sap_gui import policy

    folder = tmp_path / "user-appdata"
    folder.mkdir()
    monkeypatch.setattr(policy, "_account_appdata", lambda: str(folder))
    return folder


@pytest.fixture(autouse=True)
def answers_count_as_human(monkeypatch):
    """Fake dialogs answer at once. Count every answer as a person's, so the
    no-dialog note (confirmation.NO_DIALOG_MS) appears only in the tests that
    set the threshold themselves (tests/test_no_dialog.py)."""
    from mcp_sap_gui import confirmation
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", 0.0)


@pytest.fixture(autouse=True)
def fakes_without_an_id_are_the_element_asked_for(monkeypatch):
    """Most fake elements report no ID (a MagicMock, a class without ``Id``).

    The controller acts only on an element that reports the ID it was asked
    for (``_require_id``), and an ID that cannot be read counts as another
    one. Here a fake whose ``Id`` is no text counts as the one asked for; a
    fake that has a text ``Id`` is checked as in production.
    ``tests/test_ids_as_sap_reads_them.py`` takes this fixture back out
    (``real_id_check``) and tests the check itself.
    """
    from mcp_sap_gui.controller import SAPGUIControllerBase
    real = SAPGUIControllerBase._require_id

    def only_a_fake_that_has_one(self, element, short_id):
        try:
            modelled = isinstance(element.Id, str)
        except Exception:
            modelled = False
        if modelled:
            real(self, element, short_id)

    only_a_fake_that_has_one.real = real
    monkeypatch.setattr(SAPGUIControllerBase, "_require_id",
                        only_a_fake_that_has_one)


@pytest.fixture
def real_id_check(monkeypatch):
    """The controller's own ``_require_id``, as the server runs it."""
    from mcp_sap_gui.controller import SAPGUIControllerBase
    monkeypatch.setattr(SAPGUIControllerBase, "_require_id",
                        SAPGUIControllerBase._require_id.real)


class FrozenClock:
    """The clock mcp_sap_gui.confirmation reads, standing still.

    The server times the answer to its question, and a yes or no faster than
    confirmation.NO_DIALOG_MS did not come from a person. A test that needs
    an answer given at once to count as that fast must not time the machine
    it runs on: on a busy CI runner such an answer took 250 ms or more
    through the in-memory client, and a test for "a fast yes is refused" saw
    the yes go through (first CI run of PR #84, two of four jobs). With this
    clock an answer takes 0 ms, or what the test adds with advance().
    """

    def __init__(self) -> None:
        self._now = time.time()

    def time(self) -> float:
        return self._now

    def perf_counter(self) -> float:
        return self._now

    def advance(self, seconds: float) -> None:
        self._now += seconds


@pytest.fixture
def frozen_clock(monkeypatch):
    """Answers take 0 ms, on any machine, unless the test advances the clock.

    Only the confirmation module sees it; asyncio, the audit log and the
    tests' own sleeps keep the real clock.
    """
    from mcp_sap_gui import confirmation
    clock = FrozenClock()
    monkeypatch.setattr(confirmation, "time", clock)
    return clock
