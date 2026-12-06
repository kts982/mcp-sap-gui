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
    """A folder with no per-user policy.json in it, for the whole run."""
    return str(tmp_path_factory.mktemp("appdata"))


@pytest.fixture(autouse=True)
def no_policy_file_of_this_pc(monkeypatch, empty_appdata):
    """Keep the policy of the PC the suite runs on out of the tests.

    The server reads ``%APPDATA%\\mcp-sap-gui\\policy.json`` when it exists,
    and ``$MCP_SAP_GUI_POLICY_FILE``. A test that calls ``server.main()`` or
    starts the server as a subprocess would otherwise run with that policy and
    pass or fail by machine. A test that wants a policy file names one or sets
    ``APPDATA`` itself. A subprocess started with ``subprocess.run`` inherits
    this environment; ``StdioTransport`` passes ``APPDATA`` on only on
    Windows, so tests that use it name ``empty_appdata`` in ``env``.

    The variable is set empty, not removed: the server loads a ``.env`` file
    from the folders above it, which does not replace a variable that is
    there, and an empty one names no file.
    """
    monkeypatch.setenv("APPDATA", empty_appdata)
    monkeypatch.setenv("MCP_SAP_GUI_POLICY_FILE", "")


@pytest.fixture(autouse=True)
def answers_count_as_human(monkeypatch):
    """Fake dialogs answer at once. Count every answer as a person's, so the
    no-dialog note (confirmation.NO_DIALOG_MS) appears only in the tests that
    set the threshold themselves (tests/test_no_dialog.py)."""
    from mcp_sap_gui import confirmation
    monkeypatch.setattr(confirmation, "NO_DIALOG_MS", 0.0)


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
