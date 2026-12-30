"""A server that was not started through main() does not start.

main() reads the settings: the command-line options, the transaction
policy file, the rules per SAP system and the machine-wide rules file. A
server started another way (``fastmcp run`` on the module, an import and
``mcp.run()``) has read none of them, so the lifespan stops it before any
tool can run (``server._started_by_main``).
"""

from __future__ import annotations

import os
import subprocess
import sys

import pytest
from fastmcp import Client

from mcp_sap_gui import server


async def test_without_main_the_server_does_not_start(monkeypatch):
    monkeypatch.setattr(server, "_started_by_main", False)
    with pytest.raises(Exception) as stopped:
        async with Client(server.mcp) as client:
            await client.list_tools()

    assert server._session_mgr is None
    chain, exc = [], stopped.value
    while exc is not None:
        chain.append(str(exc))
        exc = exc.__cause__ or exc.__context__
    assert any(server.NOT_STARTED_BY_MAIN in text for text in chain), chain


async def test_no_tool_runs_without_main(monkeypatch):
    called = []
    monkeypatch.setattr(server, "_started_by_main", False)
    monkeypatch.setattr(server, "_ctrl", lambda ctx: called.append(ctx))
    with pytest.raises(Exception):
        async with Client(server.mcp) as client:
            await client.call_tool("sap_get_session_info", {})

    assert called == []


async def test_with_the_flag_it_starts():
    async with Client(server.mcp) as client:
        tools = await client.list_tools()

    assert tools


def _hermetic(monkeypatch, *argv):
    """server.main() without a developer .env; config restored afterwards."""
    monkeypatch.setattr(server, "config", server.config)
    monkeypatch.setattr(server, "load_dotenv", lambda *a, **k: None)
    monkeypatch.setattr(sys, "argv", ["mcp-sap-gui", *argv])


def test_main_sets_the_flag_before_it_runs(monkeypatch):
    seen = []
    _hermetic(monkeypatch)
    monkeypatch.setattr(server, "_started_by_main", False)
    monkeypatch.setattr(server.mcp, "run",
                        lambda **kw: seen.append(server._started_by_main))

    server.main()

    assert seen == [True]


@pytest.mark.parametrize("argv", [(), ("--transport", "http")])
def test_the_start_asks_nobody_for_a_newer_version(monkeypatch, argv):
    """FastMCP's banner sends a request to PyPI, and waits 2 seconds where
    PyPI cannot be reached."""
    seen = []
    _hermetic(monkeypatch, *argv)
    monkeypatch.setattr(server, "_started_by_main", False)
    monkeypatch.setattr(server.mcp, "run", lambda **kw: seen.append(kw))

    server.main()

    assert [kw["show_banner"] for kw in seen] == [False]


def test_main_does_not_set_it_when_it_stops_early(monkeypatch):
    """--show-policy prints and ends; nothing starts."""
    _hermetic(monkeypatch, "--show-policy")
    monkeypatch.setattr(server, "_started_by_main", False)
    monkeypatch.setattr(server.mcp, "run", lambda **kw: pytest.fail("ran"))

    server.main()

    assert server._started_by_main is False


@pytest.mark.parametrize("launch", [
    # The server object run by hand.
    ["-c", "from mcp_sap_gui.server import mcp; mcp.run(transport='stdio')"],
    # The FastMCP command on a file that imports it (the module file itself
    # cannot be run so: its relative imports need the package).
    ["-m", "fastmcp.cli", "run", "app.py", "--transport", "stdio"],
], ids=["mcp.run", "fastmcp run"])
def test_a_real_process_started_another_way_stops(launch, tmp_path):
    (tmp_path / "app.py").write_text("from mcp_sap_gui.server import mcp\n")
    env = dict(os.environ, MCP_SAP_GUI_POLICY_FILE="")
    done = subprocess.run([sys.executable, *launch], input=b"", capture_output=True,
                          env=env, cwd=tmp_path, timeout=120)

    assert done.returncode != 0
    assert b"was not started by its own command" in done.stderr
