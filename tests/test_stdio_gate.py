"""Regression test: the confirmation gate must fire over a REAL stdio server.

Pins the ``python -m`` double-module trap found live: the middleware used to
``from . import server`` per call, which under ``python -m mcp_sap_gui.server``
(how .mcp.json, VS Code and the README all launch it) loads a SECOND copy of
server.py whose globals are empty (``_session_mgr = None``) — the gate then
read confirmation points from the phantom module and silently never fired.
In-memory clients share one module object, so only a subprocess over stdio
can catch this class of bug.

No SAP needed: the gate elicits BEFORE the tool body raises "Not connected",
so the elicitation prompt (or its absence) is the verdict.

The server is started through ``tests/stdio_launcher.py`` with an empty
folder as the user's: it would otherwise read the per-user policy.json of
the PC the suite runs on. The launcher runs the server module as
``__main__``, as ``python -m`` does (``test_the_launcher_runs_the_server_as_main``).
"""

import json
import sys

import pytest
from fastmcp import Client
from fastmcp.client.elicitation import ElicitResult
from fastmcp.client.transports import StdioTransport

from tests.stdio_launcher import server_args


def _server(appdata, *args, **env):
    return StdioTransport(
        command=sys.executable, args=server_args(appdata, *args),
        # Empty, so a .env file above the package cannot name a policy file.
        env={"MCP_SAP_GUI_POLICY_FILE": "", **env},
    )


async def test_confirmation_gate_fires_over_stdio(empty_appdata):
    prompts: list[str] = []

    async def decline_handler(message, response_type, params, context):
        prompts.append(str(message))
        return ElicitResult(action="decline")

    transport = _server(empty_appdata)
    async with Client(transport, elicitation_handler=decline_handler) as client:
        await client.call_tool(
            "sap_set_confirmation_points", {"points": ["field_writes"]}
        )
        with pytest.raises(Exception) as excinfo:
            await client.call_tool(
                "sap_set_field",
                {"field_id": "wnd[0]/tbar[0]/okcd", "value": ""},
            )

    assert len(prompts) == 1, "confirmation gate did not elicit over stdio"
    assert "field_writes" in prompts[0]
    text = str(excinfo.value)
    assert "declined by user" in text
    # The old bug's signature: the tool body ran and failed on SAP instead.
    assert "Not connected" not in text


async def test_fastmcps_transport_setting_does_not_switch_the_server_to_http(empty_appdata):
    """mcp.run() without a transport takes FastMCP's own setting, which reads
    FASTMCP_TRANSPORT from the environment or a .env file in the working
    directory. The server then started over HTTP although --transport http
    was not given, and without the Host and Origin checks of that option
    (found live). It has to stay on stdio."""
    transport = _server(empty_appdata, FASTMCP_TRANSPORT="http")
    async with Client(transport, init_timeout=30) as client:
        assert await client.list_tools()


async def _policy_event(appdata, audit) -> dict:
    """Start the server over stdio and return the policy line of its audit log."""
    async with Client(_server(appdata, "--audit-log", str(audit)), init_timeout=30) as client:
        assert await client.list_tools()
    events = [json.loads(line) for line in audit.read_text(encoding="utf-8").splitlines()]
    return next(event for event in events if event.get("event") == "policy")


async def test_the_suites_server_reads_no_policy_file(empty_appdata, tmp_path):
    """Both directions, so the test means the same on every PC: a server
    started with the suite's empty folder runs on the preset alone, and the
    folder is really what decides (a policy.json placed in one is read)."""
    with_file = tmp_path / "appdata"
    (with_file / "mcp-sap-gui").mkdir(parents=True)
    (with_file / "mcp-sap-gui" / "policy.json").write_text(
        json.dumps({"preset": "strict"}), encoding="utf-8")

    isolated = await _policy_event(empty_appdata, tmp_path / "isolated.jsonl")
    seen = await _policy_event(with_file, tmp_path / "seen.jsonl")

    assert isolated["source"] == "preset" and "file_sha256" not in isolated
    assert isolated["preset"] == "default"
    assert seen["preset"] == "strict" and "file_sha256" in seen


async def test_the_audit_log_of_a_real_server_starts_with_its_settings(empty_appdata, tmp_path):
    """The line comes from the process a client starts, with the options of
    its command line, before the policy line."""
    audit = tmp_path / "audit.jsonl"
    transport = _server(
        empty_appdata, "--audit-log", str(audit), "--read-only", "--confirm", "attach")
    async with Client(transport, init_timeout=30) as client:
        assert await client.list_tools()
    events = [json.loads(line) for line in audit.read_text(encoding="utf-8").splitlines()]

    assert [event["event"] for event in events[:2]] == ["settings", "policy"]
    assert events[0]["read_only"] is True
    assert events[0]["confirm"] == ["attach"]
    assert events[0]["transport"] == "stdio"


def test_the_launcher_runs_the_server_as_main(empty_appdata):
    """The tests above start the server through tests/stdio_launcher.py. It
    has to give the state ``python -m mcp_sap_gui.server`` gives, or they
    would no longer catch the double-module trap: the server's code runs as
    ``__main__``, and ``mcp_sap_gui.server`` is not imported under its name.
    """
    import subprocess

    from tests.stdio_launcher import LAUNCHER

    probe = (
        "import runpy, sys\n"
        "sys.argv = [sys.argv[1], sys.argv[2], '--help']\n"
        "try:\n"
        "    runpy.run_path(sys.argv[0], run_name='__main__')\n"
        "except SystemExit as stop:\n"
        "    print('exit', stop.code)\n"
        "print('server imported by name:', 'mcp_sap_gui.server' in sys.modules)\n"
        "from mcp_sap_gui import policy\n"
        "print('folder:', policy._account_appdata())\n"
    )
    through_launcher = subprocess.run(
        [sys.executable, "-c", probe, LAUNCHER, str(empty_appdata)],
        capture_output=True, text=True, timeout=60)
    by_module = subprocess.run(
        [sys.executable, "-m", "mcp_sap_gui.server", "--help"],
        capture_output=True, text=True, timeout=60)

    assert through_launcher.returncode == 0, through_launcher.stderr
    usage, _, state = through_launcher.stdout.rpartition("exit 0\n")
    # The same program answered --help, under the same name.
    assert usage == by_module.stdout and "--policy-file" in usage
    assert state.splitlines() == [
        "server imported by name: False", f"folder: {empty_appdata}"]
