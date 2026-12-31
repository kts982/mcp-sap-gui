"""The ``settings`` line: what a run was started with, first in the audit log.

The transaction policy and the GetObjectTree switch have their own start-up
events; these tests cover the other launch settings.
"""

import argparse
import json
import logging
import sys
from datetime import datetime

import pytest

import mcp_sap_gui
import mcp_sap_gui.server as server

DEFAULTS = {
    "event": "settings",
    "version": mcp_sap_gui.__version__,
    "read_only": False,
    "profile": "full",
    "confirm": [],
    "client_approves": [],
    "compact_tools": False,
    "code_mode": False,
    "strict_errors": True,
    "detach_on_exit": False,
    "transport": "stdio",
}


def _main(monkeypatch, tmp_path, *argv):
    """Run main() without a transport; return the lines of its audit log."""
    audit = tmp_path / "audit.jsonl"
    monkeypatch.setattr(server, "config", server.config)
    monkeypatch.setattr(server, "load_dotenv", lambda *a, **k: None)
    monkeypatch.setattr(server.mcp, "run", lambda *a, **k: None)
    monkeypatch.setattr(
        sys, "argv", ["mcp-sap-gui", "--audit-log", str(audit), *argv])
    audit_logger = logging.getLogger("mcp_sap_gui.audit")
    before = list(audit_logger.handlers)
    try:
        server.main()
    finally:
        for handler in audit_logger.handlers[:]:
            if handler not in before:
                audit_logger.removeHandler(handler)
                handler.close()
    return [json.loads(line)
            for line in audit.read_text(encoding="utf-8").splitlines()]


def _without_ts(event):
    return {key: value for key, value in event.items() if key != "ts"}


def _args(**overrides):
    """The parsed command line as _settings_event reads it."""
    values = {"code_mode": False, "transport": "stdio", "host": "127.0.0.1",
              "port": 8000, "allowed_host": [], "allowed_origin": []}
    return argparse.Namespace(**{**values, **overrides})


def test_it_is_the_first_line_and_the_policy_follows(monkeypatch, tmp_path):
    events = _main(monkeypatch, tmp_path)

    assert [event["event"] for event in events] == ["settings", "policy"]


def test_the_start_up_lines_share_one_time(monkeypatch, tmp_path):
    """settings, policy and object_tree are one start: the same ts on each,
    so a reader can tell which policy line belongs to which run."""
    monkeypatch.setenv(server.OBJECT_TREE_DISABLE_ENV, "table")

    events = _main(monkeypatch, tmp_path)

    assert [event["event"] for event in events] == [
        "settings", "policy", "object_tree"]
    assert len({event["ts"] for event in events}) == 1


def test_without_options_every_setting_is_stated(monkeypatch, tmp_path):
    """A setting that is off is written as off: the line says what applied,
    and a reader does not have to know which keys could have been there."""
    settings = _main(monkeypatch, tmp_path)[0]

    assert _without_ts(settings) == DEFAULTS
    assert datetime.fromisoformat(settings["ts"]).utcoffset() is not None


def test_the_options_that_decide_what_the_assistant_may_do(monkeypatch, tmp_path):
    settings = _main(
        monkeypatch, tmp_path, "--read-only", "--confirm", "field_writes",
        "transactions", "--no-strict-errors", "--detach-on-exit")[0]

    assert _without_ts(settings) == {
        **DEFAULTS,
        "read_only": True,
        "confirm": ["field_writes", "transactions"],
        "strict_errors": False,
        "detach_on_exit": True,
    }


def test_the_launch_approval_is_named(monkeypatch, tmp_path):
    """A save line with approved_by 'launch' is explained by the start-up
    line of the same run."""
    settings = _main(monkeypatch, tmp_path, "--client-approves", "save")[0]

    assert settings["client_approves"] == ["save"]


def test_a_value_from_the_environment_counts(monkeypatch, tmp_path):
    """The line states what applies, not what the command line said."""
    monkeypatch.setenv(server.STRICT_ERRORS_ENV, "0")

    settings = _main(monkeypatch, tmp_path)[0]

    assert settings["strict_errors"] is False


@pytest.mark.parametrize("env, option, applies", [
    ("0", "--strict-errors", True), ("1", "--no-strict-errors", False)])
def test_the_option_wins_over_the_environment(
        monkeypatch, tmp_path, env, option, applies):
    monkeypatch.setenv(server.STRICT_ERRORS_ENV, env)

    assert _main(monkeypatch, tmp_path, option)[0]["strict_errors"] is applies


def test_http_names_the_address_and_who_may_call(monkeypatch, tmp_path):
    settings = _main(
        monkeypatch, tmp_path, "--transport", "http", "--host", "0.0.0.0",
        "--port", "8123", "--allowed-host", "sappc",
        "--allowed-origin", "https://tools.example")[0]

    assert _without_ts(settings) == {
        **DEFAULTS,
        "transport": "http",
        "host": "0.0.0.0",
        "port": 8123,
        "allowed_hosts": ["sappc"],
        "allowed_origins": ["https://tools.example"],
    }


def test_stdio_has_no_http_keys(monkeypatch, tmp_path):
    """--host and --port have defaults that mean nothing over stdio."""
    settings = _main(monkeypatch, tmp_path, "--port", "8123")[0]

    assert not {"host", "port", "allowed_hosts", "allowed_origins"} & set(settings)


def test_profile_and_code_mode():
    """Read from the helper: through main() both options change the shared
    FastMCP app (hidden tools, the code-mode transform)."""
    config = server.ServerConfig(profile="exploration")

    event = server._settings_event(
        _args(code_mode=True), config, "2026-01-01T00:00:00+00:00")

    assert event["ts"] == "2026-01-01T00:00:00+00:00"
    assert event["profile"] == "exploration"
    assert event["code_mode"] is True


def test_the_line_holds_no_path_and_no_logon_data(monkeypatch, tmp_path):
    """The audit log's own path, the policy file and the SAP_* logon variables
    are not settings of this line."""
    monkeypatch.setenv("SAP_USER", "TESTUSER")
    monkeypatch.setenv("SAP_PASSWORD", "not-a-real-password")

    settings = _main(monkeypatch, tmp_path)[0]

    text = json.dumps(settings)
    assert set(settings) == {*DEFAULTS, "ts"}
    assert "TESTUSER" not in text and "not-a-real-password" not in text
    assert tmp_path.name not in text
