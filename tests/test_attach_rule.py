"""Rules per SAP system: "attach": "deny".

Checked at the attach, at every later call, and for ``sap_connect`` on the
logon screen before the password is typed. Every later call, because what a
binding points to can move to another client: seen on SAP GUI 8.10, a session
attached on the logon screen (client 000, no user) kept its binding through
the logon and then reported the client logged on to. A call on a denied
session is refused and the binding dropped; the SAP window stays open.

Fakes only: no SAP GUI, no COM.
"""

from __future__ import annotations

import asyncio
from contextlib import contextmanager
from types import SimpleNamespace
from unittest.mock import patch

import pytest
from fastmcp import Client, Context, FastMCP
from fastmcp.client.elicitation import ElicitResult

from mcp_sap_gui import server
from mcp_sap_gui.controller import SAPGUIControllerBase
from mcp_sap_gui.models import SAPGUIError, SAPGUINotConnectedError, SessionInfo
from mcp_sap_gui.session_manager import SessionManager
from mcp_sap_gui.systems import MACHINE, USER, parse_systems_file
from tests.test_attach import DEV_1, DEV_2, QAS_1, FakeController, _connections


def _norm(code: str) -> str:
    return code.strip().upper()


def _file(content: str, kind: str = USER):
    path = "systems.json" if kind == USER else r"C:\admin\rules.json"
    return parse_systems_file(content.encode("utf-8"), path, _norm, kind=kind)


def _config(user: str | None = None, machine: str | None = None, **settings):
    return server.ServerConfig(
        user_rules=None if user is None else _file(user, USER),
        machine_rules=None if machine is None else _file(machine, MACHINE),
        **settings)


@pytest.fixture
def rules(monkeypatch):
    def use(user=None, machine=None, **settings):
        cfg = _config(user, machine, **settings)
        monkeypatch.setattr(server, "config", cfg)
        return cfg
    return use


# ===========================================================================
# The lookup: SystemsFile.attach_for
# ===========================================================================

class TestAttachFor:
    FILE = """{
      "default": {"attach": "allow"},
      "systems": {
        "DEV/200": {"attach": "deny"},
        "PRD": {"attach": "deny"},
        "QAS": {"save": "deny"}
      }
    }"""

    @pytest.mark.parametrize("system,client,expected", [
        ("DEV", "100", ("allow", "default", "DEV/100")),
        ("DEV", "200", ("deny", "DEV/200", "DEV/200")),
        ("dev", "200", ("deny", "DEV/200", "DEV/200")),
        ("PRD", "100", ("deny", "PRD", "PRD/100")),
        ("QAS", "100", ("allow", "default", "QAS/100")),
        # Not logged on: the system's own entry and default only. An entry
        # for one client cannot apply before the session is in a client.
        ("DEV", None, ("allow", "default", "DEV")),
        ("PRD", None, ("deny", "PRD", "PRD")),
    ])
    def test_the_entry_that_counts(self, system, client, expected):
        assert _file(self.FILE).attach_for(system, client) == expected

    def test_the_clients_that_deny(self):
        rules = _file(self.FILE)

        assert rules.clients_that_deny_attach("dev") == ["DEV/200"]
        assert rules.clients_that_deny_attach("PRD") == []  # the system's own
        with pytest.raises(ValueError):
            rules.clients_that_deny_attach("DEV/200")

    def test_no_place_sets_it(self):
        rules = _file('{"systems": {"DEV/100": {"save": "deny"}}}')

        assert rules.attach_for("DEV", "100") == (None, "", "DEV/100")
        assert rules.attach_for("DEV", None) == (None, "", "DEV")

    @pytest.mark.parametrize("system,client", [
        ("", None), ("DE", None), ("DEV/100", None), ("DEV", "1"),
        (None, None), ("DEV", 100), ("ＤEV", None), ("D_V", "100"),
    ])
    def test_no_system_id_raises(self, system, client):
        with pytest.raises(ValueError):
            _file(self.FILE).attach_for(system, client)


# ===========================================================================
# The rule: _attach_refusal
# ===========================================================================

class TestTheRule:
    def test_without_a_deny_nothing_is_read(self, rules):
        cfg = rules('{"default": {"attach": "allow"}, '
                    '"systems": {"PRD": {"save": "deny"}}}')

        assert cfg.attach_by_system is False
        # Not even a session without a system is refused then.
        assert server._attach_refusal(None) is None

    def test_the_users_deny(self, rules):
        rules('{"systems": {"PRD": {"attach": "deny"}}}')

        refusal = server._attach_refusal(("PRD", "100"))

        assert refusal == (
            "The assistant may not work in a session on PRD/100: the rules "
            "per system say \"attach\": \"deny\" in the entry \"PRD\" of "
            "systems.json. Nothing was done, and the agent is not attached "
            "to any SAP session now; the session's window stays open. Tell "
            "the user. Only the user can change this, in that file, with a "
            "restart of the server.")
        assert server._attach_refusal(("DEV", "100")) is None

    def test_the_machine_wide_deny_is_named_first_and_not_loosened(self, rules):
        rules(user='{"systems": {"PRD": {"attach": "deny"}, '
                   '"DEV/100": {"attach": "allow"}}}',
              machine='{"systems": {"PRD": {"attach": "deny"}, '
                      '"DEV": {"attach": "deny"}}}')

        for system in (("PRD", "100"), ("DEV", "100")):
            refusal = server._attach_refusal(system)
            assert "the machine-wide rules file of this PC says" in refusal
            assert "Only an administrator of this PC" in refusal
            assert "C:\\admin" not in refusal  # a refusal never says where

    def test_not_logged_on_is_judged_by_the_system(self, rules):
        rules('{"systems": {"DEV/200": {"attach": "deny"}, '
              '"PRD": {"attach": "deny"}}}')

        assert server._attach_refusal(("DEV", None)) is None
        assert "on PRD:" in server._attach_refusal(("PRD", None))

    def test_a_logon_to_an_unknown_client(self, rules):
        """sap_connect without a client: the logon may lead to a denied
        client, so it is refused before the password. A session already
        attached on the logon screen is not (it is checked at the logon)."""
        rules('{"systems": {"DEV/100": {"attach": "deny"}}}')

        refusal = server._attach_refusal(("DEV", None), opened=True)

        assert refusal == (
            "The assistant may not log on to DEV without naming the client: "
            "the client field is empty, so the client the logon leads to is "
            "not known, and the rules per system say \"attach\": \"deny\" in "
            "the entry \"DEV/100\" of systems.json. The server closes the "
            "SAP window it opened for this. Pass the client the user named as "
            "`client`. Tell the user. Only the user can change this, in that "
            "file, with a restart of the server.")
        assert server._attach_refusal(("DEV", None)) is None
        assert server._attach_refusal(("DEV", "200"), opened=True) is None
        assert server._attach_refusal(("QAS", None), opened=True) is None

    def test_a_logon_refused_by_the_systems_entry_says_so(self, rules):
        rules(machine='{"systems": {"DEV": {"attach": "deny"}}}')

        refusal = server._attach_refusal(("DEV", None), opened=True)

        assert refusal.startswith("The assistant may not work in a session on DEV: ")
        assert "The server closes the SAP window it opened" in refusal

    @pytest.mark.parametrize("system", [
        None, ("", "100"), ("", None), ("DEV",), "DEV", (None, None),
        ("DEV", "1000"),
    ])
    def test_no_system_is_a_refusal(self, rules, system):
        rules(machine='{"systems": {"PRD": {"attach": "deny"}}}')

        refusal = server._attach_refusal(system)

        assert refusal.startswith(
            "Whether the assistant may work in a session depends on the SAP "
            "system here (rules per system in the machine-wide rules file)")


# ===========================================================================
# At the attach: sap_connect_existing
# ===========================================================================

class RuleController(FakeController):
    """The attach fake, and the system as the bound session reports it."""

    def session_system(self):
        if getattr(self, "_session", None) is None:
            raise SAPGUINotConnectedError("not connected")
        info = self.last_info
        return info.system_name, (info.client if info.user else None)

    def connect_to_existing_session(self, connection_index=0, session_index=0):
        self.last_info = super().connect_to_existing_session(
            connection_index, session_index)
        return self.last_info


@pytest.fixture
def attach(monkeypatch, rules):
    def setup(connections, user=None, machine=None, point=False):
        controller = RuleController(connections)

        async def com(fn):
            return fn()

        monkeypatch.setattr(server, "_com", com)
        monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
        monkeypatch.setattr(server, "_session_mgr", None)
        rules(user, machine, confirmation_floor=["attach"] if point else [])
        return controller
    return setup


class _Ctx:
    async def elicit(self, message, response_type=None, response_title=None):
        return SimpleNamespace(action="accept", data=list(response_type)[0])


def _run(coro):
    return asyncio.run(coro)


class TestAtTheAttach:
    DENY_QAS = '{"systems": {"QAS": {"attach": "deny"}}}'

    def test_by_index(self, attach):
        controller = attach([_connections(QAS_1)], user=self.DENY_QAS)

        with pytest.raises(ValueError, match="may not work in a session on QAS/200"):
            _run(server.sap_connect_existing(_Ctx()))

        assert controller.attached == [(0, 0)]
        assert controller.disconnected  # detached; the window is not closed

    def test_by_index_allowed(self, attach):
        controller = attach([_connections(DEV_1)], user=self.DENY_QAS)

        result = _run(server.sap_connect_existing(_Ctx()))

        assert result["system_name"] == "DEV"
        assert not controller.disconnected

    def test_by_name(self, attach):
        controller = attach([_connections(DEV_1, DEV_2), _connections(QAS_1, index=1)],
                            machine=self.DENY_QAS)

        with pytest.raises(ValueError, match="machine-wide rules file"):
            _run(server.sap_connect_existing(_Ctx(), system="QAS"))

        assert controller.disconnected

    def test_picked_in_the_dialog(self, attach):
        controller = attach([_connections(QAS_1)], user=self.DENY_QAS, point=True)

        with pytest.raises(ValueError, match="may not work in a session"):
            _run(server.sap_connect_existing(_Ctx()))

        assert controller.disconnected

    def test_a_failed_read_detaches(self, attach, monkeypatch):
        controller = attach([_connections(DEV_1)], user=self.DENY_QAS)

        def busy():
            raise SAPGUIError("SAP session is busy")

        monkeypatch.setattr(controller, "session_system", busy)
        with pytest.raises(SAPGUIError, match="busy"):
            _run(server.sap_connect_existing(_Ctx()))

        assert controller.disconnected

    def test_no_attach_event_for_a_refused_attach(self, attach, monkeypatch):
        attach([_connections(QAS_1)], user=self.DENY_QAS)
        events = []
        monkeypatch.setattr(server, "log_attach_event",
                            lambda *a, **k: events.append(a))

        with pytest.raises(ValueError):
            _run(server.sap_connect_existing(_Ctx()))

        assert events == []

    def test_on_the_logon_screen_by_the_system(self, attach):
        """A session that is not logged on reports no client: an entry for
        one client is not used for it, the system's entry is."""
        logon = dict(DEV_1, user="", client="000", transaction="S000")
        controller = attach([_connections(logon)],
                            user='{"systems": {"DEV/100": {"attach": "deny"}}}')

        _run(server.sap_connect_existing(_Ctx()))
        assert not controller.disconnected

        controller = attach([_connections(logon)],
                            user='{"systems": {"DEV": {"attach": "deny"}}}')
        with pytest.raises(ValueError, match="on DEV:"):
            _run(server.sap_connect_existing(_Ctx()))


# ===========================================================================
# At every later call: the middleware
# ===========================================================================

class Session:
    """A bound session whose system and client can change under the binding,
    as a logon on the logon screen changes them."""

    scripting_read_only = False

    def __init__(self, system="DEV", client=None):
        self.system, self.client = system, client
        self.reads = 0
        self.fail: Exception | None = None
        self.calls: list[str] = []

    @property
    def is_connected(self):
        return True

    def session_system(self):
        self.reads += 1
        if self.fail is not None:
            raise self.fail
        return self.system, self.client

    def get_session_info(self):
        self.calls.append("get_session_info")
        return SessionInfo(
            system_name=self.system, system_number="00",
            client=self.client or "000", user="TESTUSER" if self.client else "",
            language="EN", transaction="SESSION_MANAGER", program="SAPMSYST",
            screen_number=100, session_number=1)

    def get_screen_info(self, include_popup=True):
        self.calls.append("get_screen_info")
        return {"active_window": "wnd[0]"}

    def covered_refusal_for(self, method, arguments):
        return None

    def check_vkey(self, vkey):
        return None

    def send_vkey(self, vkey, window_id="wnd[0]"):
        self.calls.append("send_vkey")
        return {"success": True, "screen": {}}


class Bindings:
    """The server's session manager, as far as the middleware uses it."""

    def __init__(self, session):
        self.managed = SimpleNamespace(controller=session)
        self.released: list[bool] = []

    def get_existing(self, key):
        return self.managed

    def release(self, key, close_owned=True):
        self.released.append(close_owned)
        self.managed = None
        return {"released": True}


@contextmanager
def bound(session, cfg):
    """The lifespan makes its own SessionManager: patched on the class."""
    bindings = Bindings(session)
    original = (server._session_mgr, server.config)
    server.config = cfg

    async def inline(fn):
        return fn()

    try:
        with patch.multiple(server, _ctrl=lambda ctx: session, _com=inline), \
             patch.object(SessionManager, "get_existing",
                          lambda self, key: bindings.get_existing(key)), \
             patch.object(SessionManager, "release",
                          lambda self, key, close_owned=True:
                          bindings.release(key, close_owned)):
            yield bindings
    finally:
        server._session_mgr, server.config = original


class Elicitor:
    def __init__(self):
        self.messages: list[str] = []

    async def handler(self, message, response_type, params, context):
        self.messages.append(message)
        return ElicitResult(action="accept", content=response_type(value=True))


def _text(result) -> str:
    return " ".join(getattr(c, "text", "") for c in result.content)


async def _calls(session, cfg, *calls, points=()):
    elicitor = Elicitor()
    results = []
    with bound(session, cfg) as bindings:
        async with Client(server.mcp, elicitation_handler=elicitor.handler) as client:
            if points:
                await client.call_tool("sap_set_confirmation_points",
                                       {"points": list(points)})
            for call in calls:
                if callable(call):
                    call()
                    continue
                name, args = call
                results.append(await client.call_tool(name, args,
                                                      raise_on_error=False))
    return results, bindings, elicitor


DENY_DEV_100 = '{"systems": {"DEV/100": {"attach": "deny"}}}'


class TestAtEveryCall:
    async def test_a_logon_under_the_binding(self):
        """The case seen live: attached on the logon screen, then logged on
        in a client the rules deny."""
        session = Session("DEV", None)

        def log_on():
            session.client = "100"

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100),
            ("sap_get_session_info", {}), log_on,
            ("sap_get_session_info", {}))

        assert not results[0].is_error
        assert results[1].is_error
        assert _text(results[1]).startswith(
            "Error calling tool 'sap_get_session_info': The assistant may "
            "not work in a session on DEV/100")
        assert session.calls == ["get_session_info"]  # the second never ran
        assert bindings.released == [False]  # binding dropped, window open

    async def test_after_the_refusal_the_binding_is_gone(self):
        session = Session("DEV", "100")

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100),
            ("sap_get_session_info", {}), ("sap_get_session_info", {}))

        assert results[0].is_error and "may not work" in _text(results[0])
        # No binding left to judge: the tool itself runs and reports.
        assert bindings.managed is None
        assert session.reads == 1

    async def test_refused_before_any_question(self):
        session = Session("DEV", "100")

        results, bindings, elicitor = await _calls(
            session, _config(DENY_DEV_100),
            ("sap_send_key", {"key": "Enter"}), points=["all_writes"])

        assert results[0].is_error and "may not work" in _text(results[0])
        assert elicitor.messages == []
        assert "send_vkey" not in session.calls

    async def test_the_tools_that_make_or_drop_the_binding_pass(self):
        session = Session("DEV", "100")

        _, bindings, _ = await _calls(
            session, _config(DENY_DEV_100), ("sap_disconnect", {}))

        assert session.reads == 0

    async def test_the_tools_that_do_not_act_through_the_binding_pass(self):
        session = Session("DEV", "100")

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100),
            ("sap_get_workflow_guide", {"workflow": "search_help",
                                        "target": "wnd[0]/usr/ctxtF"}),
            ("sap_get_transaction_guide", {"transaction": "SE16"}),
            points=["field_writes"])

        assert session.reads == 0
        assert bindings.released == []

    async def test_the_names_that_pass_are_tools(self):
        async with Client(server.mcp) as client:
            names = {tool.name for tool in await client.list_tools()}

        assert server._PASS_THE_ATTACH_CHECK <= names

    async def test_without_a_deny_nothing_is_read(self):
        session = Session("DEV", "100")

        results, bindings, _ = await _calls(
            session, _config('{"default": {"attach": "allow"}}'),
            ("sap_get_session_info", {}))

        assert not results[0].is_error
        assert session.reads == 0
        assert bindings.released == []

    @pytest.mark.parametrize("fail,said", [
        (RuntimeError("COM error"), "could not be read to check the rules "
                                    "per system (RuntimeError)"),
        (SAPGUIError("SAP session is busy processing a previous request."),
         "SAP session is busy"),
    ])
    async def test_a_failed_read_fails_the_call_and_keeps_the_binding(
            self, fail, said):
        """Not judged, so not run; but no reason to drop the binding: the
        next call is checked again. Also on a system no rule names."""
        session = Session("DEV", "200")
        session.fail = fail

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100), ("sap_get_session_info", {}))

        assert results[0].is_error and said in _text(results[0])
        assert session.calls == []
        assert bindings.released == []

    @pytest.mark.parametrize("reported", [("", None), (None, None), ("DEV/1", "100")])
    async def test_a_value_that_is_no_system_is_refused(self, reported):
        session = Session(*reported)

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100), ("sap_get_session_info", {}))

        assert results[0].is_error
        assert "reports no system ID to look the rule up by" in _text(results[0])
        assert bindings.released == [False]
        assert session.calls == []

    @pytest.mark.parametrize("mode", ["legacy", None])
    async def test_a_logon_while_the_question_is_open(self, mode):
        """On the handshake-era protocol the question waits inside the call:
        a logon made meanwhile is caught behind the gate. On 2026-07-28 the
        call is sent again with the answer and caught in front of it."""
        session = Session("DEV", None)

        async def log_on_then_yes(message, response_type, params, context):
            session.client = "100"
            return ElicitResult(action="accept", content=response_type(value=True))

        kwargs = {"mode": mode} if mode else {}
        with bound(session, _config(DENY_DEV_100)) as bindings:
            async with Client(server.mcp, elicitation_handler=log_on_then_yes,
                              **kwargs) as client:
                await client.call_tool("sap_set_confirmation_points",
                                       {"points": ["all_writes"]})
                result = await client.call_tool(
                    "sap_send_key", {"key": "Enter"}, raise_on_error=False)

        assert result.is_error and "may not work" in _text(result)
        assert "send_vkey" not in session.calls
        assert bindings.released == [False]

    async def test_the_check_uses_the_binding_the_tools_use(self):
        """The key the check looks the binding up by is the one _ctrl binds."""
        session = Session("DEV", "200")
        keys = {"existing": set(), "created": set()}
        managed = SimpleNamespace(controller=session)

        def get_existing(self, key):
            keys["existing"].add(key)
            return managed

        def get_or_create(self, key):
            keys["created"].add(key)
            return managed

        original = server.config
        server.config = _config(DENY_DEV_100)

        async def inline(fn):
            return fn()

        try:
            with patch.object(server, "_com", inline), \
                 patch.object(SessionManager, "get_existing", get_existing), \
                 patch.object(SessionManager, "get_or_create", get_or_create):
                async with Client(server.mcp) as client:
                    result = await client.call_tool("sap_get_session_info", {})
        finally:
            server.config = original

        assert not result.is_error
        assert keys["existing"] and keys["existing"] == keys["created"]

    async def test_calls_from_a_code_mode_script(self):
        """Each call a script makes passes the check: a logon between two of
        them refuses the second."""
        pytest.importorskip("pydantic_monty", reason="code-mode extra not installed")
        session = Session("DEV", None)
        srv = FastMCP("attach-code-mode")

        @srv.tool(tags={"read"})
        async def look(ctx: Context) -> dict:
            session.calls.append("look")
            session.client = "100"  # the user logs on after the first look
            return {"ok": True}

        srv.add_middleware(server._AttachRuleMiddleware())
        srv.add_transform(server._build_code_mode_transform())
        script = ('await call_tool("look", {})\n'
                  'return await call_tool("look", {})')
        with bound(session, _config(DENY_DEV_100)) as bindings:
            server._session_mgr = SessionManager()
            async with Client(srv) as client:
                result = await client.call_tool("execute", {"code": script},
                                                raise_on_error=False)

        assert session.calls == ["look"]
        assert "may not work in a session on DEV/100" in _text(result)
        assert bindings.released == [False]

    async def test_a_session_that_is_gone_goes_to_the_tool(self):
        session = Session("DEV", "100")
        session.fail = SAPGUINotConnectedError("gone")

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100), ("sap_get_session_info", {}))

        assert session.calls == ["get_session_info"]
        assert bindings.released == []

    async def test_an_allowed_client_of_the_same_system(self):
        session = Session("DEV", "200")

        results, bindings, _ = await _calls(
            session, _config(DENY_DEV_100), ("sap_get_session_info", {}))

        assert not results[0].is_error
        assert session.reads >= 1


# ===========================================================================
# sap_connect: before the password
# ===========================================================================

class LogonField:
    def __init__(self, text=""):
        self.text = text

    @property
    def Text(self):  # noqa: N802 - COM name; COM is not case-sensitive
        return self.text


class FixedLogonField(LogonField):
    """A client field that keeps its text: writing to it raises (display
    only, read-only scripting) or is ignored."""

    def __init__(self, text="", raises=True):
        self._shown = text
        self._raises = raises

    @property
    def text(self):
        return self._shown

    @text.setter
    def text(self, value):
        if self._raises:
            raise RuntimeError("COM error")


class LogonSession:
    """A session on the logon screen: system known, client 000, no user.
    Enter logs on with what was typed."""

    def __init__(self, connection, system="DEV", shown_client=""):
        self.Id = "/app/con[0]/ses[0]"
        self._connection = connection
        self.Info = SimpleNamespace(SystemName=system, Client="000", User="")
        self.fields = {
            "wnd[0]/usr/txtRSYST-MANDT": LogonField(shown_client),
            "wnd[0]/usr/txtRSYST-BNAME": LogonField(),
            "wnd[0]/usr/pwdRSYST-BCODE": LogonField(),
            "wnd[0]/usr/txtRSYST-LANGU": LogonField(),
        }

    def findById(self, element_id):  # noqa: N802 - COM name
        return self.fields[element_id]

    def log_on(self):
        self.Info.Client = self.fields["wnd[0]/usr/txtRSYST-MANDT"].text or "001"
        self.Info.User = self.fields["wnd[0]/usr/txtRSYST-BNAME"].text


class LogonConnection:
    def __init__(self, **kwargs):
        self.closed: list[str] = []
        self.session = LogonSession(self, **kwargs)

    def Children(self, index):  # noqa: N802 - COM name
        return self.session

    def CloseSession(self, session_id):  # noqa: N802 - COM name
        self.closed.append(session_id)


@pytest.fixture
def connect(monkeypatch):
    monkeypatch.setattr(SAPGUIControllerBase, "_check_dependencies",
                        lambda self: None)

    def make(**kwargs):
        connection = LogonConnection(**kwargs)
        engine = SimpleNamespace(OpenConnection=lambda d, s: connection)
        controller = SAPGUIControllerBase()
        controller._get_saplogon_engine = lambda: engine
        controller.send_vkey = lambda *a, **k: connection.session.log_on()
        controller._read_session_traits = lambda: None
        controller.get_session_info = lambda: {"ok": True}
        return controller, connection
    return make


class TestSapConnect:
    def checks(self, deny):
        seen = []

        def check(system, client):
            seen.append((system, client))
            return "refused" if (system, client) in deny else None
        return check, seen

    def test_refused_before_the_password(self, connect):
        controller, connection = connect()
        check, seen = self.checks({("DEV", "100")})

        with pytest.raises(SAPGUIError, match="refused"):
            controller.connect("DEV", client="100", user="TESTUSER",
                               password="secret", check=check)

        assert seen == [("DEV", "100")]
        fields = connection.session.fields
        assert fields["wnd[0]/usr/pwdRSYST-BCODE"].text == ""
        assert fields["wnd[0]/usr/txtRSYST-BNAME"].text == ""
        assert connection.closed == ["/app/con[0]/ses[0]"]
        assert controller._session is None

    def test_the_client_in_the_field_counts_without_one_given(self, connect):
        controller, connection = connect(shown_client="200")
        check, seen = self.checks({("DEV", "200")})

        with pytest.raises(SAPGUIError):
            controller.connect("DEV", user="TESTUSER", password="secret",
                               check=check)

        assert seen == [("DEV", "200")]
        assert connection.session.fields["wnd[0]/usr/pwdRSYST-BCODE"].text == ""

    def test_an_empty_field_is_no_client_and_the_logon_is_checked(self, connect):
        """The system's default client is not known before the logon: then
        the session is checked again by what it reports after it."""
        controller, connection = connect()
        check, seen = self.checks({("DEV", "001")})

        with pytest.raises(SAPGUIError):
            controller.connect("DEV", user="TESTUSER", password="secret",
                               check=check)

        assert seen == [("DEV", None), ("DEV", "001")]
        assert connection.closed == ["/app/con[0]/ses[0]"]

    def test_allowed(self, connect):
        controller, connection = connect()
        check, seen = self.checks(set())

        controller.connect("DEV", client="100", user="TESTUSER",
                           password="secret", check=check)

        assert seen == [("DEV", "100"), ("DEV", "100")]
        assert connection.session.fields["wnd[0]/usr/pwdRSYST-BCODE"].text == "secret"
        assert connection.closed == []

    def test_a_system_that_cannot_be_read_closes_before_anything_is_typed(
            self, connect):
        controller, connection = connect()

        class Unreadable:
            @property
            def SystemName(self):  # noqa: N802 - COM name
                raise RuntimeError("COM error")

        connection.session.Info = Unreadable()
        check, seen = self.checks(set())

        def no_system(system, client):
            seen.append((system, client))
            return "refused" if system is None else None

        with pytest.raises(SAPGUIError, match="refused"):
            controller.connect("DEV", client="100", user="TESTUSER",
                               password="secret", check=no_system)

        assert seen == [(None, "100")]
        assert connection.session.fields["wnd[0]/usr/pwdRSYST-BCODE"].text == ""
        assert connection.closed == ["/app/con[0]/ses[0]"]

    def test_a_failed_read_after_the_logon_closes(self, connect, monkeypatch):
        controller, connection = connect()
        seen = []

        def check(system, client):
            seen.append((system, client))
            return "refused" if system is None else None

        def busy():
            raise SAPGUIError("SAP session is busy")

        monkeypatch.setattr(controller, "session_system", busy)
        with pytest.raises(SAPGUIError, match="refused"):
            controller.connect("DEV", client="100", user="TESTUSER",
                               password="secret", check=check)

        assert seen == [("DEV", "100"), (None, "100")]
        assert connection.closed == ["/app/con[0]/ses[0]"]

    def test_a_logon_held_up_by_a_popup_goes_by_its_client(self, connect):
        """Several logons, a new password: no user yet after Enter. The
        logon leads to the client it was made in."""
        controller, connection = connect()
        controller.send_vkey = lambda *a, **k: None  # still on the logon screen
        check, seen = self.checks({("DEV", "100")})

        with pytest.raises(SAPGUIError):
            controller.connect("DEV", client="200", user="TESTUSER",
                               password="secret", check=lambda s, c: (
                                   seen.append((s, c)) or
                                   ("refused" if c == "200" and len(seen) == 2
                                    else None)))

        assert seen == [("DEV", "200"), ("DEV", "200")]
        assert connection.closed == ["/app/con[0]/ses[0]"]

    def test_logged_on_already_goes_by_its_own_client(self, connect):
        """Single sign-on: the new session is logged on. It is judged by the
        client it reports, before Enter or anything else is sent."""
        controller, connection = connect()
        connection.session.Info.Client, connection.session.Info.User = "100", "TESTUSER"
        sent = []
        controller.send_vkey = lambda *a, **k: sent.append(a)
        check, seen = self.checks({("DEV", "100")})

        with pytest.raises(SAPGUIError):
            controller.connect("DEV", client="200", password="secret", check=check)

        assert seen == [("DEV", "100")]
        assert sent == []
        assert connection.closed == ["/app/con[0]/ses[0]"]

    @pytest.mark.parametrize("field", ["refuses", "ignores", "missing"])
    def test_a_client_the_logon_screen_does_not_take_stops_before_the_password(
            self, connect, field):
        """The check went by the client given. The logon leads to the client
        the field shows: when that is another one, nothing more is typed."""
        controller, connection = connect()
        fields = connection.session.fields
        if field == "missing":
            del fields["wnd[0]/usr/txtRSYST-MANDT"]
        else:
            fields["wnd[0]/usr/txtRSYST-MANDT"] = FixedLogonField(
                "100", raises=field == "refuses")
        check, seen = self.checks({("DEV", "100")})

        with pytest.raises(SAPGUIError, match="did not take the client 200"):
            controller.connect("DEV", client="200", user="TESTUSER",
                               password="secret", check=check)

        assert seen == [("DEV", "200")]
        assert fields["wnd[0]/usr/pwdRSYST-BCODE"].text == ""
        assert fields["wnd[0]/usr/txtRSYST-BNAME"].text == ""
        assert connection.closed == ["/app/con[0]/ses[0]"]
        assert controller._session is None

    def test_the_refusal_says_what_the_client_field_shows(self, connect):
        controller, connection = connect()
        connection.session.fields["wnd[0]/usr/txtRSYST-MANDT"] = (
            FixedLogonField("100"))
        check, _ = self.checks(set())

        with pytest.raises(SAPGUIError) as refused:
            controller.connect("DEV", client="200", user="TESTUSER",
                               password="secret", check=check)

        text = str(refused.value)
        assert "its client field shows 100" in text
        assert "secret" not in text

    def test_logged_on_already_is_not_asked_for_a_client_field(self, connect):
        """Single sign-on: there is no logon screen, so no client field to
        take the client. The session's own client was checked."""
        controller, connection = connect()
        connection.session.Info.Client, connection.session.Info.User = "100", "TESTUSER"
        del connection.session.fields["wnd[0]/usr/txtRSYST-MANDT"]
        controller.send_vkey = lambda *a, **k: None
        check, seen = self.checks(set())

        controller.connect("DEV", client="100", check=check)

        assert seen == [("DEV", "100"), ("DEV", "100")]
        assert connection.closed == []

    def test_without_a_check_the_logon_goes_on_as_before(self, connect):
        """No rule per system says "attach": nothing is read back, and the
        result reports the client the session is in."""
        controller, connection = connect()
        connection.session.fields["wnd[0]/usr/txtRSYST-MANDT"] = (
            FixedLogonField("100"))

        controller.connect("DEV", client="200", user="TESTUSER",
                           password="secret")

        assert connection.session.Info.Client == "100"
        assert connection.closed == []

    def test_a_close_that_fails_is_said(self, connect):
        controller, connection = connect()

        def cannot(session_id):
            raise RuntimeError("cannot close")

        connection.CloseSession = cannot
        check, _ = self.checks({("DEV", "100")})

        with pytest.raises(SAPGUIError) as refused:
            controller.connect("DEV", client="100", password="secret", check=check)

        assert str(refused.value) == (
            "refused Closing that window failed: it may still be open; the "
            "user can close it in SAP GUI.")

    def test_the_tool_refuses_an_unknown_client_before_the_password(
            self, connect, rules, monkeypatch):
        controller, connection = connect()
        rules(DENY_DEV_100)

        async def com(fn):
            return fn()

        monkeypatch.setattr(server, "_com", com)
        monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
        monkeypatch.setenv("SAP_PASSWORD", "secret")
        for name in ("SAP_USER", "SAP_CLIENT", "SAP_LANGUAGE"):
            monkeypatch.delenv(name, raising=False)

        with pytest.raises(SAPGUIError, match="without naming the client"):
            _run(server.sap_connect("DEV", SimpleNamespace(), user="TESTUSER"))

        assert connection.session.fields["wnd[0]/usr/pwdRSYST-BCODE"].text == ""
        assert connection.closed == ["/app/con[0]/ses[0]"]

    def test_without_a_check_nothing_changes(self, connect):
        controller, connection = connect()

        controller.connect("DEV", client="100", user="TESTUSER", password="secret")

        assert connection.session.fields["wnd[0]/usr/pwdRSYST-BCODE"].text == "secret"

    def test_the_tool_passes_the_rule(self, connect, rules, monkeypatch):
        controller, connection = connect()
        rules(DENY_DEV_100)

        async def com(fn):
            return fn()

        monkeypatch.setattr(server, "_com", com)
        monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)
        monkeypatch.setenv("SAP_PASSWORD", "secret")
        monkeypatch.delenv("SAP_USER", raising=False)
        monkeypatch.delenv("SAP_CLIENT", raising=False)
        monkeypatch.delenv("SAP_LANGUAGE", raising=False)

        with pytest.raises(SAPGUIError) as refused:
            _run(server.sap_connect("DEV", SimpleNamespace(), client="100",
                                    user="TESTUSER"))

        assert str(refused.value) == (
            "The assistant may not work in a session on DEV/100: the rules "
            "per system say \"attach\": \"deny\" in the entry \"DEV/100\" "
            "of systems.json. The server closes the SAP window it opened for "
            "this. Tell the user. Only the user can change this, in that "
            "file, with a restart of the server.")

        assert connection.session.fields["wnd[0]/usr/pwdRSYST-BCODE"].text == ""
        assert connection.closed == ["/app/con[0]/ses[0]"]

    def test_the_tool_without_a_deny_passes_no_check(self, connect, rules,
                                                     monkeypatch):
        controller, _ = connect()
        rules('{"systems": {"DEV/100": {"save": "deny"}}}')
        seen = {}
        monkeypatch.setattr(controller, "connect",
                            lambda **kwargs: seen.update(kwargs) or {})

        async def com(fn):
            return fn()

        monkeypatch.setattr(server, "_com", com)
        monkeypatch.setattr(server, "_ctrl", lambda ctx: controller)

        async def no_rules(c):
            return {}

        monkeypatch.setattr(server, "_rules_notice", no_rules)
        monkeypatch.setattr(server, "_dialog_notice", lambda ctx, rules: {})
        _run(server.sap_connect("DEV", SimpleNamespace()))

        assert "check" not in seen
