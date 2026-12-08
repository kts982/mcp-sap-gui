"""A transaction code in a namespace, and the command prefix in front of it.

SAP takes one prefix (/n, /o, /*) off a command and reads the rest as the
code; ``StartTransaction`` takes its argument as the code. Seen on SAP GUI
8.10 PL1:

- ``/n/nSE11`` in the command field: "Transaction /NSE11 is unknown".
- ``/n/OPT/XX01``: "Transaction /OPT/XX01 is unknown".
- ``/OPT/XX01`` without a prefix: a new session, "Transaction PT/XX01 is
  unknown" (read as /o and PT/XX01).
- ``/NFM/XX01`` without a prefix: "Transaction FM/XX01 is unknown".
- ``StartTransaction("/nSE11")``: "Transaction /NSE11 is unknown".

The server stripped every leading prefix, so for a namespace that starts
with N or O it checked another code than the one that started:
``/n/OPT/VIM_WP`` was checked as ``PT/VIM_WP``. These tests pin that the code
the policy checks is the code SAP starts.
"""

import re
from unittest.mock import MagicMock

import pytest

import mcp_sap_gui.server as srv_mod
from mcp_sap_gui.models import (
    _is_namespaced_code,
    _split_command_prefix,
    _strip_tcode_prefix,
)
from mcp_sap_gui.sap_controller import SAPGUIController
from mcp_sap_gui.session_manager import SessionManager

OKCD = "wnd[0]/tbar[0]/okcd"


@pytest.fixture
def srv():
    srv_mod._session_mgr = SessionManager()
    srv_mod.config = srv_mod.ServerConfig()
    yield srv_mod
    srv_mod._session_mgr.shutdown()
    srv_mod.config = srv_mod.ServerConfig()


def controller_with_session():
    controller = SAPGUIController()
    controller._session = MagicMock(Busy=False)
    controller._session.Info.Transaction = "SESSION_MANAGER"
    controller._connection = None
    return controller


def sent(tcode, *, start_transaction_fails=False):
    """What execute_transaction sends for *tcode*: ("start", code) for
    StartTransaction, ("okcd", text) for the command field."""
    controller = controller_with_session()
    okcd = MagicMock()
    okcd.text = None
    window = MagicMock()
    controller._session.findById.side_effect = (
        lambda element_id: okcd if "okcd" in element_id else window
    )
    if start_transaction_fails:
        controller._session.StartTransaction.side_effect = Exception("no")
    controller.get_screen_info = MagicMock(return_value={})
    controller._on_embedded_start_screen = MagicMock(return_value=False)
    controller._rebind_after_new_session = MagicMock(return_value=False)

    result = controller.execute_transaction(tcode)

    if okcd.text is not None:
        return ("okcd", okcd.text), result
    (code,), _ = controller._session.StartTransaction.call_args
    return ("start", code), result


def sap_starts(route, text):
    """The code SAP tries to start, as seen live (module docstring)."""
    if route == "start":
        return text.strip().upper()
    match = re.match(r"/(?:N|O|\*)\s*", text.strip(), re.IGNORECASE)
    rest = text.strip()[match.end():] if match else text.strip()
    return rest.strip().upper()


def can_be_a_code(code):
    """False for what SAP answers "unknown" to whatever the system holds: a
    slash is the mark of a namespace, so it stands at the start and once
    more, around a name of two characters or more."""
    if "/" not in code:
        return bool(code)
    return _is_namespaced_code(code)


# ===========================================================================
# The parts
# ===========================================================================

class TestNamespacedCode:
    @pytest.mark.parametrize("text", [
        "/SCWM/MON", "/scwm/mon", "/OPT/VIM_WP", "/NFM/TX01", "/N4C/X", "/OSP/A",
        "/1BCDWB/X", "/UI5/APP_INDEX", "/BI0/X", "/NA/B", "/SAPAPO/F-02",
        "/SCWM/MC=1",
    ])
    def test_is(self, text):
        assert _is_namespaced_code(text) is True

    @pytest.mark.parametrize("text", [
        "MM03", "SE38", "", "/", "/N", "/NSE38", "/OSE38", "/*SE38", "/I",
        "/N/SCWM/MON", "/O/SCWM/MON", "/*/SCWM/MON", "/n/x", "/SCWM/", "/SCWM",
        "//MON", "/SCWM//MON", "/SCWM/MON/X", "/SC WM/MON", "/SCWM/MO N",
        "/SCWM/*", "/S*/MON", "/SCWM/MON;X", "PT/VIM_WP", " /SCWM/MON",
        "/SCWM/MON ",
    ])
    def test_is_not(self, text):
        assert _is_namespaced_code(text) is False


class TestSplit:
    @pytest.mark.parametrize("text,prefix,code", [
        ("MM03", "", "MM03"),
        ("/nMM03", "/n", "MM03"),
        ("/NMM03", "/N", "MM03"),
        ("/oMM03", "/o", "MM03"),
        ("/*MM03", "/*", "MM03"),
        ("/n MM03", "/n", "MM03"),
        ("  /n  MM03  ", "/n", "MM03"),
        ("/n", "/n", ""),
        # A code in a namespace has no prefix, whatever its first letter.
        ("/SCWM/MON", "", "/SCWM/MON"),
        ("/OPT/VIM_WP", "", "/OPT/VIM_WP"),
        ("/NFM/TX01", "", "/NFM/TX01"),
        ("/nfm/tx01", "", "/nfm/tx01"),
        # One prefix in front of one.
        ("/n/SCWM/MON", "/n", "/SCWM/MON"),
        ("/n/OPT/VIM_WP", "/n", "/OPT/VIM_WP"),
        ("/N/NFM/TX01", "/N", "/NFM/TX01"),
        ("/o/OPT/VIM_WP", "/o", "/OPT/VIM_WP"),
        ("/*/NFM/TX01", "/*", "/NFM/TX01"),
        ("/n /OPT/VIM_WP", "/n", "/OPT/VIM_WP"),
        # Exactly one prefix comes off.
        ("/n/nSE38", "/n", "/nSE38"),
        ("/n/NSE38", "/n", "/NSE38"),
        ("/N/n/SCWM/MON", "/N", "/n/SCWM/MON"),
        ("/o/*SE38", "/o", "/*SE38"),
        # No prefix and no namespace.
        ("/I", "", "/I"),
        ("/XYZ", "", "/XYZ"),
    ])
    def test_split(self, text, prefix, code):
        assert _split_command_prefix(text) == (prefix, code)
        assert _strip_tcode_prefix(text) == code


# ===========================================================================
# What the policy checks
# ===========================================================================

class TestNormalizer:
    @pytest.mark.parametrize("raw,canonical", [
        # A namespace that starts with N or O: the point of the fix.
        ("/n/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/N/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/o/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/*/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/n /opt/vim_wp", "/OPT/VIM_WP"),
        ("/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/n/NFM/TX01", "/NFM/TX01"),
        ("/N/NFM/TX01", "/NFM/TX01"),
        ("/NFM/TX01", "/NFM/TX01"),
        ("/nfm/tx01", "/NFM/TX01"),
        ("/n/N4C/X1", "/N4C/X1"),
        ("/n/OSP/A_B", "/OSP/A_B"),
        ("=/n/OPT/VIM_WP", "/OPT/VIM_WP"),
        # Other namespaces, as before.
        ("/SCWM/MON", "/SCWM/MON"),
        ("/n/SCWM/MON", "/SCWM/MON"),
        ("/o/SCWM/MON", "/SCWM/MON"),
        ("/*/SCWM/MON", "/SCWM/MON"),
        ("/n/1BCDWB/X", "/1BCDWB/X"),
        # No namespace, as before: every prefix comes off.
        ("MM03", "MM03"),
        ("/nSE38", "SE38"),
        ("/oSE38", "SE38"),
        ("/*SE38", "SE38"),
        ("/n/nSE38", "SE38"),
        ("/n/NSE38", "SE38"),
        ("/o/nSE38", "SE38"),
        ("/n/n/SCWM/MON", "/SCWM/MON"),
        ("/n/N/SCWM/MON", "/SCWM/MON"),
        ("/nex", "EX"),
        ("/nend", "END"),
        ("/i", "/I"),
        ("/i3", "/I"),
        ("/n/i", "/I"),
        ("F-02", "F-02"),
    ])
    def test_canonical_code(self, raw, canonical):
        assert srv_mod._normalize_transaction_code(raw) == canonical

    @pytest.mark.parametrize("raw", ["", "  ", "/n", "/o", "/*", "/n/n", "%PC"])
    def test_what_names_no_code_stays_refused(self, raw):
        with pytest.raises(ValueError):
            srv_mod._normalize_transaction_code(raw)


class TestPolicyForANamespaceWithNOrO:
    CALLS = ["/n/OPT/VIM_WP", "/N/OPT/VIM_WP", "/o/OPT/VIM_WP", "/*/OPT/VIM_WP",
             "/OPT/VIM_WP", "/opt/vim_wp", "/n /OPT/VIM_WP"]

    @pytest.mark.parametrize("call", CALLS)
    @pytest.mark.parametrize("entry", ["/OPT/*", "/OPT/VIM_WP", "/n/OPT/VIM_WP",
                                       "/opt/vim*", "/*/VIM_WP", "/*"])
    def test_a_block_entry_blocks(self, srv, entry, call):
        srv.config = srv.ServerConfig(blocked_transactions=[entry])

        with pytest.raises(ValueError, match="Transaction /OPT/VIM_WP is blocked"):
            srv._enforce_transaction_policy(call)

    @pytest.mark.parametrize("call", CALLS)
    @pytest.mark.parametrize("entry", ["/OPT/*", "/OPT/VIM_WP", "/n/OPT/VIM_WP"])
    def test_an_allow_entry_opens_it_under_an_allowlist(self, srv, entry, call):
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=[entry])

        assert srv._enforce_transaction_policy(call) == "/OPT/VIM_WP"
        with pytest.raises(ValueError, match="blocked"):
            srv._enforce_transaction_policy("/n/OPT/OTHER" if "*" not in entry
                                            else "/n/OPX/VIM_WP")

    @pytest.mark.parametrize("call", CALLS)
    def test_the_older_allowlist_of_exact_codes(self, srv, call):
        srv.config = srv.ServerConfig(allowed_transactions=["/OPT/VIM_WP", "MM03"])

        assert srv._enforce_transaction_policy(call) == "/OPT/VIM_WP"
        with pytest.raises(ValueError, match="not in the allowed transaction list"):
            srv._enforce_transaction_policy("/n/OPT/OTHER")

    def test_an_entry_is_stored_under_the_full_code(self, srv):
        # Before, entry and call were both misread as PT/VIM_WP, so an entry
        # with the full code matched and a pattern did not.
        srv.config = srv.ServerConfig(
            blocked_transactions=["/OPT/VIM_WP", "/n/NFM/TX01", "/OPT/A*"],
            allowed_transactions=["/OPT/VIM_WP", "/nfm/tx01"])

        assert srv.config.blocked_transactions == [
            "/OPT/VIM_WP", "/NFM/TX01", "/OPT/A*"]
        assert srv.config.allowed_transactions == ["/OPT/VIM_WP", "/NFM/TX01"]

    def test_a_pattern_for_the_misread_name_no_longer_matches(self, srv):
        srv.config = srv.ServerConfig(blocked_transactions=["PT/*", "FM/*"])

        assert srv._enforce_transaction_policy("/n/OPT/VIM_WP") == "/OPT/VIM_WP"
        assert srv._enforce_transaction_policy("/n/NFM/TX01") == "/NFM/TX01"

    @pytest.mark.parametrize("namespace", ["NFM", "N4C", "OSP", "OTX", "NA", "O1"])
    def test_other_namespaces_with_n_or_o(self, srv, namespace):
        srv.config = srv.ServerConfig(blocked_transactions=[f"/{namespace}/*"])

        for call in (f"/n/{namespace}/TX01", f"/N/{namespace}/TX01",
                     f"/{namespace}/TX01", f"/o/{namespace}/tx01"):
            with pytest.raises(ValueError, match=f"/{namespace}/TX01 is blocked"):
                srv._enforce_transaction_policy(call)
        assert srv._enforce_transaction_policy("/n/SCWM/MON") == "/SCWM/MON"

    def test_scwm_is_read_as_before(self, srv):
        srv.config = srv.ServerConfig(blocked_transactions=["/SCWM/R*"],
                                      allowed_exceptions=["/SCWM/RFUI"])

        for call in ("/n/SCWM/RFUI", "/SCWM/RFUI", "/o/scwm/rfui"):
            assert srv._enforce_transaction_policy(call) == "/SCWM/RFUI"
        for call in ("/n/SCWM/RDOCK", "/SCWM/RDOCK", "/*/SCWM/RDOCK"):
            with pytest.raises(ValueError, match="/SCWM/RDOCK is blocked"):
                srv._enforce_transaction_policy(call)
        assert srv._enforce_transaction_policy("/n/SCWM/MON") == "/SCWM/MON"

    @pytest.mark.parametrize("call", ["/n/nSU01", "/n/NSU01", "/o/nSU01",
                                      "/*/nSU01", "/n/n/nSU01", "/n /nSU01"])
    def test_a_doubled_prefix_stays_blocked(self, srv, call):
        # SAP answers "Transaction /NSU01 is unknown" to these. The check is
        # kept: it costs nothing and does not depend on that.
        with pytest.raises(ValueError, match="Transaction SU01 is blocked"):
            srv._enforce_transaction_policy(call)


# ===========================================================================
# What is sent
# ===========================================================================

class TestWhatIsSent:
    @pytest.mark.parametrize("tcode,expected", [
        ("MM03", ("start", "MM03")),
        ("/nMM03", ("start", "MM03")),
        ("/NMM03", ("start", "MM03")),
        ("/n MM03", ("start", "MM03")),
        ("/SCWM/MON", ("start", "/SCWM/MON")),
        ("/n/SCWM/MON", ("start", "/SCWM/MON")),
        # A namespace that starts with N: one /n comes off, not two.
        ("/n/NFM/TX01", ("start", "/NFM/TX01")),
        ("/N/NFM/TX01", ("start", "/NFM/TX01")),
        ("/NFM/TX01", ("start", "/NFM/TX01")),
        # A namespace that starts with O is no /o: no new session.
        ("/OPT/VIM_WP", ("start", "/OPT/VIM_WP")),
        ("/opt/vim_wp", ("start", "/opt/vim_wp")),
        ("/n/OPT/VIM_WP", ("start", "/OPT/VIM_WP")),
        # The prefixes that need the command field keep it.
        ("/oMM03", ("okcd", "/oMM03")),
        ("/o/OPT/VIM_WP", ("okcd", "/o/OPT/VIM_WP")),
        ("/*MM03", ("okcd", "/*MM03")),
        ("/*/NFM/TX01", ("okcd", "/*/NFM/TX01")),
        ("/n", ("okcd", "/n")),
        # A second prefix is not taken off: SAP answers "unknown".
        ("/n/nSE38", ("start", "/nSE38")),
        ("/n/NSE38", ("start", "/NSE38")),
        ("/N/nSE38", ("start", "/nSE38")),
    ])
    def test_route_and_code(self, tcode, expected):
        assert sent(tcode)[0] == expected

    @pytest.mark.parametrize("tcode,code", [
        ("/n/OPT/VIM_WP", "/OPT/VIM_WP"), ("/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/n/NFM/TX01", "/NFM/TX01"), ("/nMM03", "MM03"), ("MM03", "MM03"),
        ("/o/OPT/VIM_WP", "/OPT/VIM_WP"),
    ])
    def test_the_result_names_the_code(self, tcode, code):
        assert sent(tcode)[1]["transaction"] == code

    def test_a_namespace_with_o_opens_no_new_session(self):
        _, result = sent("/OPT/VIM_WP")

        assert "new_session_bound" not in result
        assert "new_session_bound" in sent("/o/OPT/VIM_WP")[1]

    @pytest.mark.parametrize("tcode,typed", [
        ("MM03", "/nMM03"),
        ("/nMM03", "/nMM03"),
        ("/n/SCWM/MON", "/n/SCWM/MON"),
        # Typed as it is, the command field would not start these.
        ("/SCWM/MON", "/n/SCWM/MON"),
        ("/OPT/VIM_WP", "/n/OPT/VIM_WP"),
        ("/NFM/TX01", "/n/NFM/TX01"),
        # No namespace and no prefix: typed as it came, as before.
        ("/i", "/i"),
        ("/XYZ", "/XYZ"),
        ("/n/nSE38", "/n/nSE38"),
    ])
    def test_the_command_field_fallback_types_the_prefix(self, tcode, typed):
        assert sent(tcode, start_transaction_fails=True)[0] == ("okcd", typed)


# ===========================================================================
# The code the policy checks is the code SAP starts
# ===========================================================================

PREFIXES = ["", "/n", "/N", "/o", "/O", "/*", "/n ", "/o  ", "/n/n", "/n/N",
            "/N/n", "/n/o", "/o/n", "/*/n", "/n/*", "/o/o", "/n/n/n", "=/n"]
CODES = ["SE38", "MM03", "F-02", "/SCWM/MON", "/OPT/VIM_WP", "/NFM/TX01",
         "/N4C/X1", "/OSP/A_B", "/1BCDWB/X", "/NA/B", "/ON/X", "/opt/vim_wp"]
MATRIX = [prefix + code for prefix in PREFIXES for code in CODES]


class TestCheckedIsStarted:
    @pytest.mark.parametrize("tcode", [t for t in MATRIX if not t.startswith("=")])
    def test_sap_execute_transaction(self, srv, tcode):
        """Block exactly the code SAP would start: the call is refused."""
        (route, text), _ = sent(tcode)
        started = sap_starts(route, text)
        checked = srv._normalize_transaction_code(tcode)

        if can_be_a_code(started):
            assert checked == started
            srv.config = srv.ServerConfig(blocked_transactions=[started])
            with pytest.raises(ValueError, match="blocked"):
                srv._enforce_transaction_policy(tcode)
        else:
            # SAP answers "unknown" (a slash that marks no namespace). The
            # check then names a real code, which costs nothing.
            assert can_be_a_code(checked) and checked != started

    @pytest.mark.parametrize("value", MATRIX)
    def test_a_value_written_into_the_command_field(self, srv, value):
        """Block exactly the code SAP would start: the write is refused."""
        text = value.lstrip("=")
        started = sap_starts("okcd", text)
        if not can_be_a_code(started):
            return
        srv.config = srv.ServerConfig(blocked_transactions=[started])
        assert srv.config.policy.block == [started]

        with pytest.raises(ValueError, match="blocked"):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value", MATRIX)
    def test_an_allowlist_holds_for_the_command_field(self, srv, value):
        """Allow everything but the code SAP would start: refused."""
        started = sap_starts("okcd", value.lstrip("="))
        if not can_be_a_code(started):
            return
        others = sorted({sap_starts("okcd", c) for c in CODES} - {started})
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=others)

        with pytest.raises(ValueError, match="blocked"):
            srv._check_okcode_bypass(OKCD, value)


class TestCommandField:
    """Typed into the command field, a code in a namespace that starts with N
    or O is read by SAP as a prefix and the rest."""

    def test_both_readings_have_to_be_permitted(self, srv):
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=["/OPT/*"])

        srv._check_okcode_bypass(OKCD, "/n/OPT/VIM_WP")
        srv._check_okcode_bypass(OKCD, "/o/OPT/VIM_WP")
        with pytest.raises(ValueError) as caught:
            srv._check_okcode_bypass(OKCD, "/OPT/VIM_WP")

        assert str(caught.value) == (
            "Command field value '/OPT/VIM_WP' is blocked by security policy: "
            "SAP reads it as a prefix and the code PT/VIM_WP, not as "
            "/OPT/VIM_WP, and the transaction policy does not permit "
            "PT/VIM_WP. Write /n/OPT/VIM_WP to start /OPT/VIM_WP."
        )

    def test_with_field_values_both_readings_count_too(self, srv):
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=["/OPT/*"])

        srv._check_okcode_bypass(OKCD, "/*/OPT/VIM_WP BUKRS=1000")
        with pytest.raises(ValueError, match="the code PT/VIM_WP, not as "):
            srv._check_okcode_bypass(OKCD, "/OPT/VIM_WP BUKRS=1000")

    def test_the_second_reading_can_be_the_blocked_one(self, srv):
        # /NSU/X1 without a prefix is /n and SU/X1 for SAP.
        srv.config = srv.ServerConfig(blocked_transactions=["SU*"])

        srv._check_okcode_bypass(OKCD, "/n/NSU/X1")
        with pytest.raises(ValueError, match="does not permit SU/X1"):
            srv._check_okcode_bypass(OKCD, "/NSU/X1")

    def test_with_the_default_policy_the_write_goes_through(self, srv):
        for value in ("/OPT/VIM_WP", "/NFM/TX01", "/n/OPT/VIM_WP", "/SCWM/MON",
                      "/n/SCWM/MON", "MM03", "/nMM03"):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value", ["/OPT/VIM_WP", "/n/OPT/VIM_WP",
                                       "/o/OPT/VIM_WP", "/*/OPT/VIM_WP"])
    def test_a_blocked_namespace_is_refused_in_every_spelling(self, srv, value):
        srv.config = srv.ServerConfig(blocked_transactions=["/OPT/*"])

        with pytest.raises(ValueError, match="/OPT/VIM_WP is blocked"):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value,code", [
        ("/*/OPT/VIM_WP BUKRS=1000", "/OPT/VIM_WP"),
        ("/*/NFM/TX01 X=1;Y=2", "/NFM/TX01"),
        ("/*/SCWM/MON LGNUM=0001", "/SCWM/MON"),
        ("/n/OPT/VIM_WP X=1", "/OPT/VIM_WP"),
        ("/*SU01 X=1", "SU01"),
        ("*SU01", "SU01"),
        ("/n/nSU01 X=1", "SU01"),
    ])
    def test_a_value_with_field_values_names_its_code(self, srv, value, code):
        assert srv._okcode_start_token(value).upper() == code
        srv.config = srv.ServerConfig(blocked_transactions=[code])

        with pytest.raises(ValueError, match=re.escape(f"{code} is blocked")):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value", ["%PC", "&ALL", "BACK", "", "/n", "=%PC"])
    def test_function_codes_are_not_touched(self, srv, value):
        srv.config = srv.ServerConfig(blocked_transactions=["/OPT/*", "SU*"])

        srv._check_okcode_bypass(OKCD, value)

    def test_another_field_is_not_checked(self, srv):
        srv.config = srv.ServerConfig(blocked_transactions=["/OPT/*"])

        srv._check_okcode_bypass("wnd[0]/usr/txtRSRD1-TBMA_VAL", "/OPT/VIM_WP")
