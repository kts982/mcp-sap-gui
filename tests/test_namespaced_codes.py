"""A transaction code in a namespace, and the command prefix in front of it.

What SAP does, seen on SAP GUI 8.10 PL1:

- The command field takes one prefix (/n, /o, /*) off a value and reads the
  rest as the code: ``/n/nSE11`` answers "Transaction /NSE11 is unknown",
  ``/n/OPT/XX01`` answers "Transaction /OPT/XX01 is unknown".
- It does so with a code in a namespace that was typed without a prefix, too:
  ``/OPT/XX01`` opens a new session that answers "Transaction PT/XX01 is
  unknown", ``/NFM/XX01`` answers "Transaction FM/XX01 is unknown".
- A value with a slash in front that starts with no prefix starts nothing:
  ``/SCWM/XX01`` answers "This function is not possible".
- ``StartTransaction`` takes its argument as the code, letter for letter:
  ``StartTransaction("/nSE11")`` answers "Transaction /NSE11 is unknown".

The server once took every leading /n and /o off, so for a namespace that
starts with N or O it checked another code than the one that started
(``/n/OPT/VIM_WP`` was checked as ``PT/VIM_WP``). A first repair read the
text in two places, and they disagreed again: ``FM/TX01`` was checked as
``FM/TX01`` and started as ``/NFM/TX01``. Now one function reads the text
(``models._split_transaction``): the policy checks the code it returns and
the controller sends the code it returns.

These tests pin that the code the policy checks is the code SAP starts. What
SAP starts comes from ``sap_starts`` below, written from the observations
above; it uses nothing of the server's parsing.
"""

import re
import time
from unittest.mock import MagicMock

import pytest

import mcp_sap_gui.server as srv_mod
from mcp_sap_gui.models import (
    _is_namespaced_code,
    _split_transaction,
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
    StartTransaction, ("okcd", text) for the command field; and its result."""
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
    """The code SAP tries to start, or None when it starts none.

    The model of SAP in these tests, from the module docstring. It shares no
    code with the server: ``StartTransaction`` takes the text as the code;
    the command field takes one prefix off and reads the rest as the code,
    and without a prefix a value with a slash in front starts nothing.
    """
    text = text.strip().upper()
    if route == "start":
        return text or None
    if text[:2] in ("/N", "/O", "/*"):
        return text[2:].strip() or None
    return None if text.startswith("/") else (text or None)


def may_exist(code):
    """Whether an SAP system can hold a transaction of this name, as far as
    these tests know. Only one kind is out: a name with a slash in front
    that names no namespace (/NSE38, /N/SCWM/MON). SAP answered "unknown" to
    /NSE11, and a namespace has a name of two characters or more. A name
    has no space in it either."""
    if not code or any(char.isspace() for char in code):
        return False
    if not code.startswith("/"):
        return True
    name, slash, rest = code[1:].partition("/")
    return len(name) >= 2 and bool(slash) and all(rest.split("/"))


# ===========================================================================
# The parts
# ===========================================================================

class TestNamespacedCode:
    @pytest.mark.parametrize("text", [
        "/SCWM/MON", "/scwm/mon", "/OPT/VIM_WP", "/NFM/TX01", "/N4C/X", "/OSP/A",
        "/1BCDWB/X", "/UI5/APP_INDEX", "/BI0/X", "/NA/B", "/SAPAPO/F-02",
        "/SCWM/MC=1", "/SCWM/MON/X", "/OPT/A/B/C", "/nFM/TX01",
    ])
    def test_is(self, text):
        assert _is_namespaced_code(text) is True

    @pytest.mark.parametrize("text", [
        "MM03", "SE38", "", "/", "/N", "/NSE38", "/OSE38", "/*SE38", "/I",
        "/N/SCWM/MON", "/O/SCWM/MON", "/*/SCWM/MON", "/n/x", "/SCWM/", "/SCWM",
        "//MON", "/SCWM//MON", "/SCWM/MON/", "/SCWM/MON//X", "/SC WM/MON",
        "/SCWM/MO N", "/SCWM/*", "/S*/MON", "/SCWM/MON;X", "PT/VIM_WP",
        "FM/TX01", " /SCWM/MON", "/SCWM/MON ",
    ])
    def test_is_not(self, text):
        assert _is_namespaced_code(text) is False

    def test_a_part_of_a_text(self):
        text = "/n/SCWM/MON X=1"

        assert _is_namespaced_code(text, 2, 11) is True
        assert _is_namespaced_code(text, 0, 11) is False
        assert _is_namespaced_code(text, 2) is False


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
        ("/o", "/o", ""),
        ("", "", ""),
        # A code in a namespace has no prefix, whatever its first letter.
        ("/SCWM/MON", "", "/SCWM/MON"),
        ("/OPT/VIM_WP", "", "/OPT/VIM_WP"),
        ("/NFM/TX01", "", "/NFM/TX01"),
        ("/nfm/tx01", "", "/nfm/tx01"),
        ("/SCWM/MON/X", "", "/SCWM/MON/X"),
        # One prefix in front of one.
        ("/n/SCWM/MON", "/n", "/SCWM/MON"),
        ("/n/OPT/VIM_WP", "/n", "/OPT/VIM_WP"),
        ("/N/NFM/TX01", "/N", "/NFM/TX01"),
        ("/o/OPT/VIM_WP", "/o", "/OPT/VIM_WP"),
        ("/*/NFM/TX01", "/*", "/NFM/TX01"),
        ("/n /OPT/VIM_WP", "/n", "/OPT/VIM_WP"),
        ("/n/OPT/VIM_WP/X", "/n", "/OPT/VIM_WP/X"),
        # More prefixes all come off; the first one is the one that counts.
        ("/n/nSE38", "/n", "SE38"),
        ("/n/NSE38", "/n", "SE38"),
        ("/N/n/SCWM/MON", "/N", "/SCWM/MON"),
        ("/o/*SE38", "/o", "SE38"),
        ("/*/oSE38", "/*", "SE38"),
        ("/n /o /* SE38", "/n", "SE38"),
        ("/n/n", "/n", ""),
        ("/n/O/X", "/n", "/X"),
        # A slash inside a code that has none in front marks no namespace ...
        ("FM/TX01", "", "FM/TX01"),
        ("PT/VIM_WP", "", "PT/VIM_WP"),
        ("/n FM/TX01", "/n", "FM/TX01"),
        ("/*FM/TX01", "/*", "FM/TX01"),
        # ... and what reads as a code in a namespace is one.
        ("/nFM/TX01", "", "/nFM/TX01"),
        ("/oPT/VIM_WP", "", "/oPT/VIM_WP"),
        ("/n/nFM/TX01", "/n", "/nFM/TX01"),
        # Leading "=" signs are dropped; one further in stays.
        ("=MM03", "", "MM03"),
        ("=/nMM03", "/n", "MM03"),
        (" = = /n /OPT/VIM_WP ", "/n", "/OPT/VIM_WP"),
        ("=", "", ""),
        ("/n=MM03", "/n", "=MM03"),
        # No prefix and no namespace.
        ("/I", "", "/I"),
        ("/XYZ", "", "/XYZ"),
        ("/n/i", "/n", "/i"),
        # What follows the code stays with it: the policy refuses the whole.
        ("/*XD03 KUNNR=1", "/*", "XD03 KUNNR=1"),
    ])
    def test_split(self, text, prefix, code):
        assert _split_transaction(text) == (prefix, code)
        assert _strip_tcode_prefix(text) == code

    def test_a_long_text_takes_no_long_time(self):
        # Prefixes come off one at a time. Done by copying the rest each
        # time, that takes a minute for a text of this length: the work has
        # to stay linear.
        text = "/n" * 200_000 + "SE38"
        begin = time.perf_counter()

        assert _split_transaction(text) == ("/n", "SE38")
        assert time.perf_counter() - begin < 5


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
        ("/n/OPT/VIM_WP/X", "/OPT/VIM_WP/X"),
        # Other namespaces, as before.
        ("/SCWM/MON", "/SCWM/MON"),
        ("/n/SCWM/MON", "/SCWM/MON"),
        ("/o/SCWM/MON", "/SCWM/MON"),
        ("/*/SCWM/MON", "/SCWM/MON"),
        ("/n/1BCDWB/X", "/1BCDWB/X"),
        ("/SCWM/MON/X", "/SCWM/MON/X"),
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
        ("=/nSE38", "SE38"),
        ("/nex", "EX"),
        ("/nend", "END"),
        ("/i", "/I"),
        ("/i3", "/I"),
        ("/n/i", "/I"),
        ("F-02", "F-02"),
        # A slash inside, none in front.
        ("FM/TX01", "FM/TX01"),
        ("/n FM/TX01", "FM/TX01"),
        ("/nFM/TX01", "/NFM/TX01"),
    ])
    def test_canonical_code(self, raw, canonical):
        assert srv_mod._normalize_transaction_code(raw) == canonical

    @pytest.mark.parametrize("raw", [
        "", "  ", "/n", "/o", "/*", "/n/n", "=", "%PC", "/n=SE38",
        # Something behind the code: sap_execute_transaction takes a code.
        "SE38 X", "SE38;X", "SE38\nSU01", "/*XD03 KUNNR=1", "/n/SCWM/MON X",
        "/SCWM/", "/SCWM/*",
    ])
    def test_what_names_no_code_stays_refused(self, raw):
        with pytest.raises(ValueError):
            srv_mod._normalize_transaction_code(raw)

    @pytest.mark.parametrize("tcode", [
        "ſE38", "/nſE38", "/nß/X", "/ß1/X", "/ıN/X1",
        "/n/ſCWM/MON",
    ])
    def test_capitals_come_after_the_split(self, tcode):
        # A letter whose capital has another length (sharp s) or is a plain
        # letter (long s, dotless i) must not move the place where the text
        # is split: what is checked is what is sent, in capitals.
        (route, text), _ = sent(tcode)

        assert route == "start"
        assert srv_mod._normalize_transaction_code(tcode) == text.upper()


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

    def test_an_entry_for_the_misread_name_no_longer_matches(self, srv):
        # PT/VIM_WP and FM/TX01 are the names older refusals printed. Plain
        # patterns that caught those names by their first letters (F*, P*)
        # do not catch the full name either.
        srv.config = srv.ServerConfig(blocked_transactions=[
            "PT/*", "FM/*", "PT/VIM_WP", "FM/TX01", "F*", "P*"])

        assert srv._enforce_transaction_policy("/n/OPT/VIM_WP") == "/OPT/VIM_WP"
        assert srv._enforce_transaction_policy("/n/NFM/TX01") == "/NFM/TX01"
        assert srv._enforce_transaction_policy("/NFM/TX01") == "/NFM/TX01"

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
    def test_a_doubled_prefix_is_the_code_behind_it(self, srv, call):
        # Checked as SU01, and SU01 is what the controller would send
        # (TestWhatIsSent).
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
        ("/O MM03", ("okcd", "/OMM03")),
        ("/o/OPT/VIM_WP", ("okcd", "/o/OPT/VIM_WP")),
        ("/*MM03", ("okcd", "/*MM03")),
        ("/*/NFM/TX01", ("okcd", "/*/NFM/TX01")),
        ("/n", ("okcd", "/n")),
        ("/n/n", ("okcd", "/n")),
        ("", ("okcd", "/n")),
        # More than one prefix: the code that was checked goes out, with the
        # first prefix. As written, SAP would answer "/NSE38 is unknown".
        ("/n/nSE38", ("start", "SE38")),
        ("/n/NSE38", ("start", "SE38")),
        ("/N/nSE38", ("start", "SE38")),
        ("/n/oSE38", ("start", "SE38")),
        ("/o/nSU01", ("okcd", "/oSU01")),
        ("/*/oSE38", ("okcd", "/*SE38")),
        # A slash inside a code that has none in front: no /n is put in
        # front before the text is read (FM/TX01 once started /NFM/TX01).
        ("FM/TX01", ("start", "FM/TX01")),
        ("/n FM/TX01", ("start", "FM/TX01")),
        ("/nFM/TX01", ("start", "/nFM/TX01")),
        # A leading "=" is not sent.
        ("=MM03", ("start", "MM03")),
        ("=/nMM03", ("start", "MM03")),
        ("=/oMM03", ("okcd", "/oMM03")),
    ])
    def test_route_and_code(self, tcode, expected):
        assert sent(tcode)[0] == expected

    @pytest.mark.parametrize("tcode,code", [
        ("/n/OPT/VIM_WP", "/OPT/VIM_WP"), ("/OPT/VIM_WP", "/OPT/VIM_WP"),
        ("/n/NFM/TX01", "/NFM/TX01"), ("/nMM03", "MM03"), ("MM03", "MM03"),
        ("/o/OPT/VIM_WP", "/OPT/VIM_WP"), ("/n/nSE38", "SE38"),
        ("FM/TX01", "FM/TX01"), ("=/nMM03", "MM03"), ("/n", ""),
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
        ("=MM03", "/nMM03"),
        ("/n/SCWM/MON", "/n/SCWM/MON"),
        # Typed as it is, the command field would not start these.
        ("/SCWM/MON", "/n/SCWM/MON"),
        ("/OPT/VIM_WP", "/n/OPT/VIM_WP"),
        ("/NFM/TX01", "/n/NFM/TX01"),
        ("/nFM/TX01", "/n/nFM/TX01"),
        # One prefix in front of the code that was checked.
        ("FM/TX01", "/nFM/TX01"),
        ("/n/nSE38", "/nSE38"),
        # A slash in front, no prefix and no namespace: typed as it came.
        ("/i", "/i"),
        ("/XYZ", "/XYZ"),
        ("/n/i", "/n/i"),
    ])
    def test_the_command_field_fallback_types_one_prefix(self, tcode, typed):
        assert sent(tcode, start_transaction_fails=True)[0] == ("okcd", typed)


# ===========================================================================
# The code the policy checks is the code SAP starts
# ===========================================================================

# Command prefixes, alone and in a row. In front of a code from CODES each of
# these is a prefix and nothing else, so what the server should read is known
# without reading the text: the code is the code, the kind is the first prefix.
PREFIXES = ["", "/n", "/N", "/o", "/O", "/*", "/n ", "/o  ", "/n/n", "/n/N",
            "/N/n", "/n/o", "/o/n", "/*/n", "/n/*", "/o/o", "/n/n/n", "/n /o "]
EQUALS = ["=", "=/n", "= /o", "==/*"]
CODES = ["SE38", "MM03", "F-02", "MC=1", "/SCWM/MON", "/OPT/VIM_WP",
         "/NFM/TX01", "/N4C/X1", "/OSP/A_B", "/1BCDWB/X", "/NA/B", "/ON/X",
         "/opt/vim_wp", "/SCWM/MON/X", "/OO/N/O"]
# Texts where prefix and code cannot be told apart by looking at the parts:
# a slash inside a name, letters N and O in every place.
ODD = ["FM/TX01", "PT/VIM_WP", "N/X", "O/N", "/nFM/TX01", "/oPT/VIM_WP",
       "/n FM/TX01", "/o FM/TX01", "/*FM/TX01", "/nN/X", "/nO/N", "/NN/NN",
       "/n/NN/NN", "/ON/ON/ON", "/n/nFM/TX01", "/o/nFM/TX01", "/*/oPT/VIM_WP",
       "/n/n/NFM/TX01", "/N/OPT/VIM_WP", "/o/OPT/VIM_WP", "/nfm/tx01"]


def kind_of(prefix):
    """The first command prefix in a row of them: "/n", "/O", "/*" or ""."""
    return prefix.lstrip("= ")[:2]


def expected_send(prefix, code, start_transaction_fails):
    kind = kind_of(prefix)
    if kind.upper() in ("/O", "/*"):
        return ("okcd", kind + code)
    if start_transaction_fails:
        return ("okcd", "/n" + code)
    return ("start", code)


class TestCheckedIsStarted:
    @pytest.mark.parametrize("fails", [False, True],
                             ids=["StartTransaction", "command field"])
    @pytest.mark.parametrize("code", CODES)
    @pytest.mark.parametrize("prefix", PREFIXES + EQUALS)
    def test_sap_execute_transaction(self, srv, prefix, code, fails):
        tcode = prefix + code

        (route, text), result = sent(tcode, start_transaction_fails=fails)

        assert (route, text) == expected_send(prefix, code, fails)
        assert result["transaction"] == code
        # SAP starts the code, and the code is what the policy checks.
        assert sap_starts(route, text) == code.upper()
        assert srv._normalize_transaction_code(tcode) == code.upper()
        srv.config = srv.ServerConfig(blocked_transactions=[code.upper()])
        assert srv.config.policy.block == [code.upper()]
        with pytest.raises(ValueError, match="blocked"):
            srv._enforce_transaction_policy(tcode)

    @pytest.mark.parametrize("fails", [False, True],
                             ids=["StartTransaction", "command field"])
    @pytest.mark.parametrize("tcode", ODD)
    def test_sap_execute_transaction_where_the_parts_are_not_plain(
            self, srv, tcode, fails):
        """Whatever the reading is: SAP starts the code that was checked."""
        checked = srv._normalize_transaction_code(tcode)

        (route, text), _ = sent(tcode, start_transaction_fails=fails)

        assert sap_starts(route, text) == checked
        srv.config = srv.ServerConfig(blocked_transactions=[checked])
        assert srv.config.policy.block == [checked]
        with pytest.raises(ValueError, match="blocked"):
            srv._enforce_transaction_policy(tcode)

    def test_a_slash_inside_does_not_get_past_a_block_on_the_namespace(self, srv):
        # The fault of the first repair: FM/TX01 passed a block on /NFM/* as
        # FM/TX01, the controller put /n in front, read /nFM/TX01 as a code
        # in a namespace and started /NFM/TX01.
        srv.config = srv.ServerConfig(blocked_transactions=["/NFM/*"])

        assert srv._enforce_transaction_policy("FM/TX01") == "FM/TX01"
        for fails in (False, True):
            (route, text), _ = sent("FM/TX01", start_transaction_fails=fails)
            assert sap_starts(route, text) == "FM/TX01"
        with pytest.raises(ValueError, match="/NFM/TX01 is blocked"):
            srv._enforce_transaction_policy("/nFM/TX01")


# A value written into the command field goes to SAP as it is, so here the
# check has to follow SAP's reading. Every value with what SAP starts for it;
# None when SAP starts nothing or a name no system holds.
COMMAND_FIELD = [
    (value, started if started and may_exist(started) else None)
    for value in [p + c for p in PREFIXES for c in CODES] + ODD
    for started in [sap_starts("okcd", value)]
]
STARTS = [(value, started) for value, started in COMMAND_FIELD if started]
STARTED_CODES = sorted({started for _, started in STARTS})


class TestCheckedIsStartedInTheCommandField:
    def test_the_cases_are_what_they_are_meant_to_be(self):
        cases = dict(COMMAND_FIELD)

        assert cases["/n/OPT/VIM_WP"] == "/OPT/VIM_WP"
        assert cases["/OPT/VIM_WP"] == "PT/VIM_WP"
        assert cases["/NFM/TX01"] == "FM/TX01"
        assert cases["/o/nFM/TX01"] == "/NFM/TX01"
        assert cases["SE38"] == "SE38"
        assert cases["/SCWM/MON"] is None       # "function is not possible"
        assert cases["/n/nSE38"] is None        # "/NSE38 is unknown"
        assert cases["/n/n/SCWM/MON"] is None   # "/N/SCWM/MON is unknown"
        assert len(STARTS) > 100 and len(STARTED_CODES) > 20

    @pytest.mark.parametrize("value,started", STARTS)
    def test_a_block_on_the_code_sap_starts_refuses_the_write(
            self, srv, value, started):
        srv.config = srv.ServerConfig(blocked_transactions=[started])
        assert srv.config.policy.block == [started]

        with pytest.raises(ValueError, match="blocked"):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value,started", STARTS)
    def test_an_allowlist_without_the_code_sap_starts_refuses_the_write(
            self, srv, value, started):
        others = [code for code in STARTED_CODES if code != started]
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=others)

        with pytest.raises(ValueError, match="blocked"):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("code", CODES)
    @pytest.mark.parametrize("prefix", PREFIXES + EQUALS)
    def test_a_block_on_the_code_a_value_names_refuses_the_write(
            self, srv, prefix, code):
        """Also where SAP would start nothing (/SCWM/MON without a prefix,
        a doubled prefix): the check does not depend on that."""
        srv.config = srv.ServerConfig(blocked_transactions=[code.upper()])

        with pytest.raises(ValueError, match="blocked"):
            srv._check_okcode_bypass(OKCD, prefix + code)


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
        ("/n   SU01 X=1", "SU01"),
        ("=/*SU01 X=1", "SU01"),
        ("/n/SCWM/MON/X Y=1", "/SCWM/MON/X"),
    ])
    def test_a_value_with_field_values_names_its_code(self, srv, value, code):
        assert srv._okcode_start_token(value).upper() == code
        srv.config = srv.ServerConfig(blocked_transactions=[code])

        with pytest.raises(ValueError, match=re.escape(f"{code} is blocked")):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value", ["%PC", "&ALL", "BACK X", "/n", "/n  ",
                                       "", "=", 7, None])
    def test_what_starts_no_transaction_names_no_code(self, srv, value):
        assert srv._okcode_start_token(value) is None

    @pytest.mark.parametrize("value", ["%PC", "&ALL", "BACK", "", "/n", "=%PC"])
    def test_function_codes_are_not_touched(self, srv, value):
        srv.config = srv.ServerConfig(blocked_transactions=["/OPT/*", "SU*"])

        srv._check_okcode_bypass(OKCD, value)

    def test_another_field_is_not_checked(self, srv):
        srv.config = srv.ServerConfig(blocked_transactions=["/OPT/*"])

        srv._check_okcode_bypass("wnd[0]/usr/txtRSRD1-TBMA_VAL", "/OPT/VIM_WP")

    @pytest.mark.parametrize("part,times,end", [
        ("/n", 200_000, "SU01 X=1"),
        ("=", 200_000, "/nSU01 X=1"),
        ("/n ", 100_000, "SU01"),
        ("/NN", 100_000, " X"),
    ], ids=["prefixes", "equals", "prefixes with spaces", "a long name"])
    def test_a_long_value_takes_no_long_time(self, srv, part, times, end):
        # Prefixes and "=" signs come off one at a time, by position. Done
        # by copying the rest each time, that takes a minute for values of
        # this length.
        srv.config = srv.ServerConfig(blocked_transactions=["SU01", "/NN/*"])
        value = "/n" + part * times + end
        begin = time.perf_counter()

        with pytest.raises(ValueError):
            srv._check_okcode_bypass(OKCD, value)
        assert time.perf_counter() - begin < 5
