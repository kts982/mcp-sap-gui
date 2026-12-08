"""A command-field value with something behind the code.

What SAP does with a value typed into the command field, seen on SAP GUI
8.10 PL1, on the start screen. The names used do not exist, so the answer
"Transaction ... is unknown" shows the name SAP looked up; SE11 is the one
real code.

- The code ends at the first space: ``SE11 X`` starts SE11, ``ZQXQ1 Y=1``
  answers "Transaction ZQXQ1 is unknown". The same behind a prefix:
  ``/nSE11 X`` starts SE11.
- Nothing else ends it. ``SE11;X`` answers "Transaction SE11;X is unknown",
  and so does every other visible character, a tab and a no-break space.
- One leading ``=`` is dropped, and no prefix comes off what follows:
  ``=SE11`` and ``=SE11 X`` start SE11, ``=/nSE11`` answers "Transaction
  /NSE11 is unknown", ``==SE11`` answers "Transaction =SE11 is unknown",
  ``=/ZQX/Q1`` answers "Transaction /ZQX/Q1 is unknown".
- A value with a slash in front and no prefix starts nothing, with a tail as
  without one: ``/ZQX/Q1 Y`` answers "This function is not possible".
- Capitals are Unicode's: a long s in place of the S starts SE11. Full-width
  letters and a Greek capital epsilon do not.

The check once looked at a value without a prefix only as a whole. ``SU01 X``
as a whole is no transaction code, so nothing was checked, and SAP started
SU01. Now the first word is checked.

``sap_reads`` below is these observations as a function, with nothing of the
server's parsing in it.
"""

from unittest.mock import MagicMock, patch

import pytest
from fastmcp.exceptions import ToolError

import mcp_sap_gui.server as srv_mod
from mcp_sap_gui.session_manager import SessionManager

OKCD = "wnd[0]/tbar[0]/okcd"


@pytest.fixture
def srv():
    srv_mod._session_mgr = SessionManager()
    srv_mod.config = srv_mod.ServerConfig()
    yield srv_mod
    srv_mod._session_mgr.shutdown()
    srv_mod.config = srv_mod.ServerConfig()


def sap_reads(value):
    """The code SAP tries to start for a command-field value, or None when
    it starts none. From the module docstring; no server code in it."""
    text = value.strip(" ").upper()
    if text.startswith("="):
        # One "=" is dropped; what follows is the name, prefix or not.
        return text[1:].lstrip(" ").split(" ", 1)[0] or None
    if text[:2] in ("/N", "/O", "/*"):
        return text[2:].lstrip(" ").split(" ", 1)[0] or None
    if text.startswith("/"):
        return None
    return text.split(" ", 1)[0] or None


def may_exist(code):
    """Whether an SAP system can hold a transaction of this name, as far as
    these tests know: visible ASCII characters without ";" and "*", a
    letter, a digit or "_" in front, or /NAME/ with a name of two characters
    or more. SAP's own codes have no other shape, and SAP answered "unknown"
    to /NSE11."""
    if not code or not all("!" <= char <= "~" for char in code):
        return False
    if ";" in code or "*" in code:
        return False
    if code.startswith("/"):
        name, slash, rest = code[1:].partition("/")
        return len(name) >= 2 and bool(slash) and all(rest.split("/"))
    return code[0].isalnum() or code[0] == "_"


LEADS = ["", "=", "= ", " ", "  ="]
PREFIXES = ["", "/n", "/N", "/o", "/*", "/n ", "/n/n", "/o/n"]
# Codes that read the same behind every prefix above ...
CODES = ["SU01", "se38", "F-02", "MC=1", "/SCWM/MON", "/OPT/VIM_WP", "/NFM/TX01"]
# ... and one that does not: /nFM/TX01 is a code in a namespace.
AMBIGUOUS = ["FM/TX01"]
TAILS = ["", " X", " X=1", "  Y Z", " /nMM03", " %PC", "\tX", ";X"]

VALUES = [(lead + prefix + code + tail, code)
          for lead in LEADS for prefix in PREFIXES
          for code in CODES + AMBIGUOUS for tail in TAILS]
STARTS = sorted({(value, started) for value, _ in VALUES
                 for started in [sap_reads(value)]
                 if started and may_exist(started)})
STARTED_CODES = sorted({started for _, started in STARTS})


class TestTheFirstWordIsTheCode:
    @pytest.mark.parametrize("value", [
        "SU01 X", "SU01 X=1", "su01  x", "SU01 /nMM03", "SU01 %PC",
        "=SU01 X", "= SU01 X", "/nSU01 X", "/*SU01 USR02-BNAME=X",
        # Ended in more places than SAP ends it: checks more, never less.
        "SU01;X",
    ])
    def test_a_blocked_code_with_a_tail_is_refused(self, srv, value):
        with pytest.raises(ValueError) as caught:
            srv._check_okcode_bypass(OKCD, value)

        assert "Transaction SU01 is blocked by security policy" in str(caught.value)
        assert "attempted via command field" in str(caught.value)

    @pytest.mark.parametrize("value", [
        "SU01\tX", "SU01\nX", "SU01\u00a0X", "SU01\u2003X", "\tSU01",
        " \n SU01 X", "SU01\u200b", "SU01\u00adX", "SU01\x00", "SU01\x00X",
        "SU01\x1a", "SU01\x7f", "SU01\x85X", "MM03\tX", "%PC\t",
    ])
    def test_a_value_with_a_character_that_cannot_be_seen_is_refused(
            self, srv, value):
        """A tab, a line break, a control character, a space other than the
        plain one. SAP GUI stops reading at a NUL, and what it makes of the
        others is not found out one by one: no command needs them. Also
        with a code that may start, and with a function code."""
        with pytest.raises(ValueError) as caught:
            srv._check_okcode_bypass(OKCD, value)

        assert "holds a character that cannot be seen" in str(caught.value)
        # The value is not in the text: it is not what it looks like.
        assert "SU01" not in str(caught.value)

    @pytest.mark.parametrize("value", [
        "\uff33\uff35\uff10\uff11",       # full-width SU01
        "\uff0f\uff4eSU01",               # full-width slash and n
        "S\u00dc01", "\u00a7X", "%PC \u00e4",
    ])
    def test_visible_characters_outside_ascii_pass_as_what_they_are(
            self, srv, value):
        """SAP looks a code up as it is written (seen on SAP GUI 8.10 with a
        Unicode system: full-width SU01 is "Transaction ... is unknown", and
        a slash with a full-width n is "function is not possible"). So such
        a value is no code and no prefix, here as there."""
        srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value", [
        "MM03 X", "MM03 RMMG1-MATNR=4711", "mm03  x y", "=MM03 X",
        "/SCWM/MON X", "/n/SCWM/MON LGNUM=0001",
        # No code in front: a function code, as before.
        "%PC X", "&ALL X", "=%PC X", "% X", "; X",
        # A word that is no blocked code passes with the default policy.
        "BACK X", "find this value",
    ])
    def test_what_the_default_policy_permits_still_passes(self, srv, value):
        srv._check_okcode_bypass(OKCD, value)

    def test_under_an_allowlist_the_first_word_has_to_be_allowed(self, srv):
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=["MM03", "/SCWM/*"])

        srv._check_okcode_bypass(OKCD, "MM03 X")
        srv._check_okcode_bypass(OKCD, "/n/SCWM/MON LGNUM=0001")
        srv._check_okcode_bypass(OKCD, "%PC X")
        # As BACK alone needs an allow entry there, so does BACK with a tail.
        for value in ("SE38 X", "BACK X", "find this value", "=SE38 X"):
            with pytest.raises(ValueError, match="blocked by security policy"):
                srv._check_okcode_bypass(OKCD, value)

    def test_the_older_allowlist_of_exact_codes(self, srv):
        srv.config = srv.ServerConfig(allowed_transactions=["MM03"])

        srv._check_okcode_bypass(OKCD, "MM03 X")
        with pytest.raises(ValueError, match="VA03 is not in the allowed"):
            srv._check_okcode_bypass(OKCD, "VA03 X")

    def test_a_namespace_with_n_or_o_and_a_tail_has_two_readings(self, srv):
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=["/OPT/*"])

        srv._check_okcode_bypass(OKCD, "/n/OPT/VIM_WP X")
        with pytest.raises(ValueError, match="the code PT/VIM_WP, not as "):
            srv._check_okcode_bypass(OKCD, "/OPT/VIM_WP X")

    @pytest.mark.parametrize("field_id", [
        "wnd[0]/usr/txtOK_CODE", "/app/con[0]/ses[0]/wnd[0]/tbar[0]/okcd",
    ])
    def test_every_field_that_works_as_a_command_field(self, srv, field_id):
        with pytest.raises(ValueError, match="Transaction SU01 is blocked"):
            srv._check_okcode_bypass(field_id, "SU01 X")

    def test_another_field_is_not_checked(self, srv):
        srv._check_okcode_bypass("wnd[0]/usr/txtRMMG1-MATNR", "SU01 X")


class TestTheParts:
    @pytest.mark.parametrize("value,token", [
        ("SU01 X", "SU01"),
        ("su01  x", "su01"),
        ("=SU01 X", "SU01"),
        ("SU01;X", "SU01"),
        ("SU01", "SU01"),
        ("/SCWM/MON X", "/SCWM/MON"),
        ("FM/TX01 X", "FM/TX01"),
        ("BACK X", "BACK"),
        ("/nSU01 X", "SU01"),
        ("/n%PC X", "%PC"),      # behind a prefix: returned, then refused
        ("/n;SU01", ";SU01"),    # no word: what SAP looks up, then refused
        ("/n ;X", ";X"),
        ("/o; SU01", ";"),
        ("=/n;SU01 X", ";SU01"),
    ])
    def test_the_word_a_value_names(self, value, token):
        assert srv_mod._okcode_start_token(value) == token

    @pytest.mark.parametrize("value", [
        "%PC X", "&ALL X", "% X", "; X", "=%PC X", " ", "", "/n", "/o", "/*",
        "/n ", "=/n", ";SU01",
        "ä X", 7, None,
    ])
    def test_what_names_no_code(self, value):
        assert srv_mod._okcode_start_token(value) is None

    @pytest.mark.parametrize("value,code", [
        ("SU01 X", "SU01"),
        ("su01", "SU01"),
        ("/nSU01 X", "SU01"),
        ("/*XD03 KUNNR=1", "XD03"),
        ("/OPT/VIM_WP X", "PT/VIM_WP"),
        ("/n/OPT/VIM_WP X", "/OPT/VIM_WP"),
        ("=SU01 X", "SU01"),
        ("= SU01", "SU01"),
        # Behind "=" no prefix comes off.
        ("=/OPT/VIM_WP X", "/OPT/VIM_WP"),
        ("=/nSU01 X", "/NSU01"),
        ("/i 3", "/I"),
        ("%PC X", None),
        ("/n", None),
        (7, None),
    ])
    def test_the_code_sap_starts_for_a_typed_value(self, value, code):
        assert srv_mod._command_field_code(value) == code


class TestCheckedIsStarted:
    def test_the_cases_are_what_they_are_meant_to_be(self):
        cases = dict(STARTS)

        assert cases["SU01 X"] == "SU01"
        assert cases["=SU01 X=1"] == "SU01"
        assert cases["/nSU01  Y Z"] == "SU01"
        assert cases["/OPT/VIM_WP X"] == "PT/VIM_WP"
        assert cases["=/OPT/VIM_WP X"] == "/OPT/VIM_WP"
        assert cases["/NFM/TX01 X"] == "FM/TX01"
        assert cases["/o/nFM/TX01 X"] == "/NFM/TX01"
        assert "/SCWM/MON X" not in cases      # "function is not possible"
        assert "=/nSU01 X" not in cases        # "/NSU01 is unknown"
        assert "SU01;X" not in cases           # "SU01;X is unknown"
        assert len(STARTS) > 400 and len(STARTED_CODES) >= 10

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

    @pytest.mark.parametrize("value,code", [
        (value, code) for value, code in VALUES if code not in AMBIGUOUS])
    def test_a_block_on_the_code_a_value_names_refuses_the_write(
            self, srv, value, code):
        """Also where SAP would start nothing: the check does not depend on
        that."""
        srv.config = srv.ServerConfig(blocked_transactions=[code.upper()])

        # A tail behind a tab is refused for the tab.
        refusal = "cannot be seen" if "\t" in value else "blocked"
        with pytest.raises(ValueError, match=refusal):
            srv._check_okcode_bypass(OKCD, value)


class TestFromTheReview:
    """What the review of this change found."""

    def test_behind_an_equals_sign_a_namespace_with_o_has_one_reading(self, srv):
        # SAP takes no prefix off behind "=": =/OPT/VIM_WP is that code, so
        # an allowlist that has it is enough. Without the "=" it is /o and
        # PT/VIM_WP.
        srv.config = srv.ServerConfig(
            blocked_transactions=["*"], allowed_exceptions=["/OPT/*"])

        for value in ("=/OPT/VIM_WP", "= /OPT/VIM_WP X", "=/opt/vim_wp"):
            assert sap_reads(value) == "/OPT/VIM_WP"
            srv._check_okcode_bypass(OKCD, value)
        with pytest.raises(ValueError, match="the code PT/VIM_WP, not as "):
            srv._check_okcode_bypass(OKCD, "/OPT/VIM_WP")

    def test_the_second_reading_counts_against_the_allowed_list_too(self, srv):
        srv.config = srv.ServerConfig(allowed_transactions=["/OPT/X1"])

        srv._check_okcode_bypass(OKCD, "/n/OPT/X1")
        srv._check_okcode_bypass(OKCD, "=/OPT/X1")
        with pytest.raises(ValueError) as caught:
            srv._check_okcode_bypass(OKCD, "/OPT/X1")

        assert str(caught.value) == (
            "Command field value '/OPT/X1' is blocked by security policy: "
            "SAP reads it as a prefix and the code PT/X1, not as /OPT/X1, "
            "and the allowed transaction list does not have PT/X1. "
            "Write /n/OPT/X1 to start /OPT/X1."
        )

    @pytest.mark.parametrize("value", [
        " SU01", " SU01 X", "   /nSU01", "  =SU01 X",
    ])
    def test_spaces_in_front_do_not_hide_the_code(self, srv, value):
        with pytest.raises(ValueError, match="Transaction SU01 is blocked"):
            srv._check_okcode_bypass(OKCD, value)

    @pytest.mark.parametrize("value", ["/n;SU01", "/n ;SU01 X", "/o;", "/*;X"])
    def test_a_prefix_without_a_word_behind_it_is_refused(self, srv, value):
        with pytest.raises(ValueError, match="is not a transaction code the "
                                             "security policy can check"):
            srv._check_okcode_bypass(OKCD, value)

    def test_a_bare_prefix_names_nothing(self, srv):
        srv.config = srv.ServerConfig(blocked_transactions=["SU01"])
        srv._check_okcode_bypass(OKCD, "/o")
        srv._check_okcode_bypass(OKCD, "/n ")

    @pytest.mark.parametrize("value", [100.0, 100, 1.5, True, None, ["SU01"],
                                       {"a": 1}])
    def test_a_command_field_value_that_is_no_text_is_refused(self, srv, value):
        # COM converts it its own way: 100.0 arrives as 100, True as -1.
        with pytest.raises(ValueError, match="is no text"):
            srv._check_okcode_bypass(OKCD, value)
        with pytest.raises(ToolError, match="is no text"):
            srv.precheck_before_confirmation(
                "sap_set_batch_fields", {"fields": {OKCD: value}})

    def test_another_field_takes_a_number_as_before(self, srv):
        srv._check_okcode_bypass("wnd[0]/usr/txtQUANTITY", 100.0)
        srv.precheck_before_confirmation(
            "sap_set_batch_fields", {"fields": {"wnd[0]/usr/txtQUANTITY": 5}})

    @pytest.mark.asyncio
    async def test_the_batch_tool_does_not_write_a_number_to_a_command_field(
            self, srv):
        controller = MagicMock()
        with patch.object(srv, "_ctrl", return_value=controller):
            with pytest.raises(ValueError, match="is no text"):
                await srv.sap_set_batch_fields(
                    {"wnd[0]/usr/txtFIELD": "hello", OKCD: 100.0}, _ctx())

        controller.set_batch_fields.assert_not_called()

    @pytest.mark.parametrize("tool,arguments", [
        ("sap_set_field", {"field_id": OKCD, "value": 100.0}),
        ("sap_set_field", {"field_id": OKCD}),
        ("sap_set_textedit", {"textedit_id": OKCD, "text": None}),
    ])
    def test_before_a_confirmation_the_typed_tools_leave_it_to_validation(
            self, srv, tool, arguments):
        # These calls fail their validation in the body with or without a
        # confirmation point, and with the same text.
        srv.precheck_before_confirmation(tool, arguments)


def _ctx():
    return MagicMock()


class TestTheTools:
    """The three tools that can write a command field, and the check that
    runs before a confirmation is asked for."""

    @pytest.mark.asyncio
    async def test_sap_set_field(self, srv):
        controller = MagicMock()
        with patch.object(srv, "_ctrl", return_value=controller):
            with pytest.raises(ValueError, match="Transaction SU01 is blocked"):
                await srv.sap_set_field(OKCD, "SU01 X", _ctx())

        controller.set_field.assert_not_called()

    @pytest.mark.asyncio
    async def test_sap_set_batch_fields(self, srv):
        controller = MagicMock()
        with patch.object(srv, "_ctrl", return_value=controller):
            with pytest.raises(ValueError, match="Transaction SU01 is blocked"):
                await srv.sap_set_batch_fields(
                    {"wnd[0]/usr/txtFIELD": "hello", OKCD: "SU01 X"}, _ctx())

        controller.set_batch_fields.assert_not_called()

    @pytest.mark.asyncio
    async def test_sap_set_textedit(self, srv):
        controller = MagicMock()
        with patch.object(srv, "_ctrl", return_value=controller):
            with pytest.raises(ValueError, match="Transaction SU01 is blocked"):
                await srv.sap_set_textedit(OKCD, "SU01 X", _ctx())

        controller.set_textedit.assert_not_called()

    @pytest.mark.parametrize("tool,arguments", [
        ("sap_set_field", {"field_id": OKCD, "value": "SU01 X"}),
        ("sap_set_batch_fields", {"fields": {OKCD: "SU01 X"}}),
        ("sap_set_textedit", {"textedit_id": OKCD, "text": "SU01 X"}),
    ])
    def test_before_a_confirmation(self, srv, tool, arguments):
        with pytest.raises(ToolError, match="Transaction SU01 is blocked"):
            srv.precheck_before_confirmation(tool, arguments)
