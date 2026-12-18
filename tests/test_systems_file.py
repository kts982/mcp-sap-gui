"""Rules per SAP system: the reader for systems.json and the machine-wide file.

The reader is not wired into the server yet. These tests pin what a file may
say, which entry applies to a system, and that a file which cannot be read as
intended stops with the file and the line instead of something looser.
"""

import json
from pathlib import Path

import pytest

import mcp_sap_gui.server as srv_mod
from mcp_sap_gui.policy import (
    PRESETS,
    SESSION_COMMANDS,
    SYSTEM_PRESETS,
    PolicyError,
    load_policy,
)
from mcp_sap_gui.systems import (
    MACHINE,
    SAVE_VALUES,
    USER,
    load_systems_file,
    parse_systems_file,
)

normalize_code = srv_mod._normalize_transaction_code

PATH = "systems.json"


def read(data, kind=USER):
    """Read a file given as a Python object or as its text."""
    text = data if isinstance(data, str) else json.dumps(data)
    return parse_systems_file(text.encode("utf-8"), PATH, normalize_code, kind=kind)


def refused(data, kind=USER) -> str:
    """The message a file is refused with."""
    with pytest.raises(PolicyError) as caught:
        read(data, kind)
    return str(caught.value)


# ===========================================================================
# What a file may say
# ===========================================================================

class TestExamples:
    """The examples of the format, as the documentation will show them."""

    def test_one_open_trial_system(self):
        rules = read({"systems": {"DEV/100": {"transactions": "open"}}})

        dev = rules.rule_for("DEV", "100")
        assert dev.transactions.permits("SE38") is True
        assert dev.attach is None and dev.save is None
        other = rules.rule_for("PRD", "100")
        assert other.transactions is None and other.set_in == {}

    def test_a_consultant_with_several_customer_systems(self):
        rules = read({
            "default": {"save": "deny"},
            "systems": {
                "DEV/100": {"save": "ask"},
                "QAS/200": {"save": "ask"},
                "PRD": {"attach": "deny"},
            },
        })

        assert rules.rule_for("DEV", "100").save == "ask"
        assert rules.rule_for("QAS", "200").save == "ask"
        assert rules.rule_for("QAS", "100").save == "deny"
        prd = rules.rule_for("PRD", "100")
        assert (prd.attach, prd.save) == ("deny", "deny")
        assert prd.set_in == {"attach": "PRD", "save": "default"}

    def test_a_developer(self):
        rules = read({"systems": {"DEV/100": {
            "transactions": {"preset": "abap-dev", "allow": ["SE38"]},
        }}})

        policy = rules.rule_for("DEV", "100").transactions
        assert policy.preset == "abap-dev"
        assert policy.permits("SE38") is True
        assert policy.permits("SA38") is True
        assert policy.permits("SU01") is False

    @pytest.mark.parametrize("save", ["deny", "ask-user"])
    def test_a_rollout_as_the_machine_wide_file(self, save):
        rules = read(
            {"default": {"save": save,
                         "transactions": {"block": ["F-*", "FB*"]}}},
            kind=MACHINE,
        )

        rule = rules.rule_for("PRD", "100")
        assert rule.save == save
        assert rule.transactions.preset == "default"
        assert rule.transactions.permits("F-02") is False
        assert rule.transactions.permits("FB01") is False
        assert rule.transactions.permits("MM03") is True
        assert rule.set_in == {"save": "default", "transactions": "default"}

    def test_an_empty_file_sets_nothing(self):
        rules = read({})

        rule = rules.rule_for("DEV", "100")
        assert (rule.attach, rule.transactions, rule.save) == (None, None, None)
        assert rule.system == "DEV/100"


class TestEntry:
    def test_every_key_is_optional(self):
        rules = read({"default": {}, "systems": {"DEV": {}}})

        assert rules.rule_for("DEV", "100").set_in == {}

    @pytest.mark.parametrize("value", ["allow", "deny"])
    def test_attach_values(self, value):
        assert read({"default": {"attach": value}}).default.attach == value

    def test_save_values_from_strict_to_loose(self):
        assert SAVE_VALUES == ("deny", "ask-user", "ask")
        for value in SAVE_VALUES:
            assert read({"default": {"save": value}}).default.save == value

    def test_save_allow_is_not_a_value_yet(self):
        message = refused({"systems": {"DEV/100": {"save": "allow"}}})

        assert '"save" is "allow"' in message
        assert "deny, ask-user, ask" in message

    @pytest.mark.parametrize("key,value", [
        ("attach", "Deny"), ("attach", "ask"), ("attach", True), ("attach", None),
        ("save", "ASK"), ("save", "no"), ("save", 0), ("save", ["deny"]),
        ("save", ""), ("save", " deny"),
    ])
    def test_an_unknown_value_is_refused(self, key, value):
        assert f'"{key}" is ' in refused({"default": {key: value}})

    def test_a_preset_name_is_the_short_form(self):
        short = read({"default": {"transactions": "strict"}}).default.transactions
        full = read(
            {"default": {"transactions": {"preset": "strict"}}}
        ).default.transactions

        assert (short.preset, short.block, short.allow) == (
            full.preset, full.block, full.allow)
        assert short.permits("MM03") is False

    def test_transactions_without_a_preset_start_from_default(self):
        policy = read(
            {"default": {"transactions": {"allow": ["se38"], "block": ["zhr*"]}}}
        ).default.transactions

        assert policy.preset == "default"
        assert policy.permits("SE38") is True
        assert policy.permits("ZHR01") is False
        assert policy.permits("SU01") is False

    def test_allow_wins_over_block_as_in_a_policy_file(self):
        policy = read({"default": {"transactions": {
            "preset": "strict", "allow": ["MM03", "/SCWM/*"],
        }}}).default.transactions

        assert policy.permits("MM03") is True
        assert policy.permits("/SCWM/MON") is True
        assert policy.permits("MM02") is False

    def test_the_policy_names_its_file(self):
        rules = read({"default": {"transactions": "strict"}})

        info = rules.default.transactions.describe()
        assert info["source"] == PATH
        assert info["file_sha256"] == rules.sha256
        assert len(rules.sha256) == 64

    @pytest.mark.parametrize("value", [
        "relaxed", "Open", "", {"preset": "relaxed"}, {"preset": None},
        {"preset": 5}, {"preset": ["open"]},
    ])
    def test_an_unknown_preset_is_refused(self, value):
        message = refused({"systems": {"DEV/100": {"transactions": value}}})

        assert "unknown preset" in message
        assert "abap-dev, default, open, strict" in message

    @pytest.mark.parametrize("place", ["default", "DEV"])
    def test_where_open_is_refused_the_message_does_not_offer_it(self, place):
        entry = {"transactions": "relaxed"}
        data = {"default": entry} if place == "default" else {"systems": {place: entry}}

        message = refused(data)

        assert message.endswith("The presets are: abap-dev, default, strict")
        assert "abap-dev, default, open, strict" in refused(data, kind=MACHINE)

    @pytest.mark.parametrize("value", [None, 5, True, ["open"]])
    def test_transactions_of_another_type_are_refused(self, value):
        message = refused({"default": {"transactions": value}})

        assert '"transactions" is ' in message
        assert "It must be a preset name (abap-dev, default, open, strict)" in message

    @pytest.mark.parametrize("key", ["allow", "block"])
    @pytest.mark.parametrize("value", ["SE38", None, 5, {"a": 1}])
    def test_a_list_must_be_a_list(self, key, value):
        message = refused({"default": {"transactions": {key: value}}})

        assert f'"{key}" must be a list' in message

    @pytest.mark.parametrize("key", ["allow", "block"])
    @pytest.mark.parametrize("item,text", [
        ("", "must be non-empty strings"),
        ("  ", "must be non-empty strings"),
        ("SU*;DROP", "Invalid transaction pattern 'SU*;DROP'"),
        ("S[U]*", "sets of characters like [AB] are not supported"),
        ("%PC", "Invalid SAP transaction code"),
    ])
    def test_an_invalid_pattern_is_refused(self, key, item, text):
        message = refused({"default": {"transactions": {key: ["MM03", item]}}})

        assert message.startswith(f"{PATH}, line 1: ")
        assert text in message

    @pytest.mark.parametrize("key", ["allow", "block"])
    @pytest.mark.parametrize("item,shown", [
        (5, "5"), (None, "null"), (True, "true"), (["SE38"], "a list"),
        ([[["SE38"]]], "a list"),
    ])
    def test_a_list_holds_text_only(self, key, item, shown):
        message = refused({"default": {"transactions": {key: ["MM03", item]}}})

        assert f'"{key}" holds {shown}. A list holds transaction codes' in message

    def test_a_long_value_is_cut_in_the_message(self):
        message = refused({"default": {"save": "x" * 5000}})

        assert len(message) < 300
        assert '"save" is "xxx' in message and '..."' in message


# ===========================================================================
# The preset "open" and the session commands
# ===========================================================================

class TestOpen:
    def test_open_starts_everything_but_the_session_commands(self):
        policy = read(
            {"systems": {"DEV/100": {"transactions": "open"}}}
        ).rule_for("DEV", "100").transactions

        for tcode in ("SE38", "SU01", "SE16N", "SM59", "STMS", "/SCWM/MON",
                      "F-02", "MM03"):
            assert policy.permits(tcode) is True, tcode
        for command in SESSION_COMMANDS:
            assert policy.permits(command) is False, command

    def test_open_is_a_preset_of_these_files_only(self):
        assert "open" in SYSTEM_PRESETS
        assert "open" not in PRESETS
        assert set(SYSTEM_PRESETS) == set(PRESETS) | {"open"}
        with pytest.raises(PolicyError, match="Unknown policy preset"):
            load_policy(normalize_code, preset="open")

    def test_a_policy_file_cannot_name_open(self, tmp_path):
        path = tmp_path / "policy.json"
        path.write_text(json.dumps({"preset": "open"}), encoding="utf-8")

        with pytest.raises(PolicyError, match="Unknown policy preset 'open'"):
            load_policy(normalize_code, policy_file=str(path))

    def test_the_general_presets_are_the_same_objects_of_rules(self):
        for name, lists in PRESETS.items():
            assert SYSTEM_PRESETS[name] == lists

    @pytest.mark.parametrize("allow", [["*"], ["?*"], ["E*"], ["E?"], ["/*"],
                                       ["*", "E*", "/I*"]])
    @pytest.mark.parametrize("preset", ["open", "default", "strict", "abap-dev"])
    def test_a_wildcard_does_not_open_a_session_command(self, preset, allow):
        policy = read({"systems": {"DEV/100": {
            "transactions": {"preset": preset, "allow": allow},
        }}}).rule_for("DEV", "100").transactions

        for command in SESSION_COMMANDS:
            assert policy.permits(command) is False, command

    @pytest.mark.parametrize("entry,command", [
        ("/nex", "EX"), ("EX", "EX"), ("/nend", "END"), ("end", "END"),
        ("/i", "/I"),
    ])
    def test_an_allow_entry_that_names_a_session_command_opens_it(
        self, entry, command
    ):
        policy = read({"systems": {"DEV/100": {
            "transactions": {"preset": "open", "allow": [entry]},
        }}}).rule_for("DEV", "100").transactions

        assert policy.permits(command) is True
        for other in set(SESSION_COMMANDS) - {command}:
            assert policy.permits(other) is False, other

    def test_in_a_policy_file_a_wildcard_still_opens_them(self, tmp_path):
        path = tmp_path / "policy.json"
        path.write_text(json.dumps({"allow": ["*"]}), encoding="utf-8")

        policy = load_policy(normalize_code, policy_file=str(path))

        for command in SESSION_COMMANDS:
            assert policy.permits(command) is True, command


class TestLooseValuesNeedSystemAndClient:
    """No switch for every system: each loose system is named, with its client."""

    @pytest.mark.parametrize("transactions", [
        "open", {"preset": "open"}, {"preset": "open", "block": ["SU01"]},
    ])
    @pytest.mark.parametrize("place", ["default", "DEV"])
    def test_open_is_refused_without_a_client(self, place, transactions):
        entry = {"transactions": transactions}
        data = {"default": entry} if place == "default" else {"systems": {place: entry}}

        message = refused(data)

        assert 'the preset "open" is accepted only in an entry for one client' in message
        assert f'not in "{place}"' in message

    @pytest.mark.parametrize("pattern", ["*", "**", "?*", "*?", "????"])
    @pytest.mark.parametrize("place", ["default", "DEV"])
    def test_an_allow_entry_of_wildcards_is_refused_without_a_client(
        self, place, pattern
    ):
        entry = {"transactions": {"preset": "strict", "allow": ["MM03", pattern]}}
        data = {"default": entry} if place == "default" else {"systems": {place: entry}}

        message = refused(data)

        assert f'the allow entry "{pattern}" is made of wildcards only' in message
        assert f'not in "{place}"' in message

    @pytest.mark.parametrize("transactions", [
        "open", {"preset": "strict", "allow": ["*"]}, {"allow": ["?*"]},
    ])
    def test_both_are_accepted_for_one_client_of_one_system(self, transactions):
        policy = read(
            {"systems": {"DEV/100": {"transactions": transactions}}}
        ).rule_for("DEV", "100").transactions

        assert policy.permits("SE38") is True

    @pytest.mark.parametrize("place", ["default", "DEV"])
    def test_a_pattern_with_a_name_in_it_is_accepted_anywhere(self, place):
        entry = {"transactions": {"preset": "strict", "allow": ["Z*", "/SCWM/*"],
                                  "block": ["*"]}}
        data = {"default": entry} if place == "default" else {"systems": {place: entry}}

        policy = read(data).rule_for("DEV", "100").transactions

        assert policy.permits("ZTEST") is True
        assert policy.permits("MM03") is False

    @pytest.mark.parametrize("transactions", [
        "open", {"preset": "strict", "allow": ["*"]},
    ])
    @pytest.mark.parametrize("place", ["default", "DEV", "DEV/100"])
    def test_the_machine_wide_file_accepts_them_anywhere(self, place, transactions):
        entry = {"transactions": transactions}
        data = {"default": entry} if place == "default" else {"systems": {place: entry}}

        policy = read(data, kind=MACHINE).rule_for("DEV", "100").transactions

        assert policy.permits("SE38") is True
        assert policy.permits("EX") is False


# ===========================================================================
# How a system is written
# ===========================================================================

class TestSystemKeys:
    @pytest.mark.parametrize("key,name", [
        ("DEV/100", "DEV/100"), ("dev/100", "DEV/100"), ("Dev/001", "DEV/001"),
        ("DEV", "DEV"), ("dev", "DEV"), ("T01/000", "T01/000"), ("qa2", "QA2"),
    ])
    def test_accepted_keys(self, key, name):
        rules = read({"systems": {key: {"save": "deny"}}})

        assert list(rules.systems) == [name]

    @pytest.mark.parametrize("key", [
        "", " ", "DE", "DEVX", "4SH", "DEV/", "DEV/1", "DEV/10", "DEV/1000",
        "DEV/1O0", "DEV-100", "DEV 100", "DEV/100 ", " DEV/100", "DEV\\100",
        "/100", "100", "DEV*", "D?V", "*", "DEV/*", "DEV/1*", "D_V", "DEV/100/1",
        "Dß", "ÄBC", "DEV/１００", "DEV/١٠٠", "default",
    ])
    def test_refused_keys(self, key):
        message = refused({"systems": {key: {"save": "deny"}}})

        assert "is not a system" in message

    def test_a_system_named_default_is_not_the_default_entry(self):
        # "default" under "systems" has seven letters: it is no system.
        assert "is not a system" in refused({"systems": {"default": {}}})


class TestWhichEntryApplies:
    FILE = {
        "default": {"attach": "allow", "save": "deny", "transactions": "strict"},
        "systems": {
            "DEV": {"save": "ask-user", "transactions": "abap-dev"},
            "DEV/100": {"save": "ask"},
            "DEV/200": {"attach": "deny"},
        },
    }

    def test_each_key_takes_the_first_place_that_sets_it(self):
        rule = read(self.FILE).rule_for("DEV", "100")

        assert rule.system == "DEV/100"
        assert (rule.attach, rule.save) == ("allow", "ask")
        assert rule.transactions.preset == "abap-dev"
        assert rule.set_in == {
            "attach": "default", "transactions": "DEV", "save": "DEV/100",
        }

    def test_another_client_of_the_system(self):
        rule = read(self.FILE).rule_for("DEV", "200")

        assert (rule.attach, rule.save) == ("deny", "ask-user")
        assert rule.set_in == {
            "attach": "DEV/200", "transactions": "DEV", "save": "DEV",
        }

    def test_a_client_without_an_entry_takes_the_system(self):
        rule = read(self.FILE).rule_for("DEV", "300")

        assert rule.set_in == {
            "attach": "default", "transactions": "DEV", "save": "DEV",
        }

    def test_a_system_that_is_not_named_takes_default(self):
        rule = read(self.FILE).rule_for("PRD", "100")

        assert (rule.attach, rule.save) == ("allow", "deny")
        assert rule.transactions.preset == "strict"
        assert set(rule.set_in.values()) == {"default"}

    def test_naming_a_system_does_not_loosen_what_it_leaves_out(self):
        rules = read({
            "default": {"save": "deny"},
            "systems": {"PRD": {"attach": "deny"}, "DEV/100": {"attach": "allow"}},
        })

        assert rules.rule_for("PRD", "100").save == "deny"
        assert rules.rule_for("DEV", "100").save == "deny"

    def test_transactions_are_one_unit_never_merged(self):
        rules = read({
            "default": {"transactions": {"block": ["ZHR*"], "allow": ["SE38"]}},
            "systems": {
                "DEV": {"transactions": {"block": ["MM*"]}},
                "DEV/100": {"transactions": "open"},
            },
        })

        default = rules.rule_for("PRD", "100").transactions
        assert default.permits("ZHR01") is False and default.permits("SE38") is True
        dev = rules.rule_for("DEV", "200").transactions
        assert dev.permits("ZHR01") is True      # the block of default is gone
        assert dev.permits("SE38") is False      # and so is its allow
        assert dev.permits("MM03") is False
        assert rules.rule_for("DEV", "100").transactions.permits("ZHR01") is True

    def test_the_system_is_compared_in_upper_case(self):
        rules = read({"systems": {"dev/100": {"save": "deny"}}})

        assert rules.rule_for("dev", "100").save == "deny"
        assert rules.rule_for("DEV", "100").system == "DEV/100"

    def test_the_client_is_compared_as_written_with_leading_zeros(self):
        rules = read({"systems": {"DEV/001": {"save": "deny"}}})

        assert rules.rule_for("DEV", "001").save == "deny"
        assert rules.rule_for("DEV", "100").save is None

    @pytest.mark.parametrize("system,client", [
        ("", ""), ("DEV", ""), ("", "100"), ("DEV", "1"), ("DEV", "01"),
        ("DEV", "1000"), ("DE", "100"), ("DEVX", "100"), ("DEV ", "100"),
        ("DEV", " 100"), ("DEV/100", "100"), ("DEV", "100/1"), ("D*V", "100"),
        ("DEV", "１００"), ("Dß", "100"), (None, "100"), ("DEV", None),
        ("DEV", 100),
    ])
    def test_what_is_no_system_and_client_is_not_looked_up(self, system, client):
        rules = read({"default": {"save": "ask"}})

        with pytest.raises(ValueError):
            rules.rule_for(system, client)


# ===========================================================================
# What stops the server
# ===========================================================================

class TestRefused:
    def test_a_message_names_the_file_and_the_line(self):
        text = (
            "{\n"
            '  "systems": {\n'
            '    "DEV/100": {\n'
            '      "save": "ask",\n'
            '      "saves": "deny"\n'
            "    }\n"
            "  }\n"
            "}\n"
        )

        message = refused(text)

        assert message.startswith(f"{PATH}, line 5: ")
        assert 'unknown key "saves" in the entry "DEV/100"' in message
        assert "attach, transactions, save" in message

    def test_not_json(self):
        message = refused('{\n  "default": {"save": "deny",}\n}')

        assert message.startswith(f"{PATH}, line 2: not valid JSON")

    @pytest.mark.parametrize("text", ["", "   ", "{", '{"default": }', "{} {}",
                                      "{'default': {}}", '{"default": {}} x',
                                      "// rules\n{}", '{"default": {},}'])
    def test_broken_json(self, text):
        assert "not valid JSON" in refused(text)

    @pytest.mark.parametrize("text", ["[]", '"open"', "5", "null", "true",
                                      '[{"default": {}}]'])
    def test_not_an_object(self, text):
        assert "must hold one JSON object" in refused(text)

    @pytest.mark.parametrize("text", [
        '{"default": {"save": NaN}}', '{"default": {"save": Infinity}}',
        '{"default": {"save": -Infinity}}',
    ])
    def test_constants_that_are_not_json(self, text):
        assert "is not valid JSON" in refused(text)

    @pytest.mark.parametrize("data,where", [
        ({"version": 1}, "at the top of the file"),
        ({"note": "why"}, "at the top of the file"),
        ({"Default": {}}, "at the top of the file"),
        ({"DEV/100": {"save": "deny"}}, "at the top of the file"),
        ({"default": {"note": "why"}}, 'in the entry "default"'),
        ({"default": {"confirm": ["transactions"]}}, 'in the entry "default"'),
        ({"systems": {"DEV": {"Save": "deny"}}}, 'in the entry "DEV"'),
        ({"systems": {"dev/100": {"user": "X"}}}, 'in the entry "DEV/100"'),
        ({"default": {"transactions": {"presets": "strict"}}},
         'in "transactions" of the entry "default"'),
        ({"systems": {"DEV": {"transactions": {"deny": ["SE38"]}}}},
         'in "transactions" of the entry "DEV"'),
    ])
    def test_an_unknown_key_at_any_level(self, data, where):
        message = refused(data)

        assert "unknown key" in message and where in message

    @pytest.mark.parametrize("text,key", [
        ('{"default": {}, "default": {"save": "deny"}}', "default"),
        ('{"systems": {}, "systems": {}}', "systems"),
        ('{"systems": {"DEV": {}, "DEV": {"save": "deny"}}}', "DEV"),
        ('{"default": {"save": "deny", "save": "ask"}}', "save"),
        ('{"default": {"transactions": {"allow": [], "allow": ["*"]}}}', "allow"),
        ('{"default": {"transactions": {"preset": "strict", "preset": "default"}}}',
         "preset"),
    ])
    def test_the_same_key_twice(self, text, key):
        # json.loads would keep the second one without notice.
        assert f'the key "{key}" is set twice (first on line 1)' in refused(text)

    def test_the_same_key_twice_names_both_lines(self):
        text = '{\n "default": {\n  "save": "deny",\n\n  "save": "ask"\n }\n}'

        message = refused(text)

        assert message.startswith(f"{PATH}, line 5: ")
        assert "(first on line 3)" in message

    @pytest.mark.parametrize("first,second", [
        ("DEV/100", "dev/100"), ("dev", "DEV"), ("Dev/100", "dEV/100"),
    ])
    def test_the_same_system_in_two_spellings(self, first, second):
        text = '{"systems": {\n"%s": {"save": "deny"},\n"%s": {"save": "ask"}}}' % (
            first, second)

        message = refused(text)

        assert message.startswith(f"{PATH}, line 3: ")
        assert f'the system "{second}" is set twice' in message
        assert f'first on line 2, as "{first}"' in message

    def test_the_same_system_written_with_an_escape(self):
        text = '{"systems": {"DEV/100": {}, "DEV\\/100": {}, "\\u0044EV": {}}}'
        assert json.loads(text)["systems"].keys() == {"DEV/100", "DEV"}

        assert 'the key "DEV/100" is set twice' in refused(text)

    def test_a_system_and_one_of_its_clients_are_two_entries(self):
        rules = read({"systems": {"DEV": {"save": "deny"}, "DEV/100": {"save": "ask"}}})

        assert set(rules.systems) == {"DEV", "DEV/100"}

    @pytest.mark.parametrize("data,text", [
        ({"systems": []}, '"systems" must be an object'),
        ({"systems": None}, '"systems" must be an object'),
        ({"systems": "DEV"}, '"systems" must be an object'),
        ({"default": None}, 'the entry "default" must be an object'),
        ({"default": "deny"}, 'the entry "default" must be an object'),
        ({"default": []}, 'the entry "default" must be an object'),
        ({"systems": {"DEV": "deny"}}, 'the entry "DEV" must be an object'),
        ({"systems": {"DEV/100": None}}, 'the entry "DEV/100" must be an object'),
    ])
    def test_a_value_of_another_type(self, data, text):
        assert text in refused(data)

    @pytest.mark.parametrize("data", [
        {"systems": [{"DEV": {"save": "deny"}}]},
        # Also with a key set twice in it, which json.loads would not notice.
        '{"default": {"transactions": {"allow": [{"a": 1, "a": 2}]}}}',
        {"default": {"transactions": {"allow": [[{"SE38": True}]]}}},
    ])
    def test_an_object_inside_a_list(self, data):
        assert "an object inside a list is not part of the format" in refused(data)

    def test_a_file_in_another_encoding(self):
        raw = '{"default": {"save": "deny"}}'.encode("utf-16")

        with pytest.raises(PolicyError, match="is not UTF-8 text.*Save the file as UTF-8"):
            parse_systems_file(raw, PATH, normalize_code, kind=USER)

    def test_a_byte_order_mark_is_accepted(self):
        raw = b"\xef\xbb\xbf" + b'{"default": {"save": "deny"}}'

        rules = parse_systems_file(raw, PATH, normalize_code, kind=USER)

        assert rules.default.save == "deny"

    @pytest.mark.parametrize("depth", [16, 17, 100, 600, 1000, 100000])
    def test_objects_nested_too_deeply(self, depth):
        # The file itself is the first object.
        text = '{"default": ' * depth + "{}" + "}" * depth

        message = refused(text)

        assert ("nested deeper than this format goes" in message
                or "nested too deeply to be a rules file" in message)

    def test_objects_nested_as_deep_as_the_limit_get_an_ordinary_message(self):
        text = '{"default": ' * 15 + "{}" + "}" * 15

        assert 'unknown key "default" in the entry "default"' in refused(text)

    @pytest.mark.parametrize("depth", [3, 500, 991, 1000, 5000, 16000, 100000])
    @pytest.mark.parametrize("template", [
        '{"default": {"save": %s}}',
        '{"default": {"attach": %s}}',
        '{"default": {"transactions": %s}}',
        '{"default": {"transactions": {"preset": %s}}}',
        '{"default": {"transactions": {"allow": %s}}}',
        '{"default": {"transactions": {"allow": ["MM03", %s]}}}',
        '{"systems": %s}',
        '{"systems": {"DEV": %s}}',
        '{"note": %s}',
    ])
    def test_lists_nested_to_any_depth_are_refused_not_a_crash(self, template, depth):
        text = template % ("[" * depth + '"X"' + "]" * depth)

        message = refused(text)

        assert message.startswith(PATH)
        assert len(message) < 300

    def test_the_kind_of_file_must_be_known(self):
        with pytest.raises(ValueError, match="Unknown kind"):
            read({}, kind="project")

    def test_text_of_any_layout_reads_the_same(self):
        tidy = read({"default": {"save": "deny"},
                     "systems": {"DEV/100": {"transactions": {"allow": ["SE38"]}}}})
        dense = read(
            '\t{"default":{"save":"deny"}\r\n,"systems"\n:\n{ "DEV/100" :'
            '{"transactions":{"allow":[ "SE38" ]} } }\r\n}\n\n'
        )

        assert dense.default.save == tidy.default.save
        assert (dense.rule_for("DEV", "100").transactions.describe()["allow"]
                == tidy.rule_for("DEV", "100").transactions.describe()["allow"])

    def test_keys_and_values_with_escapes_and_braces(self):
        message = refused('{"default": {"a\\"}{\\u007b": "x"}}')

        assert 'unknown key "a\\"}{{"' in message


class TestLines:
    def test_entries_know_their_line(self):
        text = (
            "{\n"
            '  "default": {"save": "deny"},\n'
            '  "systems": {\n'
            '    "DEV/100": {"save": "ask"},\n'
            "\n"
            '    "PRD": {"attach": "deny"}\n'
            "  }\n"
            "}\n"
        )

        rules = read(text)

        assert rules.default.line == 2
        assert rules.systems["DEV/100"].line == 4
        assert rules.systems["PRD"].line == 6

    @pytest.mark.parametrize("newline", ["\n", "\r\n"])
    def test_a_wrong_value_is_reported_on_its_own_line(self, newline):
        text = newline.join([
            "{",
            '  "systems": {',
            '    "DEV/100": {',
            '      "transactions": {',
            '        "preset": "abap-dev",',
            '        "allow": [',
            '          "SE38",',
            '          "SU*;DROP"',
            "        ]",
            "      }",
            "    }",
            "  }",
            "}",
        ])

        message = refused(text)

        # The line of the key: a list is read as one value.
        assert message.startswith(f"{PATH}, line 6: ")
        assert "SU*;DROP" in message


# ===========================================================================
# Reading from disk
# ===========================================================================

class TestLoad:
    def test_reads_a_file(self, tmp_path):
        path = tmp_path / "systems.json"
        path.write_text('{"systems": {"DEV/100": {"save": "deny"}}}', encoding="utf-8")

        rules = load_systems_file(str(path), normalize_code, kind=USER)

        assert rules.path == str(path) and rules.kind == USER
        assert rules.rule_for("DEV", "100").save == "deny"

    def test_the_hash_is_of_the_bytes_on_disk(self, tmp_path):
        import hashlib

        raw = b'\xef\xbb\xbf{"default": {"save": "deny"}}\r\n'
        path = tmp_path / "systems.json"
        path.write_bytes(raw)

        rules = load_systems_file(str(path), normalize_code, kind=MACHINE)

        assert rules.sha256 == hashlib.sha256(raw).hexdigest()

    def test_a_missing_file_is_an_error(self, tmp_path):
        path = str(tmp_path / "systems.json")

        with pytest.raises(PolicyError, match="Cannot read"):
            load_systems_file(path, normalize_code, kind=USER)

    def test_a_path_the_system_cannot_take_is_an_error(self):
        with pytest.raises(PolicyError, match="Cannot read"):
            load_systems_file("systems\x00.json", normalize_code, kind=USER)

    def test_a_large_file_keeps_its_lines(self):
        # 20,000 entries on 20,000 lines. No time limit here (a slow machine
        # would fail it): the reader takes each value from its position and
        # looks lines up in an index, so this is a fraction of a second.
        names = [f"{a}{b}{c}" for a in "ABCDEFGHIJ" for b in "ABCDEFGHIJ"
                 for c in "ABCDEFGHIJ0123456789"]
        entries = ",\n".join(
            f'"{name}/{client:03d}": {{"save": "deny"}}'
            for name in names for client in range(10)
        )
        text = '{"systems": {\n' + entries + "\n}}"

        rules = read(text)

        assert len(rules.systems) == 20000
        assert rules.systems["AAA/000"].line == 2
        assert rules.systems["AA0/000"].line == 102
        assert rules.systems["JJ9/009"].line == 20001

    def test_a_folder_is_an_error(self, tmp_path):
        with pytest.raises(PolicyError, match="Cannot read"):
            load_systems_file(str(tmp_path), normalize_code, kind=USER)

    def test_a_refusal_names_the_path(self, tmp_path):
        path = tmp_path / "systems.json"
        path.write_text('{"default": {"save": "always"}}', encoding="utf-8")

        with pytest.raises(PolicyError) as caught:
            load_systems_file(str(path), normalize_code, kind=USER)

        assert str(caught.value).startswith(f"{path}, line 1: ")


class TestShippedExamples:
    """The systems*.json files in examples/ are what users copy, and
    docs/SYSTEM_RULES.md says what each does: they must load and do just
    that."""

    FOLDER = Path(__file__).parent.parent / "examples"

    def load(self, name, kind=USER):
        return load_systems_file(str(self.FOLDER / name), normalize_code, kind=kind)

    def test_the_examples_are_these(self):
        assert sorted(p.name for p in self.FOLDER.glob("systems*.json")) == [
            "systems.example.json",
            "systems.machine-wide.example.json",
            "systems.trial.example.json",
        ]

    def test_consultant_every_system_not_named_is_no_save(self):
        rules = self.load("systems.example.json")

        for sid, client in [("DEV", "100"), ("QAS", "200")]:
            named = rules.rule_for(sid, client)
            assert (named.attach, named.save) == (None, "ask")
            assert named.set_in == {"save": f"{sid}/{client}"}
        for sid, client in [("TST", "300"), ("DEV", "200"), ("QAS", "100")]:
            other = rules.rule_for(sid, client)
            assert (other.attach, other.save) == (None, "deny")
            assert other.set_in == {"save": "default"}
        prd = rules.rule_for("PRD", "100")
        assert (prd.attach, prd.save) == ("deny", "deny")
        assert prd.set_in == {"attach": "PRD", "save": "default"}
        assert rules.places_that_set("transactions") == []

    def test_trial_one_system_open_the_rest_as_before(self):
        rules = self.load("systems.trial.example.json")

        dev = rules.rule_for("DEV", "100")
        assert dev.transactions.preset == "open"
        assert dev.transactions.permits("SE38") is True
        assert dev.transactions.permits("SU01") is True
        for command in SESSION_COMMANDS:
            assert dev.transactions.permits(command) is False
        assert (dev.attach, dev.save) == (None, None)
        for sid, client in [("DEV", "000"), ("PRD", "100")]:
            other = rules.rule_for(sid, client)
            assert (other.attach, other.transactions, other.save) == (None, None, None)

    def test_machine_wide_rollout_blocks_two_groups_and_every_save(self):
        rules = self.load("systems.machine-wide.example.json", kind=MACHINE)

        rule = rules.rule_for("PRD", "100")
        assert rule.save == "deny"
        assert rule.attach is None
        assert rule.transactions.permits("F-02") is False
        assert rule.transactions.permits("FB01") is False
        # Only those blocks: "open" leaves the rest to the other layers.
        assert rule.transactions.permits("SE38") is True
        assert rule.transactions.permits("MM03") is True
        assert rule.set_in == {"save": "default", "transactions": "default"}

    def test_machine_wide_example_is_refused_as_the_users_own_file(self):
        """The guide says so: in the user's file "open" needs one client."""
        with pytest.raises(PolicyError) as caught:
            self.load("systems.machine-wide.example.json", kind=USER)

        assert 'the preset "open" is accepted only in an entry for one client' in str(caught.value)


class TestNotWired:
    def test_the_reader_does_not_import_the_server(self):
        # Under `python -m mcp_sap_gui.server` an import of the server by
        # name would load a second copy with empty globals.
        import ast
        from pathlib import Path

        import mcp_sap_gui.systems as systems_mod

        tree = ast.parse(Path(systems_mod.__file__).read_text(encoding="utf-8"))
        imported = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.ImportFrom):
                imported.add(node.module or "")
                imported.update(alias.name for alias in node.names)
            elif isinstance(node, ast.Import):
                imported.update(alias.name for alias in node.names)

        assert "server" not in imported
        assert not any(name.endswith(".server") for name in imported)
