"""The user's own folder comes from the Windows account, not from a variable.

A client starts the server with the environment it chooses, and the ``env``
block of a server entry can sit in a project file. Up to and including 0.6.3
the per-user ``policy.json`` was found through the APPDATA variable, so such a
block could move it. The folder is now asked from Windows for the account of the process
(``policy._account_appdata``).

conftest replaces that lookup for every test. ``REAL_LOOKUP`` is the function
itself; the tests that call it give it fake Windows modules, or run it in a
child process on Windows.
"""

import os
import subprocess
import sys
from unittest.mock import MagicMock

import pytest

import mcp_sap_gui.server as srv_mod
from mcp_sap_gui import policy
from mcp_sap_gui.policy import (
    PolicyError,
    default_policy_path,
    resolve_policy_file,
    user_folder,
)

REAL_LOOKUP = policy._account_appdata

windows_only = pytest.mark.skipif(
    sys.platform != "win32", reason="asks Windows for the account's folder")


@pytest.fixture
def windows(monkeypatch):
    """Fake pywin32 modules for the lookup, on any platform. Returns the
    three modules; the environment block is ``windows.block``."""
    api, profile, security = MagicMock(), MagicMock(), MagicMock()
    fakes = MagicMock(api=api, profile=profile, security=security)
    fakes.block = {}
    fakes.token = security.OpenProcessToken.return_value
    profile.CreateEnvironmentBlock.side_effect = lambda token, inherit: fakes.block
    profile.GetProfileType.return_value = 0
    profile.PT_TEMPORARY = 1
    security.TOKEN_QUERY = 0x0008
    security.TOKEN_DUPLICATE = 0x0002
    monkeypatch.setattr(policy.sys, "platform", "win32")
    monkeypatch.setitem(sys.modules, "win32api", api)
    monkeypatch.setitem(sys.modules, "win32profile", profile)
    monkeypatch.setitem(sys.modules, "win32security", security)
    return fakes


# ===========================================================================
# The lookup
# ===========================================================================

class TestTheLookup:
    """With fake Windows modules. The tests that get a folder back give the
    lookup a real one, and on Windows a real folder has a drive in front:
    those run on Windows only. The refusals hold on any platform."""

    @windows_only
    def test_it_is_the_appdata_of_the_account(self, windows, tmp_path):
        windows.block = {"APPDATA": str(tmp_path), "USERNAME": "TESTUSER"}

        assert REAL_LOOKUP() == str(tmp_path)

    @windows_only
    def test_it_asks_for_the_account_of_this_process(self, windows, tmp_path):
        windows.block = {"APPDATA": str(tmp_path)}

        REAL_LOOKUP()

        # Both rights: Microsoft documents them for a primary token, and
        # with TOKEN_QUERY alone the block came back incomplete.
        windows.security.OpenProcessToken.assert_called_once_with(
            windows.api.GetCurrentProcess.return_value, 0x0008 | 0x0002)
        # False: without the variables of this process. With True the block
        # would carry the very APPDATA a client set.
        windows.profile.CreateEnvironmentBlock.assert_called_once_with(
            windows.token, False)
        windows.token.Close.assert_called_once_with()

    @windows_only
    def test_the_variable_is_not_read(self, windows, tmp_path, monkeypatch):
        decoy = tmp_path / "decoy"
        real = tmp_path / "real"
        real.mkdir()
        monkeypatch.setenv("APPDATA", str(decoy))
        monkeypatch.setenv("USERPROFILE", str(decoy))
        windows.block = {"APPDATA": str(real)}

        assert REAL_LOOKUP() == str(real)

    @windows_only
    @pytest.mark.parametrize("name", ["AppData", "appdata", "APPDATA"])
    def test_the_name_is_found_in_any_case(self, windows, tmp_path, name):
        # Windows does not tell variable names apart by case.
        windows.block = {name: str(tmp_path)}

        assert REAL_LOOKUP() == str(tmp_path)

    @pytest.mark.parametrize("block", [
        {},
        {"USERNAME": "TESTUSER"},
        {"APPDATA": ""},
        {"APPDATA": None},
        {"APPDATA": b"C:\\Users"},
        {"APPDATA": "AppData"},
        {"APPDATA": "mcp-sap-gui/policy"},
        {"appdata": "elsewhere"},
        # No drive in front: it would hang on the drive of the working
        # directory, which the client chooses.
        {"APPDATA": "\\Users\\TESTUSER\\AppData\\Roaming"},
        {"APPDATA": "C:Users\\TESTUSER"},
        # A variable Windows did not fill in.
        {"APPDATA": "%USERPROFILE%\\AppData\\Roaming"},
        {7: "C:\\Users"},
    ])
    def test_no_folder_from_windows_is_a_refusal(self, windows, block):
        windows.block = block

        with pytest.raises(PolicyError, match="Cannot find the user's folder"):
            REAL_LOOKUP()

    def test_two_names_that_differ_by_case_are_a_refusal(self, windows, tmp_path):
        windows.block = {"APPDATA": str(tmp_path), "AppData": str(tmp_path)}

        with pytest.raises(PolicyError, match="named no usable AppData folder"):
            REAL_LOOKUP()

    @windows_only
    def test_a_folder_that_is_not_there_is_a_refusal(self, windows, tmp_path):
        # A redirected folder that is offline: the user's file cannot be
        # seen, and the server must not go on as if there were none.
        windows.block = {"APPDATA": str(tmp_path / "offline")}

        with pytest.raises(PolicyError, match="cannot be reached"):
            REAL_LOOKUP()

    @windows_only
    def test_a_temporary_profile_is_a_refusal(self, windows, tmp_path):
        windows.block = {"APPDATA": str(tmp_path)}
        windows.profile.GetProfileType.return_value = 1 | 2

        with pytest.raises(PolicyError, match="temporary profile"):
            REAL_LOOKUP()

    @windows_only
    def test_a_roaming_profile_is_no_refusal(self, windows, tmp_path):
        windows.block = {"APPDATA": str(tmp_path)}
        windows.profile.GetProfileType.return_value = 2

        assert REAL_LOOKUP() == str(tmp_path)

    @windows_only
    def test_when_the_profile_type_cannot_be_asked_the_folder_counts(
            self, windows, tmp_path):
        windows.block = {"APPDATA": str(tmp_path)}
        windows.profile.GetProfileType.side_effect = OSError("not available")

        assert REAL_LOOKUP() == str(tmp_path)

    def test_a_variable_does_not_fill_in_for_windows(self, windows, tmp_path, monkeypatch):
        monkeypatch.setenv("APPDATA", str(tmp_path))
        windows.block = {}

        with pytest.raises(PolicyError, match="named no usable AppData folder"):
            REAL_LOOKUP()

    def test_a_failing_call_is_a_refusal_and_the_token_is_closed(self, windows):
        windows.profile.CreateEnvironmentBlock.side_effect = OSError("access denied")

        with pytest.raises(PolicyError, match="access denied"):
            REAL_LOOKUP()
        windows.token.Close.assert_called_once_with()

    def test_no_token_is_a_refusal(self, windows):
        windows.security.OpenProcessToken.side_effect = OSError("no token")

        with pytest.raises(PolicyError, match="no token"):
            REAL_LOOKUP()

    def test_an_error_of_windows_is_named_by_function_and_text(self, windows):
        class WindowsError(Exception):  # the shape of pywintypes.error
            winerror, funcname, strerror = 5, "OpenProcessToken", "Access is denied."

        windows.security.OpenProcessToken.side_effect = WindowsError(
            5, "OpenProcessToken", "Access is denied.")

        with pytest.raises(PolicyError) as caught:
            REAL_LOOKUP()

        assert str(caught.value).endswith(
            "(OpenProcessToken: Access is denied.)")

    @pytest.mark.parametrize("module", ["win32api", "win32profile", "win32security"])
    def test_a_missing_module_is_a_refusal(self, windows, monkeypatch, module):
        monkeypatch.setitem(sys.modules, module, None)

        with pytest.raises(PolicyError, match="Cannot find the user's folder"):
            REAL_LOOKUP()

    def test_off_windows_the_suite_gets_a_folder(self, monkeypatch):
        monkeypatch.setattr(policy.sys, "platform", "linux")

        assert REAL_LOOKUP() == os.path.join(os.path.expanduser("~"), ".config")


# ===========================================================================
# What is found through it
# ===========================================================================

class TestTheFolder:
    def test_the_folder_and_the_policy_file(self, user_appdata):
        assert user_folder() == str(user_appdata / "mcp-sap-gui")
        assert default_policy_path() == str(
            user_appdata / "mcp-sap-gui" / "policy.json")

    def test_a_policy_file_in_the_variables_folder_is_not_found(
            self, user_appdata, tmp_path, monkeypatch):
        decoy = tmp_path / "decoy"
        (decoy / "mcp-sap-gui").mkdir(parents=True)
        (decoy / "mcp-sap-gui" / "policy.json").write_text("{}", encoding="utf-8")
        monkeypatch.setenv("APPDATA", str(decoy))
        monkeypatch.delenv("MCP_SAP_GUI_POLICY_FILE", raising=False)

        assert resolve_policy_file(None) is None
        assert not default_policy_path().startswith(str(decoy))

    def test_naming_a_file_does_not_ask_for_the_folder(self, tmp_path, monkeypatch):
        # The lookup of the policy file alone. The server still needs the
        # folder for the rules per system (TestTheServerStart).
        def no_answer():
            raise PolicyError("Cannot find the user's folder: test")

        monkeypatch.setattr(policy, "_account_appdata", no_answer)
        named = tmp_path / "policy.json"
        named.write_text("{}", encoding="utf-8")

        assert resolve_policy_file(str(named)) == str(named)
        monkeypatch.setenv("MCP_SAP_GUI_POLICY_FILE", str(named))
        assert resolve_policy_file(None) == str(named)

    def test_without_a_named_file_no_folder_is_a_refusal(self, monkeypatch):
        def no_answer():
            raise PolicyError("Cannot find the user's folder: test")

        monkeypatch.setattr(policy, "_account_appdata", no_answer)
        monkeypatch.delenv("MCP_SAP_GUI_POLICY_FILE", raising=False)

        with pytest.raises(PolicyError) as caught:
            resolve_policy_file(None)

        # A named policy file is no way out and is not offered: it does not
        # replace the folder, the rules per system are read from it as well.
        # What helps is the folder itself.
        assert str(caught.value) == (
            "Cannot find the user's folder: test. The server reads the "
            "user's own rules from that folder (policy.json, systems.json) "
            "and does not start without it. Start it from an account whose "
            "AppData folder can be reached: log on to Windows again when it "
            "gave a temporary profile, or reconnect a redirected folder")


class TestTheServerStart:
    def _main(self, monkeypatch, *argv):
        monkeypatch.setattr(srv_mod, "config", srv_mod.config)
        monkeypatch.setattr(srv_mod, "load_dotenv", lambda *a, **k: None)
        ran = []
        monkeypatch.setattr(srv_mod.mcp, "run", lambda *a, **k: ran.append(True))
        monkeypatch.setattr(sys, "argv", ["mcp-sap-gui", *argv])
        srv_mod.main()
        return ran

    def test_the_server_does_not_start_without_the_folder(self, monkeypatch, capsys):
        def no_answer():
            raise PolicyError("Cannot find the user's folder: test")

        monkeypatch.setattr(policy, "_account_appdata", no_answer)

        with pytest.raises(SystemExit) as stopped:
            self._main(monkeypatch)

        assert stopped.value.code == 2
        message = capsys.readouterr().err
        assert "transaction policy: Cannot find the user's folder" in message
        assert "does not start without it" in message

    def test_a_named_policy_file_does_not_start_it_either(
            self, tmp_path, monkeypatch, capsys):
        """systems.json has no option and no variable for its place. Without
        the folder the server cannot tell whether the user wrote rules per
        system, and it does not go on as if there were none."""
        def no_answer():
            raise PolicyError("Cannot find the user's folder: test")

        monkeypatch.setattr(policy, "_account_appdata", no_answer)
        named = tmp_path / "policy.json"
        named.write_text("{}", encoding="utf-8")

        for option in (["--policy-file", str(named)], []):
            if not option:
                monkeypatch.setenv("MCP_SAP_GUI_POLICY_FILE", str(named))
            with pytest.raises(SystemExit) as stopped:
                self._main(monkeypatch, *option)

            assert stopped.value.code == 2
            message = capsys.readouterr().err
            assert "rules per system: Cannot find the user's folder" in message
            assert "does not start without it" in message

    def test_the_per_user_file_is_read_whatever_the_variable_says(
            self, user_appdata, tmp_path, monkeypatch):
        (user_appdata / "mcp-sap-gui").mkdir()
        (user_appdata / "mcp-sap-gui" / "policy.json").write_text(
            '{"block": ["ZZREAL*"]}', encoding="utf-8")
        decoy = tmp_path / "decoy"
        (decoy / "mcp-sap-gui").mkdir(parents=True)
        (decoy / "mcp-sap-gui" / "policy.json").write_text(
            '{"preset": "strict", "allow": ["ZZDECOY*"]}', encoding="utf-8")
        monkeypatch.setenv("APPDATA", str(decoy))
        monkeypatch.delenv("MCP_SAP_GUI_POLICY_FILE", raising=False)

        assert self._main(monkeypatch) == [True]

        assert "ZZREAL*" in srv_mod.config.blocked_transactions
        assert srv_mod.config.allowed_exceptions == []
        assert srv_mod.config.policy_preset == "default"


# ===========================================================================
# Windows itself
# ===========================================================================

ASK = (
    "from mcp_sap_gui.policy import _account_appdata, default_policy_path;"
    "print(_account_appdata()); print(default_policy_path())"
)


def _ask_in_a_child(**variables):
    answer = subprocess.run(
        [sys.executable, "-c", ASK], env={**os.environ, **variables},
        capture_output=True, text=True, timeout=60)
    assert answer.returncode == 0, answer.stderr
    folder, policy_file = answer.stdout.splitlines()
    return folder, policy_file


@windows_only
class TestOnWindows:
    def test_a_child_with_other_variables_gets_the_same_folder(self, tmp_path):
        decoy = tmp_path / "decoy"
        (decoy / "mcp-sap-gui").mkdir(parents=True)
        (decoy / "mcp-sap-gui" / "policy.json").write_text(
            '{"preset": "strict"}', encoding="utf-8")

        as_it_is = _ask_in_a_child()
        moved = _ask_in_a_child(
            APPDATA=str(decoy), LOCALAPPDATA=str(decoy), USERPROFILE=str(decoy),
            HOMEDRIVE=decoy.drive, HOMEPATH=str(decoy)[len(decoy.drive):],
            HOME=str(decoy),
            # This one does reach the block Windows builds (ProgramData
            # follows it there); the AppData folder does not follow it.
            SystemDrive="Q:")

        assert moved == as_it_is
        folder, policy_file = moved
        assert os.path.isabs(folder) and os.path.isdir(folder)
        assert str(decoy).lower() not in folder.lower()
        assert policy_file == os.path.join(folder, "mcp-sap-gui", "policy.json")

    def test_the_real_lookup_in_this_process(self):
        folder = REAL_LOOKUP()

        assert os.path.isabs(folder) and os.path.isdir(folder)
