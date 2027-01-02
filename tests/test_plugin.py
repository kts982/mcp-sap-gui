"""The plugin in plugin/ fits the package: versions, launch line, tool names.

scripts/check_plugin.py is the check; the release runs it too. Here it runs on
the repository, and on copies with one thing wrong, so that it is known to
refuse. What needs the server (tool names, parameters) is tested here only.
"""

import importlib.util
import json
import re
import shutil
from pathlib import Path

import pytest

from mcp_sap_gui import server

ROOT = Path(__file__).resolve().parents[1]
_spec = importlib.util.spec_from_file_location("check_plugin", ROOT / "scripts/check_plugin.py")
check_plugin = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(check_plugin)

MANIFEST = "plugin/.claude-plugin/plugin.json"
SKILLS = sorted((ROOT / "plugin/skills").glob("*/SKILL.md"))
TEXTS = [ROOT / "plugin/README.md", *SKILLS]


@pytest.fixture
def copy(tmp_path):
    """The files the check reads, in a folder a test may change."""
    shutil.copytree(ROOT / "plugin", tmp_path / "plugin")
    shutil.copytree(ROOT / ".claude-plugin", tmp_path / ".claude-plugin")
    shutil.copy(ROOT / "pyproject.toml", tmp_path / "pyproject.toml")
    assert check_plugin.check(tmp_path) == []
    return tmp_path


def _edit(path, old, new):
    text = path.read_text(encoding="utf-8")
    assert old in text
    path.write_text(text.replace(old, new), encoding="utf-8")


def _edit_json(path, change):
    data = json.loads(path.read_text(encoding="utf-8"))
    change(data)
    path.write_text(json.dumps(data), encoding="utf-8")


def _set_version(root, version):
    text = (root / "pyproject.toml").read_text(encoding="utf-8")
    text = re.sub(r'(?m)^version = "[^"]*"', f'version = "{version}"', text, count=1)
    (root / "pyproject.toml").write_text(text, encoding="utf-8")


def test_the_plugin_fits_the_package():
    assert check_plugin.check(ROOT) == []


class TestVersion:
    def test_a_new_package_version_is_refused_until_written(self, copy):
        _set_version(copy, "9.8.7")
        errors = "\n".join(check_plugin.check(copy))
        for name in (MANIFEST, "plugin/README.md", "plugin/skills/sap-setup/SKILL.md"):
            assert name in errors

        changed = check_plugin.write(copy)

        assert len(changed) == 3
        assert check_plugin.check(copy) == []
        assert "==9.8.7" in (copy / MANIFEST).read_text(encoding="utf-8")
        assert check_plugin.write(copy) == []

    def test_write_keeps_the_line_ends(self, copy):
        path = copy / MANIFEST
        path.write_bytes(path.read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n"))
        lines = path.read_bytes().count(b"\r\n")
        _set_version(copy, "9.8.7")
        check_plugin.write(copy)
        assert path.read_bytes().count(b"\r\n") == path.read_bytes().count(b"\n") == lines

    def test_a_launch_line_without_a_version_is_refused(self, copy):
        path = copy / "plugin/README.md"
        path.write_text(path.read_text(encoding="utf-8")
                        + '\nuvx "mcp-sap-gui[screenshots]"\n', encoding="utf-8")
        assert any("README.md" in error for error in check_plugin.check(copy))


class TestLaunchLine:
    @pytest.mark.parametrize("change", [
        lambda s: s["sap-gui"]["args"].append("--transport"),
        lambda s: s["sap-gui"].update(command="cmd"),
        lambda s: s["sap-gui"].update(env={"A": "B"}),
        lambda s: s.update(second=dict(s["sap-gui"])),
    ])
    def test_only_the_known_one_is_accepted(self, copy, change):
        _edit_json(copy / MANIFEST, lambda data: change(data["mcpServers"]))
        assert any("mcpServers" in error for error in check_plugin.check(copy))

    def test_a_key_that_stands_twice_is_refused(self, copy):
        _edit(copy / MANIFEST, '"mcpServers": {', '"mcpServers": {}, "mcpServers": {')
        assert any("stands twice" in error for error in check_plugin.check(copy))


class TestManifest:
    @pytest.mark.parametrize("key", ["hooks", "userConfig", "commands"])
    def test_nothing_more_stands_in_it(self, copy, key):
        _edit_json(copy / MANIFEST, lambda data: data.update({key: {}}))
        assert any(f"unexpected keys: {key}" in error for error in check_plugin.check(copy))

    @pytest.mark.parametrize("name", ["plugin.json", "mcp.json"])
    def test_not_the_format_with_which_codex_hides_tools(self, copy, name):
        shutil.copy(copy / MANIFEST, copy / "plugin" / name)
        assert any(f"plugin/{name}" in error and "Codex" in error
                   for error in check_plugin.check(copy))

    @pytest.mark.parametrize("change", [
        lambda entry: entry.update(version="0.0.1"),
        lambda entry: entry.update(source="./"),
        lambda entry: entry.update(name="other"),
    ])
    def test_the_marketplace_entry_only_points(self, copy, change):
        _edit_json(copy / ".claude-plugin/marketplace.json",
                   lambda data: change(data["plugins"][0]))
        assert any("marketplace.json" in error for error in check_plugin.check(copy))


class TestFiles:
    @pytest.mark.parametrize("name", [
        ".mcp.json", "hooks/hooks.json", "bin/start.exe", "skills/sap-setup/run.ps1",
        "commands/save.md", "skills/README.md",
    ])
    def test_nothing_else_belongs_in_the_plugin(self, copy, name):
        path = copy / "plugin" / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("{}", encoding="utf-8")
        assert f"plugin/{name}: does not belong in the plugin" in check_plugin.check(copy)

    @pytest.mark.parametrize("text", [
        "--client-approves save", '"save": "allow"', '"save" : "allow"', "save: allow",
        "--transport http", "--code-mode", "SAP_PASSWORD", "claude mcp list",
    ])
    @pytest.mark.parametrize("name", ["README.md", "skills/sap-setup/SKILL.md"])
    def test_no_text_opens_a_gate(self, copy, name, text):
        path = copy / "plugin" / name
        path.write_text(path.read_text(encoding="utf-8") + f"\n{text}\n", encoding="utf-8")
        assert any(name in error and "must not name" in error for error in check_plugin.check(copy))


class TestSkills:
    SKILL = "plugin/skills/sap-status/SKILL.md"

    @pytest.mark.parametrize("old, new, message", [
        ("name: sap-status", "name: status", "name is not 'sap-status'"),
        ("name: sap-status\n", "name: sap-status\nallowed-tools: sap_send_key\n", "front matter"),
        ("compatibility: Windows", "compatibility: Note: Windows", "quotes in YAML"),
        ("---\nname", "name", "no front matter"),
    ])
    def test_the_front_matter(self, copy, old, new, message):
        path = copy / self.SKILL
        text = path.read_text(encoding="utf-8")
        assert old in text
        path.write_text(text.replace(old, new, 1), encoding="utf-8")
        assert any(message in error for error in check_plugin.check(copy))

    def test_the_four_skills(self):
        assert [path.parent.name for path in SKILLS] == [
            "sap-explore", "sap-setup", "sap-status", "sap-test-evidence"]

    @pytest.mark.parametrize("name", ["sap-status", "sap-test-evidence"])
    def test_a_check_of_the_setup_is_sent_on(self, name):
        """In the text itself: with many skills installed, Copilot CLI (1.0.129)
        lists the last ones by name alone, so their descriptions decide nothing."""
        text = (ROOT / f"plugin/skills/{name}/SKILL.md").read_text(encoding="utf-8")
        first = text.split("\n# ", 1)[1].split("\n\n")[1]
        assert "stop here and use the skill `sap-setup`" in first

    @pytest.mark.parametrize("path", TEXTS, ids=lambda path: path.parent.name)
    async def test_every_tool_named_exists(self, path):
        tools = {tool.name for tool in await server.mcp.list_tools()}
        named = set(re.findall(r"\bsap_[a-z_]+", path.read_text(encoding="utf-8")))
        assert named <= tools
        assert named or path.name == "README.md"

    async def test_every_option_named_exists(self):
        """`option` or `option=value` in backticks is a parameter of a tool the skill names,
        or a part of the answer of sap_look or sap_assert that docs/TOOLS.md names."""
        tools = {tool.name: tool for tool in await server.mcp.list_tools()}
        known_results = {"scripting_disabled", "client_declared_dialogs", "rules",
                         "spro_navigate", "field_writes", "uvx", "id"}
        reference = (ROOT / "docs/TOOLS.md").read_text(encoding="utf-8")
        known_results |= {part for part in ("popup", "buttons", "keys", "controls", "left_out",
                                       "passed", "error", "actual")
                          if f"`{part}`" in reference}
        for path in SKILLS:
            text = path.read_text(encoding="utf-8")
            named = set(re.findall(r"\bsap_[a-z_]+", text))
            options = {name for tool in named
                       for name in tools[tool].parameters.get("properties", {})}
            words = set(re.findall(r"`([a-z][a-z_]*)(?==|`)", text))
            assert words - named - options - known_results == set(), path.parent.name

    @pytest.mark.parametrize("name", ["sap-status", "sap-explore"])
    async def test_a_read_only_skill_names_no_write_tool(self, name):
        text = (ROOT / f"plugin/skills/{name}/SKILL.md").read_text(encoding="utf-8")
        named = set(re.findall(r"\bsap_[a-z_]+", text))
        write = {tool.name for tool in await server.mcp.list_tools() if "write" in tool.tags}
        assert named & write == set()
