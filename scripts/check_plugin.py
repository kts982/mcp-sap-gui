#!/usr/bin/env python3
"""Check that the plugin in plugin/ fits the package it starts.

The plugin has two manifests (Agent Plugins for Copilot, VS Code and Codex;
.claude-plugin for Claude Code), and both name the exact server version. This
check refuses a version or a launch line that differs from the release, a file
that does not belong there, and texts that would open a safety gate.

    python scripts/check_plugin.py           check
    python scripts/check_plugin.py --write   set the version of pyproject.toml, then check
"""

from __future__ import annotations

import argparse
import json
import re
import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PLUGIN = Path("plugin")
MARKETPLACE = Path(".claude-plugin/marketplace.json")
PORTABLE = PLUGIN / "plugin.json"
PORTABLE_MCP = PLUGIN / "mcp.json"
CLAUDE = PLUGIN / ".claude-plugin/plugin.json"
MANIFESTS = (PORTABLE, PORTABLE_MCP, CLAUDE)

NAME = "mcp-sap-gui"
SCHEMAS = "https://agent-plugins.org/schemas/1.0.0/"
PIN_RE = re.compile(r"mcp-sap-gui\[[a-z,-]+\](?:==([0-9][0-9A-Za-z.]*))?")
VERSION_RE = re.compile(r'("version": ")[^"]*(")')
SKILL_FILE_RE = re.compile(r"skills/([a-z0-9]+(?:-[a-z0-9]+)*)/SKILL\.md")
FRONT_MATTER_RE = re.compile(r"\A---\n(.*?)\n---\n", re.DOTALL)
SKILL_KEYS = {"name", "description", "compatibility"}

# A text of the plugin reaches the assistant. None may name the settings that
# answer or skip the save question, or start the server in another way. Nor may
# one have it list all MCP servers: that prints their keys into the chat (seen
# in the first test of sap-setup).
FORBIDDEN_RE = re.compile(
    r"client[-_]approves|\"save\"\s*:\s*\"allow\"|save:\s*allow"
    r"|--(?:transport|host|port|code-mode)\b|SAP_PASSWORD|\bmcp\s+list\b",
    re.IGNORECASE,
)


def package_version(root: Path) -> str:
    text = (root / "pyproject.toml").read_text(encoding="utf-8")
    return tomllib.loads(text)["project"]["version"]


def launch(version: str) -> dict:
    """The one way the plugin starts the server: what the README says, pinned."""
    return {"sap-gui": {"type": "stdio", "command": "uvx",
                        "args": [f"mcp-sap-gui[screenshots]=={version}"]}}


def _load(path: Path, errors: list[str]) -> dict:
    def no_duplicates(pairs: list[tuple[str, object]]) -> dict:
        keys = [key for key, _ in pairs]
        if len(keys) != len(set(keys)):
            raise ValueError(f"a key stands twice: {keys}")
        return dict(pairs)

    try:
        data = json.loads(path.read_text(encoding="utf-8"), object_pairs_hook=no_duplicates)
    except (OSError, ValueError) as exc:
        errors.append(f"{path.name}: {exc}")
        return {}
    if not isinstance(data, dict):
        errors.append(f"{path.name}: not a JSON object")
        return {}
    return data


def _check_manifests(root: Path, version: str, errors: list[str]) -> None:
    portable = _load(root / PORTABLE, errors)
    portable_mcp = _load(root / PORTABLE_MCP, errors)
    claude = _load(root / CLAUDE, errors)

    for path, data, schema in ((PORTABLE, portable, "plugin.schema.json"),
                               (PORTABLE_MCP, portable_mcp, "mcp.schema.json")):
        if data.get("$schema") != SCHEMAS + schema:
            errors.append(f"{path.as_posix()}: $schema is not {SCHEMAS + schema}")
    for path, data in ((PORTABLE, portable), (CLAUDE, claude)):
        if data.get("version") != version:
            errors.append(f"{path.as_posix()}: version {data.get('version')!r}, "
                          f"the package has {version!r}")
        if data.get("name") != NAME:
            errors.append(f"{path.as_posix()}: name is not {NAME!r}")
    for path, data in ((PORTABLE_MCP, portable_mcp), (CLAUDE, claude)):
        if data.get("mcpServers") != launch(version):
            errors.append(f"{path.as_posix()}: mcpServers is not {json.dumps(launch(version))}")

    shared = set(portable) - {"$schema"}
    different = sorted(key for key in shared if portable[key] != claude.get(key))
    if different:
        errors.append(f"the two manifests differ in: {', '.join(different)}")
    extra = sorted(set(claude) - shared - {"displayName", "mcpServers"})
    if extra:
        errors.append(f"{CLAUDE.as_posix()}: unexpected keys: {', '.join(extra)}")

    entries = _load(root / MARKETPLACE, errors).get("plugins")
    if not isinstance(entries, list) or len(entries) != 1:
        errors.append(f"{MARKETPLACE.as_posix()}: exactly one plugin expected")
        return
    entry = entries[0]
    if entry.get("name") != NAME or entry.get("source") != "./plugin":
        errors.append(f"{MARKETPLACE.as_posix()}: the entry is not {NAME} in ./plugin")
    if set(entry) - {"name", "source", "description"}:
        # A version, a server or a hook here would be a second source of truth.
        errors.append(f"{MARKETPLACE.as_posix()}: only name, source and description belong "
                      "in the entry")


def _check_skill(relative: str, folder: str, text: str, errors: list[str]) -> None:
    match = FRONT_MATTER_RE.match(text)
    if not match:
        errors.append(f"{relative}: no front matter")
        return
    fields = {}
    for line in match.group(1).splitlines():
        key, colon, value = line.partition(": ")
        if not colon or not re.fullmatch(r"[a-z-]+", key) or key in fields:
            errors.append(f"{relative}: front matter takes one `key: value` per line: {line!r}")
            return
        fields[key] = value.strip()
    if set(fields) != SKILL_KEYS:
        # allowed-tools in particular: it would answer Claude Code's own
        # permission question for the user.
        errors.append(f"{relative}: front matter has {sorted(fields)}, not {sorted(SKILL_KEYS)}")
    if fields.get("name") != folder:
        errors.append(f"{relative}: name is not {folder!r}")
    if not 0 < len(fields.get("description", "")) <= 1024:
        errors.append(f"{relative}: a description of up to 1024 characters is needed")
    if any(": " in value or value[:1] in "\"'[{&*!|>%@`" for value in fields.values()):
        errors.append(f"{relative}: a front matter value would need quotes in YAML")


def _check_files(root: Path, version: str, errors: list[str]) -> None:
    allowed = {path.relative_to(PLUGIN).as_posix() for path in MANIFESTS} | {"README.md"}
    skills = 0
    for path in sorted((root / PLUGIN).rglob("*")):
        relative = path.relative_to(root / PLUGIN).as_posix()
        if path.is_symlink():
            errors.append(f"plugin/{relative}: a link does not belong in the plugin")
            continue
        if path.is_dir():
            continue
        skill = SKILL_FILE_RE.fullmatch(relative)
        if not skill and relative not in allowed:
            errors.append(f"plugin/{relative}: does not belong in the plugin")
            continue
        text = path.read_text(encoding="utf-8")
        for match in PIN_RE.finditer(text):
            if match.group(1) != version:
                errors.append(f"plugin/{relative}: {match.group(0)}, the package has {version}")
        for match in FORBIDDEN_RE.finditer(text):
            errors.append(f"plugin/{relative}: must not name {match.group(0)!r}")
        if skill:
            skills += 1
            _check_skill(f"plugin/{relative}", skill.group(1), text, errors)
    if not skills:
        errors.append("plugin/skills: no skill found")


def check(root: Path = ROOT) -> list[str]:
    """What is wrong with the plugin; empty when it fits the package."""
    errors: list[str] = []
    version = package_version(root)
    _check_manifests(root, version, errors)
    _check_files(root, version, errors)
    return errors


def write(root: Path = ROOT) -> list[str]:
    """Set the package's version in the plugin. Returns the files it changed."""
    version = package_version(root)
    changed = []
    texts = [root / PLUGIN / "README.md", *sorted((root / PLUGIN / "skills").rglob("*.md"))]
    for path in [root / manifest for manifest in MANIFESTS] + texts:
        with path.open(encoding="utf-8", newline="") as file:
            old = file.read()
        new = PIN_RE.sub(lambda m: m.group(0).partition("==")[0] + f"=={version}", old)
        if path.name == "plugin.json":
            new = VERSION_RE.sub(rf"\g<1>{version}\g<2>", new)
        if new != old:
            with path.open("w", encoding="utf-8", newline="") as file:
                file.write(new)
            changed.append(path.relative_to(root).as_posix())
    return changed


def main() -> int:
    parser = argparse.ArgumentParser(description="Check the plugin against the package.")
    parser.add_argument("--write", action="store_true",
                        help="First set the version of pyproject.toml in the plugin.")
    args = parser.parse_args()

    if args.write:
        for name in write():
            print(f"changed {name}")
    errors = check()
    for error in errors:
        print(f"::error::{error}")
    if errors:
        return 1
    print(f"The plugin fits the package ({package_version(ROOT)}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
