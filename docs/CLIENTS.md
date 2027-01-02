# Clients

The server works with any MCP client that can start a local `stdio` server. What differs between clients is whether they show the server's **confirmation questions**: a save, and every action at a confirmation point you switched on, waits for your answer in the client ([Confirmations](CONFIRMATIONS.md)). A [rule per SAP system](SYSTEM_RULES.md#save) can change what happens at a save.

## Which clients show the confirmation questions

| Client | Version tested | Tested on | MCP protocol | Confirmation questions |
|---|---|---|---|---|
| Claude Code CLI | 2.1.358 | 2026-12-30 | 2026-07-28 | Shown: a checkbox ("Yes, save") and Accept |
| GitHub Copilot CLI | 1.0.129 | 2026-12-30 | 2026-07-28 | Shown: Yes / No |
| VS Code with GitHub Copilot | 1.148.0 | 2026-11-29 | 2026-07-28 | Shown |
| Codex CLI | 0.180.0 | 2026-12-30 | 2026-07-28 | Shown |
| Codex desktop app | 26.1218.14179.0 (Codex 0.180.0-alpha.5.1) | 2026-12-30 | 2026-07-28 | Shown: a card with Yes / No and Accept |
| Claude desktop app, Code tab | 20.10192.1 (bundled Claude Code 2.1.358) | 2026-12-30 | 2026-07-28 | Shown: a card with a checkbox ("Yes, save") and Submit. Before 19.39161.1 the app declined at once, without showing anything |
| Claude desktop app, Chat (includes Cowork) | 20.10192.1 | 2026-12-30 | 2025-11-25 | Not supported |

In a client that does not show them, the assistant can still work: it starts transactions, reads screens and fills them. A save, a popup answer that may save and any call at a confirmation point are refused, and the refusal says why and what you can do: what the assistant entered stays on the screen, and you can press Save in SAP GUI yourself. Nothing that needs an answer is done without one. When the client declared no support for the questions, the assistant learns it as soon as it attaches to a SAP session, and is told to tell you.

To limit the assistant further, there are two ways:

- **`--read-only`**, only when the assistant is to change nothing at all. It then cannot start a transaction, press a button or send a key either, so it reads only the screens you open yourself.
- **An allowlist** when the assistant should look things up on its own and no more: `--policy-preset strict` with a policy file that allows the display transactions it needs ([Transaction policy](SECURITY_GUIDE.md#transaction-policy)).

Clients not listed here (Google Antigravity, Cursor and others) are untested: try a save on a test system and see whether the question appears.

## The launch definition

Every client needs the same three things. `uvx` downloads the released package from PyPI on first launch and runs it in its own environment:

```text
Command:   uvx
Arguments: mcp-sap-gui[screenshots]
Transport: stdio
```

Options go after the package name, for example `mcp-sap-gui[screenshots] --read-only` or `mcp-sap-gui[screenshots] --confirm field_writes --audit-log C:\sap\audit.jsonl`. Every option: [Configuration](CONFIGURATION.md).

Restart the client, or reload its MCP servers, after changing the configuration.

Claude Code, GitHub Copilot CLI and Codex CLI can also install the server as a **[plugin](../plugin/README.md)**: two commands, a fixed version of the server, and four skills for setup, status, screens and test evidence. The plugin starts the server without options, so use the entries below when you want your own. Take one of the two, not both.

## Claude Code CLI

For every project:

```powershell
claude mcp add sap-gui --scope user -- uvx "mcp-sap-gui[screenshots]"
```

For one project only, commit a `.mcp.json` in its root (Claude Code asks once whether to trust it):

```json
{
  "mcpServers": {
    "sap-gui": {
      "type": "stdio",
      "command": "uvx",
      "args": ["mcp-sap-gui[screenshots]"]
    }
  }
}
```

`/mcp` in Claude Code shows whether the server is connected.

## GitHub Copilot CLI

```powershell
copilot mcp add sap-gui -- uvx "mcp-sap-gui[screenshots]"
```

That writes your user configuration (`~/.copilot/mcp-config.json`). Copilot CLI also reads a `.mcp.json` (the same format as above) or `.github/mcp.json` in a folder you trust. `/mcp` lists the servers.

Copilot CLI puts a server's instructions into its system prompt only for servers on its allowlist. Our instructions tell the assistant how to discover SAP screens and how to treat a declined question; to include them, start Copilot CLI with `--allow-all-mcp-server-instructions`.

## VS Code with GitHub Copilot

1. Add the server in one of the two files that VS Code's documentation names for a new setup since version 1.146 (November 2026). They are the same files Copilot CLI reads:
   - **For one workspace (tested):** `.mcp.json` in the workspace root, the same file as for Claude Code above. This is what the test in the table used: VS Code 1.148 started the server from it and showed the confirmation question.
   - **For every workspace (not tested with VS Code yet):** `~/.copilot/mcp-config.json`. Run **MCP: Add Server** from the Command Palette and choose **Global** > **Copilot Global**, with the command `uvx` and the argument `mcp-sap-gui[screenshots]`. The `copilot mcp add` line above writes the same file.
2. Open Copilot Chat and switch to Agent mode.
3. Start the server from the tools list.

Notes:

- VS Code's reference shows the entry with one more line, `"tools": ["*"]` (every tool of the server); the test worked without it.
- The older file, `.vscode/mcp.json`, has `servers` in place of `mcpServers`. VS Code passes an existing entry in it on to Copilot, but the file belongs to its Local harness, which is deprecated and to be removed in February 2027.
- VS Code shows `sap_preview` as a rendered card with the screenshot and the values about to be written (install with `mcp-sap-gui[screenshots,apps]`; see [Configuration](CONFIGURATION.md#preview-cards)).

## Codex CLI

```powershell
codex mcp add sap-gui -- uvx "mcp-sap-gui[screenshots]"
```

That writes `~/.codex/config.toml`. You can take your time with a confirmation question: with Codex 0.180.0 an answer after more than two and a half minutes still counted, without any setting.

An older Codex that speaks MCP 2025-06-18 (seen with 0.165.0) waits for the question inside the tool call, and its default of 60 seconds can cut you off while you read. Update Codex, or add a longer tool timeout to the file by hand:

```toml
[mcp_servers.sap-gui]
command = "uvx"
args = ["mcp-sap-gui[screenshots]"]
tool_timeout_sec = 300
```

For one project only, put the same section in `.codex/config.toml` in that folder; Codex reads it once you trust the folder.

## Claude desktop app

The **Code** tab shows the confirmation questions since version 19.39161.1 (17 December 2026), the **Chat** tab does not (see the table above). In Chat the assistant can start transactions, read screens and fill them; a save is refused, and you press Save in SAP GUI yourself, unless you wrote a [rule for a test system](SYSTEM_RULES.md#saves-without-a-question). Add `--read-only` when it is to change nothing and read only the screens you open ([above](#which-clients-show-the-confirmation-questions)).

- **Chat** (includes Cowork) reads `%APPDATA%\Claude\claude_desktop_config.json`:

  ```json
  {
    "mcpServers": {
      "sap-gui": {
        "command": "uvx",
        "args": ["mcp-sap-gui[screenshots]"]
      }
    }
  }
  ```

  Quit the app from the tray icon and start it again after editing the file.
- **Code** is Claude Code. It uses the same configuration as the Claude Code CLI above: add the server there, and the questions show. The tab also lists the servers of the app's file, but reaches them through the same client as Chat, which does not support the questions.

## Google Antigravity

The Antigravity CLI, IDE and app share one MCP configuration: `~/.gemini/config/mcp_config.json` for every project, or `.agents/mcp_config.json` in a workspace.

```json
{
  "mcpServers": {
    "sap-gui": {
      "command": "uvx",
      "args": ["mcp-sap-gui[screenshots]"]
    }
  }
}
```

Not tested yet with the confirmation questions.

## Any other client

Give it the launch definition above. Then check the setup by asking:

```text
Connect to my open SAP session and tell me what system I'm on
```

Running the server from a source checkout instead of PyPI: [CONTRIBUTING](../CONTRIBUTING.md#running-from-a-source-checkout).

## Official client documentation

- Claude Code: https://code.claude.com/docs/en/mcp
- GitHub Copilot: https://docs.github.com/en/copilot/how-tos/provide-context/use-mcp
- VS Code: https://code.visualstudio.com/docs/agents/reference/mcp-configuration
- Codex: https://developers.openai.com/learn/docs-mcp
- Google Antigravity: https://antigravity.google/docs/mcp/
