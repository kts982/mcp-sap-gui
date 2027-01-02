# mcp-sap-gui: SAP GUI for Windows

This plugin lets your AI assistant work in the SAP GUI you have open: read screens and tables, fill fields, run transactions, and save test evidence. It starts the [mcp-sap-gui](https://github.com/kts982/mcp-sap-gui) server on your PC and adds four skills. Not affiliated with SAP SE.

## What you need

- **Windows** with SAP GUI for Windows. On macOS and Linux every SAP call fails.
- **SAP GUI Scripting** allowed in SAP GUI and on the SAP system: [Preparing SAP](https://github.com/kts982/mcp-sap-gui/blob/master/docs/SAP_SETUP.md).
- **uv**, which downloads and starts the server: `winget install --id=astral-sh.uv -e`

Run this once before you install the plugin. It checks the PC, changes nothing, and downloads the server, so that the first start is quick:

```powershell
uvx "mcp-sap-gui[screenshots]==0.7.3" --doctor
```

Start with a test system.

## Install

Did you add the server by hand before? Read [One server, not two](#one-server-not-two) first.

**Claude Code** (terminal, and the Code tab of the Claude desktop app)

```powershell
claude plugin marketplace add kts982/mcp-sap-gui
claude plugin install mcp-sap-gui@kts982
```

**GitHub Copilot CLI**

```powershell
copilot plugin marketplace add kts982/mcp-sap-gui
copilot plugin install mcp-sap-gui@kts982
```

**Codex** (the desktop app uses what you install here)

```powershell
codex plugin marketplace add kts982/mcp-sap-gui
codex plugin add mcp-sap-gui@kts982
```

Then start a new session and ask: "Check my SAP GUI setup, including the confirmation question test." If the assistant takes another skill, name this one: "Use the /sap-setup skill."

Tested with this plugin on 30 December 2026, each with a confirmation question that a person saw and answered: Claude Code 2.1.358, the Code tab of the Claude desktop app 20.10192.1, GitHub Copilot CLI 1.0.129, Codex CLI 0.180.0 and the Codex desktop app 26.1218.14179.0.

## The skills

| Skill | What it does |
|---|---|
| `sap-setup` | Checks the PC, SAP GUI Scripting, the confirmation questions and your rules, and says what is missing |
| `sap-status` | Says which system, transaction and popup you are on |
| `sap-explore` | Explains the screen you have open: fields, tables, buttons |
| `sap-test-evidence` | Goes through your test steps, compares the values and saves one marked screenshot per step |

## Safety

The plugin starts the server with its default settings, the same as an installation by hand.

- **A save asks you first**, in the assistant's window. Where a program does not show the question, the save is refused, and you press Save in SAP GUI yourself. [Which programs show it](https://github.com/kts982/mcp-sap-gui/blob/master/docs/CLIENTS.md#which-clients-show-the-confirmation-questions)
- **Not everything that changes data is a save.** Some SAP functions post or change something without one: [Confirmations](https://github.com/kts982/mcp-sap-gui/blob/master/docs/CONFIRMATIONS.md).
- **Keep the assistant away from production** with a rules file of your own: [Rules per SAP system](https://github.com/kts982/mcp-sap-gui/blob/master/docs/SYSTEM_RULES.md). It counts for the plugin too.

### One server, not two

If you added `sap-gui` by hand before, the plugin does not take over its options, such as `--read-only`, `--confirm` or `--audit-log`. In Claude Code both servers then run side by side, and the assistant can use the one without your options.

- **You use such options:** keep your entry and do not install the plugin.
- **You do not:** remove your entry first, for example with `claude mcp remove sap-gui`.

## What it downloads and sends

- At the start `uvx` downloads the server in the version above, and the packages it needs, from PyPI. After that it runs from the cache.
- The server itself works with SAP GUI on your PC and with nothing else. What it reads from the screen goes to your AI assistant, and so to the provider of its model.

License: MIT
