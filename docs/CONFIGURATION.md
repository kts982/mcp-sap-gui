# Configuration

Options go after the package name in the client's server configuration, for example:

```json
{
  "mcpServers": {
    "sap-gui": {
      "command": "uvx",
      "args": ["mcp-sap-gui[screenshots]", "--confirm", "field_writes", "--audit-log", "C:\\sap\\audit.jsonl"],
      "env": { "SAP_LANGUAGE": "EN" }
    }
  }
}
```

`uvx "mcp-sap-gui[screenshots]" --help` lists them all. The server reads them once at startup: to change one, change the configuration and restart the client.

## Options

| Option | What it does |
|---|---|
| `--read-only` | Refuses every tool that can change something: field writes, buttons, transactions, keys, table and tree actions. Reading works, on the screens you open yourself |
| `--profile exploration\|operator\|full` | Which tools the assistant sees at all (default `full`). See [Profiles](#profiles) |
| `--confirm POINT ...` | Confirmation points for every chat: `transactions`, `batch_fields`, `field_writes`, `all_writes`, `attach`. A chat can add points but never remove these. See [Confirmations](CONFIRMATIONS.md) |
| `--client-approves save` | For a script that starts the server, never for a chat client: every yes to a save question counts as the launching program's approval (`confirmed_by_launch`). stdio only; not with `--code-mode`. See [Scripted clients](CONFIRMATIONS.md#scripted-clients) |
| `--policy-preset default\|abap-dev\|strict` | Which transactions the assistant may start (default: the preset named in the policy file, else `default`) |
| `--policy-file FILE` | A JSON transaction policy with your own blocks and allows |
| `--allowed-transactions T ...` | An allowlist of exact codes (no patterns); it restricts on top of the policy. For patterns, use a policy file with `--policy-preset strict` |
| `--audit-log FILE` | Writes every tool call, question and answer as JSON lines. See [Audit log](SECURITY_GUIDE.md#audit-log) |
| `--no-strict-errors` | Returns a failed result as a normal result, not as an MCP error. See [Strict errors](#strict-errors) |
| `--compact-tools` | Leaves the tools for single actions out of the tool list; `sap_act` does them as its steps. See [Short tool list](#short-tool-list) |
| `--doctor` | Checks this PC, SAP GUI and the SAP systems you are logged on to, prints what is missing and what to do about it, and exits; nothing is started. Exit code 1 when there is a problem. See [Troubleshooting](TROUBLESHOOTING.md#start-here---doctor) |
| `--show-policy [SYSTEM]` | Prints the rules this start would run with and exits; nothing is started. See [Checking the rules](SYSTEM_RULES.md#checking-the-rules) |
| `--detach-on-exit` | On shutdown, leaves every SAP session open, also the ones the server opened with `sap_connect` |
| `--transport stdio\|http` | `stdio` (default) or streamable HTTP. See [HTTP transport](#http-transport) |
| `--host`, `--port` | HTTP bind address and port (default `127.0.0.1:8000`) |
| `--allowed-host HOST` | HTTP: another name clients use for this machine in the `Host` header (repeatable) |
| `--allowed-origin ORIGIN` | HTTP: a browser origin allowed to call the server (repeatable) |
| `--code-mode` | Experimental. See [Code mode](#code-mode-experimental) |
| `--debug` | Debug logging (to stderr) |

The transaction policy, the presets and the policy file are described in the [Security guide](SECURITY_GUIDE.md#transaction-policy), the rules for single SAP systems in [Rules per SAP system](SYSTEM_RULES.md). Where the server looks for each file: [Files](#files).

## Environment variables

Set them in the client's server configuration (`env`, as in the example above).

| Variable | What it does |
|---|---|
| `MCP_SAP_GUI_POLICY_FILE` | The policy file, when `--policy-file` is not given: [Files](#files) |
| `MCP_SAP_GUI_STRICT_ERRORS=0` | The same as `--no-strict-errors`. An option on the command line (`--strict-errors`, `--no-strict-errors`) wins over it |
| `MCP_SAP_GUI_DISABLE_OBJECT_TREE`, `MCP_SAP_GUI_TRACE_FILE` | Switches for a SAP GUI build that misbehaves on one-call reads: [SAP GUI versions](SAP_GUI_VERSIONS.md#switches-for-a-misbehaving-sap-gui-build) |
| `PREFAB_BUNDLED_RENDERER=1` | Builds the preview card without loading its renderer from a CDN: [Preview cards](#preview-cards) |
| `SAP_USER`, `SAP_PASSWORD`, `SAP_CLIENT`, `SAP_LANGUAGE` | Logon data for `sap_connect`. Passwords are never a tool parameter and never reach the client or the audit log. Logging on in SAP Logon yourself and attaching with `sap_connect_existing` is the safer way, since these values sit in a configuration file in plain text. In a source checkout a `.env` file in the repository root works too |

## Files

| File | Where the server looks for it | What it sets |
|---|---|---|
| `policy.json` | The file `--policy-file` names, else the one `MCP_SAP_GUI_POLICY_FILE` names, else `%APPDATA%\mcp-sap-gui\policy.json` if it exists | The [transaction policy](SECURITY_GUIDE.md#transaction-policy) |
| `systems.json` | Only `%APPDATA%\mcp-sap-gui\systems.json` | The [rules per SAP system](SYSTEM_RULES.md): `attach`, `transactions`, `save` |
| Machine-wide rules file | The path in the registry value `SystemsFile` under `HKEY_LOCAL_MACHINE\SOFTWARE\Policies\mcp-sap-gui`; no option and no variable names it | The same three keys, for [every user of a PC](SYSTEM_RULES.md#rules-for-every-user-of-a-pc). An administrator sets it, and it can only tighten |

`%APPDATA%\mcp-sap-gui` is the folder Windows gives for the account the server runs as; setting `APPDATA` or `USERPROFILE` in the client's server entry does not move it. The server does not start when Windows names no such folder, with or without a named policy file: `systems.json` is read from it as well.

The files are read once, at the start. `--show-policy` prints what a start would run with: [Checking the rules](SYSTEM_RULES.md#checking-the-rules).

## Extras

The package has optional parts, chosen in square brackets: `mcp-sap-gui[screenshots,apps]`.

| Extra | What it adds |
|---|---|
| `screenshots` | Screenshots 70-90% smaller (Pillow). Recommended |
| `apps` | The rendered `sap_preview` card in clients that support MCP Apps |
| `code-mode` | The sandbox for `--code-mode` |

## Profiles

Every tool is tagged `read` or `write`, and the profile decides which ones the assistant sees:

| Profile | Tools | What the assistant can do |
|---|---|---|
| `exploration` | `read` | Look only: inspect screens, read tables, take screenshots. It cannot navigate or change anything |
| `operator` | `read`, `write` | Normal SAP work: start transactions, fill fields, press buttons. The transaction policy and the confirmation questions still apply |
| `full` | all | All tools. The default. The same tools as `operator` in this release: `full` adds tools tagged `destructive`, and no tool has that tag |

The profile applies to every chat the server serves. A call to a tool the profile hides is refused as an unknown tool, and no confirmation question is asked about it. To be asked before writes in one chat only, use confirmation points.

## Short tool list

`--compact-tools` leaves 31 of the 63 tools out of the list the assistant gets: the ones for a single action, such as `sap_set_field` or `sap_press_button`. [`sap_act`](TOOLS.md#several-steps-in-one-call) does what they do as its steps, except for a few options (such as `skip_readonly` and `validate` of `sap_set_batch_fields`), and the list is a little over half as long (about 37,000 instead of 65,000 characters). It is meant for clients that put every tool into the model's context; a client that loads tools when they are needed, such as Claude Code, gains little.

- **It limits nothing.** The tools stay on the server, because a step of `sap_act` is a call of one of them, and a call by name still works, with all its checks and questions. To limit what the assistant may do, use `--read-only`, a [profile](#profiles) or the [rules per SAP system](SYSTEM_RULES.md).
- **Your client can no longer tell the actions apart.** With the full list you can always allow `sap_set_focus` and be asked about `sap_press_button`; with the short one both are `sap_act`. Let the server ask instead, with a [confirmation point](CONFIRMATIONS.md).
- It does not go with `--code-mode`, and with `--profile exploration`, which has no `sap_act`, it changes nothing.

## Strict errors

A failed SAP call has an `error` key in its result. The server returns such a result, and a `sap_set_batch_fields` call with a field that was not set, as an MCP error with the same content, so a client that only checks the MCP error flag does not treat a refused write as done. Up to 0.7 this was the option `--strict-errors` and off by default.

`--no-strict-errors` (or `MCP_SAP_GUI_STRICT_ERRORS=0`) returns them as normal results again, for a script of your own that relies on that. `sap_act` returns its failures as errors in any case. With `--code-mode` a failed call raises inside the script and ends it, unless the script catches the error; with `--no-strict-errors` the script goes on and has to check `error` itself.

## HTTP transport

stdio is the default and has no network surface: the client starts the server and talks to it directly. Only `--transport http` starts HTTP; FastMCP's own `FASTMCP_TRANSPORT` setting is not used. With `--transport http` the server listens on `127.0.0.1:8000`:

```powershell
uvx "mcp-sap-gui[screenshots]" --transport http
uvx "mcp-sap-gui[screenshots]" --transport http --host 0.0.0.0 --port 9000 --allowed-host sap-box
```

- A request addressed to a host name other than localhost, 127.0.0.1, the bound address or an `--allowed-host` is refused, and so is a browser request from another origin unless it is listed with `--allowed-origin`. That stops a web page from reaching the server through DNS rebinding. MCP clients send no `Origin` header and are not affected.
- Over HTTP the server needs a client on the session-based MCP protocol (2025-11-25 or earlier, for example VS Code). A request on MCP 2026-07-28 carries no client identity, so the server could not keep one SAP session per client, and refuses it with an error that says so. stdio works with every protocol version.
- An HTTP session that ends (the client closes it, or it is idle for 30 minutes) releases its SAP session and its confirmation points, and closes the SAP sessions the server opened for it, unless the server runs with `--detach-on-exit`.

The HTTP transport has no authentication of its own: never make it reachable from other machines you do not control.

## Preview cards

`sap_preview` always returns a written summary and the screenshot, so it works in every client. Clients that support MCP Apps (for example VS Code with Copilot) show a card with the screenshot and a table of the values about to be written instead. Install the `apps` extra for that: `uvx "mcp-sap-gui[screenshots,apps]"`.

By default the card loads its renderer from the jsDelivr CDN, so on a PC without internet access the card silently does not render. `PREFAB_BUNDLED_RENDERER=1` in the server's environment makes the renderer self-contained (about 6.3 MB inline, no third-party domains).

## Code mode (experimental)

`--code-mode` (with the `code-mode` extra) replaces the tool list with four meta-tools (`search`, `get_schema`, `tags`, `execute`): the assistant writes a short script that chains SAP calls in a sandbox. It is faster and cheaper on long chained flows such as full table dumps, and slower on quick questions. The confirmation questions and the transaction policy apply inside the sandbox too; on MCP 2026-07-28 a script cannot ask a question, so an action that needs one is refused there and has to be called directly. The audit log records a script by its hash and size, not its text, and each call it makes on a line of its own ([Audit log](SECURITY_GUIDE.md#audit-log)).

```powershell
uvx "mcp-sap-gui[screenshots,code-mode]" --code-mode
```
