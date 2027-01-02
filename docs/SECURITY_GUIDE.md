# Security guide

The server lets an AI assistant work in SAP GUI as the logged-on user. Everything it does runs under that user's SAP authorizations and shows in SAP's logs as that user's activity. **The SAP user's authorizations are the security boundary.** The safeguards below keep an assistant from going places by mistake and keep you in charge of what is written. They do not replace that boundary.

To report a vulnerability, see [SECURITY.md](../SECURITY.md).

## For Basis and security teams

- **Where it runs.** The server is a local process on the user's own Windows PC, and it works through SAP's own Scripting API.
- **Which sessions.** It attaches to SAP GUI sessions the user has already opened. `sap_connect` can also open an SAP Logon entry and log on with logon data from environment variables.
- **As whom.** Every action runs as that user, under that user's authorizations, and shows as that user's activity in SAP's logs.
- **Limits on the SAP side.** Scripting can be limited to named users (`S_SCR`) or to read-only: [Preparing SAP](SAP_SETUP.md#where-scripting-is-restricted).
- **Limits on the server side.** The transaction policy and the rules per SAP system, read-only mode and the confirmation questions add control, and the audit log adds a record of what the assistant did.
- **Rules for a whole PC.** An administrator can name a rules file for every user of a PC that nothing in the users' own files or launch options can loosen. With `"default": {"save": "ask"}` in it, no user can take the save question away. It binds the server as installed, not what a user can do in SAP by other means: [Rules for every user of a PC](SYSTEM_RULES.md#rules-for-every-user-of-a-pc).

## Safeguards at a glance

| Safeguard | What it does | Set with |
|---|---|---|
| [Transaction policy](#transaction-policy) | Which transactions the assistant may start | `--policy-preset`, `--policy-file` |
| [Rules per SAP system](SYSTEM_RULES.md) | For single SAP systems: whether the assistant may work there, which transactions it may start there, and whether a save is asked about, takes only a person's yes, is refused or is sent without a question | `systems.json`; for every user of a PC, a [rules file that an administrator names](SYSTEM_RULES.md#rules-for-every-user-of-a-pc) |
| [Confirmations](CONFIRMATIONS.md) | Saves wait for your yes, with two exceptions: a system that your own rules file names as one where nobody is asked ([Saves without a question](SYSTEM_RULES.md#saves-without-a-question)), and a script that started the server with `--client-approves save` ([Scripted clients](CONFIRMATIONS.md#scripted-clients)). Confirmation points add more. What counts as a save and what does not: [What asks](CONFIRMATIONS.md#what-asks) | `--confirm`, or in the chat |
| [Read-only mode](CONFIGURATION.md#options) | Refuses every tool that can change something | `--read-only` |
| [Profiles](CONFIGURATION.md#profiles) | Which tools the assistant sees at all | `--profile` |
| [Audit log](#audit-log) | Every call, question and answer as JSON lines | `--audit-log` |
| Credentials | Passwords are never a tool parameter and never reach the client, its history or the audit log | logon in SAP Logon, or `SAP_*` variables |
| [Window on top](#window-on-top) | While a popup is open, nothing is done to a window below it | always on |
| [Element ID checks](#element-id-checks) | IDs and arguments are checked before they reach SAP GUI | always on |
| [HTTP checks](CONFIGURATION.md#http-transport) | Over HTTP, requests for another host name or from another web origin are refused (DNS rebinding) | `--allowed-host`, `--allowed-origin` |

Every tool is tagged `read` or `write` and carries the MCP hints `readOnlyHint` and `destructiveHint`, so a client can show what a call may do before it runs.

### Window on top

- While a popup is open, nothing is done to a window below it: SAP GUI would hand the action to the popup, where it runs with another meaning, does nothing or is lost.
- A key that would answer a popup that looks like a save prompt, or whose question cannot be read, is refused. Cancel, help and value help are sent.
- The details and the error codes: [A popup is open](TROUBLESHOOTING.md#a-popup-is-open).

### Element ID checks

- IDs the assistant passes are validated before they reach SAP GUI: visible ASCII characters only.
- The element a tool presses, writes to or selects must report the ID that was asked for.
- Full session paths are shortened to `wnd[0]/...`.
- A call with a NUL character in any argument, or with an argument that is no text, number, true, false, null, list or object, is refused.

## Recommended setup

- **Test and trial systems first.** Run against production only when your organisation has decided to, with the controls below.
- **A dedicated SAP user with minimal authorizations** for the work at hand.
- **Rules per SAP system** when you work in more than one: name the trial system where the assistant may start every transaction, make the systems you only look at no-save, and keep it out of production with `"attach": "deny"` ([Rules per SAP system](SYSTEM_RULES.md#start-with-this-file); the trial system: [More examples](SYSTEM_RULES.md#more-examples)). Check the file with `--show-policy` before you restart.
- **Scripting per user, not for everyone:** `sapgui/user_scripting_per_user` with the `S_SCR` authorization limits scripting to named users ([Preparing SAP](SAP_SETUP.md#where-scripting-is-restricted)).
- **`--read-only`** when the assistant is to change nothing and read only the screens you open; an allowlist (`--policy-preset strict` with a policy file) when it should look things up on its own, and for repeated automation.
- **`--audit-log`** on the server, together with SAP's own logging.
- **A client that shows the confirmation questions** ([Clients](CLIENTS.md)), so that saves need your yes.
- **Never make the HTTP transport reachable for users or machines you do not trust.** stdio, the default, has no network surface.

## Transaction policy

The policy decides which transactions an assistant may start. What is dangerous depends on who runs the server against which system, so it is configurable.

- **`--policy-preset default`** (the default) blocks user and role administration (`SU01`, `SU10`, `SU01D`, `PFCG`, `SU53`), logs and dumps (`SM21`, `ST22`), development and program execution (`SE38`, `SA38`, `SE80`, `SE37`, `SE16N`), and system administration (`STMS`, `SCC4`, `RZ10`, `RZ11`, `SM36`, `SM49`, `SM69`, `SM59`, `STRUST`, `SICF`, `SM01`, `SM18`, `SM19`). It also blocks the session commands `/nex`, `/nend` and `/i`, which log off or close sessions, until an `allow` entry opens one. Customizing and display work (`SM30`, `SM34`, `SPRO`, `SE16`, `SE11`) stays open.
- **`--policy-preset abap-dev`** additionally allows `SA38`, `SE11` and `SE80`, for developers testing their own programs.
- **`--policy-preset strict`** blocks everything the policy file does not allow: an allowlist.
- **`--policy-file policy.json`** adds your own lists to the preset: [The policy file](#the-policy-file).

For single SAP systems, `transactions` in `systems.json` can stand in for this policy: [Rules per SAP system](SYSTEM_RULES.md#transactions).

### The policy file

A policy file adds your own lists to a preset:

```json
{ "preset": "abap-dev", "block": ["ZHR*"], "allow": ["SM59"] }
```

What the lists hold:

- Transaction codes, or patterns with the wildcards `*` and `?`: `SU*`, `/SCWM/*`, `F-*`.
- `allow` always wins over `block`.
- A code may contain the characters SAP's own codes use: `F-02`, `F.13`, `BRF+`.
- A set of characters like `[AB]` is not supported, and the entry is refused.
- Write a pattern without a command prefix: `/SCWM/*`, not `/n/SCWM/*`. A pattern is matched as written, so one that starts with `/n/` or `/o/`, or with `/*` and a code (`/*SE38`), would match nothing you meant, and the server refuses it at start. `/*` alone (every code in a namespace) and `/*/MON` are valid.

Which file the server reads:

1. The file that `--policy-file` names.
2. Else the file that the variable `MCP_SAP_GUI_POLICY_FILE` names.
3. Else `%APPDATA%\mcp-sap-gui\policy.json`, if it exists. The server asks Windows for that folder of the account it runs as, so an `APPDATA` variable in the client's server entry does not move it.

The first two come before the file in your own folder: who can edit the server entry can choose the policy file. Keep the file outside the assistant's workspace, so that the assistant cannot edit it.

Two policy examples ship in the repository's [`examples/`](../examples/) folder: `policy.example.json` starts from `default`, also blocks a customer namespace (`ZHR*`) and `SE16`, and allows `ST22` for dump analysis; `policy.strict.example.json` is an allowlist: only the transactions it names start. It is not a display-only setup: `SM30`, `SM34` and `/SCWM/PRDI` change data, and a display transaction such as `ME23N` has a button that switches to change mode. To make one your own policy:

```powershell
New-Item -ItemType Directory -Force "$env:APPDATA\mcp-sap-gui"
Copy-Item examples\policy.example.json "$env:APPDATA\mcp-sap-gui\policy.json"
```

### How the policy holds

- It is read once at startup and written to the audit log with the file's SHA-256. No tool can change it, and a policy file that cannot be read stops the server instead of falling back to something more permissive.
- Matching ignores case and handles the `/n`, `/o` and `/*` prefixes and spaces. A code in a namespace is checked under its own name, with or without a prefix and whatever letter the namespace starts with: for `sap_execute_transaction`, `/n/OPT/VIM_WP` and `/OPT/VIM_WP` are both `/OPT/VIM_WP`, and that code is what the tool sends to SAP.
- A value that a tool writes into the command field, or into a field that works as one (`txtOK_CODE` and similar), is checked as well:
  - **With a prefix and without one.** A blocked transaction is blocked with a prefix (`/nF-02`) and without one (`F-02`): on the SAP Easy Access screen a code without a prefix starts the transaction.
  - **The code is the first word of the value,** because SAP ends it at the first space: `SU01 X` is checked as `SU01`, also behind a prefix (`/nSU01 X`), behind a leading `=`, and for a code in a namespace (`/SCWM/MON X`).
  - **A code in a namespace without a prefix.** A value written there goes to SAP as it is, and SAP takes one prefix (`/n`, `/o` or `/*`) off the front of it: `/OPT/VIM_WP` without a prefix is `/o` and `PT/VIM_WP` for SAP. For such a value the policy has to permit both names, and the refusal says to write `/n/OPT/VIM_WP`.
  - **Behind a leading `=`** SAP takes no prefix off: `=/OPT/VIM_WP` is `/OPT/VIM_WP` for SAP, and that one name is checked.
  - **Function codes.** A first word that starts with a letter, a digit, `_` or `/` is checked as a transaction code, also when it is a function code (`BACK`, `P+`): with `--policy-preset strict` such a function code needs an `allow` entry before it can be typed there. A first word that starts with another character (`%PC`, `&ALL`) is a function code and is not checked.
  - **Values that are refused.** `sap_set_batch_fields` refuses a value for a command field that is no text (a number, `true`): SAP GUI would convert it its own way, and the policy could not check what SAP then reads. A value with a character that cannot be seen (a control character, a tab, a line break, a no-break space, a zero-width space) is refused for the same reason.
  - **Visible characters outside ASCII** pass as what they are: SAP looks a code up as it is written, so `SU01` in full-width letters is a transaction SAP does not know (seen on SAP GUI 8.10 with a Unicode system).
- `--allowed-transactions T1 T2 ...` restricts on top of the policy: only the listed codes may start, and only when the policy permits them too. It takes exact codes. A pattern (`SU*`) stops the server at startup; patterns go in the `allow` list of a policy file, with `--policy-preset strict`. Given without a code, it refuses every transaction.

It is a guardrail against an assistant's mistakes, not a security boundary: a blocked transaction can often be reached another way, through a menu path or a screen you left open. The SAP user's authorizations are the boundary.

## Rules per SAP system

`systems.json` sets rules for single SAP systems: whether the assistant may work there (`attach`), which transactions it may start there (`transactions`), and what happens at a save there (`save`). An administrator can put a second file of the same format in force for every user of a PC, and that file can only tighten. `--show-policy` prints the rules a start would run with. All of it, starting with an example file to copy: [Rules per SAP system](SYSTEM_RULES.md).

## Audit log

`--audit-log FILE` writes one JSON object per line. Arguments are recorded with secrets masked: an argument named like a password, token or secret, and a value written into a field whose ID or column looks like one (`pwdRSYST-BCODE`, `PASSWORD`). The field itself stays visible, so the log shows where a value went. With `--code-mode`, the script of an `execute` call is recorded by its hash and size (`sha256`, `chars`, `lines`), not its text: masking by name cannot find a value written into source code. Each call the script makes has its own line, masked as above.

| `event` | When | Fields |
|---|---|---|
| `settings` | At startup, as the first line | `ts` (the start time; the `policy` and `object_tree` lines of the same start carry the same value), `version` (the server's), and the options as they apply to this run: `read_only`, `profile`, `confirm`, `client_approves`, `code_mode`, `compact_tools`, `strict_errors`, `detach_on_exit`, `transport`; with `--transport http` also `host`, `port`, `allowed_hosts`, `allowed_origins`. A setting that is off is written as `false` or `[]`, and a value an environment variable set counts (`strict_errors`) |
| `policy` | At startup | `ts`, `preset`, `source`, `block`, `allow`, and the fields listed below the table |
| `tool_call` | Every tool call | `ts`, `tool`, `args`, `status` (`ok`, `error`, or `input_required` when the call asks you a question on MCP 2026-07-28), `duration_ms`, `error` and `error_msg` on a failure, `verdicts` (`passed`, `failed` or `error` for each check of `sap_assert` or of the `checks` of `sap_act`; not the value that was read), `sap` (the system, client and user the chat is attached to; read again for a call that is checked by the rules of its system), `protocol` (the MCP protocol version), `mcp_client` (the client's name and version as it reports them) |
| `confirmation` | Every question and answer, and every save that a rule refuses or sends without a question | `ts`, `point`, `tool`, `outcome`, `elapsed_ms`, `no_dialog`, `client_answer`, `approved_by`, and for a save without a question where it went: see [Confirmations](CONFIRMATIONS.md#in-the-audit-log) |
| `attach` | `sap_connect_existing` attached the chat to an SAP session. A session that `sap_connect` opened has no line of its own: the `tool_call` line of that call carries `sap` | `ts`, `system`, `client`, `user`, `session`, `chosen_by` (`named`, `dialog` or `index`) |
| `object_tree` | At startup, when one-call reads are switched off somewhere or a trace file is set | `ts`, the switched-off call sites and the trace file |

More fields of the `policy` line:

- `file_sha256`: when a policy file was read.
- `allowed_transactions`: when `--allowed-transactions` was given.
- `systems_file`: when `systems.json` exists. It has six fields:
  - `path` and `sha256`;
  - `rules`: the entries as they were read, each with the preset and the `block` and `allow` lists of its `transactions`, with its `save` and with its `attach`;
  - `transactions_set_in`: the entries that set `transactions`;
  - `save_set_in` and `attach_set_in`: the entries that set `save` and `attach`, each with its value.
- `save_without_question`: when an entry of `systems.json` says `"save": "allow"`. The systems where a save is sent without a question in this run; `[]` when the entries do not count (over HTTP, with `--code-mode`, in read-only mode, or under stricter machine-wide rules).
- `policy_from_launch`: also when `systems.json` exists. A launch option named the policy, so it counts on every system.
- `machine_systems_file`: when the registry names a machine-wide rules file. It has the same six fields.
