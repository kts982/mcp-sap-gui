# Security guide

The server lets an AI assistant work in SAP GUI as the logged-on user. Everything it does runs under that user's SAP authorizations and shows in SAP's logs as that user's activity. **The SAP user's authorizations are the security boundary.** The safeguards below keep an assistant from going places by mistake and keep you in charge of what is written. They do not replace that boundary.

To report a vulnerability, see [SECURITY.md](../SECURITY.md).

## Safeguards at a glance

| Safeguard | What it does | Set with |
|---|---|---|
| [Transaction policy](#transaction-policy) | Which transactions the assistant may start | `--policy-preset`, `--policy-file`, `systems.json` for single SAP systems, and a [rules file for the whole PC](#rules-for-every-user-of-a-pc) that an administrator names |
| [Confirmations](CONFIRMATIONS.md) | Saves always wait for your yes, unless a script started the server with `--client-approves save` ([Scripted clients](CONFIRMATIONS.md#scripted-clients)); on single SAP systems `systems.json` can refuse them, or take only a person's yes, and so can an administrator's rules file for the whole PC; confirmation points add more | `--confirm`, or in the chat; `save` in `systems.json` or in the machine-wide file |
| [Read-only mode](CONFIGURATION.md#options) | Refuses every tool that can change something | `--read-only` |
| [Profiles](CONFIGURATION.md#profiles) | Which tools the assistant sees at all | `--profile` |
| [Audit log](#audit-log) | Every call, question and answer as JSON lines | `--audit-log` |
| Credentials | Passwords are never a tool parameter and never reach the client, its history or the audit log | logon in SAP Logon, or `SAP_*` variables |
| [Window on top](TROUBLESHOOTING.md#a-popup-is-open) | While a popup is open, nothing is done to a window below it: SAP GUI would hand the action to the popup, where it runs with another meaning, does nothing or is lost. A key that would answer a popup that looks like a save prompt, or whose question cannot be read, is refused; Cancel, help and value help are sent | always on |
| Element ID checks | IDs the assistant passes are validated before they reach SAP GUI: visible ASCII characters only, and the element a tool presses, writes to or selects must report the ID that was asked for. Full session paths are shortened to `wnd[0]/...`. A call with a NUL character in any argument, or with an argument that is no text, number, true, false, null, list or object, is refused | always on |
| [HTTP checks](CONFIGURATION.md#http-transport) | Over HTTP, requests for another host name or from another web origin are refused (DNS rebinding) | `--allowed-host`, `--allowed-origin` |

Every tool is tagged `read` or `write` and carries the MCP hints `readOnlyHint` and `destructiveHint`, so a client can show what a call may do before it runs.

## Transaction policy

The policy decides which transactions an assistant may start. What is dangerous depends on who runs the server against which system, so it is configurable.

- **`--policy-preset default`** (the default) blocks user and role administration (`SU01`, `SU10`, `SU01D`, `PFCG`, `SU53`), logs and dumps (`SM21`, `ST22`), development and program execution (`SE38`, `SA38`, `SE80`, `SE37`, `SE16N`), and system administration (`STMS`, `SCC4`, `RZ10`, `RZ11`, `SM36`, `SM49`, `SM69`, `SM59`, `STRUST`, `SICF`, `SM01`, `SM18`, `SM19`). It also blocks the session commands `/nex`, `/nend` and `/i`, which log off or close sessions, until an `allow` entry opens one. Customizing and display work (`SM30`, `SM34`, `SPRO`, `SE16`, `SE11`) stays open.
- **`--policy-preset abap-dev`** additionally allows `SA38`, `SE11` and `SE80`, for developers testing their own programs.
- **`--policy-preset strict`** blocks everything the policy file does not allow: an allowlist.
- **`--policy-file policy.json`** adds to the preset: `{"preset": "abap-dev", "block": ["ZHR*"], "allow": ["SM59"]}`. Entries are transaction codes or patterns with the wildcards `*` and `?` (`SU*`, `/SCWM/*`, `F-*`), and `allow` always wins over `block`. A code may contain the characters SAP's own codes use (`F-02`, `F.13`, `BRF+`); a set of characters like `[AB]` is not supported and the entry is refused. Write a pattern without a command prefix: `/SCWM/*`, not `/n/SCWM/*`. A pattern is matched as written, so one that starts with `/n/`, `/o/` or `/*` and a code (`/*SE38`) would match nothing you meant, and the server refuses it at start; `/*` alone (every code in a namespace) and `/*/MON` stay valid. Without the option the server reads `$MCP_SAP_GUI_POLICY_FILE`, else `%APPDATA%\mcp-sap-gui\policy.json` if it exists. The server asks Windows for that folder of the account it runs as, so an `APPDATA` variable in the client's server entry does not move it. `--policy-file` and `MCP_SAP_GUI_POLICY_FILE` in a server entry still name the file, and come before the per-user one: who can edit the server entry can choose the policy file. Keep the file outside the assistant's workspace, so it cannot edit it.
- Two policy examples ship in the repository's [`examples/`](../examples/) folder: `policy.example.json` starts from `default`, also blocks a customer namespace (`ZHR*`) and `SE16`, and allows `ST22` for dump analysis; `policy.strict.example.json` is an allowlist: only the transactions it names start. It is not a display-only setup: `SM30`, `SM34` and `/SCWM/PRDI` change data, and a display transaction such as `ME23N` has a button that switches to change mode. To make one your own policy:

  ```powershell
  New-Item -ItemType Directory -Force "$env:APPDATA\mcp-sap-gui"
  Copy-Item examples\policy.example.json "$env:APPDATA\mcp-sap-gui\policy.json"
  ```

### A policy for one SAP system

`systems.json` in your own folder (`%APPDATA%\mcp-sap-gui\systems.json`, beside `policy.json`) sets the policy for single systems. A trial system open, one system as an allowlist, no save by the server on a third, a fourth the assistant does not work in at all, everything else as before:

```json
{
  "systems": {
    "DEV/100": { "transactions": "open" },
    "QAS":     { "transactions": { "preset": "strict", "allow": ["MM03", "VA03"] } },
    "TST":     { "save": "deny" },
    "PRD":     { "attach": "deny" }
  }
}
```

- **How a system is written.** As the server shows it: `DEV/100` is client 100 of system DEV, `DEV` alone is every client of DEV. `"default"`, beside `"systems"`, is the entry for every system that is not named. An entry can set `attach`, `transactions` and `save`, each optional, and for each key the server takes the first of the three that sets it. Patterns are not supported.
- **What `transactions` holds.** A preset name, or the object a policy file holds (`preset`, `block`, `allow`). The preset `open` exists only here: every transaction starts. The session commands (`/nex`, `/nend`, `/i`) stay blocked until the `allow` list of the entry names one; a wildcard does not open them. `open`, and an `allow` entry made of wildcards only, are accepted only in an entry with system and client, so every open system is named.
- **How it counts.** An entry stands in for the general policy (the per-user `policy.json`, else the preset `default`) on its system, as one unit: lists are never merged. A system without an entry keeps the general policy.
- **Launch options still count.** With `--policy-preset`, `--policy-file` or `MCP_SAP_GUI_POLICY_FILE` in the server entry, a transaction has to pass that policy on every system as well: a launch option is never loosened by `systems.json`. So `open` in the file does not open more than the option permits, and a strict entry in the file still holds under a policy file that someone named in a server entry. `--policy-preset` alone still takes the lists of your own `policy.json`, as it always did: an `allow` entry there opens a code under the preset. `--allowed-transactions` counts on every system.
- **Which system a session is on.** The server goes by the system ID and the client the SAP session itself reports, read again at each call; never by the name of the SAP Logon entry or a tool argument. A session that is not logged on starts nothing while the file sets `transactions`, and takes no code in its command field: a logon screen reports a client of its own (000 on SAP GUI 8.10), not the one you log on to, so no rule is looked up by it. System ID and client are not unique: an entry for `DEV/100` matches every system that reports DEV and 100.
- **Where the file is.** Only in your own folder: no option and no variable names another place, so a project file cannot. It is read once at start. A file the server cannot read as intended stops the start with the file and the line. It also stops when `default` sets `transactions` while a `policy.json` stands in the same folder, because both would be your policy for the systems without an entry of their own: keep one of the two. An `allow` entry made of wildcards only cannot move into `default`, which does not take it.
- **What `save` holds.** What happens at a save on that system, one of three values. `"deny"`: a save is refused there. F11, the Save button and a popup answer that may save get an error, and the save question is not asked; the entries stay on the screen and you save in SAP GUI yourself. The error tells the assistant to leave every save on that system to you. `"ask-user"`: you are asked, and only a person's yes counts: `--client-approves save` does not answer on that system, so a yes that comes faster than a person can give one is refused there as it is without the option. `"ask"`: you are asked as without the file. A system that no entry sets `save` for is asked about as before.
- **What `save` does not do.** It covers what the save question covers, no more: a save through a menu or an application button is not recognised as one ([Known gaps](CONFIRMATIONS.md#known-gaps)), and `deny` does not stop the assistant from filling the screen. So `deny` is the strictest value the server has, not a lock on the system: what must never be saved there is a matter of the SAP user's authorizations. With the confirmation point `all_writes` on, a save that `deny` refuses is refused before its question, as a target below an open popup is: nobody is asked about a save that cannot happen. Where the server cannot read the screen at that point, it asks, and the save is refused after the answer. `ask-user` is as strong as the check for a person, which goes by how fast the answer comes: a program that waits before it answers reads as a person. Where a program's yes must not count at all, write `deny`. While an entry says `deny` or `ask-user`, a session that is not logged on saves nothing, and a popup answer is pressed only if the session still reports the system the question was asked on.
- **What `attach` holds.** `"deny"`: the assistant does not work in a session on that system. `sap_connect_existing` does not attach to it, and every later call is refused too when the session the chat is attached to is on such a system by then: the chat is detached, and the SAP window stays open for you. The second check is there because a session attached on the logon screen gets its client only at the logon. A session that is not logged on is judged by the entry of its system and by `default`, not by an entry for one client. `"allow"` on its own limits nothing; in the same file a more specific `allow` makes an exception to a broader `deny` (`"default": {"attach": "deny"}` with `"DEV/100": {"attach": "allow"}` opens DEV/100 only), but never to the machine-wide file.
- **`sap_connect` and the password.** It checks before it types anything, by the system the logon screen reports and the client the logon leads to: its `client` argument (or `SAP_CLIENT`), else the client field. With neither, the client is not known, and the logon is refused when an entry for one client of that system says `deny`, because the logon may lead there; the assistant is told to pass the client. A client it was given counts only when the logon screen takes it: when the client field shows another client after it was typed, or none, it types no user name and no password and closes the window. It checks again after the logon, and on a deny, or when the system cannot be read, it closes the window it opened.
- **What `attach` does not do.** The tools that do not act through the session are not refused: `sap_disconnect`, `sap_set_confirmation_points`, the guides, and `sap_list_connections`, which still lists sessions on such a system with their system, client, user and window title. It binds this server, not SAP GUI: you work in that system as before.

A refusal says what blocked: the entry of the system, the general policy (with the system the session is on), a launch option, `--allowed-transactions`, or the machine-wide rules file; for a save or an attach, the entry that says `deny`.

#### Examples to copy

Three examples ship in the repository's [`examples/`](../examples/) folder.

- **`systems.example.json`, for a consultant who works in several customer systems.** Every system the file does not name is *no-save*, the docs' word for `"save": "deny"`: the assistant looks things up and fills in screens there, and you press Save. A save on the development and test systems it names is asked about, and the assistant does not work in production at all. It is an example, not a default: without a file every system is asked about as before.

  ```json
  {
    "default": { "save": "deny" },
    "systems": {
      "DEV/100": { "save": "ask" },
      "QAS/200": { "save": "ask" },
      "PRD":     { "attach": "deny" }
    }
  }
  ```

- **`systems.trial.example.json`**: every transaction starts on one trial system, `DEV/100`, and every other system stays as it was. The session commands stay blocked there as well.
- **`systems.machine-wide.example.json`**: the rollout example of the [machine-wide file](#rules-for-every-user-of-a-pc), with every save refused and two groups of transactions blocked on every system. It is not for your own folder: there `open` needs an entry with system and client, and the server would not start.

Put your own systems in place of `DEV/100`, `QAS/200` and `PRD`: the system ID and client of each, which `sap_list_connections` shows for every open session. Then copy the file to your folder, check it, and restart the server:

```powershell
New-Item -ItemType Directory -Force "$env:APPDATA\mcp-sap-gui"
Copy-Item examples\systems.example.json "$env:APPDATA\mcp-sap-gui\systems.json"
uvx mcp-sap-gui --show-policy DEV/100
```

### Rules for every user of a PC

An administrator can put a second rules file in force for everyone who runs the server on a PC. It has the format of `systems.json`, and it can only tighten: nothing in it opens what your own files, the launch options or the built-in rules refuse.

One registry value names the file. It is a plain text value (`REG_SZ`) with the full path:

```powershell
# In a PowerShell that runs as administrator
New-Item -ItemType Directory -Path "C:\Program Files\mcp-sap-gui" -Force
Copy-Item .\systems.json "C:\Program Files\mcp-sap-gui\systems.json"
New-Item -Path "HKLM:\SOFTWARE\Policies\mcp-sap-gui" -Force
New-ItemProperty -Path "HKLM:\SOFTWARE\Policies\mcp-sap-gui" -Name SystemsFile -PropertyType String -Value "C:\Program Files\mcp-sap-gui\systems.json"
```

A rollout where every save is refused and two groups of transactions do not start, on any system:

```json
{ "default": { "save": "deny", "transactions": { "preset": "open", "block": ["F-*", "FB*"] } } }
```

- **How it counts.** As one more layer that can say no. Where the file sets `transactions` for a system, a transaction has to pass that as well as your own policy and the launch options. For a save the stricter of this file's value and yours counts: `deny`, then `ask-user`, then `ask`. A key the file does not set limits nothing, and a system it does not name (without `default`) is not limited.
- **What `transactions` means here.** The entry is this layer's own limit, and the other layers still decide inside it. `"preset": "open"` with a `block` list blocks those codes and nothing else. An entry without a preset starts from `default`, as in every policy file, and then this layer blocks `SE38` and the rest of that list for every user, also for one who runs `abap-dev`. An entry that sets `transactions` blocks the session commands (`/nex`, `/nend`, `/i`) too, `open` included, until its `allow` list names them.
- **Every value on every entry.** `open` and an `allow` entry made of wildcards only need no entry with system and client here, because nothing in this file can loosen.
- **`--client-approves save`** counts only where the result is `ask`. `"default": {"save": "ask-user"}` in this file switches it off on that PC: no program answers a save there.
- **What stops the server.** The value is set and its file is missing, cannot be read or is not a rules file. The value itself cannot be read. The value is no plain text (`REG_EXPAND_SZ` is refused too: its variables come from the environment, which the program that starts the server sets) or no full path; an empty value is no path, so delete the value to take the file out of force, do not clear it. The 64-bit and the 32-bit view of the registry name different files; Windows keeps this key as one for both, so that is not expected. The message names the value or the file and the line, and says that an administrator has to correct it. The server never goes on without rules that an administrator put in force. Started another way than by its own command (`mcp-sap-gui`, or `python -m mcp_sap_gui.server`), for example with `fastmcp run`, it reads none of its settings and does not start at all.
- **Protect the file.** Only an administrator can write the registry value, and the value is the administrator's word for where the file is. The file is as safe as its folder. A folder under `C:\Program Files` is read by every user and written by administrators only. `C:\ProgramData` is no such place: by default every user may create folders and files in it, so a user can make the folder before you do, and then owns it. Use a local disk, not a mapped drive letter, which a user can point somewhere else. Check with `icacls` that the users of the PC cannot write to the file or its folder. The server does not check that. A rule in a file its user can edit holds nothing.
- **What it binds.** This server, as it is installed. It does not bind the user: someone who can run other programs on the PC can start a changed copy of the server, or drive SAP GUI without it. What a user must not do in SAP is a matter of SAP authorizations and of the scripting settings of the SAP system ([For Basis and security teams](#for-basis-and-security-teams)).
- **What a refusal says.** That the machine-wide rules file blocked, with the entry, and that only an administrator can change it. It does not say where the file is: the path is in the server's start log and in the audit log.
- **`attach`.** `"deny"` here counts as in `systems.json`, and an `"allow"` in your own file does not undo it.

### Checking the rules

`--show-policy` prints what a start with the same options and files would run with, and exits. Nothing is started and nothing is written to the audit log. With a system (system ID and client) it also says what counts there:

```powershell
uvx mcp-sap-gui --show-policy DEV/100
```

```text
mcp-sap-gui 0.7.0: the rules a start with these options and files runs with. Nothing was started.

Transaction policy: preset 'default' (built in, no policy file)
Machine-wide rules file: none (nothing names one in the registry: HKEY_LOCAL_MACHINE\SOFTWARE\Policies\mcp-sap-gui, value SystemsFile)
The user's rules file: C:\Users\you\AppData\Roaming\mcp-sap-gui\systems.json
  SHA-256 68c22e46a0cdbc1e3dcfed86e9d9b00cf565821e97a150de1c694b1cb0d64850
  "DEV/100": transactions preset 'open'
  "PRD": save deny

On DEV/100, the assistant may attach to a session (no rule per system says "attach": "deny" for it).
On DEV/100, a transaction starts when each of these permits it:
  - systems.json, entry "DEV/100": preset 'open'
On DEV/100, a save is asked about ("ask", no rule sets it).
A save is what the server recognises as one: F11, the Save button and a popup answer that may save.
The session commands (/nex, /nend, /i) start only where a policy names them in its allow list.
```

- **A way to test a file before a restart.** The files are read as at a start. One that cannot be used stops the check with the message a start would give.
- **Give it the options of the server entry.** `--policy-preset`, `--policy-file` and `--allowed-transactions` count in the answer, and so does `MCP_SAP_GUI_POLICY_FILE` in the environment the check runs in. A check without them answers for a start without them.
- **Whether the assistant may work there at all** is the first line under the system; with `"attach": "deny"` it names the file and the entry, and the rest still says what would count there.
- **Every layer is listed.** A transaction has to pass each line under the system: the machine-wide rules file, a policy named by a launch option, your entry for the system or the general policy, and `--allowed-transactions`. "I wrote `open` and it is still blocked" has its answer in that list.
- The system is the one you name. The server itself goes by what the SAP session reports.

In a session the assistant gets the same answer. Where a rules file sets `transactions` or `save` for some system, the result of an attach (`sap_connect_existing`, `sap_connect`) and of `sap_get_session_info` carries `rules`, looked up by the system and client the session reports. With the file above, on PRD/100:

```json
"rules": {
  "system": "PRD/100",
  "transactions": [
    { "set_by": "built-in", "policy": "preset 'default'" }
  ],
  "save": {
    "rule": "deny",
    "set_by": "systems.json",
    "entry": "PRD",
    "note": "A save (F11, the Save button, a popup answer that may save) is refused on PRD/100. Leave every save there to the user, who can save in SAP GUI. Tell the user now."
  }
}
```

- `transactions` lists the layers in the order they are asked; a transaction starts when every one permits it. `set_by` is `machine-wide file`, `launch options`, `systems.json`, `policy.json` or `built-in`. The list from `--allowed-transactions` is an entry with `only`.
- `save.rule` is `deny`, `ask-user` or `ask`. A `deny` comes with the note, so that you hear it at the start of a task and not at its last step.
- It names the file, never where the file is, as the refusals do.
- A session that is not logged on has no client yet: `rules` then says that no rule can be looked up and what is refused meanwhile.
- Without such a file the results are as they were, and the system is not read for it.

How the policy holds:

- It is read once at startup and written to the audit log with the file's SHA-256. No tool can change it, and a policy file that cannot be read stops the server instead of falling back to something more permissive.
- Matching ignores case and handles the `/n`, `/o` and `/*` prefixes and spaces. A code in a namespace is checked under its own name, with or without a prefix and whatever letter the namespace starts with: for `sap_execute_transaction`, `/n/OPT/VIM_WP` and `/OPT/VIM_WP` are both `/OPT/VIM_WP`, and that code is what the tool sends to SAP.
- Writing a blocked transaction into the command field, or into a field that works as one (`txtOK_CODE` and similar), is blocked as well, with a prefix (`/nF-02`) and without one (`F-02`): on the SAP Easy Access screen a code without a prefix starts the transaction. A value written there goes to SAP as it is, and SAP takes one prefix (`/n`, `/o` or `/*`) off the front of it: `/OPT/VIM_WP` without a prefix is `/o` and `PT/VIM_WP` for SAP. For such a value the policy has to permit both names, and the refusal says to write `/n/OPT/VIM_WP`. Behind a leading `=` SAP takes no prefix off: `=/OPT/VIM_WP` is `/OPT/VIM_WP` for SAP, and that one name is checked.
- In the command field the code is the first word of the value, because SAP ends it at the first space: `SU01 X` is checked as `SU01`, also behind a prefix (`/nSU01 X`), behind a leading `=`, and for a code in a namespace (`/SCWM/MON X`). A first word that starts with another character than a letter, a digit, `_` or `/` (`%PC`, `&ALL`) is a function code and is not checked. With `--policy-preset strict` a function code such as `BACK` or `P+` therefore needs an `allow` entry before it can be typed there. `sap_set_batch_fields` refuses a value for a command field that is no text (a number, `true`): SAP GUI would convert it its own way, and the policy could not check what SAP then reads. A value with a character that cannot be seen (a control character, a tab, a line break, a no-break space, a zero-width space) is refused for the same reason. Visible characters outside ASCII pass as what they are: SAP looks a code up as it is written, so `SU01` in full-width letters is a transaction SAP does not know (seen on SAP GUI 8.10 with a Unicode system).
- The older `--allowed-transactions T1 T2 ...` restricts on top of the policy: only the listed codes may start, and only when the policy permits them too. It takes exact codes. A pattern (`SU*`) stops the server at startup; patterns go in the `allow` list of a policy file, with `--policy-preset strict`. Given without a code, it refuses every transaction.

It is a guardrail against an assistant's mistakes, not a security boundary: a blocked transaction can often be reached another way, through a menu path or a screen you left open. The SAP user's authorizations are the boundary.

## Audit log

`--audit-log FILE` writes one JSON object per line. Arguments are recorded with secrets masked: an argument named like a password, token or secret, and a value written into a field whose ID or column looks like one (`pwdRSYST-BCODE`, `PASSWORD`). The field itself stays visible, so the log shows where a value went. With `--code-mode`, the script of an `execute` call is recorded by its hash and size (`sha256`, `chars`, `lines`), not its text: masking by name cannot find a value written into source code. Each call the script makes has its own line, masked as above.

| `event` | When | Fields |
|---|---|---|
| `settings` | At startup, as the first line | `ts` (the start time; the `policy` and `object_tree` lines of the same start carry the same value), `version` (the server's), and the options as they apply to this run: `read_only`, `profile`, `confirm`, `client_approves`, `code_mode`, `strict_errors`, `detach_on_exit`, `transport`; with `--transport http` also `host`, `port`, `allowed_hosts`, `allowed_origins`. A setting that is off is written as `false` or `[]`, and a value an environment variable set counts (`strict_errors`) |
| `policy` | At startup | `ts`, `preset`, `source`, `block`, `allow`, `file_sha256` (when a policy file was read), `allowed_transactions` (when `--allowed-transactions` was given); when `systems.json` exists also `systems_file` (`path`, `sha256`, `rules`: the entries as they were read, each with the preset and the `block` and `allow` lists of its `transactions`, with its `save` and with its `attach`, `transactions_set_in`: the entries that set `transactions`, `save_set_in` and `attach_set_in`: the entries that set `save` and `attach`, each with its value) and `policy_from_launch` (a launch option named the policy, so it counts on every system); when the registry names a machine-wide rules file also `machine_systems_file`, with the same six fields |
| `tool_call` | Every tool call | `ts`, `tool`, `args`, `status` (`ok`, `error`, or `input_required` when the call asks you a question on MCP 2026-07-28), `duration_ms`, `error` and `error_msg` on a failure, `sap` (the system, client and user the chat is attached to; read again for a call that is checked by the rules of its system), `protocol` (the MCP protocol version), `mcp_client` (the client's name and version as it reports them) |
| `confirmation` | Every question and answer | `ts`, `point`, `tool`, `outcome`, `elapsed_ms`, `no_dialog`, `client_answer`, `approved_by`: see [Confirmations](CONFIRMATIONS.md#in-the-audit-log) |
| `attach` | `sap_connect_existing` attached the chat to an SAP session. A session that `sap_connect` opened has no line of its own: the `tool_call` line of that call carries `sap` | `ts`, `system`, `client`, `user`, `session`, `chosen_by` (`named`, `dialog` or `index`) |
| `object_tree` | At startup, when one-call reads are switched off somewhere or a trace file is set | `ts`, the switched-off call sites and the trace file |

## Recommended setup

- **Test and trial systems first.** Run against production only when your organisation has decided to, with the controls below.
- **A dedicated SAP user with minimal authorizations** for the work at hand.
- **Rules per SAP system** when you work in more than one: name the trial system where the assistant may start every transaction, make the systems you only look at no-save, and keep it out of production with `"attach": "deny"` ([Examples to copy](#examples-to-copy)). Check the file with `--show-policy` before you restart.
- **Scripting per user, not for everyone:** `sapgui/user_scripting_per_user` with the `S_SCR` authorization limits scripting to named users ([Preparing SAP](SAP_SETUP.md#where-scripting-is-restricted)).
- **`--read-only`** when the assistant is to change nothing and read only the screens you open; an allowlist (`--policy-preset strict` with a policy file) when it should look things up on its own, and for repeated automation.
- **`--audit-log`** on the server, together with SAP's own logging.
- **A client that shows the confirmation questions** ([Clients](CLIENTS.md)), so that saves need your yes.
- **Never make the HTTP transport reachable for users or machines you do not trust.** stdio, the default, has no network surface.

## For Basis and security teams

In short: the server is a local process on the user's own Windows PC. It attaches to SAP GUI sessions the user has already opened, or opens an SAP Logon entry and logs on with logon data from environment variables (`sap_connect`), through SAP's own Scripting API, and every action runs as that user, under that user's authorizations, and shows as that user's activity in SAP's logs. Scripting can be limited to named users (`S_SCR`) or to read-only on the SAP side ([Preparing SAP](SAP_SETUP.md#where-scripting-is-restricted)); on the server side, the transaction policy and the rules per SAP system, read-only mode, the confirmation questions and the audit log above add control and a record of what the assistant did. An administrator can name a rules file for every user of a PC that nothing in the users' own files or launch options can loosen. It binds the server as installed, not what a user can do in SAP by other means: [Rules for every user of a PC](#rules-for-every-user-of-a-pc).
