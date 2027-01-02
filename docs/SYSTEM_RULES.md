# Rules per SAP system

`systems.json` sets rules for single SAP systems: whether the assistant may work there (`attach`), which transactions it may start there (`transactions`), and what happens at a save there (`save`). Without a rules file no system has a rule: the assistant may attach to every session, the general [transaction policy](SECURITY_GUIDE.md#transaction-policy) counts on every system, and a save is asked about.

An administrator can put a second file of the same format in force for [every user of a PC](#rules-for-every-user-of-a-pc), the machine-wide rules file. `--show-policy` prints the rules a start would run with: [Checking the rules](#checking-the-rules).

## Start with this file

`systems.example.json` in the repository's [`examples/`](../examples/) folder is for a consultant who works in several customer systems:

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

- On DEV client 100 and QAS client 200, a save is asked about.
- In PRD, in every client, the assistant does not work at all.
- Every other system, and every other client of DEV and QAS, is *no-save*, the docs' word for `"save": "deny"`: the assistant looks things up and fills in screens there, and you press Save.

It is an example, not a default: without a file, a save is asked about on every system.

1. Copy the file to your folder:

   ```powershell
   New-Item -ItemType Directory -Force "$env:APPDATA\mcp-sap-gui"
   Copy-Item examples\systems.example.json "$env:APPDATA\mcp-sap-gui\systems.json"
   ```

   Without a checkout of the repository, run the first line and save the JSON above as `%APPDATA%\mcp-sap-gui\systems.json`.

2. In that file, put your own systems in place of `DEV/100`, `QAS/200` and `PRD`: the system ID and client of each. `sap_list_connections` shows them for every open session.
3. Check it, with one of your own systems in place of `DEV/100`. This prints what counts there and starts nothing ([Checking the rules](#checking-the-rules)):

   ```powershell
   uvx mcp-sap-gui --show-policy DEV/100
   ```

4. Restart the client, or reload its MCP servers: the file is read once, at the start of the server.

## The rules in short

1. **The file has one place:** `%APPDATA%\mcp-sap-gui\systems.json`, in your own folder, beside `policy.json`. No option and no variable names another place. A file the server cannot read as intended stops the start ([The file](#the-file)).
2. **A system is written as the server shows it.** `DEV/100` is client 100 of system DEV, `DEV` alone is every client of DEV. `"default"`, beside `"systems"`, is the entry for every system that is not named. Patterns are not supported. The server goes by what the SAP session reports, never by the name of the SAP Logon entry ([Which system a session is on](#which-system-a-session-is-on)).
3. **An entry can set three keys, each optional.** For each key on its own, the server takes the first of these three that sets it: the entry with system and client (`DEV/100`), the entry with the system alone (`DEV`), `default`.

   | Key | Values | When no entry sets the key |
   |---|---|---|
   | [`attach`](#attach) | `"allow"`, `"deny"` | The assistant may work there |
   | [`transactions`](#transactions) | A preset name, or the object a policy file holds (`preset`, `block`, `allow`) | The general policy counts: your `policy.json`, else the preset `default` |
   | [`save`](#save) | `"ask"`, `"ask-user"`, `"deny"`; with system and client also `"allow"` | A save is asked about |

4. **Your file never loosens a launch option or the machine-wide rules file.** A launch option is an option or a variable in the client's server entry, such as `--policy-preset`. `transactions` in an entry stands in for your own general policy on that system, and for nothing else ([`transactions`](#transactions), [Rules for every user of a PC](#rules-for-every-user-of-a-pc)).
5. **The rules bind this server, not the SAP system.** `save` covers what the save question covers and no more, and `attach` does not keep you out of the system. What must never happen on a system is a matter of the SAP user's authorizations.

## `transactions`

The value is a preset name, or the object a policy file holds (`preset`, `block`, `allow`):

```json
{
  "systems": {
    "DEV/100": { "transactions": "open" },
    "QAS":     { "transactions": { "preset": "strict", "allow": ["MM03", "VA03"] } }
  }
}
```

- **It stands in for the general policy on that system.** The general policy is the per-user `policy.json`, else the preset `default`. An entry stands in for it as one unit: lists are never merged. A system without an entry keeps the general policy.
- **The preset `open` exists only here:** every transaction starts.
- **Every open system is named.** `open`, and an `allow` entry made of wildcards only, are accepted only in an entry with system and client.
- **The session commands stay blocked.** `/nex`, `/nend` and `/i`, which log off or close sessions, start only when the `allow` list of the entry names one. A wildcard does not open them, and `open` does not either.
- **Launch options count on every system as well:** `--policy-preset`, `--policy-file` and `MCP_SAP_GUI_POLICY_FILE` in the client's server entry. With one of them, a transaction has to pass that policy too, on every system: `systems.json` never loosens a launch option. So `open` in the file does not open more than the option permits, and a strict entry in the file holds under a policy file that someone named in a server entry.
- **`--policy-preset` alone** (without `--policy-file` and without `MCP_SAP_GUI_POLICY_FILE`) takes the `block` and `allow` lists of your own `policy.json`: an `allow` entry there opens a code under the preset.
- **`--allowed-transactions`** counts on every system.
- **Presets, patterns and the command field are as in the general policy.** The presets `default`, `abap-dev` and `strict`: [Transaction policy](SECURITY_GUIDE.md#transaction-policy). What `block` and `allow` hold (codes, the wildcards `*` and `?`, no command prefix): [The policy file](SECURITY_GUIDE.md#the-policy-file). How a code is matched, also when it is typed into the command field: [How the policy holds](SECURITY_GUIDE.md#how-the-policy-holds).

## `save`

`save` says what happens at a save on that system. A save here is what the [save question](CONFIRMATIONS.md#what-asks) covers: F11, the Save button, and a popup answer that may save. `deny` refuses more than that: also [what looks like a save or a post](#what-deny-refuses).

| Value | What happens |
|---|---|
| `"ask"` | You are asked, as on a system without a rule. A system that no entry sets `save` for is asked about too. |
| `"ask-user"` | You are asked, and only a person's yes counts. [`--client-approves save`](CONFIRMATIONS.md#scripted-clients), the option for a script that starts the server, does not answer on that system: a yes that comes faster than a person can give one is refused there, as it is without the option. |
| `"deny"` | A save is refused. The call gets an error, and the save question is not asked. The entries stay on the screen, and you save in SAP GUI yourself. The error tells the assistant to leave every save on that system to you. |
| `"allow"` | A save is sent, and nobody is asked. Only in an entry with system and client: [Saves without a question](#saves-without-a-question). |

What `save` does not do:

- **`ask-user`, `ask` and `allow` cover what the save question covers, no more.** A save through a menu or an application button is not recognised as one ([Known gaps](CONFIRMATIONS.md#known-gaps)).
- **`deny` does not stop the assistant from filling the screen.**
- **`deny` is not a lock on the system.** It is the strictest value the server has, and it goes by what the server can recognise ([what it does not](#what-deny-refuses)). What must never be saved on a system is a matter of the SAP user's authorizations.
- **`ask-user` is as strong as the check for a person.** That check goes by how fast the answer comes, so a program that waits before it answers reads as a person. Where a program's yes must not count at all, write `deny`.

Three details:

- **With the confirmation point [`all_writes`](CONFIRMATIONS.md#what-asks) on,** a save that `deny` refuses is refused before the question of the point, as a target below an open popup is: nobody is asked about a save that cannot happen. Where the server cannot read the screen at that point, it asks, and the save is refused after the answer.
- **A session that is not logged on** saves nothing while an entry says `deny`, `ask-user` or `allow`.
- **A popup answer** is pressed only if the session still reports the system the question was asked on, with a rule or without one.

#### What `deny` refuses

On a system whose rule says `deny`, the server reads the label of what is about to be pressed and refuses what looks like a save or a post. A step of `sap_act` is refused like the single tool.

| Where | What is refused |
|---|---|
| A button, or the key of a toolbar button | *Save* or *Post* in its text or tooltip; *Activate* or *Release* as the whole text; the icon for Save or Activate, in any logon language |
| A menu entry | The same words |
| The toolbar and the menus of a grid | The same words, and function codes such as `&DATA_SAVE`. A button is refused, too, when the toolbar cannot be read. A menu entry named by its position is refused too, and so is one named by its function code in a menu that cannot be read, because its text is not known |
| A button or an icon in a cell of a grid | The same words and icons |
| A popup | A button with the same words, and every answer to a question about posting, activating, releasing or deleting, except one that begins with a word such as *No*, *Cancel*, *Close*, *Back* or *Do not* |
| The command field | Everything but the start of a transaction (`/nSE16`) or a session command. A function code such as `=SAVE` does not say what it does |
| The transactions `SM35` and `SHDB` | Their start with `sap_execute_transaction` or in the command field: they replay recordings with every save in them |

What keeps only your own view or a file passes: Save Layout, Save as Variant, Save to PC file, Save Trace.

The words are known in English and German, where they were tried on the function texts of a test system. The word for *Save* is in the list for 39 languages, as SAP translates it in SAPUI5, and the word for *Post* for French, Spanish, Portuguese, Italian and Dutch; these are not tried. *Activate*, *Release* and the questions of popups are known in English and German only. In other languages the icons and the function codes still count.

A rule by words has gaps. The server does not recognise:

- F8 (Execute) of a program that writes, or an Enter, a double-click or a link in a tree that posts;
- a button or a menu entry with another name, such as *Confirm* for a warehouse task or *Goods Issue*;
- a button without a text, a tooltip or one of the two icons;
- a key whose function has no button in a toolbar, only a menu entry.

It can also refuse something harmless with one of these words. You can then do it yourself in SAP GUI.

### Saves without a question

For a test or trial system where the assistant should save on its own, also in a client that does not show the questions:

```json
{
  "systems": {
    "DEV/100": { "save": "allow" }
  }
}
```

**Nobody sees such a save before it is sent.** What the assistant entered is saved, a mistake too. Write it only for a system where that does no harm, and never for production.

- **It covers everything the save question covers,** also an answer to a popup whose question the server cannot read. On SAP GUI 8.10 that can be the standard "Save ... first?" popup, and such an answer may save, delete or discard data.
- **Every system is named, with its client.** In `default`, or for a system without a client, `allow` stops the start.
- **It counts for every client that uses this server on the PC,** since they all read the same file. The server logs a WARNING at start-up that names the systems.
- **It takes away the save question and nothing else.** Read-only mode, profiles, the transaction policy, `"attach": "deny"` and the check for an open popup refuse as before. A [confirmation point](CONFIRMATIONS.md#what-asks) you switched on still asks: under `all_writes` a save asks once, for the point.
- **Where it goes is still checked.** Right before the save the server reads the screen, or the popup, and the system again. If one of them changed, nothing is sent and the result says `action: changed`.
- **It counts as `ask` over HTTP and with `--code-mode`.** The start goes on, a WARNING says so, and a save is asked about.
- **The result says that nobody was asked:** `save_question: "not_asked"`, never `confirmed_by_user`. With `--audit-log`, each such save has a line with the outcome `allowed_by_rule`, the system, the transaction and the screen ([In the audit log](CONFIRMATIONS.md#in-the-audit-log)). Switch the log on: without it no file records these saves.
- **An administrator can rule it out.** The stricter of the two files counts, so `"default": {"save": "ask"}` in the machine-wide file keeps the question on every system of the PC.
- **Version 0.7.0 does not know the value** and does not start with it. Update the server in every client of the PC before you write it.

## `attach`

| Value | What happens |
|---|---|
| `"deny"` | The assistant does not work in a session on that system. |
| `"allow"` | On its own it limits nothing. In the same file a more specific `allow` makes an exception to a broader `deny`: `"default": {"attach": "deny"}` with `"DEV/100": {"attach": "allow"}` opens DEV/100 only. It never makes an exception to the machine-wide file. |

`deny` is checked at three points:

1. **At the attach.** `sap_connect_existing` does not attach to a session on that system.
2. **At every later call.** When the session the chat is attached to is on such a system by then, the call is refused and the chat is detached. The SAP window stays open for you. This check is there because a session attached on the logon screen gets its client only at the logon.
3. **At a logon with `sap_connect`,** before it types anything and again after the logon (the steps below).

A session that is not logged on is judged by the entry of its system and by `default`, not by an entry for one client.

A logon with `sap_connect`:

1. Before it types anything, the tool looks the rule up by the system the logon screen reports and the client the logon leads to: its `client` argument (or `SAP_CLIENT`), else the client field.
2. With neither, the client is not known. The logon is then refused when an entry for one client of that system says `deny`, because the logon may lead there. The assistant is told to pass the client.
3. A client the tool was given counts only when the logon screen takes it. When the client field shows another client after it was typed, or none, the tool types no user name and no password and closes the window.
4. After the logon the tool checks again. On a `deny`, or when the system cannot be read, it closes the window it opened.

What `attach` does not do:

- **It does not refuse the tools that do not act through the session:** `sap_disconnect`, `sap_set_confirmation_points`, the guides, and `sap_list_connections`, which still lists sessions on such a system with their system, client, user and window title.
- **It binds this server, not SAP GUI.** You can work in that system yourself.

## Which system a session is on

- The server goes by the system ID and the client the SAP session itself reports, read again at each call; never by the name of the SAP Logon entry or a tool argument.
- System ID and client are not unique: an entry for `DEV/100` matches every system that reports DEV and 100.
- **A session that is not logged on** has no client to look a rule up by: a logon screen reports a client of its own (000 on SAP GUI 8.10), not the one you log on to. So:
  - while the file sets `transactions`, such a session starts nothing and takes no code in its command field;
  - while an entry says `"save": "deny"`, `"ask-user"` or `"allow"`, it saves nothing;
  - for `attach` it is judged by the entry of its system and by `default`, not by an entry for one client.

## The file

- **Where.** Only in your own folder, `%APPDATA%\mcp-sap-gui\systems.json`. No option and no variable names another place, so a project file cannot.
- **When it is read.** Once, at the start of the server. No tool can change the rules: a change is made in the file and takes a restart.
- **What stops the start.**
  - A file the server cannot read as intended. The message names the file and the line.
  - `default` sets `transactions` while a `policy.json` stands in the same folder. Both would be your policy for the systems without an entry of their own: keep one of the two. An `allow` entry made of wildcards only cannot move from `policy.json` into `default`, which does not take it.
- **What is recorded.** With `--audit-log`, the `policy` line holds the file's path, its SHA-256 and the entries as they were read: [Audit log](SECURITY_GUIDE.md#audit-log).

## What a refusal says

A refusal says what blocked: the entry of the system, the general policy (with the system the session is on), a launch option, `--allowed-transactions`, or the machine-wide rules file; for a save or an attach, the entry that says `deny`. For the machine-wide file: [What a refusal by the machine-wide file says](#what-a-refusal-by-the-machine-wide-file-says).

## More examples

One file can use all three keys. Here a trial system is open, one system is an allowlist, a save is refused on a third, and the assistant does not work in a fourth. A system the file does not name has no rule:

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

Two more files ship in [`examples/`](../examples/):

- **`systems.trial.example.json`**: every transaction starts on one trial system, `DEV/100`, and no rule is set for any other system. The session commands stay blocked on `DEV/100` as well.
- **`systems.machine-wide.example.json`**: the rollout example of the [machine-wide file](#rules-for-every-user-of-a-pc), with every save refused and two groups of transactions blocked on every system. It is not for your own folder: there `open` needs an entry with system and client, and the server would not start.

## Rules for every user of a PC

An administrator can put a second rules file in force for everyone who runs the server on a PC: the machine-wide rules file. It has the format of `systems.json`, and it can only tighten: nothing in it opens what the users' own files, the launch options or the built-in rules refuse.

It binds this server, as it is installed. It does not bind the user: someone who can run other programs on the PC can start a changed copy of the server, or drive SAP GUI without it. What a user must not do in SAP is a matter of SAP authorizations and of the scripting settings of the SAP system ([For Basis and security teams](SECURITY_GUIDE.md#for-basis-and-security-teams)).

### Putting the file in force

1. **Write the file** and save it as `systems.json`. For example a rollout where every save is refused and two groups of transactions do not start, on any system (`systems.machine-wide.example.json`):

   ```json
   { "default": { "save": "deny", "transactions": { "preset": "open", "block": ["F-*", "FB*"] } } }
   ```

2. **Put it in a folder that only administrators can write to.** The file is as safe as its folder, and the server does not check who can write to the file or the folder. A rule in a file its user can edit holds nothing.
   - A folder under `C:\Program Files` is read by every user and written by administrators only.
   - `C:\ProgramData` is no such place: by default every user may create folders and files in it, so a user can make the folder before you do, and then owns it.
   - Use a local disk, not a mapped drive letter, which a user can point somewhere else.
   - After the copy, check with `icacls` that the users of the PC cannot write to the file or its folder.

   ```powershell
   # In a PowerShell that runs as administrator
   New-Item -ItemType Directory -Path "C:\Program Files\mcp-sap-gui" -Force
   Copy-Item .\systems.json "C:\Program Files\mcp-sap-gui\systems.json"
   ```

3. **Name the file in the registry.** One value names it: `SystemsFile` under `HKEY_LOCAL_MACHINE\SOFTWARE\Policies\mcp-sap-gui`, a plain text value (`REG_SZ`) with the full path. Only an administrator can write the value, and the value is the administrator's word for where the file is.

   ```powershell
   # In a PowerShell that runs as administrator
   New-Item -Path "HKLM:\SOFTWARE\Policies\mcp-sap-gui" -Force
   New-ItemProperty -Path "HKLM:\SOFTWARE\Policies\mcp-sap-gui" -Name SystemsFile -PropertyType String -Value "C:\Program Files\mcp-sap-gui\systems.json"
   ```

4. **Check it as a user of the PC.** `uvx mcp-sap-gui --show-policy` prints the machine-wide rules file with its SHA-256 and what each entry sets ([Checking the rules](#checking-the-rules)).

To take the file out of force, delete the registry value. Do not clear it: an empty value is no path, and the server does not start.

### How the machine-wide file counts

- **As one more layer that can say no.** A key the file does not set limits nothing, and a system it does not name (without `default`) is not limited.
- **`transactions`.** Where the file sets it for a system, a transaction has to pass that as well as the user's own policy and the launch options. The entry is this layer's own limit, and the other layers still decide inside it.
  - `"preset": "open"` with a `block` list blocks those codes and nothing else.
  - An entry without a preset starts from `default`, as in every policy file. This layer then blocks `SE38` and the rest of that list for every user, also for one who runs `abap-dev`.
  - An entry that sets `transactions` blocks the session commands (`/nex`, `/nend`, `/i`) too, `open` included, until its `allow` list names them.
  - `open`, and an `allow` entry made of wildcards only, need no entry with system and client here, because nothing in this file can loosen.
- **`save`.** The stricter of this file's value and the user's counts: `deny`, then `ask-user`, then `ask`.
  - `"allow"` in this file says that the file sets no limit there. It needs no client, and on its own it never sends a save without a question: that takes an `"allow"` in the user's own file.
  - It makes an exception to the file's own `default`: with `"default": {"save": "deny"}` and `"DEV/100": {"save": "allow"}`, what counts on DEV/100 is the user's own file, or a question.
- **`--client-approves save`** answers only where the result is `ask`. `"default": {"save": "ask-user"}` in this file switches the option off on that PC: no program answers a save there.
- **`attach`.** `"deny"` counts as in `systems.json`, and an `"allow"` in the user's own file does not undo it.

### What stops the server

The server never goes on without rules that an administrator put in force. It does not start when:

- the value is set, and its file is missing, cannot be read or is not a rules file;
- the value itself cannot be read;
- the value is no plain text. `REG_EXPAND_SZ` is refused too: its variables come from the environment, which the program that starts the server sets;
- the value is no full path. An empty value is no path;
- the 64-bit and the 32-bit view of the registry name different files. Windows keeps this key as one for both, so that is not expected.

The message names the value, or the file and the line, and says that an administrator has to correct it.

The server also starts only by its own command (`mcp-sap-gui`, or `python -m mcp_sap_gui.server`). Started another way, for example with `fastmcp run`, it would read none of its settings, so it does not start at all.

### What a refusal by the machine-wide file says

That the machine-wide rules file blocked, with the entry, and that only an administrator can change it. It does not say where the file is: the path is in the server's start log and in the `policy` line of the audit log ([Audit log](SECURITY_GUIDE.md#audit-log)).

## Checking the rules

`--show-policy` prints what a start with the same options and files would run with, and exits. Nothing is started and nothing is written to the audit log. With a system (system ID and client) it also says what counts there.

The examples in this section use this `systems.json`. In it PRD is no-save, not closed to the assistant as in the file at the top:

```json
{
  "systems": {
    "DEV/100": { "transactions": "open" },
    "PRD":     { "save": "deny" }
  }
}
```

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

### What the assistant is told

In a session the assistant gets the same answer. Where a rules file sets `transactions` or `save` for some system, the result of an attach (`sap_connect_existing`, `sap_connect`) and of `sap_get_session_info` carries `rules`, looked up by the system and client the session reports. With the same file, in a session on PRD/100:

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
    "note": "A save (F11, the Save button, a popup answer that may save) is refused on PRD/100, and so is what looks like a save or a post (a menu entry, a button such as Post or Activate). Leave every save there to the user, who can save in SAP GUI. Tell the user now."
  }
}
```

- `transactions` lists the layers in the order they are asked; a transaction starts when every one permits it. `set_by` is `machine-wide file`, `launch options`, `systems.json`, `policy.json` or `built-in`. The list from `--allowed-transactions` is an entry with `only`.
- `save.rule` is `deny`, `ask-user`, `ask` or `allow`. A `deny` comes with the note, so that you hear it at the start of a task and not at its last step. An `allow` comes with a note too: nobody is asked, so the assistant is to save only what you asked for.
- It names the file, never where the file is, as the refusals do.
- A session that is not logged on has no client yet: `rules` then says that no rule can be looked up and what is refused meanwhile.
- Without such a file the results carry no `rules`, and the system is not read for it.
