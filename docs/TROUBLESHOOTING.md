# Troubleshooting

## Start here: `--doctor`

Log on to SAP as usual and run this in a terminal, as the same Windows user:

```powershell
uvx "mcp-sap-gui[screenshots]" --doctor
```

It looks at this PC, at SAP GUI and at the systems you are logged on to, and says for each thing that is missing what to do about it. For example, with a system that does not allow scripting:

```text
[ok]       Windows 11 (10.0.26100), Python 3.13.5, 64-bit
[ok]       Rules: transaction policy preset 'default', no rules per SAP system. --show-policy prints them
[ok]       pywin32 312
[ok]       Screenshots: Pillow 13.0.0
[ok]       SAP GUI 8.10 PL1: scripting is on
[ok]       DEV/100: scripting works. A save is asked about.
[problem]  My QAS: the SAP system does not allow scripting
           What to do: Ask your Basis team for sapgui/user_scripting = TRUE (RZ11). ...
```

It does not start the server and changes nothing. If your client's server entry has options, add them too: an option or a rules file that stops the start is then one of the lines. The report does not cover the client itself; for that, read on below.

Run it in a terminal of your own. An assistant that runs it for you may do so in a sandbox (Codex CLI does), from which SAP GUI and your rules cannot be seen; the report then says so and ends there.

"unrecognized arguments: --doctor" means that `uvx` still has a release older than 0.7.2: [update](GETTING_STARTED.md#updating-to-a-new-release). The report names your SAP systems, so take the names out before you post it in an issue.

## The SAP tools do not appear in the client

- Restart the client after changing its MCP configuration, or reload its MCP servers. Most clients list the servers and their state: `/mcp` in Claude Code, Copilot CLI and Codex, the MCP view in VS Code.
- Check that `uvx` can start the server: run `uvx "mcp-sap-gui[screenshots]" --help` in a terminal. If `uvx` is not found, open a new terminal after installing uv. On the first launch `uvx` downloads the package from PyPI: behind a proxy, set `HTTPS_PROXY`; with an internal package mirror, point uv at it with `UV_DEFAULT_INDEX`.
- A project-level configuration (`.mcp.json`, `.vscode/mcp.json`, `.codex/config.toml`) is only read in a folder the client trusts.

## The server does not start

The client lists the server as failed. The reason is the server's last message: the client's MCP log has it. For the rules files you can also run the command of the server entry in a terminal with `--show-policy` added (`uvx mcp-sap-gui --show-policy`, with the entry's options): it reads the files as a start does and prints the same message.

- **`transaction policy:`** or **`rules per system:`**: your `policy.json` or `systems.json` cannot be read as intended. The message says what is wrong: for `systems.json` with the file and the line, for `policy.json` with the file or with the entry that cannot be used. Correct it and start again: the server never goes on with rules looser than the file. What stops the start for `systems.json`: [The file](SYSTEM_RULES.md#the-file).
- **`machine-wide rules:`**: the rules file an administrator named for this PC, or the registry value that names it, cannot be used. Only an administrator of the PC can correct it. The cases: [What stops the server](SYSTEM_RULES.md#what-stops-the-server).
- **"reads the user's own rules from that folder"**: Windows gave the account no AppData folder the server can reach, for example a temporary profile. Log on to Windows again, or reconnect a redirected folder.
- **"was not started by its own command"**: it was started another way, for example with `fastmcp run`, and then reads none of its settings. Start it with `mcp-sap-gui` (which `uvx mcp-sap-gui` runs) and its options.

## "Cannot connect to SAP GUI"

- SAP Logon, SAP Business Client or another SAP GUI session has to be running, and you logged on.
- Scripting has to be enabled in SAP GUI: Options → Accessibility & Scripting → Scripting → "Enable scripting".

## "Scripting disabled"

`sap_list_connections` reports such a system with `scripting_disabled: true` and no sessions. The SAP system does not allow scripting: your Basis team sets `sapgui/user_scripting` in `RZ11`. If they will not enable it for everyone, they can enable it for named users only, or read-only: [Preparing SAP](SAP_SETUP.md#where-scripting-is-restricted).

## A save or another change is refused

- **"the user could not be asked"** or **"answered ... without showing a dialog"**: your client cannot show the server's confirmation questions, so nothing that needs one can be approved there. What the assistant entered is still on the screen: press Save in SAP GUI yourself, or use a client that shows the questions: [Confirmations](CONFIRMATIONS.md#clients-that-cannot-show-the-questions), [Clients](CLIENTS.md).
- **"was called from a script"**: with `--code-mode` on MCP 2026-07-28 a script cannot ask you. The assistant has to call the tool directly.
- **"a save is refused on DEV/100"**: an entry in `systems.json`, or in the machine-wide rules file, says `"save": "deny"` for that system, and the message names it. Nothing was saved, and the question was not asked. The entries, or the popup, are still on the screen: save in SAP GUI yourself. **"Not sent: ... What looks like a save or a post is refused on DEV/100"** is the same rule for a button, a menu entry, a popup answer or a function code that reads like one, and it can be wrong: [What `deny` refuses](SYSTEM_RULES.md#what-deny-refuses).
- **"only a person's yes counts"**: the entry for that system says `"save": "ask-user"`, so a yes from a program does not count there, also not with `--client-approves save`. Answer the question yourself, in a client that shows it. The values of `save`: [Rules per SAP system](SYSTEM_RULES.md#save).
- **A save is asked about, or refused, although `systems.json` says `"save": "allow"`**: run `--show-policy` with the system and client the session is on, for example `DEV/100`; its line about the save says what counts and why. The value does not count over HTTP or with `--code-mode`, a stricter machine-wide rules file wins, and the file is read once, at the start of the server ([Saves without a question](SYSTEM_RULES.md#saves-without-a-question)).
- **"declined by user"**: you, or the client, answered no. Nothing was done.
- **"changed before the answer arrived"**: the SAP screen or popup changed while the question was open. Ask again.
- **The client gives up while the question is still open** (an older Codex, after 60 seconds by default): update the client or raise its tool timeout, see [Clients](CLIENTS.md#codex-cli).

## The action is blocked

- The server may run with `--read-only`.
- The transaction policy may block the transaction: the error names the active preset. Allow it in a policy file, or pick another preset, then restart the server; the policy cannot be changed from inside a chat. See [Transaction policy](SECURITY_GUIDE.md#transaction-policy).
- The server may run with `--allowed-transactions`, which allows only the transactions listed.
- A rule per SAP system may block it on the system the session is on: the error names the system, the file (`systems.json`, or the machine-wide rules file an administrator named) and the entry. If you wrote `open` for a system and a transaction is still blocked there, a launch option (`--policy-preset`, `--policy-file`, `MCP_SAP_GUI_POLICY_FILE`) or the machine-wide file counts as well: `--show-policy DEV/100` with the options of the server entry lists every layer a transaction has to pass ([Checking the rules](SYSTEM_RULES.md#checking-the-rules)).
- A session that is not logged on starts no transaction while a rules file sets `transactions`: log on first.
- **"may not work in a session on PRD"**: an entry says `"attach": "deny"` for that system. The assistant is detached, and the SAP window stays open for you; a window that `sap_connect` opened for the logon is closed. See [`attach`](SYSTEM_RULES.md#attach).

## "Element not found"

Element IDs differ between SAP systems, releases and customizing. The assistant should discover them on the screen (`sap_look`) instead of guessing; ask it to look at the screen again.

When SAP GUI cannot find an ID (its error 619), the result says so: the `error` text ends with "no element with this ID on the current screen", `error_code` is `element_not_found`, and a `hint` tells the assistant to read the screen again (`sap_look`) instead of trying the same ID. In `sap_set_batch_fields` the line of that field carries the same text.

## "A popup is open"

While a popup is open, SAP GUI hands an action on a window below it to the popup: a key or a toolbar button runs as the popup's own key, a pushbutton, tab or grid event goes to the popup's program, and a value written into a field below it is lost when the popup closes. So the server does nothing to a window below the window on top. The result is an error with `error_code: window_covered`, `window_on_top` names the popup, and `screen` shows the popup's summary. The assistant reads the popup (`sap_look` or `sap_get_popup_window`) and answers it (`sap_handle_popup`), or works inside it: its fields, its list lines, its buttons.

Reading below a popup works, but not a read that scrolls (`sap_read_table` with `start_row` on a table control, `sap_read_list` with `scroll_to`): a scroll is a round trip, and below SAP's Status popup it closed the popup instead of scrolling. A popup that opens during a call stops the rest of the call with the same error: a dropdown in `sap_set_batch_fields` whose screen logic opens one leaves the fields after it unset and does not press Enter, and a table-control scroll that opens one stops the rows after it.

`sap_send_key` sends its key to the window on top. On a popup that looks like a save prompt, or whose question cannot be read (SAP's "Data may be lost." shows its text in an HTML viewer that scripts cannot read), a key that would answer the popup in a way nobody has seen is not sent. F12, F1 and F4 are always sent; a key for which the popup has its own toolbar button is judged by that button, so F3 on a Back button goes through. The result is an error with `error_code: popup_needs_an_answer`; answer with `sap_handle_popup`, pressing the button by its text, or cancel.

With a confirmation point on (`field_writes`, `all_writes`), you are not asked about such a call: the refusal comes before the question.

The window with the highest number counts as on top. A window that is not modal was not tested: while one is open, the main window below it counts as covered too. Close it first.

## "SAP GUI did not set the focus"

`sap_set_focus` reads the focus back after the call. When SAP GUI left it on another element, the result is an error: `error_code` is `focus_not_set` and `focus` names the element that has the focus. A key sent after it (F2, F4) would act on that other element. `sap_double_click_cell` and `sap_set_current_cell` check the same for a cell of a table control, and the double-click is then not sent.

Seen in SAP Business Client: it ignores a focus call on a field while another application is the active window, and reports no error. That is the usual state while you type in the chat.

The error's hint tells the assistant what helped in our tests: `sap_set_focus` on the status bar (`wnd[0]/sbar`) first, then the same call again. The status bar call gives the SAP screen the keyboard focus back, and focus calls on fields work from then on, until you click into Business Client and away again. It can also bring Business Client to the front: in our tests it did in some runs and not in others, and we do not know what decides that. If it happens while you type, your keystrokes go to SAP.

If the status bar call does not help, click once into the SAP screen and leave Business Client in front while the assistant works, or use SAP GUI for Windows for that step: it sets the focus in the background too. A popup that a tool opens can bring Business Client to the front as well, so the same call can work once and fail later.

The check covers input fields, checkboxes, radio buttons, dropdowns, labels, boxes and buttons. For other elements (a status bar, a tab, a grid) the result is a success, and `focus` says where the focus is when that is another element.

## SAP Logon exits during a read

A SAP GUI build can fail on the server's one-call reads (`GetObjectTree`). Switch them off per call site with `MCP_SAP_GUI_DISABLE_OBJECT_TREE`, and find the call that fails with `MCP_SAP_GUI_TRACE_FILE`: [Switches for a misbehaving SAP GUI build](SAP_GUI_VERSIONS.md#switches-for-a-misbehaving-sap-gui-build).

## A new release is not picked up

`uvx` keeps the version it downloaded first. Run `uvx "mcp-sap-gui[screenshots]@latest" --help` once, then restart the client: [Getting started](GETTING_STARTED.md#updating-to-a-new-release).
