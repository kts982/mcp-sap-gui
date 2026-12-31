# Confirmations

Some actions wait for your answer before they reach SAP. The server asks the question itself, through your MCP client, and decides on your answer: what the assistant does or says cannot get past it.

## What asks

**A save asks**, unless your own rules file names the SAP system as one where it need not (below). No option, no tool and no confirmation point switches the question off. It covers the standard ways to save:

- `F11` / the Save key, and the Save button in the toolbar (`wnd[0]/tbar[0]/btn[11]`);
- on a popup: a Save button, Yes or OK on a popup about saving, and any answer except Cancel to a popup whose question the server cannot read (SAP shows some questions in a browser control that scripting cannot read: the question then tells you to check the SAP window).

Other ways to save do not ask: a save through a menu, a Save button in an ALV or application toolbar, an application button that posts. See [Known gaps](#known-gaps).

For single SAP systems you can make this stricter with `save` in [`systems.json`](SYSTEM_RULES.md#save): `deny` refuses these saves on a system (the save question is not asked, the assistant gets an error and tells you, and you save in SAP GUI yourself), `ask-user` takes only a person's yes there. An administrator's [rules file for the whole PC](SYSTEM_RULES.md#rules-for-every-user-of-a-pc) can say the same, and then the stricter of the two counts.

The same key can take the question away for a test system: `allow`, in an entry of your own file with system and client, sends a save there without asking anyone ([Saves without a question](SYSTEM_RULES.md#saves-without-a-question)).

**Confirmation points** add more. Switch them on in the chat (*"ask me before every field write"*), or for every chat with the `--confirm` option:

| Point | What asks |
|---|---|
| `transactions` | Starting a transaction (`sap_execute_transaction`) |
| `batch_fields` | Filling several fields at once (`sap_set_batch_fields`, or `sap_act` with two or more steps that write a field or a cell) |
| `field_writes` | Each single write: a field, a table cell, a text editor, a checkbox, a radio button, a dropdown |
| `all_writes` | Every tool that can change something, including ones that only select, scroll or navigate. Strict and noisy; a save then asks twice, once for the point and once for the save (once where a rule sends saves without the save question) |
| `attach` | Attaching to an SAP session: you pick the session from a list of every open one (system, session number, client, user, transaction, window title), unless the assistant names a system with exactly one open session |

You are not asked about a call the server would refuse anyway: in read-only mode, a transaction the policy blocks, an action on a window below an open popup ([A popup is open](TROUBLESHOOTING.md#a-popup-is-open)), a key the popup on top would take unseen, or a save on a system whose rule says `"save": "deny"`. The assistant gets the refusal at once, the same one it gets without a confirmation point.

## Known gaps

The server recognises a save by how it is sent, not by what it does in SAP. What a function does depends on the screen: the same code may save a document on one screen and only a selection variant on another, and a customer's own screen can use any code. So these do not ask:

- A save through a menu (for example Table View → Save in SM30) or through a Save button in an ALV or application toolbar: those element IDs differ by screen and logon language, so the server cannot recognise them as a save.
- An application button or function that posts or changes data (Execute, Activate, Post, an ALV "More Methods" entry), or a function code typed into the command field.

A popup that asks about saving is recognised by its words: the word for *save* in 39 languages, as SAP translates it in SAPUI5. Only popups in English and German were seen on a real system. One that asks about saving in other words gets no question.

For a system where nothing should be saved, `"save": "deny"` goes further: there these are refused as far as the server recognises them by their text, icon or function code ([What `deny` refuses](SYSTEM_RULES.md#what-deny-refuses)). To be asked before every action that can change something, switch on `all_writes`. The SAP user's authorizations remain the boundary for what can change at all.

## "Always allow" in your client

Your client asks before it runs a tool, and many offer to always allow that tool. This is the client's question, not the server's. For `sap_act` it covers more than for a single tool: with one "always allow" the assistant can fill fields, press buttons, choose menu entries and start transactions without the client asking again, and a button or a menu entry can post, release or activate something.

What holds all the same: the question before a save, the transaction policy, the rules per SAP system, read-only mode, and the confirmation points you switched on. To keep more in your hands, choose one of these:

- For a system where nothing should be saved: `"save": "deny"`, or `"attach": "deny"` to keep the assistant out, in [`systems.json`](SYSTEM_RULES.md).
- Ask before every action: the confirmation point `all_writes`; or `transactions` before each start of a transaction.
- Do not always allow `sap_act`: allow the single tools you are comfortable with instead. With [`--compact-tools`](CONFIGURATION.md#short-tool-list) the assistant has no single tools, so use a confirmation point there.

## What a question looks like

The server's text says what is about to happen and where (*"You are about to send 'F11' which triggers Save (F11) in SAP. [...] It goes to screen 'Maintain User Profile (SU3, SAPLSUU5, 100)' on system DEV/100."*), and the answer is labelled with what a yes does: *Yes, save*, *Yes, run it*, *Yes, press 'No'*. Each client draws it its own way: a checkbox and Accept (Claude Code CLI), Yes / No (GitHub Copilot CLI), True / False and Submit (VS Code, Codex). Only a yes goes ahead; anything else, including closing the question, is a no.

## After you answer

- **Yes:** the action runs, and its result carries `confirmed_by_user: true`, so the assistant, which never sees the question, knows that you approved it.
- **No:** nothing is done. The assistant gets an error that says you declined, and the server's rules tell it not to retry the call or reach the same result another way, but to tell you and wait for your next instruction.

Three more rules protect the answer:

- **An answer that comes back faster than a person can give one** (under 250 ms) came from the client, not from you. A no still counts, and the error says that no person saw the question; a yes is refused.
- **An answer counts only for what the question showed.** If SAP changed while the question was open (you moved on in SAP GUI, a popup opened), nothing is saved and nothing is pressed. The assistant then reads the screen again and asks again if still needed. The server checks at these moments:
  - **A save, right before it is sent.** A save goes only to the screen the question named: the server reads the screen, system, client, user and SAP session again, and if any of them changed, nothing is saved and the result says `action: changed`.
  - **A popup answer that may save, right before the press.** The question names the popup and the SAP system. The server checks that a popup with the same window and title is still on top and that the session reports the same system; if not, nothing is pressed.
  - **On MCP 2026-07-28, also when your answer arrives.** The server reads SAP again then, for a popup and the list of sessions too: an answer for a popup that is another one by then presses nothing, and the result says `action: changed` as well, not that you declined.
- **An answer counts once.** It cannot be replayed to repeat the action.

## Clients that cannot show the questions

The question has to reach you. Some clients never show it: the Chat tab of the Claude desktop app does not support the questions, and its Code tab declined them at once, without showing anything, before version 19.39161.1 ([Clients](CLIENTS.md) has the list). There, a save and every action at a confirmation point are refused, and the refusal tells the assistant why and what you can do:

- **Press Save yourself.** Nothing is lost: what the assistant entered is still on the screen in SAP GUI. Check it there and press Save. A popup that asks whether to save is on the screen too: answer it in SAP GUI.
- **Use a client that shows the questions** when the assistant is to save after your yes.
- What happens at a save can be set for each SAP system, in a file of your own: [Rules per SAP system](SYSTEM_RULES.md#save).
- A confirmation point cannot be switched off there, since switching it off asks too.

You do not have to wait for the first refusal. When the assistant attaches to a SAP session, the result says whether the client declared that it can show questions (`client_declared_dialogs`), and if it did not, the assistant is told to tell you at once. A client can declare it and still show nothing, so a refusal can come all the same.

With the experimental `--code-mode` on MCP 2026-07-28, a tool that a script calls cannot ask you either: an action that needs a question is refused inside the script. That refusal is about the script, not about your client: it tells the assistant to call the tool directly.

## Switching points on and off

- **In the chat:** ask the assistant, which calls `sap_set_confirmation_points`. Adding a point takes effect at once. Removing one asks you first, and if you say no, it stays.
- **For every chat:** start the server with `--confirm`, for example `--confirm field_writes transactions`. These points cannot be removed in a chat.
- Points belong to the chat (the MCP session), not to the SAP connection: they stay after `sap_disconnect` and a later reconnect.

## See it before it happens

Ask the assistant to *"show me the values first"*: `sap_preview` shows the current screen, the session and the values about to be written, without writing anything. Most clients get a written summary and a screenshot; VS Code shows a card. A preview is no approval: the save question comes all the same.

## In the audit log

With `--audit-log`, every question and answer gets a `confirmation` line, and so does every save that a rule refuses or sends without a question. The other audit lines: [Security guide](SECURITY_GUIDE.md#audit-log).

| Field | Content |
|---|---|
| `ts` | The time of the line |
| `point` | `save`, or a confirmation point: the one that asked, or the one that the question was about to switch off (one line for each point) |
| `tool` | The tool that was called |
| `outcome` | See the next table |
| `elapsed_ms` | How long the answer took |
| `no_dialog` | `true` for an answer that came faster than a person can give one |
| `client_answer` | `"accept"` for a yes that was refused |
| `approved_by` | For an accepted answer, who approved it: `"user"` for a person, `"launch"` under `--client-approves` ([Scripted clients](#scripted-clients)). For a save that was sent without a question, the file whose rule says so: `"systems.json"` |
| `system`, `transaction`, `program`, `screen_number` | Only for `allowed_by_rule`: where the save went |
| `unread_question` | Only for `allowed_by_rule`: `true` for an answer to a popup whose question the server cannot read |

| `outcome` | Meaning |
|---|---|
| `asked` | On MCP 2026-07-28: the question went to the client. The answer comes with the next call and gets a line of its own |
| `accepted` | A yes that was taken as an approval. `approved_by` says whose. Where the action was not sent after all, a `changed`, `not_a_person` or `no_approver` line follows |
| `declined` | A no, or a question that was closed. A yes that came faster than a person can give one reads `declined` too, with `client_answer: "accept"` and `no_dialog: true`, unless `--client-approves` answers that question: then it reads `accepted` with `approved_by: "launch"` |
| `changed` | The save or the popup press was not sent, because the screen, the popup or the SAP system was another when the answer arrived or when it was to be sent |
| `replayed` | An answer that had counted once was sent again. Nothing was executed |
| `unsolicited_answer` | On MCP 2026-07-28: the call carried an answer to a question the server had not asked. It does not count, and the question is asked |
| `invalid_answer` | An accepted answer that is none of the choices offered, for example in the session list of `attach`. Nothing was done |
| `unsupported_client` | The question could not be asked, in most cases because the client does not support the questions. The call was refused |
| `script_call` | A script in `--code-mode` called the tool on MCP 2026-07-28, where a script cannot be asked. The call was refused |
| `no_approver` | A yes that named neither a person nor the launch option as its approver. Nothing was executed. It is a safeguard and is not expected to occur |
| `denied_by_rule` | For a save under a rule of `systems.json`: the system's entry says `deny`, and the save question was not asked. `looks_like` names a call that was refused because it [looks like a save or a post](SYSTEM_RULES.md#what-deny-refuses), for example `the menu entry 'Post'` |
| `allowed_by_rule` | For a save under a rule of `systems.json`: the system's entry says `allow`, and nobody was asked. The line is written before the save is sent; where it was not sent after all, a `changed` line follows |
| `not_a_person` | For a save under a rule of `systems.json`: a second check behind `ask-user` that no path leads to today. Under `ask-user` a yes that came too fast is refused as on any system, and reads `declined` with `client_answer: "accept"` and `no_dialog: true` |

## Scripted clients

This section is for programs, not for chat clients. A script answers the save question itself, at once, and such a yes is refused as no person's. So a script cannot save, also not a reviewed script that a person starts, naming the system and the change. `--client-approves save` is for that case: started with it, the server takes every yes to a save question as the approval of the program that started it:

- The question is still asked, and the script has to answer it. A no still counts.
- Every yes to a save counts as the launcher's, a slow one too: with the option on, the server cannot tell a person's yes from the program's. The result carries `confirmed_by_launch: true` instead of `confirmed_by_user: true`, and the audit line `approved_by: "launch"`. It never carries both: when a person approved a confirmation point of the same call, the save is still marked as the launcher's only.
- Only `save` can be named. Confirmation points, the session picker of `attach` and the question that turns a point off still need a person.
- Not on a system whose entry in [`systems.json`](SYSTEM_RULES.md#save) says `"save": "ask-user"` or `"deny"`: there a yes given at once is refused as no person's, or the save is refused outright. The same where an administrator's [rules file for the whole PC](SYSTEM_RULES.md#rules-for-every-user-of-a-pc) says so: `"default": {"save": "ask-user"}` there switches the option off on that PC. The server logs a WARNING at start-up when the option meets such a file.
- On a system whose entry says `"save": "allow"`, nothing is asked, so the option has nothing to answer: the result carries `save_question: "not_asked"` instead of `confirmed_by_launch`.
- `save` means every save question ([What asks](#what-asks)), so the option also approves the answer to a popup whose question the server cannot read. That can be the standard "Save ... first?" popup (seen on SAP GUI 8.10), and such an answer may save, delete or discard data: the script has to know which popup it answers.
- Over stdio only: the server refuses to start with `--transport http` or with `--code-mode`. It logs a WARNING at start-up that names the option and its points, and the `settings` line of the audit log lists them under `client_approves`.
- The option is set on the command line only; no tool can set or clear it.

Never put it into a chat client's configuration: there the client would approve every save without you.

Two things to know when writing the client with the MCP Python SDK's `mcp.ClientSession` (mcp 2.3):

- `initialize()` stays on the handshake protocol (2025-11-25), where the SDK calls your `elicitation_callback` inside `call_tool`. On 2026-07-28 (`discover()`), `ClientSession` does not run the `input_required` loop for you: call the tool with `allow_input_required=True`, answer each request through `dispatch_input_request`, and call again with `input_responses` and `request_state`.
- `stdio_client` passes only a short default environment to the server, so `MCP_SAP_GUI_*` settings go in `StdioServerParameters(env=...)`:

```python
StdioServerParameters(
    command="uvx",
    args=["mcp-sap-gui", "--client-approves", "save", "--audit-log", "audit.jsonl"],
    env={"MCP_SAP_GUI_POLICY_FILE": "C:\\sap\\policy.json"},
)
```
