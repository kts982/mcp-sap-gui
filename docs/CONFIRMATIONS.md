# Confirmations

Some actions wait for your answer before they reach SAP. The server asks the question itself, through your MCP client, and decides on your answer: what the assistant does or says cannot get past it.

## What asks

**A save asks.** This cannot be switched off. It covers the standard ways to save:

- `F11` / the Save key, and the Save button in the toolbar (`wnd[0]/tbar[0]/btn[11]`);
- on a popup: a Save button, Yes or OK on a popup about saving, and any answer except Cancel to a popup whose question the server cannot read (SAP shows some questions in a browser control that scripting cannot read: the question then tells you to check the SAP window).

For single SAP systems you can make this stricter with `save` in [`systems.json`](SECURITY_GUIDE.md#a-policy-for-one-sap-system): `deny` refuses these saves on a system (the save question is not asked, the assistant gets an error and tells you, and you save in SAP GUI yourself), `ask-user` takes only a person's yes there. An administrator's [rules file for the whole PC](SECURITY_GUIDE.md#rules-for-every-user-of-a-pc) can say the same, and then the stricter of the two counts.

**Confirmation points** add more. Switch them on in the chat (*"ask me before every field write"*), or for every chat with the `--confirm` option:

| Point | What asks |
|---|---|
| `transactions` | Starting a transaction (`sap_execute_transaction`) |
| `batch_fields` | Filling several fields at once (`sap_set_batch_fields`) |
| `field_writes` | Each single write: a field, a table cell, a text editor, a checkbox, a radio button, a dropdown |
| `all_writes` | Every tool that can change something, including ones that only select, scroll or navigate. Strict and noisy; a save then asks twice, once for the point and once for the save |
| `attach` | Attaching to an SAP session: you pick the session from a list of every open one (system, session number, client, user, transaction, window title), unless the assistant names a system with exactly one open session |

You are not asked about a call the server would refuse anyway: in read-only mode, a transaction the policy blocks, an action on a window below an open popup ([A popup is open](TROUBLESHOOTING.md#a-popup-is-open)), a key the popup on top would take unseen, or a save on a system whose rule says `"save": "deny"`. The assistant gets the refusal at once, the same one it gets without a confirmation point.

## What a question looks like

The server's text says what is about to happen and where (*"You are about to send 'F11' which triggers Save (F11) in SAP. [...] It goes to screen 'Maintain User Profile (SU3, SAPLSUU5, 100)' on system DEV/100."*), and the answer is labelled with what a yes does: *Yes, save*, *Yes, run it*, *Yes, press 'No'*. Each client draws it its own way: a checkbox and Accept (Claude Code CLI), Yes / No (GitHub Copilot CLI), True / False and Submit (VS Code, Codex). Only a yes goes ahead; anything else, including closing the question, is a no.

## After you answer

- **Yes:** the action runs, and its result carries `confirmed_by_user: true`, so the assistant, which never sees the question, knows that you approved it.
- **No:** nothing is done. The assistant gets an error that says you declined, and the server's rules tell it not to retry the call or reach the same result another way, but to tell you and wait for your next instruction.

Three more rules protect the answer:

- **An answer that comes back faster than a person can give one** (under 250 ms) came from the client, not from you. A no still counts, and the error says that no person saw the question; a yes is refused.
- **An answer counts only for what the question showed.** A save goes only to the screen the question named: right before it sends the save, the server reads the screen, system, client, user and SAP session again, and if any of them changed while the question was open (you moved on in SAP GUI, a popup opened), nothing is saved and the result says `action: changed`. A popup answer that may save goes the same way: the question names the popup and the SAP system, and right before the press the server checks that a popup with the same window and title is still on top and that the session reports the same system; if not, nothing is pressed. On MCP 2026-07-28 the server also reads SAP again when your answer arrives, for a popup and the list of sessions too: an answer for a popup that is another one by then presses nothing, and the result says `action: changed` as well, not that you declined. The assistant then reads the screen again and asks again if still needed.
- **An answer counts once.** It cannot be replayed to repeat the action.

## Clients that cannot show the questions

The question has to reach you. Some clients never show it: the Code tab of the Claude desktop app declines at once without showing anything, and its Chat tab does not support the questions at all ([Clients](CLIENTS.md) has the list). There, a save and every action at a confirmation point are refused, and the refusal tells the assistant why and what you can do:

- **Press Save yourself.** Nothing is lost: what the assistant entered is still on the screen in SAP GUI. Check it there and press Save. A popup that asks whether to save is on the screen too: answer it in SAP GUI.
- **Use a client that shows the questions** when the assistant is to save after your yes.
- A confirmation point cannot be switched off there, since switching it off asks too.

You do not have to wait for the first refusal. When the assistant attaches to a SAP session, the result says whether the client declared that it can show questions (`client_declared_dialogs`), and if it did not, the assistant is told to tell you at once. A client can declare it and still show nothing, so a refusal can come all the same.

With `--code-mode` on MCP 2026-07-28, a tool that a script calls cannot ask you either. That refusal is about the script, not about your client: it tells the assistant to call the tool directly.

## Switching points on and off

- **In the chat:** ask the assistant, which calls `sap_set_confirmation_points`. Adding a point takes effect at once. Removing one asks you first, and if you say no, it stays.
- **For every chat:** start the server with `--confirm`, for example `--confirm field_writes transactions`. These points cannot be removed in a chat.
- Points belong to the chat (the MCP session), not to the SAP connection: they stay after `sap_disconnect` and a later reconnect.

## See it before it happens

Ask the assistant to *"show me the values first"*: `sap_preview` shows the current screen, the session and the values about to be written, without writing anything. Most clients get a written summary and a screenshot; VS Code shows a card. A preview is no approval: the save still asks.

## In the audit log

With `--audit-log`, every question and answer gets a `confirmation` line: the point, the tool, the outcome (`asked`, `accepted`, `declined`, `changed`, `replayed`, `unsolicited_answer`, `invalid_answer`, `unsupported_client`, `script_call`, `no_approver`, and for a save under a rule of `systems.json` `denied_by_rule` and `not_a_person`), and `elapsed_ms`, how long the answer took. An answer faster than a person also has `no_dialog: true`, and a refused yes `client_answer: "accept"`. An accepted answer says who approved it: `approved_by: "user"` for a person, `"launch"` under `--client-approves` ([Scripted clients](#scripted-clients)). `changed`: the save or the popup press was not sent, because the screen, the popup or the SAP system was another when the answer arrived or when it was to be sent. `denied_by_rule`: the system's entry says `deny`, and the save question was not asked. `not_a_person` is a second check behind `ask-user` that no path leads to today: under `ask-user` a yes that came too fast is refused as on any system, and reads `declined` with `client_answer: "accept"` and `no_dialog: true`. The other audit lines: [Security guide](SECURITY_GUIDE.md#audit-log).

## Scripted clients

This section is for programs, not for chat clients. A reviewed script that a person starts, naming the system and the change, cannot save otherwise: it answers the save question itself, at once, and such a yes is refused as no person's. Started with `--client-approves save`, the server takes every yes to a save question as the approval of the program that started it:

- The question is still asked, and the script has to answer it. A no still counts.
- Every yes to a save counts as the launcher's, a slow one too: with the option on, the server cannot tell a person's yes from the program's. The result carries `confirmed_by_launch: true` instead of `confirmed_by_user: true`, and the audit line `approved_by: "launch"`. It never carries both: when a person approved a confirmation point of the same call, the save is still marked as the launcher's only.
- Only `save` can be named. Confirmation points, the session picker of `attach` and the question that turns a point off still need a person.
- Not on a system whose entry in [`systems.json`](SECURITY_GUIDE.md#a-policy-for-one-sap-system) says `"save": "ask-user"` or `"deny"`: there a yes given at once is refused as no person's, or the save is refused outright. The same where an administrator's [rules file for the whole PC](SECURITY_GUIDE.md#rules-for-every-user-of-a-pc) says so: `"default": {"save": "ask-user"}` there switches the option off on that PC. The server logs a WARNING at start-up when the option meets such a file.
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
    env={"MCP_SAP_GUI_STRICT_ERRORS": "1"},
)
```

## Known gaps

The server recognises a save by how it is sent, not by what it does in SAP. What a function does depends on the screen: the same code may save a document on one screen and only a selection variant on another, and a customer's own screen can use any code. So these do not ask:

- A save through a menu (for example Table View → Save in SM30) or through a Save button in an ALV or application toolbar: those element IDs differ by screen and logon language, so the server cannot recognise them as a save.
- An application button or function that posts or changes data (Execute, Activate, Post, an ALV "More Methods" entry), or a function code typed into the command field.

To be asked before every action that can change something, switch on `all_writes`. The SAP user's authorizations remain the boundary for what can change at all.

With the experimental `--code-mode`, a script cannot ask a question on MCP 2026-07-28: an action that needs one is refused inside the script, and the assistant has to call that tool directly.
