---
name: sap-setup
description: Check or set up SAP GUI for the assistant (mcp-sap-gui) on this PC, and test whether the server's confirmation question reaches the user. Covers SAP GUI Scripting, the start of the server, the confirmation question test and the rules per SAP system. Use when the user asks to check the SAP GUI setup or to test the confirmation questions, the first time they work with SAP GUI here, when the sap_* tools are missing or the server does not start, when no SAP session is found, or when a save is refused although the user wanted it.
compatibility: Windows only. Needs SAP GUI for Windows with SAP GUI Scripting enabled, and uv on the PATH.
---

# Set up SAP GUI for the assistant

This skill checks and explains. It changes nothing in SAP. Do not install
programs, edit the configuration of this program or write the user's rules file
on your own: show the user the command or the page, and let them decide.

## 1. The PC and SAP GUI

Run this in a terminal. It looks at the PC and at SAP GUI and changes nothing:

```powershell
uvx "mcp-sap-gui[screenshots]==0.7.2" --doctor
```

If you have no terminal here, or yours is a sandbox, ask the user to run it in
PowerShell and to paste the output. The output names open SAP systems. Do not
work around a sandbox: from there neither SAP GUI nor the user's rules are seen,
and the server does not run in it. Go on with step 2.

- Each line starts with how it went. Explain only the lines that are not `[ok]`.
- **`uvx` is not found:** uv is missing. The user installs it with
  `winget install --id=astral-sh.uv -e` and then restarts this program, which
  still has the old PATH. On a company PC this may be a request to IT.
- **The download fails:** the company network may block PyPI or need a proxy.
  That is a question for IT.
- The first run downloads the server, and later starts are quick. Some programs
  wait only 10 seconds for a server, so if it did not start the first time,
  restart the program after this command.

## 2. One server, not two

The plugin starts its own server, named `sap-gui`, with the default settings. If
the user added this server by hand before, both can run side by side, and the
plugin's server does not have the options of the other one, such as
`--read-only` or `--confirm`.

Look at your own tools: are the `sap_*` tools there twice, from two servers? If
so, look at the entry added by hand, and at that one only
(`claude mcp get sap-gui`, `codex mcp get sap-gui`, `copilot mcp get sap-gui`).
Do not print the configuration of all servers: it can hold keys and passwords of
the others, and they would end up in this chat.

- The entry added by hand has options of its own: tell the user that the plugin
  does not have them. The safe choice is to keep that entry and turn the plugin
  off.
- It has none: the user can remove it.

## 3. The SAP session

Call `sap_list_connections`.

- Nothing is open: ask the user to log on in SAP Logon. Do not log on for them.
- `scripting_disabled: true`: the SAP system does not allow scripting. Only its
  Basis team can change that (profile parameter `sapgui/user_scripting`).

Attach with `sap_connect_existing`, and pass `system` when the user named one.

## 4. Do the questions reach the user?

A save waits for the user's answer in this program, and some programs do not
show the question. `client_declared_dialogs: false` in the result of
`sap_connect_existing` means that this one does not: tell the user that the
assistant can fill screens here, and that they press Save in SAP GUI themselves.

Otherwise offer a test that touches nothing in SAP. Tell the user that a
question will appear and that they answer it as they like:

1. `sap_set_confirmation_points` with the points that are on now plus
   `field_writes`. Nothing is asked.
2. `sap_set_confirmation_points` again without `field_writes`. Taking a point
   away asks the user.

Ask the user whether they saw the question. If they did not, or said no, the
point stays on in this chat, and a new chat starts without it.

If you do not have `sap_set_confirmation_points`, say so and stop here: this
program then hides tools of the server. Nothing else replaces this test, no
save and no automated test either.

## 5. Rules per SAP system

`sap_get_session_info` shows `rules` when the user has rules that differ by
system. Without any, recommend that the user keeps the assistant away from
production systems with a file of their own. How to write it:
https://github.com/kts982/mcp-sap-gui/blob/master/docs/SYSTEM_RULES.md

Do not write or change that file, and do not suggest a rule that takes the
question before a save away.

## Report

Say what works, what is missing and who can fix it: the user, their IT or the
SAP system's Basis team. More help:
https://github.com/kts982/mcp-sap-gui/blob/master/docs/TROUBLESHOOTING.md
