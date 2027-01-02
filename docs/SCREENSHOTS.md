# Screenshots for documents and tests

The assistant can save a screenshot of the SAP screen it is on, frame the field you are talking about, black out what nobody should see, and write a caption under the image. Use it for test evidence, user guides, specifications and defect reports.

It needs the `screenshots` part of the package, `mcp-sap-gui[screenshots]`, which the [setup for every client](CLIENTS.md) already has. It works in read-only mode too: a screenshot changes nothing in SAP.

<img src="images/screenshot-marked.png" alt="An ALV grid of flights: one cell framed in red, the column Booking total blacked out, a caption under the image" width="660">

SAP's flight demo data: one cell framed, the column "Booking total" blacked out, a caption below. The image is cut to the grid; the server saves the whole window.

## What to ask

```text
Take a screenshot of this screen and save it to C:\evidence\step-01.png.
Frame the delivery date in red and write under it "Step 3: delivery date after the change".
Save the same screen again with the customer name and the net value blacked out.
Show only the status field, and black out the rest of the screen.
Add the system, the transaction and the time to the caption.
In this grid, frame the quantity in the second row.
```

For a whole test run, describe the steps once:

```text
Go through these five steps in VA03. After each step save a screenshot to C:\evidence,
named step-01.png to step-05.png, with the field from the step framed in red and the step's
text, the system and the time as the caption. Black out the customer name everywhere.
Check each value against the expected one. At the end list the steps, passed or failed,
the values you read and the files.
```

## The options

You ask in your own words, and the assistant fills in the options of [`sap_screenshot`](TOOLS.md):

| What you want | Option | What happens |
|---|---|---|
| A file | `save_path` | A PNG in full resolution. The other options need it |
| A field framed | `highlight` | A red frame around each target |
| A value hidden | `mask` | A black box over each target |
| Only one part of the screen | `isolate` | Everything outside the framed targets is black |
| A text under the image | `caption` | A dark strip below the screen with your text |
| Where and when | `include_context` | A second line in that strip: system, client, user, transaction and time. It needs a caption, and it shows the SAP user ID |

A target is a field, a button or another element of the screen, or one cell or column of an ALV grid.

## Rules for the file

- The name ends in `.png`, and the folder has to exist.
- **An existing file is never overwritten.** Ask for a new name for each step.
- The file is written on the PC the server runs on.
- When a popup is open, the image shows the popup.

## When nothing is saved

The assistant gets an error, and no file is left behind, when:

- a target is not on the screen, or lies outside the visible part;
- a grid cell to be framed is only partly visible: ask the assistant to scroll to it first;
- the screen moved while the image was taken;
- the SAP window is minimized, or its tab in SAP Business Client is hidden.

So a value that you asked to hide is never saved unhidden because it could not be found.

## What blacking out does not do

- **It covers the elements you name, and only those.** The same value in the window title, in the status bar or in another field stays visible. Look at the image before you pass it on.
- **It changes the image, not what the assistant can read.** The image the assistant gets is the masked one, but it can still read the field itself with its other tools.
- **A caption is a text, not a check.** For test evidence, have the assistant compare the value with the expected one (`sap_assert` gives the verdict, see [Checks with a verdict](TOOLS.md#checks-with-a-verdict)) and write the result into the caption.

With `--audit-log`, each screenshot has its line, with the file name and the options: [Audit log](SECURITY_GUIDE.md#audit-log).
