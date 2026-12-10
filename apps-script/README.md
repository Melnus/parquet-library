# apps-script/ — INOUT for your own Google Sheets

The script edition of INOUT. You attach it to **your own** spreadsheet
(no store, no installation by anyone else) and get:

- an **INOUT menu** in the spreadsheet,
- a sidebar that **opens a Parquet file** and writes it into a new sheet,
- one-click **export of the active sheet as a Parquet file**,

all powered by the same library as `lib/`.

> **Status: not yet tested in a real Google Sheets environment.**
> The code has passed syntax checks only. The first real run may surface
> Apps Script / HtmlService quirks; error messages are shown in the sidebar
> rather than swallowed, by design.

## Files

| File | Role |
|---|---|
| `Code.gs` | Server side: menu, sidebar hosting, moving values to/from the sheet. |
| `Sidebar.html` | The sidebar UI (file picker, preview, buttons). |
| `LibBundle.html` | Generated from `lib/vendor/hyparquet-bundle.js` (third-party, MIT). Do not edit by hand. |
| `LibCore.html` | Generated from `lib/inout-core.js`. Do not edit by hand. |
| `LibErrors.html` | Generated from `lib/errors.js` (the error dictionary). Do not edit by hand. |
| `LibFacade.html` | Generated from `lib/index.js`. Do not edit by hand. |

## Setup (paste-in installation)

1. Open the Google Sheets file you want to use INOUT with.
2. Menu: **Extensions → Apps Script**. A script project bound to the
   spreadsheet opens.
3. Replace the default `Code.gs` content with this folder's `Code.gs`.
4. Add HTML files with exactly these names and paste the matching contents:
   `Sidebar`, `LibBundle`, `LibCore`, `LibErrors`, `LibFacade`
   (in the Apps Script editor: **File → New → HTML file**; the editor adds
   the `.html` extension itself).
5. Save, then reload the spreadsheet. An **INOUT** menu appears;
   choose **INOUT → Open sidebar**.
6. The first run asks you to authorize the script. Review and allow —
   and see "Permissions" below for how to keep what it asks for to the
   current spreadsheet only.

## Permissions

`Code.gs` only ever touches the spreadsheet it is attached to
(`SpreadsheetApp.getActiveSpreadsheet()` / `getActiveSheet()`), and the
sidebar makes no network calls. The scopes the code needs are:

```
https://www.googleapis.com/auth/spreadsheets.currentonly
https://www.googleapis.com/auth/script.container.ui
```

(`script.container.ui` grants no data access; Google requires it for
`Ui.showSidebar`. Found in the 2026-12-10 real-device test: without it
the sidebar call throws an exception naming this scope.)

**Caveat:** this folder ships no manifest file. In a fresh project
without one, Apps Script auto-detects scopes and may ask for the broader
`https://www.googleapis.com/auth/spreadsheets` scope at authorization
time — more than the code uses. To pin it to the current spreadsheet:

1. In the Apps Script editor: **Project Settings → Show "appsscript.json"
   manifest file in editor** (turn it on).
2. Replace the manifest's contents with `store/appsscript.json` from
   this repository (it declares exactly the one scope above).

The store edition always uses that pinned manifest; this caveat is only
about the paste-in edition's install prompt. The full scope check is
recorded in `store/README.md`.

## Behaviour notes

- **Import writes values as text.** Imported cells get a plain-text number
  format so codes like `06` keep their exact form instead of being turned
  into the number 6. Convert columns to numbers inside Sheets afterwards
  if you need arithmetic.
- **Export uses display values.** What you see in the sheet is what goes
  into the Parquet file; the first row is the header.
- **Reading cap.** Files are read up to 300,000 rows in the sidebar
  (the library's table model holds cells in memory).
- **Mixed-type columns.** If a sheet column mixes numbers and text, the
  Parquet export stops with an explanation instead of guessing.
- **Download link.** Export produces a download link in the sidebar.
  HtmlService sandboxes can occasionally interfere with programmatic
  downloads; if the link does not start a download, long-press / right-click
  it and save the target.

## Updating the library parts

If `lib/` changes, regenerate the four `Lib*.html` files:

```sh
{ echo '<script>'; cat lib/vendor/hyparquet-bundle.js; echo '</script>'; } > apps-script/LibBundle.html
{ echo '<script>'; cat lib/inout-core.js;             echo '</script>'; } > apps-script/LibCore.html
{ echo '<script>'; cat lib/errors.js;                 echo '</script>'; } > apps-script/LibErrors.html
{ echo '<script>'; cat lib/index.js;                  echo '</script>'; } > apps-script/LibFacade.html
```

## Troubleshooting

- **Sidebar buttons fail with PERMISSION_DENIED / a server error while
  reading from storage, and the Executions log shows no run:** the
  browser is signed into several Google accounts at once. Apps Script
  sidebar server calls break in that state. Use a browser context with
  only the spreadsheet owner's account signed in.
