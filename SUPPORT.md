# SUPPORT.md — office2parquet (INOUT) support manual

For people using the Google Sheets add-on or the library. Error codes
themselves live in [ERRORS.md](ERRORS.md) — this manual covers usage
and the problems that are not library errors.

Support contact: hokuto.kym@gmail.com ·
Issues: https://github.com/Melnus/parquet-library

When you write, include the error code (`INOUT_E0xx`) if one was shown,
what you tapped, and whether you were in the Sheets app or a browser.

## Quick start (Google Sheets)

1. Open your spreadsheet **in a browser** (see the note below).
2. Menu **INOUT → Open sidebar**. The first run asks you to authorize
   the add-on; approve it.
3. **Open a Parquet file**: pick a `.parquet` file in the sidebar. A
   preview and the inferred column types appear.
4. **Write to a new sheet**: the table lands in a new sheet named
   `parquet_import`, written as plain text so codes like `06` stay
   exactly as they are.
5. **Export**: with a sheet active, **Build Parquet from the active
   sheet** creates a `.parquet` file from its values (first row =
   header) and offers it as a download. If the download does not start
   in an in-app browser, open the page in Chrome.

## Requirements and limits

- The Sheets **mobile app does not show script menus or sidebars** —
  that is a Google platform rule, not an add-on choice. Use the
  spreadsheet's browser UI (a phone browser works; verified
  2026-12-10).
- Reading is capped at the first **300,000 rows**. If a file is larger,
  the sidebar says the result was truncated.
- Everything is processed locally in your browser. Files are never
  uploaded.

## Troubleshooting

### The INOUT menu does not appear

Reload the spreadsheet. If you are in the Sheets mobile app, open the
same spreadsheet in a browser instead. For a script you copied
yourself, check the script is attached to this spreadsheet and that
you authorized it.

### Buttons fail with PERMISSION_DENIED, or "a server error occurred while reading from storage", and nothing happens

Your browser is signed into **several Google accounts at once**. In
that state, Apps Script sidebar calls to the server fail before they
reach the script — the Executions log shows no run at all. Use a
browser context with only the spreadsheet owner's account signed in
(for example, an incognito window signed in with that one account)
and try again. This is an Apps Script platform behaviour, not an
add-on defect. (Found and confirmed in the 2026-12-10 device test.)

### The sidebar opens but says "The INOUT library failed to load"

The build is older than the 2026-12-10 fix (a comment in the library
source broke the inlined sidebar page). Update to the latest version
of the add-on / script files.

### A value looks different after a round trip

Type inference is deliberate and documented in the README: columns of
integers become INT32/INT64, decimals become DOUBLE, and **zero-padded
numbers are codes, not quantities, and stay strings** (`06`, `001`).
A string like `1.0` in a numeric column is written as the number 1.
A column that mixes numbers and text is refused with `INOUT_E006`
rather than silently changed. See ERRORS.md for the code you got.

### The export from a sheet is empty or wrong

The export reads the **active** sheet, first row as the header, using
displayed values — what you see is what is written. Switch to the
sheet you mean to export before pressing the button.

## For library users (npm)

```sh
npm install @melnus/office2parquet
```

API and type rules: [lib/README.md](lib/README.md). Every failure is
an `InoutError` with a stable code — look it up in
[ERRORS.md](ERRORS.md) before filing an issue.
