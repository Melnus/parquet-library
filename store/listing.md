# listing.md — Marketplace listing copy for INOUT

Draft copy for the Google Workspace Marketplace listing.
All text is in English, matching the add-on UI. Nothing here has been
registered yet; the values are prepared so the console work is copy-paste.
Fields whose limits are set by Google are noted — re-check the current
limits in the Marketplace SDK console at registration time, as they change.

## App name

```
office2parquet
```

(App name decided by Hokuto on 2026-12-10: office2parquet, the same
name as the npm package and the Cloud project. The OAuth consent
screen already carries this name; the listing must use the same one.
"INOUT" remains the name of the underlying library/project.)

## Short description

One line, shown in search results and cards (keep under ~132 characters):

```
Open Parquet files in Google Sheets and export any sheet back to Parquet. Runs locally — your data never leaves your device.
```

## Detailed description

Shown on the listing page:

---

**A library for the AI era, connecting office files and databases — now inside Google Sheets.**

Office work produces tables — budgets, settlements, statistics, ledgers —
as spreadsheets and CSV files. Databases and AI pipelines want the same
tables typed, compact, and machine-checkable, and Apache Parquet is the
format that fits that world. Until now, spreadsheet tools could read or
query Parquet, but *creating* Parquet from a sheet meant leaving for a
programming environment. INOUT is the missing bridge.

**What INOUT does**

- **Open a Parquet file** from the INOUT sidebar and pour it into a new
  sheet in the current spreadsheet.
- **Export the active sheet** as a Parquet file with one click.
- **Type inference designed for administrative data.** Column types are
  inferred under rules made for office data — most importantly,
  zero-padded codes (`06`, `001`) are kept as strings, because in office
  data the padding is meaning, not decoration.
- **No silent coercion.** If a column mixes numbers and text, the export
  stops and explains, instead of losing values quietly.

**Errors you can act on**

Every failure surfaces as a structured error with a stable code
(`INOUT_E001`–`INOUT_E015`), a message naming what is wrong, and a
remedy. The full error dictionary ships with the add-on, so a code you
see in the sidebar can always be looked up.

**Private by construction**

INOUT processes everything locally. The Parquet file you pick is read in
your browser and is never uploaded anywhere. The add-on touches only the
spreadsheet it is opened in — it requests the
`spreadsheets.currentonly` scope, plus the `script.container.ui` scope
that Google requires just to display the sidebar: no access to your
other files, Drive, or email, no analytics, no accounts, no servers of
ours involved at any point.

**Who it is for**

Anyone who receives Parquet — from a data pipeline, an open-data
portal, or a colleague — and does their actual work in Google Sheets,
and anyone who needs to hand spreadsheet data back in a typed,
machine-checkable form. INOUT grew out of the Harvester project, which
collects and verifies the settlement accounts of all 1,741 Japanese
municipalities and publishes them as Parquet; the add-on is the input
side of that same bridge. The underlying library is open source (MIT)
and also available on npm as `@melnus/office2parquet`.

---

## Category (proposal — select in the console)

- Primary: **Productivity**
- Also plausible, if the console's current category list offers them:
  "Workflow & Automation", "Business Tools".
- Works with: Google Sheets (editor add-on).

## Regions / languages at launch (proposal)

- Listing language: English.
- Target regions: all (the add-on has no region-specific behaviour);
  initial announcement focus: Japan + English-speaking users.

## Graphics required (spec list — files not yet created)

Exact dimensions are set by Google and change occasionally; confirm each
in the Marketplace SDK console when registering. Known requirements:

| Asset | Spec | Notes |
|---|---|---|
| App icon | 128×128 px, PNG | Required. Simple glyph, legible at small size; no text smaller than the icon can carry. |
| App icon (small) | 32×32 px, PNG | Required alongside the 128 px icon. Same artwork, simplified if needed. |
| Listing banner / feature graphic | 1150×425 px, PNG or JPG | Shown at the top of the listing page. Name + one-line positioning only; no screenshots inside it. |
| Screenshots | 1280×800 px (16:10), PNG or JPG; at least 1, up to 5 | Must show real behaviour: (1) sidebar with a Parquet file chosen, (2) the imported table as a sheet, (3) exporting the active sheet, (4) an error message with its INOUT_E0xx code. Capture from the test deployment, not mock-ups. |
| Intro video (optional) | YouTube URL | Doubles as the OAuth scope-justification demo (see README.md step 5). Strongly recommended even though optional. |

## Support / links to fill in at registration

- Support email: hokuto.kym@gmail.com (decided by Hokuto, 2026-12-10).
  Support URL: the GitHub repository (issues) — https://github.com/Melnus/parquet-library
- Privacy policy URL / Terms of service URL: from `privacy-policy.md`
  and `terms.md` in this folder, once published (see README.md step 4).
- Website: the GitHub repository,
  https://github.com/Melnus/parquet-library
