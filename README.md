# parquet-library (INOUT)

[![npm version](https://img.shields.io/npm/v/@melnus/office2parquet)](https://www.npmjs.com/package/@melnus/office2parquet)

**A library and command-line tool for the AI era, connecting office files and databases.**

Office work produces tables — budgets, settlements, statistics, ledgers —
as spreadsheets and CSV files. Databases and AI pipelines want the same
tables typed, compact, and machine-checkable. Apache Parquet is the format
that fits the second world, but until now there was no small, dependency-free
way to *create* Parquet from the first world: spreadsheet add-ons could read
Parquet or query it, yet writing it from a sheet meant leaving for a
programming environment.

INOUT is that bridge. It reads and writes Parquet in the browser, converts
between Parquet / CSV / TSV / JSON, reads Excel `.xlsx` and Shift_JIS CSV, and infers column types under rules
designed for administrative data — most importantly, zero-padded codes
(`06`, `001`) are kept as strings, because in office data the padding is
meaning, not decoration.

## Repository layout

| Path | Contents |
|---|---|
| `lib/` | The library itself: conversion core + vendored Parquet engine. Start at `lib/README.md`. |
| `apps-script/` | Google Sheets version: a script you attach to your own spreadsheet (custom menu + sidebar) to open Parquet files, pour them into a sheet, and export a sheet as Parquet. |
| `store/` | Google Workspace Marketplace edition: manifest template and the submission checklist. (Not yet submitted.) |
| `test/` | Round-trip verification (Node + pyarrow as an independent checker) and its record. |

## Quick start

Browser (single page, works offline):

```html
<script src="lib/vendor/hyparquet-bundle.js"></script>
<script src="lib/errors.js"></script>
<script src="lib/inout-core.js"></script>
<script src="lib/xlsx.js"></script>   <!-- optional: only needed to read .xlsx -->
<script src="lib/index.js"></script>
<script>
  const table = INOUT.tableFromCsv('code,qty\n06,12\n001,3\n', true);
  const { buffer, types } = INOUT.writeParquet(table);
  // buffer is a Parquet ArrayBuffer; `types` shows the inferred schema.
</script>
```

Node:

```js
const INOUT = require('./lib/index.js');
const table = await INOUT.readParquet(fs.readFileSync('input.parquet'));
fs.writeFileSync('copy.parquet', Buffer.from(INOUT.writeParquet(table).buffer));
```

## Install (npm)

The library is published on npm as **`@melnus/office2parquet`**.

```sh
npm install @melnus/office2parquet
```

```js
// CommonJS
const INOUT = require('@melnus/office2parquet');

// ESM (loads the same entry point via Node's CJS interop)
import INOUT from '@melnus/office2parquet';

const table = INOUT.tableFromCsv('code,qty\n06,12\n001,3\n', true);
const { buffer, types } = INOUT.writeParquet(table);
```

The package ships only `lib/` (conversion core + vendored Parquet engine),
`README.md`, `LICENSE`, and `ERRORS.md` — no build step and no runtime
dependencies.
In the browser, the same files can be loaded with plain `<script>` tags
as shown in Quick start above.

## Command line

Convert files or whole folders without writing any code:

```
npx @melnus/office2parquet budget.xlsx
npx @melnus/office2parquet ./csv-folder -o ./parquet-folder
npx @melnus/office2parquet ledger.xlsx --all-sheets --type municipality_code=string
```

- Reads `.csv`, `.tsv`, `.json`, `.xlsx` (and `.parquet`, with `--to csv` or `--to json`).
- **Japanese CSV just works**: UTF-8 is tried first, then Shift_JIS (what Excel in Japan saves as "CSV"). Force it with `-e shift_jis`.
- **Excel**: first sheet by default; `-s <name|number>` picks one, `--all-sheets` converts all. Dates become ISO text; zero-padded text codes stay strings.
- Folders: `-r` includes subfolders and keeps the folder structure under `-o`.
- One bad file never stops a batch: it is reported with its error code and a remedy, the rest are converted, and the exit status is 1. For a mixed-type column the message suggests the exact `--type column=string` to add.

`office2parquet --help` lists every option.

## Design rules

- **String-cell table model.** Everything passes through
  `{ columns, rows }` with string cells, so a human can always see and edit
  exactly what will be written.
- **Codes are not quantities.** Zero-padded numbers stay strings.
- **No silent coercion.** A column mixing numbers and strings fails the
  Parquet write with an explanation, instead of losing values quietly.
- **Errors surface, with codes.** Every failure is an `InoutError` with a
  stable code (`INOUT_E0xx`), a message naming what is wrong, and a
  remedy. The full dictionary is in [ERRORS.md](ERRORS.md) and in code
  as `INOUT.errors`.
- **Local only.** The library runs entirely in the page or process; data
  never leaves the machine.

Usage help and troubleshooting are in [SUPPORT.md](SUPPORT.md).

## Background

This library grew out of the Harvester project, which collects and verifies
the settlement accounts of all 1,741 Japanese municipalities and publishes
them as Parquet (github.com/Melnus/japan-municipal-settlement-harvest).
The publishing side standardized on Parquet; INOUT is the missing piece on
the input side — a way for office files to *become* Parquet without a data
engineering team in between.

## License

The project's own code is MIT (see `LICENSE`).
The vendored Parquet engine under `lib/vendor/` is third-party MIT code by
the hyparam project; see `lib/vendor/THIRD-PARTY-NOTICES.md`.
