# lib/ — the INOUT library

The conversion core of parquet-library. It turns a **string-cell table**
into Apache Parquet (and back), and also converts to/from CSV, TSV and JSON.

```js
table = { columns: ['code', 'qty'], rows: [['06', '12'], ['001', '3']], notes: [] }
```

Cells are always strings in the table model; `''` is empty (null in Parquet).
Types are inferred per column when writing.

## Files

| File | What it is |
|---|---|
| `index.js` | Facade. One entry point for browser and Node. |
| `inout-core.js` | This project's conversion core (DOM-independent, MIT). |
| `xlsx.js` | Dependency-free `.xlsx` reader (optional in the browser: load it before `index.js` to enable `tableFromXlsx`). |
| `errors.js` | This project's error dictionary: every failure is an `InoutError` with a stable code (`INOUT_E0xx`) and a remedy. Human-readable version: `../ERRORS.md`. |
| `vendor/hyparquet-bundle.js` | **Third-party** bundle: hyparquet + hyparquet-compressors + hyparquet-writer (MIT). See `vendor/THIRD-PARTY-NOTICES.md`. |

## Browser usage

```html
<script src="lib/vendor/hyparquet-bundle.js"></script>
<script src="lib/errors.js"></script>
<script src="lib/inout-core.js"></script>
<script src="lib/index.js"></script>
<script>
  const table = INOUT.tableFromCsv(csvText, true);
  const { buffer, types } = INOUT.writeParquet(table);   // ArrayBuffer
  const back = await INOUT.readParquet(buffer);          // Promise<table>
</script>
```

Everything runs locally in the page. No network access is needed or used.

## Node usage

```js
const INOUT = require('./lib/index.js');   // vendor bundle is loaded for you

const table = INOUT.tableFromCsv('code,qty\n06,12\n', true);
const { buffer } = INOUT.writeParquet(table);
require('fs').writeFileSync('out.parquet', Buffer.from(buffer));
```

## API (facade)

| Function | Description |
|---|---|
| `tableFromCsv(text, hasHeader=true)` | CSV text → table |
| `tableFromTsv(text, hasHeader=true)` | TSV / pasted spreadsheet text → table |
| `tableFromCsvBytes(bytes, {encoding, hasHeader})` | CSV **bytes** → table. Decodes UTF-8 or Shift_JIS (`encoding`: `auto` (default), `utf-8`, `shift_jis`/`cp932`, `euc-jp`, ...). `table.encoding` says what was used. |
| `tableFromTsvBytes(bytes, options)` | Same, for TSV |
| `decodeText(bytes, encoding)` | bytes → `{ text, encoding, notes }` |
| `tableFromXlsx(bytes, {sheet, hasHeader})` | `.xlsx` bytes → `Promise<table>` for one sheet (name or 1-based number; default first). `table.sheetName` is set. |
| `openXlsx(bytes)` | `.xlsx` bytes → `Promise<{ sheetNames, readSheet(sheet?, {hasHeader}) }>`; opens the file once for several sheets |
| `tableFromJson(text)` | JSON (array of objects, array of arrays, or one object) → table |
| `readParquet(bytes, maxRows=300000)` | Parquet bytes → `Promise<table & {total, truncated}>` |
| `writeParquet(table, options?)` | table → `{ buffer, types }`; throws with a reason on mixed-type columns. `options.columnTypes` pins a column's type (`{ municipality_code: 'string' }`); values: `'string' \| 'int32' \| 'int64' \| 'double'` |
| `toCsv(table)` | table → CSV text (UTF-8 BOM, CRLF) that spreadsheets open cleanly |
| `toJson(table)` | table → JSON text with values converted to inferred types |
| `inferTypes(table)` | per-column inferred types with value counts |
| `core` / `hyparquet` | the underlying modules, for advanced use |
| `errors` / `InoutError` | the error dictionary (`errors.lookup(code)`, `errors.definitions`) and the structured error class |

## Errors

No failure is swallowed. Every error thrown by the facade or the core is
an `InoutError` carrying a stable `code` (`INOUT_E001`–`INOUT_E021`), a
message that names what is wrong (the offending column, index, or value),
and a `remedy`. Exceptions from the vendored Parquet engine are wrapped
(`INOUT_E009` on read, `INOUT_E012` on write) with the original message
kept in the detail. The full dictionary is in
[`../ERRORS.md`](../ERRORS.md).

## Type inference rules

For each column, every non-empty cell is classified:

- Integer literal → INT32 (INT64 if any value leaves the 32-bit range)
- Other numeric literal → DOUBLE
- Anything else → UTF8 (string)

Two deliberate exceptions:

1. **Zero-padded numbers are codes, not quantities.** A value like `06` or
   `001` forces its column to UTF8 so the padding — which usually carries
   meaning in administrative codes — is never lost.
2. **Mixed columns fail loudly.** If a column contains both numeric and
   string values, `writeParquet` throws an error naming the column instead
   of silently coercing values. (CSV/JSON export still works.)

Reading Parquet renders values into the string-cell model: timestamps
become ISO strings, booleans become `true`/`false`, nested values become
JSON text. Numeric *types* may narrow or widen on a read→write round trip
(e.g. INT64 → INT32 when all values fit), but values are preserved;
see `test/VERIFICATION.md` for the checked round trips.

## Reading cap

`readParquet` reads at most 300,000 rows by default. The table model holds
every cell in memory as a string, which is the right trade-off for office
documents, not for data-lake scans. The result's `total` and `truncated`
fields tell you when the cap was hit.

## Text encodings

Excel in Japan saves "CSV" as Shift_JIS (Windows-31J), so CSV from
Japanese offices is often not UTF-8. `tableFromCsvBytes` handles both:
with `encoding: 'auto'` it uses a BOM if present, then UTF-8 if the bytes
are valid UTF-8, otherwise Shift_JIS, and says so in `table.notes`.

```js
const table = INOUT.tableFromCsvBytes(fs.readFileSync('決算.csv'));   // auto
const table2 = INOUT.tableFromCsvBytes(bytes, { encoding: 'shift_jis' });
```

## Excel (.xlsx) rules

- Text cells stay text: `06` typed as text stays `06`.
- Numbers pass through exactly as Excel stored them.
- Date/time cells (recognized from the cell's number format, including
  Japanese `yyyy"年"m"月"d"日"` and era formats) become ISO text:
  `2025-04-01`, `2025-04-01T09:30:00`, `09:30:00`. In Parquet they are
  strings, like every other non-numeric cell.
- Furigana stored beside text is dropped; formula cells give the value
  Excel last saved; booleans become `true`/`false`; error cells (`#N/A`)
  come through as text.
- Empty rows are skipped, and a sheet that starts at, say, B3 is read from
  there; both are reported in `table.notes`.
- Not supported: `.xls` (old format), password-protected files, ZIP64.
