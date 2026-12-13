# Error dictionary — INOUT

Every failure this library raises is an **InoutError**: an `Error` with a
stable `code`, a message that says exactly what is wrong (naming the
offending column, row, or value where relevant), and a `remedy` that says
how to fix it. Errors are never swallowed: exceptions from the underlying
Parquet engine are wrapped in a coded error, with the original message
kept in the detail.

```js
try {
  INOUT.writeParquet(table);
} catch (e) {
  e.name;    // 'InoutError'
  e.code;    // 'INOUT_E006'
  e.message; // '[INOUT_E006] Cannot write to Parquet because ...'
  e.remedy;  // 'Split the column, or make every non-empty value ...'
}
```

The same dictionary is available in code:

```js
const { errors } = require('@melnus/office2parquet');
errors.lookup('INOUT_E006');  // { code, name, message, remedy }
errors.definitions;           // all codes
```

## Codes

| Code | Name | Raised when |
|---|---|---|
| [INOUT_E001](#inout_e001--empty_input) | EMPTY_INPUT | The input contains no data rows |
| [INOUT_E002](#inout_e002--no_columns) | NO_COLUMNS | No columns could be determined |
| [INOUT_E003](#inout_e003--no_rows) | NO_ROWS | Columns exist but there are no rows to write |
| [INOUT_E004](#inout_e004--invalid_json) | INVALID_JSON | The input is not valid JSON |
| [INOUT_E005](#inout_e005--unsupported_json_shape) | UNSUPPORTED_JSON_SHAPE | Top-level JSON value is a scalar |
| [INOUT_E006](#inout_e006--mixed_types) | MIXED_TYPES | A column mixes numbers and strings |
| [INOUT_E007](#inout_e007--duplicate_column_name) | DUPLICATE_COLUMN_NAME | Two columns share one name (write side) |
| [INOUT_E008](#inout_e008--empty_column_name) | EMPTY_COLUMN_NAME | A column name is empty / not a string (write side) |
| [INOUT_E009](#inout_e009--invalid_parquet) | INVALID_PARQUET | Input cannot be read as Parquet |
| [INOUT_E010](#inout_e010--engine_not_loaded) | ENGINE_NOT_LOADED | The hyparquet bundle is not loaded |
| [INOUT_E011](#inout_e011--core_not_loaded) | CORE_NOT_LOADED | inout-core.js is not loaded |
| [INOUT_E012](#inout_e012--parquet_write_failed) | PARQUET_WRITE_FAILED | The Parquet writer itself failed |
| [INOUT_E013](#inout_e013--invalid_table) | INVALID_TABLE | The table argument is malformed |
| [INOUT_E014](#inout_e014--invalid_value) | INVALID_VALUE | A cell cannot be converted to its column type |
| [INOUT_E015](#inout_e015--invalid_text_input) | INVALID_TEXT_INPUT | A text input was not a string |
| [INOUT_E016](#inout_e016--invalid_type_override) | INVALID_TYPE_OVERRIDE | A columnTypes override names an unknown column or type |
| [INOUT_E017](#inout_e017--decode_failed) | DECODE_FAILED | Bytes could not be decoded as text (unknown encoding, or not bytes) |
| [INOUT_E018](#inout_e018--invalid_xlsx) | INVALID_XLSX | The input is not a readable .xlsx workbook |
| [INOUT_E019](#inout_e019--sheet_not_found) | SHEET_NOT_FOUND | The requested sheet does not exist in the workbook |
| [INOUT_E020](#inout_e020--unsupported_file_type) | UNSUPPORTED_FILE_TYPE | The command-line tool got a file type it cannot convert |
| [INOUT_E021](#inout_e021--output_collision) | OUTPUT_COLLISION | Two inputs would be written to the same output file |

---

### INOUT_E001 — EMPTY_INPUT

- **What happened:** The input contains no data rows.
- **Cause:** The CSV/TSV text was empty, or the JSON input was an empty
  array (`[]`).
- **Remedy:** Provide at least one row of data. For JSON input, pass a
  non-empty array or an object.

### INOUT_E002 — NO_COLUMNS

- **What happened:** No columns could be determined from the input.
- **Cause:** Every row of the grid is empty, the JSON objects have no
  keys, or a table's `columns` array is empty.
- **Remedy:** Make sure the input has at least one field: a header row
  (CSV/TSV), keys on the objects (JSON), or a non-empty `columns` array
  (table).

### INOUT_E003 — NO_ROWS

- **What happened:** The table has columns but no data rows to write.
- **Cause:** `writeParquet` was called with a header-only table.
- **Remedy:** Add at least one data row before writing. An empty Parquet
  file with only a schema is not produced.

### INOUT_E004 — INVALID_JSON

- **What happened:** The input could not be parsed as JSON.
- **Cause:** A JSON syntax error (the parser's message is included in the
  error detail), or the input was actually CSV/TSV text.
- **Remedy:** Fix the JSON syntax. If the input is CSV or TSV, use
  `tableFromCsv` / `tableFromTsv` instead.

### INOUT_E005 — UNSUPPORTED_JSON_SHAPE

- **What happened:** The top-level JSON value is a scalar (number, string,
  boolean, or null), not an array or an object.
- **Cause:** `tableFromJson` was given e.g. `42` or `"text"`.
- **Remedy:** Wrap the value in an array or an object, e.g.
  `[{"value": 1}]` or `[["value"], [1]]`.

### INOUT_E006 — MIXED_TYPES

- **What happened:** A column mixes numeric and string values, so a
  single Parquet type cannot be chosen for it. The error message names
  the column(s).
- **Cause:** The column contains both numbers (or numeric literals) and
  non-numeric strings. This is refused rather than coerced, because
  coercing would silently change values.
- **Remedy:** Split the column, or make every non-empty value in the
  column the same kind (all numbers, or all strings). Note that
  zero-padded codes such as `"06"` count as strings by design.

### INOUT_E007 — DUPLICATE_COLUMN_NAME

- **What happened:** Two or more columns share the same name. The error
  message names the column and both indexes.
- **Cause:** A table built by hand (or passed directly to `writeParquet`
  / `toJson`) repeats a column name. Tables imported from CSV/TSV/JSON
  never trigger this: there, duplicates are renamed and the rename is
  reported in the table's `notes`.
- **Remedy:** Rename the columns so every name is unique before writing.
  Same-named columns collapse into one on read-back, which would silently
  drop the other columns' values — that is why this is an error, not a
  rename, on the write side.

### INOUT_E008 — EMPTY_COLUMN_NAME

- **What happened:** A column name is empty or not a string. The error
  message names the column index.
- **Cause:** A hand-built table has `''`, `null`, or a non-string where a
  column name belongs.
- **Remedy:** Give every column a non-empty string name before writing.
  (On import, empty names are auto-named `"Column N"` and reported in
  `notes`; on write, the schema must be exact.)

### INOUT_E009 — INVALID_PARQUET

- **What happened:** The input could not be read as a Parquet file. The
  reader's original message is kept in the error detail (e.g.
  `parquet file invalid (footer != PAR1)`, `parquet file is too short`).
- **Cause:** The bytes are not Parquet at all, the file is empty, or the
  file is truncated / partially downloaded so its footer is missing.
- **Remedy:** Check that the input is a complete, uncorrupted Parquet
  file: it starts and ends with the magic bytes `PAR1`. Re-download or
  re-export the file if it may be truncated.

### INOUT_E010 — ENGINE_NOT_LOADED

- **What happened:** The Parquet engine (hyparquet bundle) is not loaded,
  so `lib/index.js` cannot start.
- **Cause:** In the browser, `lib/vendor/hyparquet-bundle.js` was not
  loaded before `lib/index.js`, or the files were separated.
- **Remedy:** In the browser, load `lib/vendor/hyparquet-bundle.js`
  first. In Node, require `lib/index.js` (it loads the bundle itself);
  do not copy `index.js` away from the `vendor/` folder.

### INOUT_E011 — CORE_NOT_LOADED

- **What happened:** The conversion core (`inout-core.js`) is not loaded,
  so `lib/index.js` cannot start.
- **Cause:** In the browser, `lib/inout-core.js` was not loaded before
  `lib/index.js`, or the files were separated.
- **Remedy:** In the browser, load `lib/inout-core.js` before
  `lib/index.js`. In Node, require `lib/index.js` (it loads the core
  itself); keep `inout-core.js` next to `index.js`.

### INOUT_E012 — PARQUET_WRITE_FAILED

- **What happened:** The Parquet writer itself failed while producing
  the file. The writer's original message is kept in the error detail.
- **Cause:** A problem inside the vendored writer, typically triggered by
  values that do not fit the inferred column types.
- **Remedy:** Read the original message in the detail. Check that cell
  values match the inferred column types (see INOUT_E014) and that the
  table is well-formed (see INOUT_E013).

### INOUT_E013 — INVALID_TABLE

- **What happened:** The table argument is malformed: expected
  `{ columns: string[], rows: string[][] }`.
- **Cause:** `writeParquet` / `toCsv` / `toJson` / `inferTypes` (or the
  core's `buildParquetBuffer` / `toJsonText`) was called with something
  that is not a table — e.g. `null`, or an object whose `columns` or
  `rows` is not an array.
- **Remedy:** Pass a table produced by `tableFromCsv` / `tableFromTsv` /
  `tableFromJson` / `readParquet`, or build one with a `columns` array of
  names and a `rows` array of string arrays.

### INOUT_E014 — INVALID_VALUE

- **What happened:** A cell value cannot be converted to its column's
  inferred type. The error message names the value.
- **Cause:** Typically an integer literal outside the signed 64-bit range
  in an INT64 column.
- **Remedy:** Check the value named in the error detail: for an integer
  column it must be an integer literal within the 64-bit range. If the
  values are identifiers rather than quantities, make the column strings
  (e.g. zero-pad them, which this library treats as codes).

### INOUT_E015 — INVALID_TEXT_INPUT

- **What happened:** A text input was not a string.
- **Cause:** `tableFromCsv` / `tableFromTsv` / `tableFromJson` was given
  bytes, an object, `null`, or `undefined` instead of text.
- **Remedy:** Read the file as text and pass the string. To read Parquet
  bytes, use `readParquet` instead.

### INOUT_E016 — INVALID_TYPE_OVERRIDE

- **What happened:** A `columnTypes` override passed to `writeParquet`
  names a column that is not in the table, or a type the library does
  not support.
- **Cause:** A typo in the column name, or a type other than `string`,
  `int32`, `int64`, `double`.
- **Remedy:** Use the table's exact column names and one of the four
  supported type names, e.g.
  `writeParquet(table, { columnTypes: { municipality_code: "string" } })`.

### INOUT_E017 — DECODE_FAILED

- **What happened:** Bytes could not be turned into text.
- **Cause:** `decodeText` / `tableFromCsvBytes` / `tableFromTsvBytes` was
  given an encoding name the library does not know (or that this
  JavaScript environment cannot decode), or was given something that is
  not bytes (a string, `null`, ...).
- **Remedy:** Use `auto`, `utf-8`, `shift_jis` (aliases: `cp932`, `sjis`,
  `windows-31j`), `euc-jp`, `utf-16le` or `utf-16be`, and pass an
  `ArrayBuffer`, `Uint8Array` or Node `Buffer`. With `auto`, UTF-8 is
  tried first and Shift_JIS is the fallback. If the decoded text looks
  wrong, the result's `notes` say how many characters could not be
  decoded; pass the encoding explicitly.

### INOUT_E018 — INVALID_XLSX

- **What happened:** The bytes are not an Excel `.xlsx` workbook, or the
  workbook is damaged.
- **Cause:** A CSV or other file renamed to `.xlsx`; an old-format `.xls`
  file; a password-protected workbook; a truncated download; a workbook
  with no worksheets; ZIP64 or encrypted ZIP parts (not supported); or the
  input was text instead of bytes.
- **Remedy:** Re-save the workbook from Excel or Google Sheets as `.xlsx`
  without a password and try again. Read the file as bytes (in Node,
  `fs.readFileSync(path)` without an encoding).

### INOUT_E019 — SHEET_NOT_FOUND

- **What happened:** The `sheet` option names a sheet that is not in the
  workbook.
- **Cause:** A typo, a different spelling, or a number past the last sheet.
- **Remedy:** Use the sheet's exact name or its 1-based number. The error
  message lists the sheets that do exist. `INOUT.openXlsx(bytes)` gives
  `sheetNames` without reading any sheet.

### INOUT_E020 — UNSUPPORTED_FILE_TYPE

- **What happened:** The command-line tool was given a file it cannot
  convert.
- **Cause:** An extension other than `.csv`, `.tsv`, `.json`, `.xlsx` or
  `.parquet` (for example an old `.xls`).
- **Remedy:** Convert the file to a supported type first. Inside a folder
  the tool simply ignores other files; this error only appears when such a
  file is named directly.

### INOUT_E021 — OUTPUT_COLLISION

- **What happened:** Two inputs of one run would have written the same
  output file, so the second was not written (nothing is overwritten
  silently within a run).
- **Cause:** For example `data.csv` and `data.xlsx` in one folder, both
  becoming `data.parquet`.
- **Remedy:** Rename one input, send outputs to separate folders with
  `-o`, or, for workbooks with several sheets, use `--all-sheets`, which
  puts the sheet name in the file name.
