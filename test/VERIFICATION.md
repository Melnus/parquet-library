# Verification record

## Addendum — structured errors (2026-12-10)

Change: every failure in `lib/` is now an `InoutError` with a stable
code (`INOUT_E001`–`INOUT_E015`), a specific message, and a remedy.
The dictionary ships as `lib/errors.js` (machine-readable, exported as
`INOUT.errors`) and `ERRORS.md` (human-readable, linked from the README).
The write side now validates column names: duplicate names
(`INOUT_E007`) and empty/non-string names (`INOUT_E008`) are hard errors
in `buildParquetBuffer` and `toJsonText`, closing the silent column-loss
path found in the pre-publish check (a hand-built table with duplicate
names previously read back with one column collapsed into the other).
Import paths (CSV/TSV/JSON) keep their rename-with-notes behaviour.
Vendor (hyparquet) exceptions are wrapped, not hidden: `INOUT_E009` on
read (original message kept, e.g. "parquet file invalid (footer !=
PAR1)", "parquet file is too short") and `INOUT_E012` on write.
`readParquet` now always settles asynchronously — metadata failures
reject the promise with the coded error instead of throwing
synchronously — so callers have exactly one error channel.

Run:

```
node test/errors-check.js
node test/roundtrip.js
python3 test/verify_with_pyarrow.py   (format-trial venv python, pyarrow 26.0.1)
npm pack --dry-run
```

Results — all passed:

- `test/errors-check.js`: 29/29. Every matrix case (broken Parquet,
  empty file, truncated Parquet, null read input, mixed-type column,
  zero rows, no columns, duplicate names on direct write — including a
  duplicate at index 0 —, empty column name, duplicate names in toJson,
  malformed table, empty CSV, empty JSON array, invalid JSON, top-level
  JSON scalar, non-string inputs) raised an `InoutError` with the
  expected code, a non-empty remedy, and the code embedded in the
  message. Dictionary checks: 15 codes, all with message + remedy,
  `lookup` works, unknown code returns null. Normal paths unaffected;
  import-side duplicates still renamed with notes.
- `test/roundtrip.js`: all JS checks passed (CSV types/round trip,
  Kashiwa 565 rows × 10 columns read and rewritten).
- `test/verify_with_pyarrow.py`: all passed; Kashiwa rewritten file vs.
  original: 5,650 cells, 0 mismatches.
- `npm pack --dry-run`: 10 files, 130.7 kB packed; tarball contains
  `ERRORS.md` and `lib/errors.js`.

Known remaining gap: `apps-script/LibCore.html` / `LibFacade.html` are
generated copies of the pre-change lib files and do not yet include
`errors.js` or the new validation; they need regeneration before the
Apps Script variant is used.

---

Date: 2026-12-10
Environment: Node 22 or later (verified on v22 and v24.22.1), pyarrow 26.0.1 (independent second implementation)

## What was run

```
node test/roundtrip.js
python3 test/verify_with_pyarrow.py
```

## Results — all passed

JavaScript side (`test/roundtrip.js`):

- CSV fixture → table: columns and inferred types as expected
  (`UTF8, UTF8, INT32, DOUBLE, UTF8`); the zero-padded code column
  ("06", "001") stays UTF8 by design.
- CSV → Parquet → table (this library): rows and columns identical.
- Kashiwa test file (a real Layer 1.5 extract, 565 rows × 10 columns):
  read 565 rows / 10 columns, written back out without error.

Independent check (`test/verify_with_pyarrow.py`, Apache Arrow):

- `from_csv.parquet`: physical schema is
  `string, string, int32, double, string`; all values match the fixture,
  including the quoted comma field, the escaped quotes, and the empty
  cell coming back as null.
- Kashiwa rewritten file vs. the original: 565 rows, **all 5,650 cells
  equal** (compared string-normalized, because the string-cell table model
  renders timestamps/booleans as text; nulls preserved).

## Notes

- This is the same round-trip verification the INOUT trial build passed;
  the library packaging (UMD core + facade + vendored bundle) reproduces it.
- Two packaging issues were found and fixed during this verification:
  1. The vendor bundle needs `atob`/`btoa` in scope when loaded under Node.
  2. The bundle must run in the caller's realm: loading it in a separate
     vm context gives it a different `Uint8Array` constructor and its
     `instanceof` checks reject caller-created values
     ("parquet expected Uint8Array value, got object"). `lib/index.js`
     therefore uses `vm.runInThisContext` under Node.

## Addendum (2026-12-10): columnTypes overrides, in-repo fixture

- `writeParquet(table, { columnTypes: { municipality_code: 'string' } })`
  pins a column's type, so a code column stays a string in every file of
  a series even when one file has no zero-padded values. New test
  `test/column-types-check.js`: 8/8 passed, including the new
  INOUT_E016 (unknown column / unsupported type) and INOUT_E014 for a
  non-numeric value under a numeric override. pyarrow confirms the
  pinned column is physically `string` in the written file.
- The Kashiwa fixture now ships in the repo
  (`test/fixtures/kashiwa.parquet`, the same 565x10 extract), and
  `test/roundtrip.js` uses it by default — no path outside the repo.
- Apps Script generated files were checked against the committed lib
  sources: all four were in sync; they were regenerated again after
  this change.
