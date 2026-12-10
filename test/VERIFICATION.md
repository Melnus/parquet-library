# Verification record

Date: 2026-12-10
Environment: Node v24.22.1, pyarrow 26.0.1 (independent second implementation)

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
