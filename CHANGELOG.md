# Changelog

## 0.3.0 — 2026-12-13

- Added a command-line tool: `office2parquet` (`bin/office2parquet.js`), converting CSV (UTF-8 / Shift_JIS), TSV, JSON and Excel `.xlsx` to and from Apache Parquet.
- Added `lib/xlsx.js` for reading Excel `.xlsx` files.
- Repository restructured: library code now lives in `lib/` (previously `src/`); Google Sheets edition in `apps-script/`, Marketplace edition in `store/`.
- Added tests: CLI check, encoding/xlsx check, large-sparse check, with new fixtures.

## 0.2.0 — 2026-12-11

- `writeParquet` accepts per-column type specification (`columnTypes`); municipality codes stay strings.
- Test fixtures moved into the repository; Node requirement documented as 22+ verified.

## 0.1.1 — 2026-12-10

- Initial public release on npm as `@melnus/office2parquet`.
