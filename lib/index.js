/**
 * index.js — parquet-library facade
 *
 * One entry point over:
 *   - vendor/hyparquet-bundle.js  (third-party Parquet reader/writer, MIT)
 *   - inout-core.js               (this project's table conversion core, MIT)
 *
 * Browser usage: load these files with script tags, in this order —
 *   vendor/hyparquet-bundle.js, errors.js, inout-core.js, index.js —
 *   and window.INOUT is ready to use.
 *   (The tags are spelled out in words on purpose: a literal closing
 *   script tag inside this comment once broke the Apps Script sidebar
 *   build, which inlines this file into an HTML page.)
 *
 * Node usage:
 *   const INOUT = require('./lib/index.js');
 *   (the vendor bundle is loaded automatically with a window shim)
 *
 * Errors: every failure is an InoutError with a stable code
 * (INOUT_E0xx), a message naming what is wrong, and a remedy.
 * See ERRORS.md; the same dictionary is exported as INOUT.errors.
 *
 * A "table" everywhere below is:
 *   { columns: string[], rows: string[][], notes: string[] }
 * Cells are strings; '' means empty (null in Parquet).
 */
(function () {
  'use strict';

  var core = null;
  var H = null;
  var ERRORS = null;

  if (typeof module !== 'undefined' && module.exports) {
    try { ERRORS = require('./errors.js'); } catch (e) { ERRORS = null; }
  }
  if (!ERRORS && typeof window !== 'undefined') {
    ERRORS = window.INOUT_ERRORS || null;
  }

  function fail(code, detail) {
    if (ERRORS) throw ERRORS.create(code, detail);
    var err = new Error('[' + code + '] ' + detail);
    err.name = 'InoutError';
    err.code = code;
    throw err;
  }

  function checkTable(table, fnName) {
    if (!table || !Array.isArray(table.columns) || !Array.isArray(table.rows)) {
      fail('INOUT_E013', fnName + ' needs a table { columns: string[], rows: string[][] }, got ' +
        (table === null ? 'null' : typeof table) +
        (table && !Array.isArray(table.columns) ? ' with columns=' + typeof table.columns : '') +
        (table && !Array.isArray(table.rows) ? ' with rows=' + typeof table.rows : ''));
    }
  }

  if (typeof module !== 'undefined' && module.exports) {
    // Node: load the vendor bundle with a minimal window shim.
    var fs = require('fs');
    var path = require('path');
    var vm = require('vm');
    // Run the bundle in *this* realm (runInThisContext), with window aliased
    // to globalThis. A separate vm context would give the bundle a different
    // Uint8Array constructor, and its instanceof checks would reject values
    // created by the caller.
    globalThis.window = globalThis;
    var bundleCode = fs.readFileSync(path.join(__dirname, 'vendor', 'hyparquet-bundle.js'), 'utf8');
    vm.runInThisContext(bundleCode, { filename: 'hyparquet-bundle.js' });
    H = globalThis.HYPARQUET;
    core = require('./inout-core.js');
  } else if (typeof window !== 'undefined') {
    H = window.HYPARQUET;
    core = window.INOUT_CORE;
  }

  if (!H) {
    fail('INOUT_E010', 'hyparquet bundle is not loaded (window.HYPARQUET is missing)');
  }
  if (!core) {
    fail('INOUT_E011', 'inout-core.js is not loaded (window.INOUT_CORE is missing)');
  }

  var DEFAULT_MAX_ROWS = 300000;

  var api = {
    /** The underlying conversion core (all functions of inout-core.js). */
    core: core,
    /** The underlying Parquet engine (hyparquet + hyparquet-writer). */
    hyparquet: H,
    /** The error dictionary module: { definitions, lookup, InoutError }. */
    errors: ERRORS,
    /** The structured error class (errors carry .code and .remedy). */
    InoutError: ERRORS ? ERRORS.InoutError : null,

    /** CSV text -> table. hasHeader: whether the first row is a header. */
    tableFromCsv: function (text, hasHeader) {
      return core.gridToTable(core.parseCsv(text), hasHeader !== false);
    },
    /** TSV text (e.g. pasted from a spreadsheet) -> table. */
    tableFromTsv: function (text, hasHeader) {
      return core.gridToTable(core.parseTsv(text), hasHeader !== false);
    },
    /** JSON text (array of objects / array of arrays / single object) -> table. */
    tableFromJson: function (text) {
      return core.jsonToTable(text);
    },
    /**
     * Parquet bytes (ArrayBuffer or Uint8Array) -> Promise<table>.
     * The result also carries { total, truncated } from the reader.
     * Reading is capped at maxRows (default 300000) to stay usable
     * in a browser tab; `truncated` tells you the cap was hit.
     */
    readParquet: function (bytes, maxRows) {
      return core.parquetToTable(H, bytes, maxRows || DEFAULT_MAX_ROWS);
    },
    /**
     * table -> { buffer, types } where buffer is a Parquet ArrayBuffer and
     * types is the inferred per-column type list. Throws an InoutError
     * (with code and reason) if a column mixes numbers and strings, if a
     * column name is duplicated or empty, or if there are no rows.
     *
     * options.columnTypes pins a column to a type instead of the inferred
     * one: writeParquet(table, { columnTypes: { municipality_code:
     * 'string' } }). Values: 'string' | 'int32' | 'int64' | 'double'.
     * Use it for code columns, so every file of a series gets the same
     * schema even when one file has no zero-padded values.
     */
    writeParquet: function (table, options) {
      checkTable(table, 'writeParquet');
      return core.buildParquetBuffer(H, table.columns, table.rows, options);
    },
    /** table -> CSV text (UTF-8 BOM, CRLF), ready to open in a spreadsheet. */
    toCsv: function (table) {
      checkTable(table, 'toCsv');
      return core.toCsvText(table.columns, table.rows);
    },
    /** table -> JSON text (values converted to the inferred types). */
    toJson: function (table) {
      checkTable(table, 'toJson');
      return core.toJsonText(table.columns, table.rows);
    },
    /** table -> inferred per-column types: [{name, type, ...counts}] */
    inferTypes: function (table) {
      checkTable(table, 'inferTypes');
      return core.inferTypes(table.columns, table.rows);
    }
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (typeof window !== 'undefined') {
    window.INOUT = api;
  }
})();
