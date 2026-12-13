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
  var XLSX = null;   // optional in the browser (lib/xlsx.js); always loaded in Node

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
    XLSX = require('./xlsx.js');
  } else if (typeof window !== 'undefined') {
    H = window.HYPARQUET;
    core = window.INOUT_CORE;
    XLSX = window.INOUT_XLSX || null;
  }

  if (!H) {
    fail('INOUT_E010', 'hyparquet bundle is not loaded (window.HYPARQUET is missing)');
  }
  if (!core) {
    fail('INOUT_E011', 'inout-core.js is not loaded (window.INOUT_CORE is missing)');
  }

  var DEFAULT_MAX_ROWS = 300000;

  // --- text decoding (UTF-8 / Shift_JIS / ...) ------------------------------
  function toU8(bytes, what) {
    if (bytes instanceof Uint8Array) return bytes;
    if (bytes instanceof ArrayBuffer) return new Uint8Array(bytes);
    if (bytes && bytes.buffer instanceof ArrayBuffer && typeof bytes.byteLength === 'number') {
      return new Uint8Array(bytes.buffer, bytes.byteOffset || 0, bytes.byteLength);
    }
    fail('INOUT_E017', what + ' needs bytes (ArrayBuffer, Uint8Array or Buffer), got ' +
      (bytes === null ? 'null' : typeof bytes));
  }

  var ENCODING_ALIASES = {
    'utf8': 'utf-8', 'utf-8': 'utf-8',
    'shift_jis': 'shift_jis', 'shift-jis': 'shift_jis', 'shiftjis': 'shift_jis', 'sjis': 'shift_jis',
    'cp932': 'shift_jis', 'ms932': 'shift_jis', 'windows-31j': 'shift_jis', 'x-sjis': 'shift_jis',
    'eucjp': 'euc-jp', 'euc-jp': 'euc-jp', 'euc_jp': 'euc-jp',
    'utf-16le': 'utf-16le', 'utf-16be': 'utf-16be'
  };

  function makeDecoder(label, fatal) {
    try { return new TextDecoder(label, { fatal: !!fatal }); }
    catch (e) {
      fail('INOUT_E017', 'This environment cannot decode "' + label + '" (' + (e && e.message || e) + ')');
    }
  }

  /**
   * bytes -> { text, encoding, notes }.
   * encoding: 'auto' (default) | 'utf-8' | 'shift_jis' (also cp932, sjis,
   * windows-31j) | 'euc-jp' | 'utf-16le' | 'utf-16be'.
   * 'auto' uses a BOM if there is one, then UTF-8 if the bytes are valid
   * UTF-8, otherwise Shift_JIS (Windows-31J, what Excel's "CSV" writes in Japan).
   */
  function decodeText(bytes, encoding) {
    var u8 = toU8(bytes, 'decodeText');
    var want = String(encoding || 'auto').toLowerCase();
    var notes = [], label, auto = false;
    if (want === 'auto') {
      auto = true;
      if (u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF) label = 'utf-8';
      else if (u8[0] === 0xFF && u8[1] === 0xFE) label = 'utf-16le';
      else if (u8[0] === 0xFE && u8[1] === 0xFF) label = 'utf-16be';
      else {
        try {
          return { text: makeDecoder('utf-8', true).decode(u8), encoding: 'utf-8', notes: notes };
        } catch (e) {
          if (e && e.code === 'INOUT_E017') throw e;
          label = 'shift_jis';
        }
      }
    } else {
      label = ENCODING_ALIASES[want];
      if (!label) {
        fail('INOUT_E017', 'Unknown encoding "' + encoding + '". Use auto, utf-8, shift_jis, euc-jp, utf-16le or utf-16be');
      }
    }
    var text = makeDecoder(label, false).decode(u8);
    if (auto && label === 'shift_jis') {
      notes.push('The file is not valid UTF-8, so it was decoded as Shift_JIS (Windows-31J)');
    }
    var bad = (text.match(/\uFFFD/g) || []).length;
    if (bad > 0) {
      notes.push('Warning: ' + bad + ' character(s) could not be decoded as ' + label +
        (auto ? '; if the text looks wrong, pass the encoding explicitly' : '; check that this is the right encoding'));
    }
    return { text: text, encoding: label, notes: notes };
  }

  function tableFromBytes(parse, bytes, options) {
    options = options || {};
    var d = decodeText(bytes, options.encoding);
    var table = parse(d.text, options.hasHeader);
    table.encoding = d.encoding;
    table.notes = d.notes.concat(table.notes || []);
    return table;
  }

  function needXlsx() {
    if (!XLSX) {
      fail('INOUT_E011', 'xlsx.js is not loaded (window.INOUT_XLSX is missing). ' +
        'Add <script src="lib/xlsx.js"> before lib/index.js to read .xlsx files');
    }
  }

  function xlsxSheetToTable(sheet, hasHeader) {
    var table = core.gridToTable(sheet.grid, hasHeader !== false);
    table.sheetName = sheet.sheetName;
    table.notes = sheet.notes.concat(table.notes || []);
    return table;
  }

  var INOUT = null;
  var api = {
    /** The underlying conversion core (all functions of inout-core.js). */
    core: core,
    /** The underlying Parquet engine (hyparquet + hyparquet-writer). */
    hyparquet: H,
    /** The error dictionary module: { definitions, lookup, InoutError }. */
    errors: ERRORS,
    /** The structured error class (errors carry .code and .remedy). */
    InoutError: ERRORS ? ERRORS.InoutError : null,

    /**
     * Raw bytes of a CSV file -> table, decoding the text first.
     * options: { encoding: 'auto' | 'utf-8' | 'shift_jis' | ..., hasHeader: true }
     * The table also carries .encoding (what was used) and notes about it.
     */
    tableFromCsvBytes: function (bytes, options) {
      return tableFromBytes(function (t, h) { return INOUT.tableFromCsv(t, h); }, bytes, options);
    },
    /** Raw bytes of a TSV file -> table (same options as tableFromCsvBytes). */
    tableFromTsvBytes: function (bytes, options) {
      return tableFromBytes(function (t, h) { return INOUT.tableFromTsv(t, h); }, bytes, options);
    },
    /** Raw bytes of a text file -> { text, encoding, notes }. */
    decodeText: decodeText,
    /**
     * .xlsx bytes -> Promise<table> for one sheet.
     * options: { sheet: name | 1-based number (default: first sheet), hasHeader: true }
     * The table also carries .sheetName. Dates become ISO text; see lib/xlsx.js.
     */
    tableFromXlsx: function (bytes, options) {
      options = options || {};
      return Promise.resolve().then(function () {
        needXlsx();
        return XLSX.open(bytes);
      }).then(function (wb) {
        return wb.readSheet(options.sheet);
      }).then(function (sheet) {
        return xlsxSheetToTable(sheet, options.hasHeader);
      });
    },
    /**
     * .xlsx bytes -> Promise<{ sheetNames, readSheet(sheet?, { hasHeader }) }>.
     * Opens the workbook once so several sheets can be read cheaply.
     */
    openXlsx: function (bytes) {
      return Promise.resolve().then(function () {
        needXlsx();
        return XLSX.open(bytes);
      }).then(function (wb) {
        return {
          sheetNames: wb.sheetNames,
          readSheet: function (sheet, options) {
            return wb.readSheet(sheet).then(function (r) {
              return xlsxSheetToTable(r, options && options.hasHeader);
            });
          }
        };
      });
    },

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

  INOUT = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (typeof window !== 'undefined') {
    window.INOUT = api;
  }
})();
