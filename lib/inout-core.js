/**
 * inout-core.js — INOUT core logic (DOM-independent)
 *
 * Converts between a string-cell table model
 *   { columns: string[], rows: string[][] }
 * and CSV / TSV / JSON / Apache Parquet, with per-column type inference.
 *
 * Design rules:
 * - Cells are held as strings; types are inferred per column at write time.
 * - Zero-padded numbers ("06", "001", ...) are treated as codes, not
 *   quantities, and are kept as strings so no information is lost.
 * - A column with mixed numeric/string values is never written to Parquet
 *   silently: the write fails with an explanatory error.
 * - No error is ever swallowed. Every failure is an InoutError with a
 *   stable code (INOUT_E0xx), a message naming what is wrong (column,
 *   row, or value where relevant), and a remedy. The dictionary is in
 *   errors.js / ERRORS.md.
 *
 * Parquet binary I/O itself is delegated to the H argument (an object with
 * the same shape as window.HYPARQUET), so this file never touches Parquet
 * bytes on its own.
 *
 * Origin: extracted verbatim from the INOUT trial build (inout_trial.html),
 * except that comments and message strings were translated to English and
 * the default column-name prefix was changed from Japanese to "Column ".
 * Conversion logic and inference rules are unchanged.
 *
 * License: MIT (see ../../LICENSE)
 */
var INOUT_CORE = (function () {
  'use strict';

  // Structured errors (errors.js). Loaded via require under Node, via the
  // INOUT_ERRORS global in the browser. If it is somehow missing, fail()
  // still attaches the code to a plain Error rather than hiding it.
  var ERRORS = null;
  if (typeof module !== 'undefined' && module.exports) {
    try { ERRORS = require('./errors.js'); } catch (e) { ERRORS = null; }
  }
  if (!ERRORS && typeof INOUT_ERRORS !== 'undefined') ERRORS = INOUT_ERRORS;

  function fail(code, detail) {
    if (ERRORS) throw ERRORS.create(code, detail);
    var err = new Error('[' + code + '] ' + detail);
    err.name = 'InoutError';
    err.code = code;
    throw err;
  }

  // Write-side column-name validation. Import paths (CSV/TSV/JSON) rename
  // empty/duplicate names and report it in notes, but a table handed
  // directly to a writer must be exact: same-named columns collapse into
  // one on read-back (silent value loss), and an empty name is not a
  // usable schema field. Both are hard errors here.
  function validateColumnNames(columns) {
    var seen = {};
    columns.forEach(function (n, j) {
      if (typeof n !== 'string' || n === '') {
        fail('INOUT_E008', 'Column name at index ' + j + ' is ' +
          (n === '' ? 'empty' : 'not a string (' + typeof n + ')') +
          '; every column needs a non-empty string name');
      }
      if (Object.prototype.hasOwnProperty.call(seen, n)) {
        fail('INOUT_E007', 'Column name "' + n + '" is used more than once ' +
          '(indexes ' + seen[n] + ' and ' + j + '); same-named columns collapse ' +
          'into one on read-back and the other columns\' values would be lost');
      }
      seen[n] = j;
    });
  }

  var INT_RE = /^[+-]?\d+$/;
  var NUM_RE = /^[+-]?(\d+\.\d*|\.\d+|\d+)([eE][+-]?\d+)?$/;
  var INT32_MIN = -2147483648, INT32_MAX = 2147483647;
  var SAFE_MAX = 9007199254740991n;

  function fmtVal(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'bigint') return v.toString();
    if (typeof v === 'boolean') return v ? 'true' : 'false';
    if (v instanceof Date) return v.toISOString();
    if (typeof v === 'object') {
      try { return JSON.stringify(v); } catch (e) { return String(v); }
    }
    return String(v);
  }

  // --- CSV (handles quoted fields and embedded newlines) ---
  function parseCsv(text) {
    if (typeof text !== 'string') {
      fail('INOUT_E015', 'CSV input must be text (a string), got ' +
        (text === null ? 'null' : typeof text));
    }
    if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
    var rows = [], row = [], field = '', inQ = false, i, c;
    for (i = 0; i < text.length; i++) {
      c = text[i];
      if (inQ) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i++; }
          else inQ = false;
        } else field += c;
      } else if (c === '"' && field === '') {
        inQ = true;
      } else if (c === ',') {
        row.push(field); field = '';
      } else if (c === '\n') {
        row.push(field); field = ''; rows.push(row); row = [];
      } else if (c === '\r') {
        if (text[i + 1] !== '\n') { row.push(field); field = ''; rows.push(row); row = []; }
      } else field += c;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    while (rows.length && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === '') rows.pop();
    return rows;
  }

  // --- TSV (for pasted text; no quote handling) ---
  function parseTsv(text) {
    if (typeof text !== 'string') {
      fail('INOUT_E015', 'TSV input must be text (a string), got ' +
        (text === null ? 'null' : typeof text));
    }
    if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
    var lines = text.split(/\r\n|\r|\n/);
    while (lines.length && lines[lines.length - 1] === '') lines.pop();
    return lines.map(function (l) { return l.split('\t'); });
  }

  function dedupeNames(names) {
    var seen = {}, notes = [], out = [];
    names.forEach(function (n, i) {
      var base = (n === null || n === undefined || String(n) === '') ? 'Column ' + (i + 1) : String(n);
      var name = base, k = 2;
      while (seen[name]) { name = base + '_' + k; k++; }
      if (name !== base) notes.push('Column name "' + base + '" was duplicated; renamed to "' + name + '"');
      seen[name] = true;
      out.push(name);
    });
    return { names: out, notes: notes };
  }

  // 2D array -> {columns, rows, notes}
  function gridToTable(grid, hasHeader) {
    if (!grid.length) {
      fail('INOUT_E001', 'Data is empty: the input contained no rows at all');
    }
    var width = 0;
    grid.forEach(function (r) { if (r.length > width) width = r.length; });
    if (width === 0) {
      fail('INOUT_E002', 'There are no columns: every row in the input is empty');
    }
    var names, data;
    if (hasHeader) {
      names = grid[0].slice();
      data = grid.slice(1);
    } else {
      names = [];
      for (var i = 0; i < width; i++) names.push('Column ' + (i + 1));
      data = grid.slice();
    }
    while (names.length < width) names.push('Column ' + (names.length + 1));
    var dd = dedupeNames(names);
    var rows = data.map(function (r) {
      var out = [];
      for (var j = 0; j < width; j++) out.push(r[j] === undefined ? '' : String(r[j]));
      return out;
    });
    return { columns: dd.names, rows: rows, notes: dd.notes };
  }

  function objectsToTable(objs) {
    var cols = [], seen = {};
    objs.forEach(function (o) {
      if (o && typeof o === 'object') {
        Object.keys(o).forEach(function (k) { if (!seen[k]) { seen[k] = true; cols.push(k); } });
      }
    });
    if (!cols.length) {
      fail('INOUT_E002', 'Objects have no keys: no column names could be taken from the objects');
    }
    var rows = objs.map(function (o) {
      return cols.map(function (k) { return o ? fmtVal(o[k]) : ''; });
    });
    return { columns: cols, rows: rows, notes: [] };
  }

  function jsonToTable(text) {
    if (typeof text !== 'string') {
      fail('INOUT_E015', 'JSON input must be text (a string), got ' +
        (text === null ? 'null' : typeof text));
    }
    var data;
    try { data = JSON.parse(text); }
    catch (e) {
      fail('INOUT_E004', 'Could not parse as JSON: ' + (e && e.message || e));
    }
    if (Array.isArray(data)) {
      if (!data.length) {
        fail('INOUT_E001', 'Empty array: the JSON input is an array with no elements');
      }
      var first = data[0];
      if (first && typeof first === 'object' && !Array.isArray(first)) return objectsToTable(data);
      if (Array.isArray(first)) {
        var grid = data.map(function (r) { return r.map(fmtVal); });
        return gridToTable(grid, true);
      }
      return { columns: ['Value'], rows: data.map(function (v) { return [fmtVal(v)]; }), notes: [] };
    }
    if (data && typeof data === 'object') return objectsToTable([data]);
    fail('INOUT_E005', 'Top-level JSON value must be an array or an object, got ' +
      (data === null ? 'null' : typeof data) + ' (' + String(data) + ')');
  }

  // --- Type inference ---
  // Returns: [{name, type: 'INT32'|'INT64'|'DOUBLE'|'UTF8'|'MIXED', ints, doubles, strings, codes, empties}]
  function inferTypes(columns, rows) {
    return columns.map(function (name, j) {
      var ints = 0, doubles = 0, strings = 0, codes = 0, empties = 0, needsBig = false;
      for (var i = 0; i < rows.length; i++) {
        var raw = rows[i][j];
        if (raw === '' || raw === null || raw === undefined) { empties++; continue; }
        var t = String(raw).trim();
        if (t === '') { empties++; continue; }
        if (INT_RE.test(t)) {
          // Zero-padded values (06, 001, ...) are codes, not quantities: keep them as strings so nothing is lost
          if (/^-?0\d/.test(t)) { codes++; continue; }
          ints++;
          var b = BigInt(t);
          if (b > 2147483647n || b < -2147483648n) needsBig = true;
        } else if (NUM_RE.test(t)) {
          doubles++;
        } else {
          strings++;
        }
      }
      var type;
      if (strings > 0 && (ints + doubles) > 0) type = 'MIXED';
      else if (strings > 0) type = 'UTF8';
      else if (codes > 0) type = 'UTF8';
      else if (doubles > 0) type = 'DOUBLE';
      else if (ints > 0) type = needsBig ? 'INT64' : 'INT32';
      else type = 'UTF8';
      return { name: name, type: type, ints: ints, doubles: doubles, strings: strings, codes: codes, empties: empties };
    });
  }

  function convertValue(raw, type) {
    if (raw === '' || raw === null || raw === undefined) return null;
    var t = String(raw).trim();
    if (t === '' && type !== 'UTF8') return null;
    if (type === 'INT32' || type === 'DOUBLE') return Number(t);
    if (type === 'INT64') {
      try { return BigInt(t); }
      catch (e) {
        fail('INOUT_E014', 'Value "' + t + '" cannot be converted to INT64: ' +
          (e && e.message || e));
      }
    }
    return raw;
  }

  function mixedColumns(types) {
    var out = [];
    types.forEach(function (t) { if (t.type === 'MIXED') out.push(t.name); });
    return out;
  }

  var TYPE_OVERRIDES = { string: 'UTF8', int32: 'INT32', int64: 'INT64', double: 'DOUBLE' };

  // Apply caller-supplied per-column type overrides (options.columnTypes)
  // to the inferred types. This is what keeps a code column a string in
  // every file of a series: inference alone makes "122173" an integer in
  // a file where no zero-padded code happens to appear, and the schemas
  // of the series then disagree when the files are joined.
  function applyTypeOverrides(types, columns, rows, overrides) {
    Object.keys(overrides).forEach(function (name) {
      var j = columns.indexOf(name);
      if (j === -1) {
        fail('INOUT_E016', 'columnTypes names a column that is not in the table: "' + name + '"');
      }
      var target = TYPE_OVERRIDES[String(overrides[name]).toLowerCase()];
      if (!target) {
        fail('INOUT_E016', 'columnTypes for column "' + name + '" has an unsupported type "' +
          overrides[name] + '"; use one of: string, int32, int64, double');
      }
      if (target !== 'UTF8') {
        for (var i = 0; i < rows.length; i++) {
          var raw = rows[i][j];
          if (raw === '' || raw === null || raw === undefined) continue;
          var t = String(raw).trim();
          if (t === '') continue;
          var ok = target === 'DOUBLE' ? NUM_RE.test(t) : INT_RE.test(t);
          if (!ok) {
            fail('INOUT_E014', 'Value "' + t + '" in column "' + name + '" (row ' + (i + 1) +
              ') cannot be converted to the overridden type ' + target);
          }
        }
      }
      types[j].type = target;
      types[j].overridden = true;
    });
    return types;
  }

  // --- Parquet writing (H = a window.HYPARQUET-shaped object) ---
  // options.columnTypes: { columnName: 'string' | 'int32' | 'int64' | 'double' }
  function buildParquetBuffer(H, columns, rows, options) {
    if (!Array.isArray(columns) || !Array.isArray(rows)) {
      fail('INOUT_E013', 'buildParquetBuffer needs a columns array and a rows array, got columns=' +
        (Array.isArray(columns) ? 'array' : typeof columns) + ', rows=' +
        (Array.isArray(rows) ? 'array' : typeof rows));
    }
    if (!columns.length) {
      fail('INOUT_E002', 'There are no columns: the table\'s columns array is empty');
    }
    validateColumnNames(columns);
    if (!rows.length) {
      fail('INOUT_E003', 'There are no rows to write: the table has ' +
        columns.length + ' column(s) but 0 data rows');
    }
    var types = inferTypes(columns, rows);
    if (options && options.columnTypes) {
      types = applyTypeOverrides(types, columns, rows, options.columnTypes);
    }
    var mixed = mixedColumns(types);
    if (mixed.length) {
      fail('INOUT_E006', 'Cannot write to Parquet because some columns have mixed types: ' + mixed.join(', ') +
        ' (numbers and strings share a column; split the column or make its values uniform)');
    }
    // The type and nullability of every column are passed to the Parquet
    // writer explicitly. Left to itself the writer guesses both from only
    // the first 1000 values of a column, which fails on real data: a column
    // whose first 1000 cells are all empty is mistaken for text, and one
    // whose first empty cell comes after row 1000 is marked "required".
    // inferTypes has looked at every row, so its answer is exact.
    var WRITER_TYPE = { UTF8: 'STRING', INT32: 'INT32', INT64: 'INT64', DOUBLE: 'DOUBLE' };
    var columnData = columns.map(function (name, j) {
      return {
        name: name,
        type: WRITER_TYPE[types[j].type],
        nullable: types[j].empties > 0,
        data: rows.map(function (r) { return convertValue(r[j], types[j].type); })
      };
    });
    var buffer;
    try {
      buffer = H.parquetWriteBuffer({ columnData: columnData });
    } catch (e) {
      fail('INOUT_E012', 'The Parquet writer failed: ' + (e && e.message || e));
    }
    return { buffer: buffer, types: types };
  }

  // The bundled async reader expects an ArrayBuffer (whose slice returns an ArrayBuffer), so normalize here
  function toArrayBuffer(b) {
    if (b instanceof ArrayBuffer) return b;
    if (ArrayBuffer.isView(b)) return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength);
    return b;
  }

  // --- Parquet reading -> table ---
  // Always returns a Promise: even failures detected synchronously
  // (bad metadata, no input) reject asynchronously with an InoutError,
  // so callers have exactly one error channel.
  function parquetToTable(H, buffer, maxRows) {
    var read;
    try {
      if (buffer === null || buffer === undefined) {
        fail('INOUT_E009', 'No data was provided to read as Parquet (input is ' + buffer + ')');
      }
      buffer = toArrayBuffer(buffer);
      var meta;
      try {
        meta = H.parquetMetadata(buffer);
      } catch (e) {
        fail('INOUT_E009', 'Could not read Parquet metadata: ' + (e && e.message || e));
      }
      var total = Number(meta.num_rows);
      var readRows = Math.min(total, maxRows);
      var leafNames = meta.schema.filter(function (s) {
        return s.num_children === undefined || s.num_children === 0;
      }).slice(1).map(function (s) { return s.name; });
      read = H.parquetReadObjects({
        file: buffer, compressors: H.compressors, rowStart: 0, rowEnd: readRows
      });
    } catch (e) {
      if (e && e.name === 'InoutError') return Promise.reject(e);
      return Promise.reject(ERRORS ? ERRORS.create('INOUT_E009',
        'Could not read Parquet rows: ' + (e && e.message || e)) : e);
    }
    return read.then(function (objs) {
      var t;
      if (objs.length) {
        t = objectsToTable(objs);
      } else {
        t = { columns: leafNames, rows: [], notes: [] };
      }
      return { columns: t.columns, rows: t.rows, notes: t.notes, total: total, truncated: total > maxRows };
    }).catch(function (e) {
      if (e && e.name === 'InoutError') throw e;
      fail('INOUT_E009', 'Could not read Parquet rows: ' + (e && e.message || e));
    });
  }

  // --- CSV / JSON export ---
  function toCsvText(columns, rows) {
    function cell(v) {
      var s = v === null || v === undefined ? '' : String(v);
      if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
      return s;
    }
    var lines = [columns.map(cell).join(',')];
    rows.forEach(function (r) { lines.push(r.map(cell).join(',')); });
    return '﻿' + lines.join('\r\n');
  }

  function toJsonText(columns, rows) {
    if (!Array.isArray(columns) || !Array.isArray(rows)) {
      fail('INOUT_E013', 'toJsonText needs a columns array and a rows array, got columns=' +
        (Array.isArray(columns) ? 'array' : typeof columns) + ', rows=' +
        (Array.isArray(rows) ? 'array' : typeof rows));
    }
    // JSON objects are keyed by column name, so duplicate or empty names
    // would silently drop columns here just as they would in Parquet.
    validateColumnNames(columns);
    var types = inferTypes(columns, rows);
    var objs = rows.map(function (r) {
      var o = {};
      columns.forEach(function (name, j) {
        var ty = types[j].type;
        if (ty === 'MIXED' || ty === 'UTF8') {
          o[name] = (r[j] === '' ? null : r[j]);
        } else if (ty === 'INT64') {
          var v = convertValue(r[j], ty);
          o[name] = (v === null) ? null : ((v <= SAFE_MAX && v >= -SAFE_MAX) ? Number(v) : v.toString());
        } else {
          o[name] = convertValue(r[j], ty);
        }
      });
      return o;
    });
    return JSON.stringify(objs, null, 2);
  }

  return {
    fmtVal: fmtVal,
    parseCsv: parseCsv,
    parseTsv: parseTsv,
    gridToTable: gridToTable,
    objectsToTable: objectsToTable,
    jsonToTable: jsonToTable,
    inferTypes: inferTypes,
    convertValue: convertValue,
    mixedColumns: mixedColumns,
    validateColumnNames: validateColumnNames,
    buildParquetBuffer: buildParquetBuffer,
    parquetToTable: parquetToTable,
    toCsvText: toCsvText,
    toJsonText: toJsonText,
    errors: ERRORS
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = INOUT_CORE;
}
if (typeof window !== 'undefined') {
  window.INOUT_CORE = INOUT_CORE;
}
