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
    if (!grid.length) throw new Error('Data is empty');
    var width = 0;
    grid.forEach(function (r) { if (r.length > width) width = r.length; });
    if (width === 0) throw new Error('There are no columns');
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
    if (!cols.length) throw new Error('Objects have no keys');
    var rows = objs.map(function (o) {
      return cols.map(function (k) { return o ? fmtVal(o[k]) : ''; });
    });
    return { columns: cols, rows: rows, notes: [] };
  }

  function jsonToTable(text) {
    var data;
    try { data = JSON.parse(text); }
    catch (e) { throw new Error('Could not parse as JSON: ' + (e && e.message || e)); }
    if (Array.isArray(data)) {
      if (!data.length) throw new Error('Empty array');
      var first = data[0];
      if (first && typeof first === 'object' && !Array.isArray(first)) return objectsToTable(data);
      if (Array.isArray(first)) {
        var grid = data.map(function (r) { return r.map(fmtVal); });
        return gridToTable(grid, true);
      }
      return { columns: ['Value'], rows: data.map(function (v) { return [fmtVal(v)]; }), notes: [] };
    }
    if (data && typeof data === 'object') return objectsToTable([data]);
    throw new Error('Top-level JSON value must be an array or an object');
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
    if (type === 'INT64') return BigInt(t);
    return raw;
  }

  function mixedColumns(types) {
    var out = [];
    types.forEach(function (t) { if (t.type === 'MIXED') out.push(t.name); });
    return out;
  }

  // --- Parquet writing (H = a window.HYPARQUET-shaped object) ---
  function buildParquetBuffer(H, columns, rows) {
    if (!columns.length) throw new Error('There are no columns');
    if (!rows.length) throw new Error('There are no rows to write');
    var types = inferTypes(columns, rows);
    var mixed = mixedColumns(types);
    if (mixed.length) {
      throw new Error('Cannot write to Parquet because some columns have mixed types: ' + mixed.join(', ') +
        ' (numbers and strings share a column; split the column or make its values uniform)');
    }
    var columnData = columns.map(function (name, j) {
      return { name: name, data: rows.map(function (r) { return convertValue(r[j], types[j].type); }) };
    });
    return { buffer: H.parquetWriteBuffer({ columnData: columnData }), types: types };
  }

  // The bundled async reader expects an ArrayBuffer (whose slice returns an ArrayBuffer), so normalize here
  function toArrayBuffer(b) {
    if (b instanceof ArrayBuffer) return b;
    if (ArrayBuffer.isView(b)) return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength);
    return b;
  }

  // --- Parquet reading -> table ---
  function parquetToTable(H, buffer, maxRows) {
    buffer = toArrayBuffer(buffer);
    var meta = H.parquetMetadata(buffer);
    var total = Number(meta.num_rows);
    var readRows = Math.min(total, maxRows);
    var leafNames = meta.schema.filter(function (s) {
      return s.num_children === undefined || s.num_children === 0;
    }).slice(1).map(function (s) { return s.name; });
    return H.parquetReadObjects({
      file: buffer, compressors: H.compressors, rowStart: 0, rowEnd: readRows
    }).then(function (objs) {
      var t;
      if (objs.length) {
        t = objectsToTable(objs);
      } else {
        t = { columns: leafNames, rows: [], notes: [] };
      }
      return { columns: t.columns, rows: t.rows, notes: t.notes, total: total, truncated: total > maxRows };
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
    buildParquetBuffer: buildParquetBuffer,
    parquetToTable: parquetToTable,
    toCsvText: toCsvText,
    toJsonText: toJsonText
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = INOUT_CORE;
}
if (typeof window !== 'undefined') {
  window.INOUT_CORE = INOUT_CORE;
}
