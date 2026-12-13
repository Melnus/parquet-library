/**
 * xlsx.js — INOUT .xlsx reader (no dependencies)
 *
 * Reads one sheet of an Excel .xlsx workbook into a 2D grid of strings,
 * which index.js turns into the usual string-cell table.
 *
 * How it works: an .xlsx file is a ZIP of XML parts. This module reads the
 * ZIP directory itself, inflates the parts it needs (Node: built-in zlib;
 * browser: DecompressionStream) and picks cell values out of the XML.
 *
 * Design rules (same as the rest of INOUT):
 * - Text cells stay text. "06" typed as text in Excel stays "06".
 * - Numbers are passed on exactly as Excel stored them (no rounding).
 * - Date/time cells (recognized from the cell's number format, including
 *   Japanese era formats) become ISO text: 2025-04-01,
 *   2025-04-01T09:30:00, or 09:30:00. The table is string-celled, so the
 *   date stays visible and editable; it is written to Parquet as a string.
 * - Furigana (phonetic runs) stored beside text is dropped, so the cell
 *   holds the text that is shown.
 * - Formula cells give the value Excel last calculated and saved.
 * - Merged cells: only the top-left cell holds a value (as in Excel).
 * - Fully empty rows are skipped (their number is reported in notes).
 * - No error is swallowed: failures are InoutError with codes
 *   INOUT_E018 (not a readable .xlsx) and INOUT_E019 (sheet not found).
 *
 * Uses async/await (Node 16+, any current browser).
 *
 * License: MIT (see ../LICENSE)
 */
var INOUT_XLSX = (function () {
  'use strict';

  var ERRORS = null;
  var nodeZlib = null;
  if (typeof module !== 'undefined' && module.exports) {
    try { ERRORS = require('./errors.js'); } catch (e) { ERRORS = null; }
    try { nodeZlib = require('zlib'); } catch (e) { nodeZlib = null; }
  }
  if (!ERRORS && typeof INOUT_ERRORS !== 'undefined') ERRORS = INOUT_ERRORS;

  function fail(code, detail) {
    if (ERRORS) throw ERRORS.create(code, detail);
    var err = new Error('[' + code + '] ' + detail);
    err.name = 'InoutError';
    err.code = code;
    throw err;
  }

  // --- bytes ---------------------------------------------------------------
  function toU8(bytes) {
    if (bytes instanceof Uint8Array) return bytes;
    if (bytes instanceof ArrayBuffer) return new Uint8Array(bytes);
    if (bytes && bytes.buffer instanceof ArrayBuffer && typeof bytes.byteLength === 'number') {
      return new Uint8Array(bytes.buffer, bytes.byteOffset || 0, bytes.byteLength);
    }
    fail('INOUT_E018', 'An .xlsx input must be bytes (ArrayBuffer, Uint8Array or Buffer), got ' +
      (bytes === null ? 'null' : typeof bytes));
  }

  function utf8(u8) { return new TextDecoder('utf-8').decode(u8); }

  // --- ZIP -----------------------------------------------------------------
  function readZipDirectory(u8) {
    if (u8.length < 22) fail('INOUT_E018', 'The input is too small to be an .xlsx file (' + u8.length + ' bytes)');
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var eocd = -1, i;
    var lowest = Math.max(0, u8.length - 22 - 65535);
    for (i = u8.length - 22; i >= lowest; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) {
      if (u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0) {
        fail('INOUT_E018', 'This is an old-format .xls file or a password-protected workbook, not an .xlsx file. ' +
          'Re-save it as .xlsx (without a password) and try again');
      }
      fail('INOUT_E018', 'The input is not a ZIP-based .xlsx file (no ZIP directory found)');
    }
    var count = dv.getUint16(eocd + 10, true);
    var cdOffset = dv.getUint32(eocd + 16, true);
    if (count === 0xFFFF || cdOffset === 0xFFFFFFFF) {
      fail('INOUT_E018', 'ZIP64 workbooks are not supported');
    }
    var entries = {}, p = cdOffset, n;
    for (n = 0; n < count; n++) {
      if (p + 46 > u8.length || dv.getUint32(p, true) !== 0x02014b50) {
        fail('INOUT_E018', 'The ZIP directory is damaged (entry ' + (n + 1) + ' of ' + count + ')');
      }
      var flags = dv.getUint16(p + 8, true);
      var method = dv.getUint16(p + 10, true);
      var csize = dv.getUint32(p + 20, true);
      var nameLen = dv.getUint16(p + 28, true);
      var extraLen = dv.getUint16(p + 30, true);
      var commentLen = dv.getUint16(p + 32, true);
      var localOffset = dv.getUint32(p + 42, true);
      var name = utf8(u8.subarray(p + 46, p + 46 + nameLen));
      entries[name] = { method: method, csize: csize, localOffset: localOffset, encrypted: (flags & 1) === 1 };
      p += 46 + nameLen + extraLen + commentLen;
    }
    return { entries: entries, dv: dv };
  }

  var forceWebInflate = false;

  async function inflateRaw(raw) {
    if (nodeZlib && !forceWebInflate) {
      return new Uint8Array(nodeZlib.inflateRawSync(raw));
    }
    if (typeof DecompressionStream === 'undefined') {
      fail('INOUT_E018', 'This environment cannot decompress ZIP data (no zlib, no DecompressionStream)');
    }
    var stream = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function entryText(zip, u8, name) {
    var e = zip.entries[name];
    if (!e) return null;
    if (e.encrypted) fail('INOUT_E018', 'The part "' + name + '" is encrypted; password-protected workbooks are not supported');
    var dv = zip.dv, lo = e.localOffset;
    if (dv.getUint32(lo, true) !== 0x04034b50) {
      fail('INOUT_E018', 'The ZIP data for "' + name + '" is damaged (bad local header)');
    }
    var start = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
    var raw = u8.subarray(start, start + e.csize);
    var data;
    if (e.method === 0) data = raw;
    else if (e.method === 8) {
      try { data = await inflateRaw(raw); }
      catch (err) {
        if (err && err.code === 'INOUT_E018') throw err;
        fail('INOUT_E018', 'Could not decompress "' + name + '": ' + (err && err.message || err));
      }
    } else fail('INOUT_E018', 'Unsupported ZIP compression method ' + e.method + ' for "' + name + '"');
    return utf8(data);
  }

  // --- XML helpers (regex-based; the xlsx parts used here are regular) -----
  function unescapeXml(s) {
    if (s.indexOf('&') >= 0) {
      s = s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|lt|gt|amp|quot|apos);/g, function (m, g) {
        if (g === 'lt') return '<';
        if (g === 'gt') return '>';
        if (g === 'amp') return '&';
        if (g === 'quot') return '"';
        if (g === 'apos') return "'";
        var cp = g.charAt(1) === 'x' ? parseInt(g.slice(2), 16) : parseInt(g.slice(1), 10);
        try { return String.fromCodePoint(cp); } catch (e) { return m; }
      });
    }
    if (s.indexOf('_x') >= 0) {
      s = s.replace(/_x([0-9A-Fa-f]{4})_/g, function (m, h) { return String.fromCharCode(parseInt(h, 16)); });
    }
    return s;
  }

  function attrs(str) {
    var out = {}, re = /([\w:.\-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, m;
    while ((m = re.exec(str))) out[m[1]] = unescapeXml(m[2] !== undefined ? m[2] : m[3]);
    return out;
  }

  // Text of a <si> / <is> element: all <t> runs, without phonetic (furigana) runs.
  function richText(inner) {
    inner = inner.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').replace(/<phoneticPr\b[^>]*\/>/g, '');
    var out = '', re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, m;
    while ((m = re.exec(inner))) out += unescapeXml(m[1]);
    return out;
  }

  function parseSharedStrings(xml) {
    var list = [];
    if (!xml) return list;
    var re = /<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g, m;
    while ((m = re.exec(xml))) list.push(m[1] === undefined ? '' : richText(m[1]));
    return list;
  }

  // --- number formats: which cells are dates / times ----------------------
  var BUILTIN_DATE = { 14: 1, 15: 1, 16: 1, 17: 1, 27: 1, 28: 1, 29: 1, 30: 1, 31: 1, 36: 1 };
  var BUILTIN_TIME = { 18: 1, 19: 1, 20: 1, 21: 1, 32: 1, 33: 1, 34: 1, 35: 1, 45: 1, 46: 1, 47: 1 };

  function classifyFormat(id, custom) {
    var i;
    if (custom[id] === undefined) {
      if (id === 22) return 'datetime';
      if (BUILTIN_DATE[id]) return 'date';
      if (id >= 50 && id <= 58) return 'date';
      if (BUILTIN_TIME[id]) return 'time';
      return null;
    }
    var code = custom[id];
    if (/^general$/i.test(code)) return null;
    var elapsed = /\[(h+|m+|s+)\]/i.test(code);
    code = code.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
    var hasDate = /[ydg]/i.test(code);
    var hasTime = /[hs]/i.test(code) || elapsed;
    if (hasDate && hasTime) return 'datetime';
    if (hasDate) return 'date';
    if (hasTime) return 'time';
    return null;
  }

  function parseStyles(xml) {
    var kinds = [];
    if (!xml) return kinds;
    var custom = {}, re = /<numFmt\b([^>]*?)\/?>/g, m;
    while ((m = re.exec(xml))) {
      var a = attrs(m[1]);
      if (a.numFmtId !== undefined && a.formatCode !== undefined) custom[parseInt(a.numFmtId, 10)] = a.formatCode;
    }
    var block = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (!block) return kinds;
    var xre = /<xf\b([^>]*?)\/?>/g;
    while ((m = xre.exec(block[1]))) {
      var xa = attrs(m[1]);
      kinds.push(classifyFormat(parseInt(xa.numFmtId || '0', 10), custom));
    }
    return kinds;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function serialToText(raw, kind, date1904) {
    var n = Number(raw);
    if (!isFinite(n)) return raw;
    if (kind === 'time') {
      var ts = Math.round(n * 86400);
      return pad2(Math.floor(ts / 3600)) + ':' + pad2(Math.floor(ts / 60) % 60) + ':' + pad2(ts % 60);
    }
    var days = Math.floor(n);
    var sec = Math.round((n - days) * 86400);
    if (sec >= 86400) { days += 1; sec -= 86400; }
    var hms = pad2(Math.floor(sec / 3600)) + ':' + pad2(Math.floor(sec / 60) % 60) + ':' + pad2(sec % 60);
    if (days < 1) return sec > 0 ? hms : raw;
    var epoch;
    if (date1904) epoch = Date.UTC(1904, 0, 1);
    else if (days === 60) return '1900-02-29' + (kind === 'datetime' || sec > 0 ? 'T' + hms : '');
    else if (days < 60) epoch = Date.UTC(1899, 11, 31);
    else epoch = Date.UTC(1899, 11, 30);
    var iso = new Date(epoch + days * 86400000).toISOString().slice(0, 10);
    return (kind === 'datetime' || sec > 0) ? iso + 'T' + hms : iso;
  }

  // --- workbook ------------------------------------------------------------
  function colIndex(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }

  function parseSheetXml(xml, shared, styleKinds, date1904) {
    var rows = {}, minR = Infinity, maxR = -1, minC = Infinity, maxC = -1;
    var rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, rm, nextRow = 0;
    while ((rm = rowRe.exec(xml))) {
      var ra = attrs(rm[1]);
      var r = ra.r !== undefined ? parseInt(ra.r, 10) - 1 : nextRow;
      nextRow = r + 1;
      if (rm[2] === undefined) continue;
      var cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, cm, nextCol = 0;
      while ((cm = cellRe.exec(rm[2]))) {
        var ca = attrs(cm[1]);
        var c = nextCol;
        if (ca.r) {
          var ref = /^([A-Za-z]+)/.exec(ca.r);
          if (ref) c = colIndex(ref[1].toUpperCase());
        }
        nextCol = c + 1;
        var inner = cm[2];
        if (inner === undefined) continue;
        var vm = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner);
        var v = vm ? vm[1] : '';
        var t = ca.t || 'n', val;
        if (t === 's') {
          var si = parseInt(v, 10);
          val = shared[si] === undefined ? '' : shared[si];
        } else if (t === 'inlineStr') {
          var im = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(inner);
          val = im ? richText(im[1]) : '';
        } else if (t === 'b') {
          val = v === '1' ? 'true' : (v === '0' ? 'false' : v);
        } else if (t === 'str' || t === 'e') {
          val = unescapeXml(v);
        } else if (t === 'd') {
          val = v;
        } else {
          val = v;
          if (v !== '' && ca.s !== undefined) {
            var kind = styleKinds[parseInt(ca.s, 10)];
            if (kind) val = serialToText(v, kind, date1904);
          }
        }
        if (val === '') continue;
        (rows[r] || (rows[r] = {}))[c] = val;
        if (r < minR) minR = r;
        if (r > maxR) maxR = r;
        if (c < minC) minC = c;
        if (c > maxC) maxC = c;
      }
    }
    var grid = [], skipped = 0, rr, cc;
    for (rr = minR; rr <= maxR; rr++) {
      if (!rows[rr]) { skipped++; continue; }
      var line = [];
      for (cc = minC; cc <= maxC; cc++) line.push(rows[rr][cc] === undefined ? '' : rows[rr][cc]);
      grid.push(line);
    }
    return { grid: grid, skippedEmptyRows: skipped, firstRow: minR + 1, firstCol: minC };
  }

  function colName(i) {
    var s = '';
    for (i = i + 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s;
    return s;
  }

  /**
   * Open a workbook. Returns Promise<{ sheetNames, readSheet(selector) }>
   * where selector is a sheet name, a 1-based number, or omitted (first sheet).
   * readSheet returns Promise<{ sheetName, grid, notes }>.
   */
  async function open(bytes) {
    var u8 = toU8(bytes);
    var zip = readZipDirectory(u8);
    var wbXml = await entryText(zip, u8, 'xl/workbook.xml');
    if (wbXml === null) {
      fail('INOUT_E018', 'The ZIP file has no xl/workbook.xml, so it is not an Excel .xlsx workbook');
    }
    var relsXml = (await entryText(zip, u8, 'xl/_rels/workbook.xml.rels')) || '';
    var rels = {}, m, re = /<Relationship\b([^>]*?)\/?>/g;
    while ((m = re.exec(relsXml))) {
      var ra = attrs(m[1]);
      if (ra.Id && ra.Target) rels[ra.Id] = ra.Target;
    }
    var sheets = [];
    re = /<sheet\b([^>]*?)\/?>/g;
    while ((m = re.exec(wbXml))) {
      var sa = attrs(m[1]);
      var target = rels[sa['r:id']];
      if (!target) continue;
      var path = target.charAt(0) === '/' ? target.slice(1) : 'xl/' + target;
      if (path.indexOf('/worksheets/') < 0) continue;
      sheets.push({ name: sa.name, path: path });
    }
    if (!sheets.length) fail('INOUT_E018', 'The workbook contains no worksheets');
    var date1904 = /<workbookPr\b[^>]*\bdate1904\s*=\s*"(?:1|true)"/.test(wbXml);

    var shared = null, kinds = null;
    async function ensureShared() {
      if (shared === null) shared = parseSharedStrings(await entryText(zip, u8, 'xl/sharedStrings.xml'));
      if (kinds === null) kinds = parseStyles(await entryText(zip, u8, 'xl/styles.xml'));
    }

    var names = sheets.map(function (s) { return s.name; });

    function pick(selector) {
      if (selector === undefined || selector === null || selector === '') return sheets[0];
      var i;
      if (typeof selector === 'number' || /^\d+$/.test(String(selector))) {
        i = parseInt(selector, 10);
        // A sheet may also be literally named "2"; a name match wins.
        for (var k = 0; k < sheets.length; k++) if (sheets[k].name === String(selector)) return sheets[k];
        if (i >= 1 && i <= sheets.length) return sheets[i - 1];
      } else {
        for (i = 0; i < sheets.length; i++) if (sheets[i].name === selector) return sheets[i];
      }
      fail('INOUT_E019', 'Sheet "' + selector + '" was not found. Sheets in this workbook: ' +
        names.map(function (n, j) { return (j + 1) + '="' + n + '"'; }).join(', '));
    }

    return {
      sheetNames: names,
      readSheet: async function (selector) {
        var sheet = pick(selector);
        var xml = await entryText(zip, u8, sheet.path);
        if (xml === null) fail('INOUT_E018', 'The workbook lists sheet "' + sheet.name + '" but its data (' + sheet.path + ') is missing');
        await ensureShared();
        var parsed = parseSheetXml(xml, shared, kinds, date1904);
        var notes = [];
        if (parsed.firstRow > 1 || parsed.firstCol > 0) {
          notes.push('Sheet "' + sheet.name + '": the data starts at ' + colName(parsed.firstCol) + parsed.firstRow +
            ', not A1; the empty rows/columns before it were skipped');
        }
        if (parsed.skippedEmptyRows > 0) {
          notes.push('Sheet "' + sheet.name + '": ' + parsed.skippedEmptyRows + ' completely empty row(s) were skipped');
        }
        return { sheetName: sheet.name, grid: parsed.grid, notes: notes };
      }
    };
  }

  var api = {
    open: open,
    /** Test hook: use DecompressionStream even where Node's zlib exists. */
    _forceWebInflate: function (on) { forceWebInflate = !!on; }
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (typeof window !== 'undefined') window.INOUT_XLSX = api;
  return api;
})();
