/**
 * encoding-xlsx-check.js — Shift_JIS / UTF-8 decoding and .xlsx reading.
 * Run with Node, no dependencies: node test/encoding-xlsx-check.js
 *
 * Fixtures (test/fixtures) were made with Python: sjis.csv / utf8.csv hold
 * the same text in two encodings; sample.xlsx was written by openpyxl;
 * handmade.xlsx is a hand-built workbook exercising furigana, inline
 * strings, error cells, era/custom date formats and a sheet that starts
 * at B3.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const INOUT = require('../lib/index.js');
const XLSX = require('../lib/xlsx.js');
const fx = (n) => fs.readFileSync(path.join(__dirname, 'fixtures', n));

let failures = 0;
function check(name, cond, detail) {
  console.log((cond ? 'PASS' : 'FAIL') + '  ' + name + (cond || !detail ? '' : '  — ' + detail));
  if (!cond) failures++;
}
const J = JSON.stringify;
async function rejects(p, code) {
  try { await p; return false; } catch (e) { return e && e.code === code; }
}

async function main() {
  // --- text encoding -------------------------------------------------------
  const sj = INOUT.tableFromCsvBytes(fx('sjis.csv'));
  const u8 = INOUT.tableFromCsvBytes(fx('utf8.csv'));
  check('auto: Shift_JIS file is detected', sj.encoding === 'shift_jis');
  check('auto: UTF-8 file is detected', u8.encoding === 'utf-8');
  check('Shift_JIS and UTF-8 give the same table', J(sj.rows) === J(u8.rows) && J(sj.columns) === J(u8.columns));
  check('Japanese text decoded', sj.columns[1] === '団体名' && sj.rows[0][1] === '柏市');
  check('zero-padded code stays a string', sj.rows[0][0] === '012025');
  check('explicit cp932 alias works', INOUT.tableFromCsvBytes(fx('sjis.csv'), { encoding: 'cp932' }).rows[1][1] === '札幌市');
  const wrong = INOUT.decodeText(fx('sjis.csv'), 'utf-8');
  check('wrong explicit encoding warns', wrong.notes.some(n => n.startsWith('Warning')));
  check('UTF-8 BOM is accepted', INOUT.decodeText(Buffer.concat([Buffer.from([0xEF, 0xBB, 0xBF]), Buffer.from('a,b\n')])).text === 'a,b\n');
  let code = null;
  try { INOUT.decodeText(fx('utf8.csv'), 'klingon'); } catch (e) { code = e.code; }
  check('unknown encoding -> INOUT_E017', code === 'INOUT_E017');
  code = null;
  try { INOUT.decodeText('not bytes'); } catch (e) { code = e.code; }
  check('string instead of bytes -> INOUT_E017', code === 'INOUT_E017');

  // --- xlsx: openpyxl workbook --------------------------------------------
  const t = await INOUT.tableFromXlsx(fx('sample.xlsx'));
  check('xlsx: first sheet by default', t.sheetName === '決算');
  check('xlsx: columns', J(t.columns) === J(['団体コード', '団体名', '人口', '比率', '基準日', '有効']));
  check('xlsx: text code keeps zero padding', t.rows[0][0] === '012025' && t.rows[2][0] === '001');
  check('xlsx: numbers as stored', t.rows[0][2] === '430000' && t.rows[0][3] === '0.125' && t.rows[2][3] === '0.001');
  check('xlsx: date -> ISO date', t.rows[0][4] === '2025-04-01' && t.rows[2][4] === '2024-02-29');
  check('xlsx: datetime -> ISO datetime', t.rows[1][4] === '2025-04-02T09:30:00');
  check('xlsx: booleans', t.rows[0][5] === 'true' && t.rows[1][5] === 'false');
  check('xlsx: XML entities decoded', t.rows[2][1] === '＆テスト<>');
  check('xlsx: empty row skipped and reported', t.rows.length === 3 && t.notes.some(n => /empty row/.test(n)));
  const t2 = await INOUT.tableFromXlsx(fx('sample.xlsx'), { sheet: 'Sheet2' });
  check('xlsx: sheet by name', J(t2.rows) === J([['1', '2']]));
  const t3 = await INOUT.tableFromXlsx(fx('sample.xlsx'), { sheet: 2 });
  check('xlsx: sheet by number', t3.sheetName === 'Sheet2');
  const t4 = await INOUT.tableFromXlsx(fx('sample.xlsx'), { hasHeader: false, sheet: 2 });
  check('xlsx: hasHeader=false', t4.columns[0] === 'Column 1' && t4.rows.length === 2);
  check('xlsx: unknown sheet -> INOUT_E019', await rejects(INOUT.tableFromXlsx(fx('sample.xlsx'), { sheet: 'nope' }), 'INOUT_E019'));
  const wb = await INOUT.openXlsx(fx('sample.xlsx'));
  check('xlsx: sheet names listed', J(wb.sheetNames) === J(['決算', 'Sheet2']));

  // --- xlsx: hand-made workbook -------------------------------------------
  const h = await INOUT.tableFromXlsx(fx('handmade.xlsx'), { hasHeader: false });
  check('hand-made: chart sheet is not listed as a sheet', (await INOUT.openXlsx(fx('handmade.xlsx'))).sheetNames.join() === 'データ');
  check('hand-made: data starts at B3 (offset removed)', h.rows[0][0] === 'コード' && h.rows[0][3] === 'inline');
  check('hand-made: start offset is reported', h.notes.some(n => /starts at B3/.test(n)));
  check('hand-made: shared string "06" stays text', h.rows[1][0] === '06');
  check('hand-made: furigana dropped', h.rows[1][1] === '柏市');
  check('hand-made: built-in date format', h.rows[1][2] === '2025-04-01');
  check('hand-made: formula cell uses cached value (entities decoded)', h.rows[1][3] === 'x&y');
  check('hand-made: whitespace/entities in shared string', h.rows[2][0] === ' a & b ');
  check('hand-made: error cell as text', h.rows[2][1] === '#N/A');
  check('hand-made: custom Japanese date format', h.rows[2][2] === '2025-04-01');
  check('hand-made: era format [$-411]ge.m.d', h.rows[2][3] === '2025-04-01');
  check('hand-made: time format', h.rows[3][0] === '12:00:00');
  check('hand-made: Excel 1900 leap-day quirk', h.rows[3][1] === '1900-02-29');
  check('hand-made: scientific format is NOT a date', h.rows[3][2] === '0.0015');
  const hs = await INOUT.tableFromXlsx(fx('handmade-stored.xlsx'), { hasHeader: false });
  check('uncompressed (stored) zip entries work', J(hs.rows) === J(h.rows));

  // browser path (DecompressionStream) gives identical results
  XLSX._forceWebInflate(true);
  const hw = await INOUT.tableFromXlsx(fx('handmade.xlsx'), { hasHeader: false });
  XLSX._forceWebInflate(false);
  check('browser inflate path (DecompressionStream) matches', J(hw.rows) === J(h.rows));

  // --- xlsx: bad input -----------------------------------------------------
  check('not a zip -> INOUT_E018', await rejects(INOUT.tableFromXlsx(Buffer.from('a,b\n1,2\n'.repeat(10))), 'INOUT_E018'));
  check('old .xls / protected file -> INOUT_E018',
    await rejects(INOUT.tableFromXlsx(Buffer.concat([Buffer.from([0xD0, 0xCF, 0x11, 0xE0]), Buffer.alloc(100)])), 'INOUT_E018'));
  check('text instead of bytes -> INOUT_E018', await rejects(INOUT.tableFromXlsx('hello'), 'INOUT_E018'));

  // --- end to end: xlsx -> parquet -> table --------------------------------
  const { buffer } = INOUT.writeParquet(t, { columnTypes: { 団体コード: 'string' } });
  const back = await INOUT.readParquet(buffer);
  check('xlsx -> Parquet -> table keeps every cell', J(back.rows) === J(t.rows));

  console.log(failures ? '\n' + failures + ' FAILED' : '\nAll checks passed');
  process.exit(failures ? 1 : 0);
}
main().catch((e) => { console.error(e); process.exit(1); });
