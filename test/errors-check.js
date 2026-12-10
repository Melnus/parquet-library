/**
 * errors-check.js — verification that every failure path raises a coded
 * InoutError (never a plain Error, never silent), and that the write side
 * rejects duplicate / empty column names instead of losing columns.
 *
 * Usage: node test/errors-check.js
 */
'use strict';
const INOUT = require('../lib/index.js');

let failures = 0;
function check(name, cond, detail) {
  console.log((cond ? 'PASS' : 'FAIL') + '  ' + name + (detail ? '  — ' + detail : ''));
  if (!cond) failures++;
}

function expectCode(name, fn, code) {
  try {
    fn();
    check(name, false, 'no error was thrown');
  } catch (e) {
    check(name,
      e && e.name === 'InoutError' && e.code === code &&
      typeof e.remedy === 'string' && e.remedy.length > 0 &&
      e.message.indexOf(code) === 1,
      e ? (e.name + ' ' + e.code + ': ' + e.message) : 'no error object');
  }
}

async function expectCodeAsync(name, promise, code) {
  try {
    await promise;
    check(name, false, 'no error was thrown');
  } catch (e) {
    check(name,
      e && e.name === 'InoutError' && e.code === code &&
      typeof e.remedy === 'string' && e.remedy.length > 0,
      e ? (e.name + ' ' + e.code + ': ' + e.message) : 'no error object');
  }
}

async function main() {
  // A valid buffer to mutilate for the read-side cases.
  const good = INOUT.tableFromCsv('a,b\n1,2\n3,4\n', true);
  const goodBuf = INOUT.writeParquet(good).buffer;

  // --- Read side: invalid Parquet -------------------------------------
  await expectCodeAsync('broken parquet (random bytes)',
    INOUT.readParquet(new Uint8Array([9, 8, 7, 6, 5, 4, 3, 2, 1, 0]).buffer), 'INOUT_E009');
  await expectCodeAsync('empty file (0 bytes)',
    INOUT.readParquet(new ArrayBuffer(0)), 'INOUT_E009');
  const truncated = goodBuf.slice(0, Math.floor(goodBuf.byteLength / 2));
  await expectCodeAsync('truncated parquet (footer missing)',
    INOUT.readParquet(truncated), 'INOUT_E009');
  await expectCodeAsync('null input to readParquet',
    INOUT.readParquet(null), 'INOUT_E009');

  // --- Write side ------------------------------------------------------
  expectCode('mixed-type column',
    () => INOUT.writeParquet({ columns: ['v'], rows: [['1'], ['abc']], notes: [] }), 'INOUT_E006');
  expectCode('zero rows to write',
    () => INOUT.writeParquet({ columns: ['a', 'b'], rows: [], notes: [] }), 'INOUT_E003');
  expectCode('no columns to write',
    () => INOUT.writeParquet({ columns: [], rows: [['1']], notes: [] }), 'INOUT_E002');
  expectCode('duplicate column names (direct write)',
    () => INOUT.writeParquet({ columns: ['a', 'a'], rows: [['1', '2']], notes: [] }), 'INOUT_E007');
  expectCode('duplicate column names at index 0 (direct write)',
    () => INOUT.writeParquet({ columns: ['x', 'y', 'x'], rows: [['1', '2', '3']], notes: [] }), 'INOUT_E007');
  expectCode('empty column name (direct write)',
    () => INOUT.writeParquet({ columns: ['a', ''], rows: [['1', '2']], notes: [] }), 'INOUT_E008');
  expectCode('duplicate column names (toJson)',
    () => INOUT.toJson({ columns: ['a', 'a'], rows: [['1', '2']], notes: [] }), 'INOUT_E007');
  expectCode('malformed table (null)',
    () => INOUT.writeParquet(null), 'INOUT_E013');
  expectCode('malformed table (rows not an array)',
    () => INOUT.writeParquet({ columns: ['a'], rows: 'x' }), 'INOUT_E013');

  // --- Text input side ---------------------------------------------------
  expectCode('empty CSV', () => INOUT.tableFromCsv('', true), 'INOUT_E001');
  expectCode('empty JSON array', () => INOUT.tableFromJson('[]'), 'INOUT_E001');
  expectCode('invalid JSON', () => INOUT.tableFromJson('{not json'), 'INOUT_E004');
  expectCode('top-level JSON scalar', () => INOUT.tableFromJson('42'), 'INOUT_E005');
  expectCode('non-string CSV input', () => INOUT.tableFromCsv(123, true), 'INOUT_E015');
  expectCode('non-string JSON input', () => INOUT.tableFromJson(null), 'INOUT_E015');

  // --- Dictionary --------------------------------------------------------
  check('errors module is exported', !!INOUT.errors && !!INOUT.errors.definitions);
  check('InoutError class is exported', typeof INOUT.InoutError === 'function');
  const defs = INOUT.errors.definitions;
  const codes = Object.keys(defs);
  check('dictionary has 15 codes', codes.length === 15, codes.join(','));
  check('every definition has message and remedy',
    codes.every(c => defs[c].message && defs[c].remedy && defs[c].name));
  check('lookup returns the definition',
    INOUT.errors.lookup('INOUT_E007') === defs.INOUT_E007);
  check('lookup of unknown code returns null',
    INOUT.errors.lookup('INOUT_E999') === null);

  // --- Normal paths still work -------------------------------------------
  const t = INOUT.tableFromCsv('code,qty\n06,12\n001,3\n', true);
  const back = await INOUT.readParquet(INOUT.writeParquet(t).buffer);
  check('normal CSV round trip unaffected',
    JSON.stringify(back.rows) === JSON.stringify(t.rows) &&
    JSON.stringify(back.columns) === JSON.stringify(t.columns));
  const tj = INOUT.tableFromJson('[{"a":1},{"a":2}]');
  check('normal JSON import unaffected', tj.rows.length === 2 && tj.columns[0] === 'a');
  // Import-side renaming behaviour is unchanged (notes, not errors):
  const td = INOUT.tableFromCsv('a,a,\n1,2,3\n', true);
  check('import-side duplicates still renamed with notes',
    JSON.stringify(td.columns) === JSON.stringify(['a', 'a_2', 'Column 3']) && td.notes.length > 0,
    td.columns.join(','));

  console.log(failures === 0 ? 'ALL ERROR CHECKS PASSED' : failures + ' ERROR CHECKS FAILED');
  process.exit(failures === 0 ? 0 : 1);
}

main().catch(e => { console.error('ERROR', e); process.exit(2); });
