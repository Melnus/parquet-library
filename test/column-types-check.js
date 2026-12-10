/**
 * column-types-check.js — writeParquet columnTypes overrides (Node, no deps)
 *
 * The case this exists for: a municipality_code column reads as INT32 in
 * a file where every code is plain digits ("122173") and as UTF8 in a
 * file that happens to contain a zero-padded code ("011002"). Joined
 * later, the schemas disagree. Pinning the type per column fixes it.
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
    check(name, false, 'no error thrown');
  } catch (e) {
    check(name, e && e.code === code, e && (e.code + ': ' + e.message));
  }
}

async function main() {
  const csv = ['municipality_code,name,qty', '122173,Kashiwa,3', '122041,Matsudo,5'].join('\n');
  const table = INOUT.tableFromCsv(csv, true);

  // Default: plain-digit codes infer as INT32 (the instability itself).
  const dflt = INOUT.writeParquet(table);
  check('default inference makes the code INT32',
    dflt.types[0].type === 'INT32', dflt.types.map(t => t.type).join(','));

  // Override: the same column is written as a string and reads back so.
  const pinned = INOUT.writeParquet(table, { columnTypes: { municipality_code: 'string' } });
  check('override pins the code column to UTF8', pinned.types[0].type === 'UTF8');
  const back = await INOUT.readParquet(pinned.buffer);
  check('read-back values stay exact strings',
    JSON.stringify(back.rows) === JSON.stringify([['122173', 'Kashiwa', '3'], ['122041', 'Matsudo', '5']]),
    JSON.stringify(back.rows));

  // Numeric overrides work and convert.
  const big = INOUT.writeParquet(table, { columnTypes: { qty: 'int64' } });
  check('int64 override applies', big.types[2].type === 'INT64');
  const dbl = INOUT.writeParquet(table, { columnTypes: { qty: 'double' } });
  check('double override applies', dbl.types[2].type === 'DOUBLE');

  // Bad overrides fail with codes, never silently.
  expectCode('unknown column -> INOUT_E016',
    () => INOUT.writeParquet(table, { columnTypes: { nope: 'string' } }), 'INOUT_E016');
  expectCode('unsupported type -> INOUT_E016',
    () => INOUT.writeParquet(table, { columnTypes: { qty: 'date' } }), 'INOUT_E016');
  expectCode('non-numeric value under int override -> INOUT_E014',
    () => INOUT.writeParquet(table, { columnTypes: { name: 'int32' } }), 'INOUT_E014');

  console.log(failures ? ('\n' + failures + ' FAILURES') : '\nALL PASSED');
  process.exit(failures ? 1 : 0);
}
main().catch(e => { console.error(e); process.exit(1); });
