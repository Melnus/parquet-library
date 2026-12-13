/**
 * large-sparse-check.js — regression test found with the real Harvester
 * data (193,624-row Layer 2 nodes file).
 *
 * The bundled Parquet writer used to guess each column's type and
 * nullability from only the first 1000 values. Real tables broke it:
 *   - an integer column whose first 1000+ cells are empty was written as
 *     text and then failed on the first number (INOUT_E012);
 *   - a text column whose first empty cell comes after row 1000 was marked
 *     "required" and failed on that empty cell (INOUT_E012).
 * The library now passes type and nullability explicitly.
 *
 * Run with Node, no dependencies: node test/large-sparse-check.js
 */
'use strict';
const INOUT = require('../lib/index.js');
let failures = 0;
function check(name, cond, detail) {
  console.log((cond ? 'PASS' : 'FAIL') + '  ' + name + (cond || !detail ? '' : '  — ' + detail));
  if (!cond) failures++;
}

async function main() {
  const N = 5000;
  const columns = ['empty_head_int', 'empty_tail_text', 'all_empty', 'big_int', 'plain', 'dbl_late'];
  const rows = [];
  for (let i = 0; i < N; i++) {
    rows.push([
      i < 3000 ? '' : String(i),                 // first 3000 empty, then integers
      i < 4000 ? 'name' + i : '',                // no empties until row 4000
      '',                                        // never any value
      i < 2500 ? '' : String(4000000000 + i),    // empty head, then values beyond int32
      'row' + i,
      i < 3500 ? '' : String(i) + '.5'           // empty head, then decimals
    ]);
  }
  const table = { columns, rows, notes: [] };
  let out, err = null;
  try { out = INOUT.writeParquet(table); } catch (e) { err = e; }
  check('writes without error', !err, err && err.message);
  if (err) { process.exit(1); }
  const byName = {};
  out.types.forEach(t => { byName[t.name] = t.type; });
  check('empty-head integer column is INT32, not text', byName.empty_head_int === 'INT32');
  check('empty-head big integer column is INT64', byName.big_int === 'INT64');
  check('empty-head decimal column is DOUBLE', byName.dbl_late === 'DOUBLE');
  check('all-empty column is text', byName.all_empty === 'UTF8');

  const back = await INOUT.readParquet(out.buffer);
  check('row count survives', back.rows.length === N);
  check('every cell survives the round trip', JSON.stringify(back.rows) === JSON.stringify(rows));

  // Without a single empty cell the column is still written (REQUIRED) and reads back
  const full = { columns: ['a', 'b'], rows: Array.from({ length: 1500 }, (_, i) => [String(i), 'x' + i]), notes: [] };
  const back2 = await INOUT.readParquet(INOUT.writeParquet(full).buffer);
  check('table with no empty cells round-trips', JSON.stringify(back2.rows) === JSON.stringify(full.rows));

  console.log(failures ? '\n' + failures + ' FAILED' : '\nAll checks passed');
  process.exit(failures ? 1 : 0);
}
main().catch((e) => { console.error(e); process.exit(1); });
