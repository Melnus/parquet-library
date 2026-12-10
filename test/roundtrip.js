/**
 * roundtrip.js — verification for lib/ (run with Node, no dependencies)
 *
 * Checks, mirroring the INOUT trial's verification:
 *   1. CSV -> table -> Parquet: pyarrow (see verify_with_pyarrow.py) must
 *      read back identical values and physical types.
 *   2. CSV -> Parquet -> table (this library): string-level round trip.
 *   3. Kashiwa test file (565 rows x 10 cols, a real Layer 1.5 extract):
 *      read with this library, write back out; pyarrow compares every cell
 *      against the original file.
 *
 * Usage: node test/roundtrip.js [kashiwa.parquet path] [outdir]
 */
'use strict';
const fs = require('fs');
const path = require('path');
const INOUT = require('../lib/index.js');

const kashiwaPath = process.argv[2] ||
  path.join(__dirname, '..', '..', 'goals', 'goal-2', 'files', 'reader_test_kashiwa.parquet');
const outdir = process.argv[3] || '/tmp/parquet-library-test';
fs.mkdirSync(outdir, { recursive: true });

let failures = 0;
function check(name, cond, detail) {
  console.log((cond ? 'PASS' : 'FAIL') + '  ' + name + (detail ? '  — ' + detail : ''));
  if (!cond) failures++;
}

async function main() {
  // --- 1+2: CSV -> Parquet -> table -------------------------------------
  const csv = [
    'code,name,qty,price,note',
    '06,"Widget, large",12,1980.5,in stock',
    '001,Gadget,3,450,',
    '10,Gizmo,0,99.99,"say ""hi"""'
  ].join('\n');
  const table = INOUT.tableFromCsv(csv, true);
  check('csv columns', JSON.stringify(table.columns) === JSON.stringify(['code', 'name', 'qty', 'price', 'note']));
  const types = INOUT.inferTypes(table);
  check('code column stays UTF8 (zero-padded codes)',
    types[0].type === 'UTF8', JSON.stringify(types.map(t => t.type)));
  check('qty INT32 / price DOUBLE', types[2].type === 'INT32' && types[3].type === 'DOUBLE');

  const { buffer } = INOUT.writeParquet(table);
  fs.writeFileSync(path.join(outdir, 'from_csv.parquet'), Buffer.from(buffer));
  fs.writeFileSync(path.join(outdir, 'from_csv_table.json'), JSON.stringify(table));

  const back = await INOUT.readParquet(buffer);
  check('csv->parquet->table rows equal',
    JSON.stringify(back.rows) === JSON.stringify(table.rows),
    back.rows.length + ' rows');
  check('csv->parquet->table columns equal',
    JSON.stringify(back.columns) === JSON.stringify(table.columns));

  // --- 3: Kashiwa ---------------------------------------------------------
  const kbuf = fs.readFileSync(kashiwaPath);
  const ab = kbuf.buffer.slice(kbuf.byteOffset, kbuf.byteOffset + kbuf.byteLength);
  const ktable = await INOUT.readParquet(ab);
  check('kashiwa rows = 565', ktable.rows.length === 565, 'got ' + ktable.rows.length);
  check('kashiwa cols = 10', ktable.columns.length === 10, ktable.columns.join(','));
  const kre = INOUT.writeParquet(ktable);
  fs.writeFileSync(path.join(outdir, 'kashiwa_rewritten.parquet'), Buffer.from(kre.buffer));
  fs.writeFileSync(path.join(outdir, 'kashiwa_table.json'), JSON.stringify(ktable));

  console.log(failures === 0 ? 'ALL JS CHECKS PASSED' : failures + ' JS CHECKS FAILED');
  process.exit(failures === 0 ? 0 : 1);
}

main().catch(e => { console.error('ERROR', e); process.exit(2); });
