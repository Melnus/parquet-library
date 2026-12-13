/**
 * cli-check.js — end-to-end checks of bin/office2parquet.js.
 * Run with Node, no dependencies: node test/cli-check.js
 */
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawnSync } = require('child_process');
const INOUT = require('../lib/index.js');

const BIN = path.join(__dirname, '..', 'bin', 'office2parquet.js');
const FX = path.join(__dirname, 'fixtures');
let failures = 0;
function check(name, cond, detail) {
  console.log((cond ? 'PASS' : 'FAIL') + '  ' + name + (cond || !detail ? '' : '  — ' + detail));
  if (!cond) failures++;
}
function run(args, cwd) {
  const r = spawnSync(process.execPath, [BIN].concat(args), { cwd: cwd, encoding: 'utf8' });
  return { code: r.status, out: r.stdout, err: r.stderr };
}
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'o2p-'));
function put(rel, src) {
  const dest = path.join(tmp, rel);
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  fs.copyFileSync(path.join(FX, src), dest);
}
async function readBack(p) { return INOUT.readParquet(fs.readFileSync(p)); }

async function main() {
  put('in/sjis.csv', 'sjis.csv');
  put('in/utf8.csv', 'utf8.csv');
  put('in/book.xlsx', 'sample.xlsx');
  put('in/~$book.xlsx', 'sample.xlsx');      // Excel lock file: must be ignored
  put('in/deep/more.csv', 'sjis.csv');
  put('in/mixed.xlsx', 'handmade.xlsx');     // has a mixed-type column: must fail alone

  let r = run(['--version']);
  check('--version', r.code === 0 && /^\d+\.\d+\.\d+/.test(r.out));
  r = run(['--help']);
  check('--help', r.code === 0 && /Usage:/.test(r.out));
  r = run(['--bogus']);
  check('unknown option -> exit 2', r.code === 2);
  r = run([path.join(tmp, 'nope.csv')]);
  check('missing input -> exit 2', r.code === 2);

  // folder batch: one file fails, the rest are still converted
  r = run([path.join(tmp, 'in'), '-o', path.join(tmp, 'out')]);
  check('batch: exit 1 because one file failed', r.code === 1, r.out + r.err);
  check('batch: Shift_JIS csv converted', fs.existsSync(path.join(tmp, 'out', 'sjis.parquet')));
  check('batch: UTF-8 csv converted', fs.existsSync(path.join(tmp, 'out', 'utf8.parquet')));
  check('batch: xlsx converted', fs.existsSync(path.join(tmp, 'out', 'book.parquet')));
  check('batch: subfolder not entered without -r', !fs.existsSync(path.join(tmp, 'out', 'deep')));
  check('batch: Excel lock file ignored', !/~\$/.test(r.out + r.err));
  check('batch: failure names the error code', /INOUT_E006/.test(r.err) && /mixed\.xlsx/.test(r.err));
  check('batch: failure suggests --type', /--type 日付=string/.test(r.err));
  check('batch: summary line', /2 converted|3 converted/.test(r.out) && /1 failed/.test(r.out));
  const sj = await readBack(path.join(tmp, 'out', 'sjis.parquet'));
  check('Shift_JIS content survives, codes stay strings', sj.rows[0][0] === '012025' && sj.rows[0][1] === '柏市');
  const bk = await readBack(path.join(tmp, 'out', 'book.parquet'));
  check('xlsx content survives', bk.rows[0][4] === '2025-04-01' && bk.rows[2][0] === '001');

  // recursive keeps folder structure
  r = run([path.join(tmp, 'in'), '-r', '-o', path.join(tmp, 'out-r'), '-q']);
  check('-r keeps relative folders', fs.existsSync(path.join(tmp, 'out-r', 'deep', 'more.parquet')));

  // --type fixes the mixed column
  r = run([path.join(tmp, 'in', 'mixed.xlsx'), '-o', path.join(tmp, 'mixed.parquet'), '--type', '日付=string']);
  check('--type resolves a mixed column', r.code === 0 && fs.existsSync(path.join(tmp, 'mixed.parquet')), r.err);

  // --all-sheets names files by sheet
  r = run([path.join(tmp, 'in', 'book.xlsx'), '--all-sheets', '-o', path.join(tmp, 'sheets'), '-q']);
  check('--all-sheets writes one file per sheet',
    fs.existsSync(path.join(tmp, 'sheets', 'book.決算.parquet')) && fs.existsSync(path.join(tmp, 'sheets', 'book.Sheet2.parquet')), r.err);

  // --sheet
  r = run([path.join(tmp, 'in', 'book.xlsx'), '-s', 'Sheet2', '-o', path.join(tmp, 's2.parquet'), '-q']);
  const s2 = fs.existsSync(path.join(tmp, 's2.parquet')) ? await readBack(path.join(tmp, 's2.parquet')) : null;
  check('--sheet picks the sheet', s2 && s2.columns.join() === 'a,b', r.err);
  r = run([path.join(tmp, 'in', 'book.xlsx'), '-s', 'nope', '-o', path.join(tmp, 'x.parquet')]);
  check('unknown sheet -> exit 1 with INOUT_E019', r.code === 1 && /INOUT_E019/.test(r.err));

  // --to csv / json, and parquet input
  r = run([path.join(tmp, 'out', 'sjis.parquet'), '--to', 'csv', '-o', path.join(tmp, 'back.csv'), '-q']);
  const csv = fs.readFileSync(path.join(tmp, 'back.csv'), 'utf8');
  check('--to csv from Parquet', r.code === 0 && csv.includes('012025') && csv.includes('柏市'));
  r = run([path.join(tmp, 'out', 'sjis.parquet'), '--to', 'json', '-o', path.join(tmp, 'back.json'), '-q']);
  check('--to json from Parquet', r.code === 0 && JSON.parse(fs.readFileSync(path.join(tmp, 'back.json'), 'utf8')).length === 2);
  r = run([path.join(tmp, 'out', 'sjis.parquet')]);
  check('Parquet -> Parquet is skipped, not an error', r.code === 0 && /already Parquet/.test(r.out));

  // --no-header and explicit encoding
  fs.writeFileSync(path.join(tmp, 'plain.csv'), '1,2\n3,4\n');
  r = run([path.join(tmp, 'plain.csv'), '--no-header', '-e', 'utf-8', '-o', path.join(tmp, 'nh.parquet'), '-q']);
  const nh = await readBack(path.join(tmp, 'nh.parquet'));
  check('--no-header uses generic column names', nh.columns[0] === 'Column 1' && nh.rows.length === 2, r.err);

  // two inputs that map to the same output name
  fs.mkdirSync(path.join(tmp, 'clash'));
  fs.copyFileSync(path.join(FX, 'utf8.csv'), path.join(tmp, 'clash', 'data.csv'));
  fs.copyFileSync(path.join(FX, 'sample.xlsx'), path.join(tmp, 'clash', 'data.xlsx'));
  r = run([path.join(tmp, 'clash')]);
  check('output name collision is reported (INOUT_E021)', r.code === 1 && /INOUT_E021/.test(r.err));

  fs.rmSync(tmp, { recursive: true, force: true });
  console.log(failures ? '\n' + failures + ' FAILED' : '\nAll checks passed');
  process.exit(failures ? 1 : 0);
}
main().catch((e) => { console.error(e); process.exit(1); });
