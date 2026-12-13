#!/usr/bin/env node
/**
 * office2parquet — command-line converter for the INOUT library.
 *
 *   npx @melnus/office2parquet <files or folders...> [options]
 *
 * Converts .csv / .tsv / .json / .xlsx (and .parquet) files, one by one,
 * with the same rules as the library: zero-padded codes stay strings,
 * mixed-type columns fail with a reason instead of losing values.
 * One bad file never stops the rest of a batch; the exit code tells you.
 *
 * License: MIT (see ../LICENSE)
 */
'use strict';

const fs = require('fs');
const path = require('path');
const INOUT = require('../lib/index.js');
const pkg = require('../package.json');

const INPUT_EXT = ['.csv', '.tsv', '.json', '.xlsx', '.parquet'];
const OUTPUT_EXT = { parquet: '.parquet', csv: '.csv', json: '.json' };

const HELP = `office2parquet ${pkg.version} — convert office files to Apache Parquet

Usage:
  office2parquet <file-or-folder...> [options]

Inputs:   .csv  .tsv  .json  .xlsx  .parquet
Folders are searched for supported files (add -r to go into subfolders).

Options:
  -o, --out <path>     Output folder (or a single output file name when
                       converting one file). Default: next to each input.
  -t, --to <format>    parquet (default) | csv | json
  -r, --recursive      Search subfolders of folder inputs
  -e, --encoding <e>   Text encoding of CSV/TSV/JSON: auto (default),
                       utf-8, shift_jis (cp932), euc-jp. "auto" tries
                       UTF-8 first and falls back to Shift_JIS.
  -s, --sheet <s>      Sheet of an .xlsx: a name or a 1-based number
                       (default: the first sheet)
      --all-sheets     Convert every sheet of each .xlsx; output files are
                       named <book>.<sheet>.<ext>
      --no-header      The first row of CSV/TSV/xlsx is data, not a header
      --type <c=type>  Pin a column's Parquet type (repeatable, or
                       comma-separated): string | int32 | int64 | double.
                       Example: --type code=string,qty=int64
  -q, --quiet          Print only errors and the final summary
  -h, --help           Show this help
  -v, --version        Show the version

Exit status: 0 all converted, 1 some files failed, 2 bad command line.

Examples:
  office2parquet budget.xlsx
  office2parquet ./csv-folder -o ./parquet-folder -e auto
  office2parquet ledger.xlsx --all-sheets --type municipality_code=string
`;

class UsageError extends Error {}

function parseArgs(argv) {
  const o = {
    inputs: [], out: null, to: 'parquet', recursive: false, encoding: 'auto',
    sheet: undefined, allSheets: false, hasHeader: true, types: {}, quiet: false
  };
  function value(i, flag) {
    if (i + 1 >= argv.length) throw new UsageError(flag + ' needs a value');
    return argv[i + 1];
  }
  for (let i = 0; i < argv.length; i++) {
    let a = argv[i], inline = null;
    if (a.startsWith('--') && a.includes('=')) { inline = a.slice(a.indexOf('=') + 1); a = a.slice(0, a.indexOf('=')); }
    const take = () => { if (inline !== null) return inline; const v = value(i, a); i++; return v; };
    switch (a) {
      case '-h': case '--help': o.help = true; break;
      case '-v': case '--version': o.version = true; break;
      case '-o': case '--out': o.out = take(); break;
      case '-t': case '--to': o.to = take().toLowerCase(); break;
      case '-r': case '--recursive': o.recursive = true; break;
      case '-e': case '--encoding': o.encoding = take(); break;
      case '-s': case '--sheet': o.sheet = take(); break;
      case '--all-sheets': o.allSheets = true; break;
      case '--no-header': o.hasHeader = false; break;
      case '-q': case '--quiet': o.quiet = true; break;
      case '--type': {
        take().split(',').forEach(pair => {
          const k = pair.lastIndexOf('=');
          if (k <= 0 || k === pair.length - 1) throw new UsageError('--type expects column=type, got "' + pair + '"');
          const type = pair.slice(k + 1).trim().toLowerCase();
          if (!['string', 'int32', 'int64', 'double'].includes(type)) {
            throw new UsageError('--type: unknown type "' + type + '" (use string, int32, int64 or double)');
          }
          o.types[pair.slice(0, k).trim()] = type;
        });
        break;
      }
      default:
        if (a.startsWith('-') && a !== '-') throw new UsageError('Unknown option ' + a + ' (see --help)');
        o.inputs.push(argv[i]);
    }
  }
  if (!OUTPUT_EXT[o.to]) throw new UsageError('--to must be parquet, csv or json, got "' + o.to + '"');
  return o;
}

// Excel's "~$book.xlsx" lock files and hidden files are never inputs.
function isIgnorable(name) { return name.startsWith('~$') || name.startsWith('.'); }

function collect(inputPath, recursive, found, baseDir) {
  const st = fs.statSync(inputPath);
  if (st.isDirectory()) {
    for (const name of fs.readdirSync(inputPath).sort()) {
      if (isIgnorable(name)) continue;
      const p = path.join(inputPath, name);
      const s = fs.statSync(p);
      if (s.isDirectory()) { if (recursive) collect(p, recursive, found, baseDir); }
      else if (INPUT_EXT.includes(path.extname(name).toLowerCase())) found.push({ file: p, base: baseDir });
    }
  } else {
    found.push({ file: inputPath, base: path.dirname(inputPath), explicit: true });
  }
}

function sanitizeForFile(name) { return name.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_'); }

function outputPath(item, opts, sheetName, onlyOne) {
  const ext = OUTPUT_EXT[opts.to];
  const stem = path.basename(item.file, path.extname(item.file)) + (sheetName ? '.' + sanitizeForFile(sheetName) : '');
  if (!opts.out) return path.join(path.dirname(item.file), stem + ext);
  const looksLikeFile = Object.values(OUTPUT_EXT).includes(path.extname(opts.out).toLowerCase());
  if (looksLikeFile) {
    if (!onlyOne) throw new UsageError('-o names a single file (' + opts.out + ') but more than one output would be written; give a folder instead');
    return opts.out;
  }
  const rel = path.relative(item.base, path.dirname(item.file));
  return path.join(opts.out, rel, stem + ext);
}

function convertTable(table, opts) {
  if (opts.to === 'csv') return Buffer.from(INOUT.toCsv(table), 'utf8');
  if (opts.to === 'json') return Buffer.from(INOUT.toJson(table), 'utf8');
  const overrides = {};
  const notes = [];
  for (const [col, type] of Object.entries(opts.types)) {
    if (table.columns.includes(col)) overrides[col] = type;
    else notes.push('--type ' + col + '=' + type + ' ignored: this file has no column "' + col + '"');
  }
  const res = INOUT.writeParquet(table, Object.keys(overrides).length ? { columnTypes: overrides } : undefined);
  table.notes = (table.notes || []).concat(notes);
  return Buffer.from(res.buffer);
}

async function main() {
  let opts;
  try { opts = parseArgs(process.argv.slice(2)); }
  catch (e) {
    if (e instanceof UsageError) { console.error('office2parquet: ' + e.message); process.exit(2); }
    throw e;
  }
  if (opts.help) { process.stdout.write(HELP); return 0; }
  if (opts.version) { console.log(pkg.version); return 0; }
  if (!opts.inputs.length) { process.stdout.write(HELP); return 2; }

  const items = [];
  for (const inp of opts.inputs) {
    if (!fs.existsSync(inp)) { console.error('office2parquet: not found: ' + inp); return 2; }
    collect(inp, opts.recursive, items, fs.statSync(inp).isDirectory() ? inp : path.dirname(inp));
  }
  if (!items.length) {
    console.error('office2parquet: no supported files found (' + INPUT_EXT.join(' ') + ')' +
      (opts.recursive ? '' : '. Use -r to search subfolders'));
    return 2;
  }

  const written = new Set();
  let ok = 0, failed = 0, skipped = 0;
  const say = (m) => { if (!opts.quiet) console.log(m); };
  const onlyOne = items.length === 1 && !opts.allSheets;

  function report(err, file) {
    failed++;
    console.error('✗ ' + file + '\n    ' + (err && err.message || err));
    if (err && err.remedy) console.error('    → ' + err.remedy);
    if (err && err.code === 'INOUT_E006') {
      const m = /mixed types: (.+?) \(/.exec(err.message);
      const cols = m ? m[1].split(/,\s*/) : [];
      console.error('    → To keep ' + (cols.length ? 'that column' : 'those columns') + ' as text, run again with ' +
        (cols.length ? cols.map(c => '--type ' + c + '=string').join(' ') : '--type <column>=string'));
    }
  }

  function save(table, item, sheetName) {
    const dest = outputPath(item, opts, sheetName, onlyOne);
    if (written.has(path.resolve(dest))) {
      throw INOUT.errors.create('INOUT_E021', 'Both "' + item.file + '" and an earlier input would be written to "' + dest + '"');
    }
    const data = convertTable(table, opts);
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.writeFileSync(dest, data);
    written.add(path.resolve(dest));
    ok++;
    say('✓ ' + item.file + (sheetName ? ' [' + sheetName + ']' : '') + ' → ' + dest +
      '  (' + table.rows.length + ' rows × ' + table.columns.length + ' columns)');
    for (const n of table.notes || []) say('    ' + n);
  }

  for (const item of items) {
    const ext = path.extname(item.file).toLowerCase();
    try {
      if (!INPUT_EXT.includes(ext)) {
        throw INOUT.errors.create('INOUT_E020', '"' + item.file + '" has the extension "' + ext + '"');
      }
      if (ext === '.parquet' && opts.to === 'parquet') {
        skipped++;
        say('- ' + item.file + ' is already Parquet; use --to csv or --to json to convert it');
        continue;
      }
      const bytes = fs.readFileSync(item.file);
      if (ext === '.xlsx') {
        const wb = await INOUT.openXlsx(bytes);
        const targets = opts.allSheets ? wb.sheetNames : [opts.sheet];
        for (const sel of targets) {
          try {
            const table = await wb.readSheet(sel, { hasHeader: opts.hasHeader });
            save(table, item, opts.allSheets ? table.sheetName : null);
          } catch (e) { report(e, item.file + (opts.allSheets ? ' [' + sel + ']' : '')); }
        }
        continue;
      }
      let table;
      if (ext === '.parquet') {
        table = await INOUT.readParquet(bytes);
        if (table.truncated) {
          table.notes = (table.notes || []).concat(['Warning: only the first ' + table.rows.length + ' of ' + table.total + ' rows were read (library row cap)']);
        }
      } else if (ext === '.json') {
        const d = INOUT.decodeText(bytes, opts.encoding);
        table = INOUT.tableFromJson(d.text);
        table.notes = d.notes.concat(table.notes || []);
      } else {
        const fn = ext === '.tsv' ? INOUT.tableFromTsvBytes : INOUT.tableFromCsvBytes;
        table = fn(bytes, { encoding: opts.encoding, hasHeader: opts.hasHeader });
      }
      save(table, item, null);
    } catch (e) { report(e, item.file); }
  }

  const parts = [ok + ' converted'];
  if (skipped) parts.push(skipped + ' skipped');
  if (failed) parts.push(failed + ' failed');
  console.log(parts.join(', '));
  return failed ? 1 : 0;
}

main().then(code => { process.exitCode = code; }, err => {
  console.error('office2parquet: unexpected error: ' + (err && err.stack || err));
  process.exitCode = 1;
});
