/**
 * html-safety-check.js — the Apps Script build inlines lib sources into
 * HTML <script> blocks. A literal closing script tag anywhere in a lib
 * source (even inside a comment) terminates the block early and breaks
 * the sidebar. Found the hard way in the 2026-12-10 real-device test.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const files = ['lib/index.js', 'lib/inout-core.js', 'lib/errors.js', 'lib/vendor/hyparquet-bundle.js'];
let bad = 0;
for (const f of files) {
  const src = fs.readFileSync(path.join(__dirname, '..', f), 'utf8');
  const hits = (src.match(/<\/script/gi) || []).length;
  if (hits > 0) { console.log(`FAIL ${f}: ${hits} literal closing script tag(s)`); bad++; }
  else { console.log(`ok   ${f}`); }
}
if (bad) { process.exitCode = 1; } else { console.log('html-safety: all clear'); }
