# Third-party notices

`hyparquet-bundle.js` in this directory is **not** this project's own code.
It is a bundle of the following open-source packages, inlined verbatim (plus
one glue line at the end that assigns the public functions to
`window.HYPARQUET`) so the library works offline from a single file.

| Package | Version | Role | Project |
|---|---|---|---|
| hyparquet | 1.35.0 | Parquet reader | https://github.com/hyparam/hyparquet |
| hyparquet-compressors | 1.1.5 | Compression codecs (snappy, gzip, etc.) | https://github.com/hyparam/hyparquet-compressors |
| hyparquet-writer | 0.18.8 | Parquet writer | https://github.com/hyparam/hyparquet-writer |

All three are distributed under the MIT License:

---

MIT License

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

---

Notes:

- The bundle in this repository is the exact build that the INOUT trial
  (a single-file HTML prototype) shipped and was verified with, so the
  library's behaviour matches the verified trial.
- If you prefer, you can replace the bundle with the upstream packages from
  npm (`hyparquet`, `hyparquet-compressors`, `hyparquet-writer`) as long as
  you provide the same `H` shape used by `inout-core.js`:
  `{ parquetRead, parquetReadObjects, parquetMetadata, compressors, parquetWriteBuffer }`.
