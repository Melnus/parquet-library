/**
 * errors.js — INOUT structured error dictionary
 *
 * Every failure this library raises is an InoutError: an Error with a
 * stable `code` (INOUT_E0xx), a message that says exactly what is wrong
 * (including the offending column name, row, or value where relevant),
 * and a `remedy` that says how to fix it. Nothing is swallowed: vendor
 * (hyparquet) exceptions are wrapped, never hidden, and the original
 * message is kept in the detail.
 *
 * The full human-readable dictionary lives in ERRORS.md at the
 * repository root; this module is the machine-readable copy of the
 * same definitions, exported so callers can look codes up:
 *
 *   const { errors } = require('./lib/index.js');
 *   errors.lookup('INOUT_E006');   // { code, name, message, remedy }
 *   errors.definitions;            // the whole dictionary
 *
 * License: MIT (see ../../LICENSE)
 */
var INOUT_ERRORS = (function () {
  'use strict';

  var DEFINITIONS = {
    INOUT_E001: {
      code: 'INOUT_E001',
      name: 'EMPTY_INPUT',
      message: 'The input contains no data rows.',
      remedy: 'Provide at least one row of data. For JSON input, pass a non-empty array or an object.'
    },
    INOUT_E002: {
      code: 'INOUT_E002',
      name: 'NO_COLUMNS',
      message: 'No columns could be determined from the input.',
      remedy: 'Make sure the input has at least one field: a header row (CSV/TSV), keys on the objects (JSON), or a non-empty columns array (table).'
    },
    INOUT_E003: {
      code: 'INOUT_E003',
      name: 'NO_ROWS',
      message: 'The table has columns but no data rows to write.',
      remedy: 'Add at least one data row before writing. An empty Parquet file with only a schema is not produced.'
    },
    INOUT_E004: {
      code: 'INOUT_E004',
      name: 'INVALID_JSON',
      message: 'The input could not be parsed as JSON.',
      remedy: 'Check the JSON syntax (the parser message in the error detail points at the problem). If the input is CSV or TSV, use tableFromCsv / tableFromTsv instead.'
    },
    INOUT_E005: {
      code: 'INOUT_E005',
      name: 'UNSUPPORTED_JSON_SHAPE',
      message: 'The top-level JSON value must be an array or an object.',
      remedy: 'Wrap a single value in an array or an object, e.g. [{"value": 1}] or [["value"], [1]].'
    },
    INOUT_E006: {
      code: 'INOUT_E006',
      name: 'MIXED_TYPES',
      message: 'A column mixes numeric and string values, so a single Parquet type cannot be chosen for it.',
      remedy: 'Split the column, or make every non-empty value in the column the same kind (all numbers, or all strings). Zero-padded codes such as "06" count as strings by design.'
    },
    INOUT_E007: {
      code: 'INOUT_E007',
      name: 'DUPLICATE_COLUMN_NAME',
      message: 'Two or more columns share the same name.',
      remedy: 'Rename the columns so every name is unique before writing. Same-named columns collapse into one on read-back, which would silently drop the other columns\' values.'
    },
    INOUT_E008: {
      code: 'INOUT_E008',
      name: 'EMPTY_COLUMN_NAME',
      message: 'A column name is empty or not a string.',
      remedy: 'Give every column a non-empty string name before writing. (When importing CSV/TSV/JSON this never happens: empty names are auto-named "Column N" and the rename is reported in the table\'s notes.)'
    },
    INOUT_E009: {
      code: 'INOUT_E009',
      name: 'INVALID_PARQUET',
      message: 'The input could not be read as a Parquet file.',
      remedy: 'Check that the input is a complete, uncorrupted Parquet file: it starts and ends with the magic bytes "PAR1", and truncated or partially downloaded files cannot be read. The reader\'s original message is kept in the error detail.'
    },
    INOUT_E010: {
      code: 'INOUT_E010',
      name: 'ENGINE_NOT_LOADED',
      message: 'The Parquet engine (hyparquet bundle) is not loaded.',
      remedy: 'In the browser, load lib/vendor/hyparquet-bundle.js before lib/index.js. In Node, require lib/index.js (it loads the bundle itself); do not copy index.js away from the vendor/ folder.'
    },
    INOUT_E011: {
      code: 'INOUT_E011',
      name: 'CORE_NOT_LOADED',
      message: 'The conversion core (inout-core.js) is not loaded.',
      remedy: 'In the browser, load lib/inout-core.js before lib/index.js. In Node, require lib/index.js (it loads the core itself); keep inout-core.js next to index.js.'
    },
    INOUT_E012: {
      code: 'INOUT_E012',
      name: 'PARQUET_WRITE_FAILED',
      message: 'The Parquet writer failed to produce a file.',
      remedy: 'The writer\'s original message is kept in the error detail. Check that cell values match the inferred column types (see INOUT_E014) and that the table is well-formed (see INOUT_E013).'
    },
    INOUT_E013: {
      code: 'INOUT_E013',
      name: 'INVALID_TABLE',
      message: 'The table argument is malformed: expected { columns: string[], rows: string[][] }.',
      remedy: 'Pass a table produced by tableFromCsv / tableFromTsv / tableFromJson / readParquet, or build one with a columns array of names and a rows array of string arrays.'
    },
    INOUT_E014: {
      code: 'INOUT_E014',
      name: 'INVALID_VALUE',
      message: 'A cell value cannot be converted to its column\'s inferred type.',
      remedy: 'Check the value named in the error detail: for an integer column it must be an integer literal within the 64-bit range.'
    },
    INOUT_E015: {
      code: 'INOUT_E015',
      name: 'INVALID_TEXT_INPUT',
      message: 'The input must be text (a string).',
      remedy: 'Read the file as text and pass the string. To read Parquet bytes, use readParquet instead.'
    },
    INOUT_E016: {
      code: 'INOUT_E016',
      name: 'INVALID_TYPE_OVERRIDE',
      message: 'A columnTypes override names an unknown column or an unsupported type.',
      remedy: 'Use the table\'s exact column names, and one of: "string", "int32", "int64", "double". Example: writeParquet(table, { columnTypes: { municipality_code: "string" } }).'
    }
  };

  /**
   * Structured error. Carries:
   *   .code    — stable code, e.g. 'INOUT_E006'
   *   .message — '[INOUT_E006] <what exactly is wrong, with the
   *              offending column/row/value where relevant>'
   *   .remedy  — how to fix it (from the dictionary)
   */
  function InoutError(code, detail) {
    if (!(this instanceof InoutError)) return new InoutError(code, detail);
    var def = DEFINITIONS[code];
    this.name = 'InoutError';
    this.code = code;
    this.message = '[' + code + '] ' + (detail || (def && def.message) || 'Unknown error');
    this.remedy = def ? def.remedy : '';
    if (Error.captureStackTrace) Error.captureStackTrace(this, InoutError);
  }
  InoutError.prototype = Object.create(Error.prototype);
  InoutError.prototype.constructor = InoutError;

  function lookup(code) {
    return DEFINITIONS[code] || null;
  }

  return {
    definitions: DEFINITIONS,
    InoutError: InoutError,
    create: function (code, detail) { return new InoutError(code, detail); },
    lookup: lookup
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = INOUT_ERRORS;
}
if (typeof window !== 'undefined') {
  window.INOUT_ERRORS = INOUT_ERRORS;
}
