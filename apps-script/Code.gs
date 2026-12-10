/**
 * Code.gs — INOUT for Google Sheets (script attached to a spreadsheet)
 *
 * Adds an "INOUT" menu to the spreadsheet. The sidebar (Sidebar.html) does
 * all Parquet work in the browser using the library in lib/ (included via
 * LibBundle.html / LibCore.html / LibFacade.html); this server side only
 * moves cell values between the sheet and the sidebar.
 *
 * Values cross the boundary as strings, matching the library's table model.
 * Imported cells are written with a plain-text number format so that codes
 * like "06" are not reinterpreted as numbers by Sheets.
 */

/* global HtmlService, SpreadsheetApp */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('INOUT')
    .addItem('Open sidebar', 'inoutShowSidebar')
    .addToUi();
}

function inoutShowSidebar() {
  var html = HtmlService.createTemplateFromFile('Sidebar')
    .evaluate()
    .setTitle('INOUT — Parquet')
    .setWidth(380);
  SpreadsheetApp.getUi().showSidebar(html);
}

/** Helper for <?!= include('...') ?> in HTML files. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Called from the sidebar: write a table into a new sheet.
 * arg: { columns: string[], rows: string[][] }
 * Returns the new sheet's name.
 */
function inoutWriteTableToSheet(arg) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var base = 'parquet_import';
  var name = base;
  var n = 2;
  while (ss.getSheetByName(name)) {
    name = base + '_' + n;
    n++;
  }
  var sheet = ss.insertSheet(name);
  var values = [arg.columns].concat(arg.rows);
  var range = sheet.getRange(1, 1, values.length, arg.columns.length);
  range.setNumberFormat('@'); // plain text: preserve values exactly as strings
  range.setValues(values);
  ss.setActiveSheet(sheet);
  return name;
}

/**
 * Called from the sidebar: read the active sheet as a table.
 * The first row is treated as the header. Display values are used, so what
 * you see in the sheet is what gets exported.
 * Returns { columns: string[], rows: string[][] }.
 */
function inoutGetActiveSheetTable() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getDataRange();
  var display = range.getDisplayValues();
  if (!display.length) {
    throw new Error('The active sheet is empty.');
  }
  var columns = display[0].map(function (v, i) {
    return v === '' ? 'Column ' + (i + 1) : v;
  });
  var rows = display.slice(1).map(function (r) {
    return r.map(function (v) { return v === null || v === undefined ? '' : String(v); });
  });
  return { columns: columns, rows: rows };
}
