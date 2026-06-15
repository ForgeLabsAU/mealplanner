/**
 * 💰 Cashflow & Budget – weekly CSV importer for Google Sheets
 *
 * Adds a "💰 Budget" menu that imports a bank CSV (Date, Description, Amount)
 * from Google Drive, auto-categorises each row using the "Rules" tab, looks up
 * the bucket from the "Categories" tab, and appends everything to "Transactions".
 *
 * Setup: Extensions ▸ Apps Script → paste this file → Save → reload the sheet.
 *
 * Assumptions (match the supplied workbook):
 *   - Transactions: row 1 title, row 2 headers, data from row 3.
 *     Columns: A Date | B Description | C Amount | D Account | E Category |
 *              F Bucket | G Month | H Notes
 *   - Rules:      headers row 3, data from row 4. A Keyword | B Category
 *   - Categories: headers row 3, data from row 4. A Category | B Bucket
 *   - Bank CSV has a header row and columns Date, Description, Amount.
 */

var TX_SHEET   = 'Transactions';
var RULES_SHEET = 'Rules';
var CAT_SHEET  = 'Categories';
var TX_FIRST_DATA_ROW = 3;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 Budget')
    .addItem('Import bank CSV from Drive…', 'importCsvFromDrive')
    .addItem('Paste CSV text…', 'importCsvFromPaste')
    .addToUi();
}

/** Prompt for a Drive file name, find the newest match, import it. */
function importCsvFromDrive() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('Import bank CSV',
    'Enter the name (or part of the name) of the CSV file in your Google Drive:',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  var name = res.getResponseText().trim();
  if (!name) { ui.alert('No file name entered.'); return; }

  var files = DriveApp.searchFiles(
    'title contains "' + name.replace(/"/g, '\\"') + '" and trashed = false');
  var newest = null;
  while (files.hasNext()) {
    var f = files.next();
    if (!newest || f.getLastUpdated() > newest.getLastUpdated()) newest = f;
  }
  if (!newest) { ui.alert('No Drive file found matching "' + name + '".'); return; }

  var csv = newest.getBlob().getDataAsString();
  var added = importCsvText_(csv);
  ui.alert('Imported ' + added + ' new transaction(s) from "' + newest.getName() + '".');
}

/** Paste CSV text directly (handy on mobile). */
function importCsvFromPaste() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('Paste CSV',
    'Paste your CSV (including the header row: Date,Description,Amount):',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var added = importCsvText_(res.getResponseText());
  ui.alert('Imported ' + added + ' new transaction(s).');
}

/** Core: parse CSV text, categorise, append new rows. Returns count added. */
function importCsvText_(csv) {
  if (!csv || !csv.trim()) return 0;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tx = ss.getSheetByName(TX_SHEET);
  var rules = loadRules_(ss);
  var catToBucket = loadCategoryBuckets_(ss);

  var rows = Utilities.parseCsv(csv);
  if (rows.length < 2) return 0;
  var idx = headerIndex_(rows[0]);

  var existing = existingKeys_(tx);
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r || r.join('').trim() === '') continue;
    var date = parseDate_(r[idx.date]);
    var desc = (r[idx.desc] || '').toString().trim();
    var amt  = parseAmount_(r[idx.amount]);
    if (!date || desc === '' || amt === null) continue;

    var key = date.getTime() + '|' + desc.toLowerCase() + '|' + amt.toFixed(2);
    if (existing[key]) continue;          // skip duplicates already imported
    existing[key] = true;

    var category = categorise_(desc, rules);
    var bucket = catToBucket[category] || 'Uncategorised';
    var month = new Date(date.getFullYear(), date.getMonth(), 1);

    out.push([date, desc, amt, '', category, bucket, month, '']);
  }

  if (out.length === 0) return 0;
  var startRow = Math.max(TX_FIRST_DATA_ROW, tx.getLastRow() + 1);
  tx.getRange(startRow, 1, out.length, 8).setValues(out);
  tx.getRange(startRow, 1, out.length, 1).setNumberFormat('dd mmm yyyy');
  tx.getRange(startRow, 3, out.length, 1).setNumberFormat('"$"#,##0.00');
  tx.getRange(startRow, 7, out.length, 1).setNumberFormat('mmm yyyy');
  return out.length;
}

function headerIndex_(header) {
  var h = header.map(function (x) { return (x || '').toString().toLowerCase().trim(); });
  function find(names) {
    for (var n = 0; n < names.length; n++) {
      var j = h.indexOf(names[n]);
      if (j >= 0) return j;
    }
    return -1;
  }
  var date = find(['date', 'transaction date', 'posted date']);
  var desc = find(['description', 'narrative', 'details', 'transaction', 'payee']);
  var amount = find(['amount', 'value', 'debit/credit']);
  return {
    date: date >= 0 ? date : 0,
    desc: desc >= 0 ? desc : 1,
    amount: amount >= 0 ? amount : 2
  };
}

function loadRules_(ss) {
  var sh = ss.getSheetByName(RULES_SHEET);
  var last = sh.getLastRow();
  if (last < 4) return [];
  var vals = sh.getRange(4, 1, last - 3, 2).getValues();
  return vals
    .filter(function (v) { return (v[0] + '').trim() !== ''; })
    .map(function (v) { return { kw: (v[0] + '').toLowerCase().trim(), cat: (v[1] + '').trim() }; });
}

function loadCategoryBuckets_(ss) {
  var sh = ss.getSheetByName(CAT_SHEET);
  var last = sh.getLastRow();
  var map = {};
  if (last < 4) return map;
  var vals = sh.getRange(4, 1, last - 3, 2).getValues();
  vals.forEach(function (v) {
    if ((v[0] + '').trim() !== '') map[(v[0] + '').trim()] = (v[1] + '').trim();
  });
  return map;
}

function categorise_(desc, rules) {
  var d = desc.toLowerCase();
  for (var i = 0; i < rules.length; i++) {
    if (rules[i].kw && d.indexOf(rules[i].kw) >= 0) return rules[i].cat;
  }
  return 'Uncategorised';
}

function existingKeys_(tx) {
  var keys = {};
  var last = tx.getLastRow();
  if (last < TX_FIRST_DATA_ROW) return keys;
  var vals = tx.getRange(TX_FIRST_DATA_ROW, 1, last - TX_FIRST_DATA_ROW + 1, 3).getValues();
  vals.forEach(function (v) {
    if (v[0] instanceof Date && (v[1] + '').trim() !== '') {
      var amt = typeof v[2] === 'number' ? v[2] : parseFloat(v[2]);
      if (!isNaN(amt)) keys[v[0].getTime() + '|' + (v[1] + '').toLowerCase().trim() + '|' + amt.toFixed(2)] = true;
    }
  });
  return keys;
}

function parseDate_(s) {
  if (s instanceof Date) return s;
  s = (s || '').toString().trim();
  if (!s) return null;
  // ISO yyyy-mm-dd
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  // dd/mm/yyyy or dd-mm-yyyy (Australian)
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (m) {
    var y = +m[3]; if (y < 100) y += 2000;
    return new Date(y, +m[2] - 1, +m[1]);
  }
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function parseAmount_(s) {
  if (typeof s === 'number') return s;
  s = (s || '').toString().trim().replace(/[$,\s]/g, '');
  if (s === '') return null;
  // (123.45) → -123.45
  if (/^\(.*\)$/.test(s)) s = '-' + s.replace(/[()]/g, '');
  var n = parseFloat(s);
  return isNaN(n) ? null : n;
}
