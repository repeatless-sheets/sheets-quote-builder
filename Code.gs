/**
 * Quote Builder (Lite) for Google Sheets
 * Free tool by Repeatless - MIT License. Not affiliated with Google.
 *
 * Fill the "Quote Info" and "Quote Lines" sheets, then click Quote > Build quote.
 * A print-ready "Quote" sheet is written with line amounts, subtotal, tax and total.
 *
 * @OnlyCurrentDoc
 */

var INFO_SHEET = 'Quote Info';
var LINES_SHEET = 'Quote Lines';
var QUOTE_SHEET = 'Quote';
var LINE_HEADERS = ['Item', 'Description', 'Qty', 'Unit price'];
var INFO_KEYS = ['From', 'To', 'Quote no.', 'Date', 'Tax rate %', 'Notes'];
var MONEY = '#,##0.00';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Quote')
    .addItem('Build quote', 'buildQuote')
    .addSeparator()
    .addItem('Set up sheets (with sample data)', 'setupSheets')
    .addToUi();
}

/** Creates the Quote Info and Quote Lines sheets with sample data. Never overwrites a sheet that has data. */
function setupSheets() {
  var ss = SpreadsheetApp.getActive();
  var made = [];
  var info = ss.getSheetByName(INFO_SHEET);
  if (!info || info.getLastRow() === 0) {
    if (!info) info = ss.insertSheet(INFO_SHEET, 0);
    var infoRows = [
      ['From', 'Bright Studio'],
      ['To', 'Sample Bakery'],
      ['Quote no.', 'Q-001'],
      ['Date', ''],
      ['Tax rate %', 8],
      ['Notes', 'Prices are in USD. 50% deposit to start.']
    ];
    info.getRange(1, 1, infoRows.length, 2).setValues(infoRows);
    info.getRange(1, 1, infoRows.length, 1).setFontWeight('bold');
    info.getRange(4, 3).setValue('Leave Date blank to use today.').setFontColor('#777777');
    info.setColumnWidth(1, 110);
    info.setColumnWidth(2, 320);
    made.push(INFO_SHEET);
  }
  var lines = ss.getSheetByName(LINES_SHEET);
  if (!lines || lines.getLastRow() === 0) {
    if (!lines) lines = ss.insertSheet(LINES_SHEET, 1);
    var lineRows = [
      LINE_HEADERS,
      ['Logo design', '3 concepts, 2 rounds of changes', 1, 450],
      ['Business cards', 'Print-ready files', 1, 120],
      ['Social media kit', '10 post templates', 1, 180],
      ['Extra changes', 'Per hour', 1.5, 60]
    ];
    lines.getRange(1, 1, lineRows.length, LINE_HEADERS.length).setValues(lineRows);
    lines.getRange(1, 1, 1, LINE_HEADERS.length).setFontWeight('bold');
    lines.getRange(2, 4, lines.getMaxRows() - 1, 1).setNumberFormat(MONEY);
    lines.setFrozenRows(1);
    lines.autoResizeColumns(1, LINE_HEADERS.length);
    made.push(LINES_SHEET);
  }
  if (!made.length) {
    ss.toast('Both sheets already have data. Nothing was changed.', 'Quote', 6);
    return;
  }
  ss.setActiveSheet(lines);
  ss.toast('Ready: ' + made.join(' and ') + '. Replace the sample data with yours, then click Quote > Build quote.', 'Quote', 8);
}

/** Menu action: reads Quote Info and Quote Lines, writes the Quote sheet. */
function buildQuote() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var infoSh = ss.getSheetByName(INFO_SHEET), linesSh = ss.getSheetByName(LINES_SHEET);
  if (!infoSh || !linesSh) {
    ui.alert('The "' + INFO_SHEET + '" and "' + LINES_SHEET + '" sheets are needed. Use Quote > Set up sheets first.');
    return;
  }
  var values = linesSh.getDataRange().getValues();
  var problem = checkHeaders_(values[0]);
  if (problem) { ui.alert(problem); return; }
  var infoRange = infoSh.getDataRange();
  var info = readInfo_(infoRange.getValues(), infoRange.getDisplayValues());
  var plan = planQuote_(values.slice(1), info['Tax rate %']);
  if (plan.error) { ui.alert(plan.error); return; }
  if (!plan.lines.length) {
    ui.alert('No lines to quote. Each line needs an Item, a Qty and a Unit price.' + skippedText_(plan.skipped));
    return;
  }
  if (info['Date'] === '' || info['Date'] === null || info['Date'] === undefined) info['Date'] = new Date();

  var out = ss.getSheetByName(QUOTE_SHEET) || ss.insertSheet(QUOTE_SHEET);
  out.clear();
  var lay = layoutQuote_(info, plan);
  out.getRange(1, 1, lay.rows.length, 5).setValues(lay.rows);
  out.getRange(1, 1).setFontSize(18).setFontWeight('bold');
  out.getRange(2, 1, 4, 1).setFontWeight('bold');
  if (info['Date'] instanceof Date) out.getRange(5, 2).setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('left');
  out.getRange(lay.headerRow, 1, 1, 5).setFontWeight('bold').setBorder(false, false, true, false, false, false);
  out.getRange(lay.headerRow, 3, 1, 3).setHorizontalAlignment('right');
  out.getRange(lay.headerRow + 1, 4, plan.lines.length, 2).setNumberFormat(MONEY);
  out.getRange(lay.totalsRow, 4, 3, 1).setHorizontalAlignment('right');
  out.getRange(lay.totalsRow, 5, 3, 1).setNumberFormat(MONEY);
  out.getRange(lay.totalsRow + 2, 4, 1, 2).setFontWeight('bold').setBorder(true, false, false, false, false, false);
  if (lay.notesRow) out.getRange(lay.notesRow, 1).setFontWeight('bold');
  out.getRange(1, 1, lay.rows.length, 5).setVerticalAlignment('top');
  out.getRange(lay.headerRow + 1, 2, plan.lines.length, 1).setWrap(true);
  out.setColumnWidth(1, 170);
  out.setColumnWidth(2, 260);
  out.setColumnWidths(3, 3, 95);
  out.setHiddenGridlines(true);
  ss.setActiveSheet(out);

  ss.toast(plan.lines.length + ' line(s). Total ' + plan.total.toFixed(2) + '. To save a PDF: File > Download > PDF.' + skippedText_(plan.skipped), 'Quote', 10);
}

function skippedText_(skipped) {
  return skipped.length ? ' Skipped Quote Lines rows (missing or non-number values): ' + skipped.join(', ') + '.' : '';
}

/** Returns an error message if the Quote Lines header row is not the expected one, else ''. */
function checkHeaders_(row) {
  for (var i = 0; i < LINE_HEADERS.length; i++) {
    var got = String(row && row[i] !== undefined ? row[i] : '').trim().toLowerCase();
    if (got !== LINE_HEADERS[i].toLowerCase()) {
      return 'Row 1 of the Quote Lines sheet must be: ' + LINE_HEADERS.join(' | ') +
        '. Column ' + (i + 1) + ' is "' + (row && row[i] !== undefined ? row[i] : '') + '".';
    }
  }
  return '';
}

/**
 * Reads the two-column Quote Info sheet into { key: value } for the known keys. Unknown rows are ignored.
 * shown (optional) is the same range as displayed text. Tax rate is read from it, so a cell
 * formatted as a percentage ("8%", stored as 0.08) still means 8.
 */
function readInfo_(rows, shown) {
  var info = {};
  for (var k = 0; k < INFO_KEYS.length; k++) info[INFO_KEYS[k]] = '';
  for (var i = 0; i < rows.length; i++) {
    var key = String(rows[i][0] === undefined ? '' : rows[i][0]).trim().toLowerCase();
    for (var j = 0; j < INFO_KEYS.length; j++) {
      if (key === INFO_KEYS[j].toLowerCase()) {
        var v = (key === 'tax rate %' && shown && shown[i]) ? shown[i][1] : rows[i][1];
        info[INFO_KEYS[j]] = (v === undefined || v === null) ? '' : v;
      }
    }
  }
  return info;
}

/**
 * Pure calculation step (no Sheets calls).
 * rows: Quote Lines rows without the header. Row numbers in `skipped` are sheet rows (header = row 1).
 * Amount = Qty x Unit price, rounded to cents. A negative unit price works as a discount line.
 */
function planQuote_(rows, taxRaw) {
  var rate = 0;
  if (!(taxRaw === '' || taxRaw === null || taxRaw === undefined)) {
    rate = num_(String(taxRaw).replace('%', ''));
    if (typeof taxRaw === 'number') rate = taxRaw;
    if (rate === null || rate < 0 || rate > 100) {
      return { error: 'Tax rate % in Quote Info must be a number from 0 to 100 (for example 8.25). It is "' + taxRaw + '".' };
    }
  }
  var lines = [], skipped = [], sub = 0;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var item = String(r[0] === undefined ? '' : r[0]).trim();
    var blank = true;
    for (var c = 0; c < LINE_HEADERS.length; c++) if (String(r[c] === undefined || r[c] === null ? '' : r[c]).trim() !== '') blank = false;
    if (blank) continue;
    var qty = num_(r[2]), price = num_(r[3]);
    if (!item || qty === null || price === null) { skipped.push(i + 2); continue; }
    var amount = round2_(qty * price);
    sub += amount;
    lines.push({ item: item, desc: String(r[1] === undefined ? '' : r[1]).trim(), qty: qty, price: price, amount: amount });
  }
  var subtotal = round2_(sub);
  var tax = round2_(subtotal * rate / 100);
  return { lines: lines, skipped: skipped, subtotal: subtotal, rate: rate, tax: tax, total: round2_(subtotal + tax), error: '' };
}

/** Turns info + plan into 5-column rows for the Quote sheet, and says where the table and totals start (1-based rows). */
function layoutQuote_(info, plan) {
  var rows = [
    ['QUOTE', '', '', '', ''],
    ['From', info['From'], '', '', ''],
    ['To', info['To'], '', '', ''],
    ['Quote no.', info['Quote no.'], '', '', ''],
    ['Date', info['Date'], '', '', ''],
    ['', '', '', '', ''],
    ['Item', 'Description', 'Qty', 'Unit price', 'Amount']
  ];
  var headerRow = rows.length;
  for (var i = 0; i < plan.lines.length; i++) {
    var l = plan.lines[i];
    rows.push([l.item, l.desc, l.qty, l.price, l.amount]);
  }
  rows.push(['', '', '', '', '']);
  var totalsRow = rows.length + 1;
  rows.push(['', '', '', 'Subtotal', plan.subtotal]);
  rows.push(['', '', '', 'Tax (' + plan.rate + '%)', plan.tax]);
  rows.push(['', '', '', 'Total', plan.total]);
  var notesRow = 0;
  if (String(info['Notes']).trim() !== '') {
    rows.push(['', '', '', '', '']);
    rows.push(['Notes', info['Notes'], '', '', '']);
    notesRow = rows.length;
  }
  return { rows: rows, headerRow: headerRow, totalsRow: totalsRow, notesRow: notesRow };
}

function round2_(x) {
  var s = x < 0 ? -1 : 1;
  return s * Math.round(Math.abs(x) * 100 + 1e-7) / 100;
}

function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = String(v === undefined || v === null ? '' : v).replace(/,/g, '').trim();
  if (s === '') return null;
  var n = Number(s);
  return isFinite(n) ? n : null;
}

/** Run from the editor to check the calculation logic without touching your sheets. */
function selfCheck() {
  var p = planQuote_([
    ['Logo design', '3 concepts', 1, 450],     // 450.00
    ['Cards', '', '1', '120'],                  // text numbers are fine: 120.00
    ['', '', '', ''],                           // blank row: ignored
    ['Extra changes', 'Per hour', 1.5, 60],     // 90.00
    ['Rush', '', 2, 'soon'],                    // non-number price: skipped (sheet row 6)
    ['', 'no item', 1, 10],                     // no item: skipped (sheet row 7)
    ['Ink', '', 3, 1.005],                      // 3.015 -> 3.02
    ['Discount', '', 1, -50]                    // -50.00
  ], '8%');
  var got = p.lines.map(function (l) { return l.item + '=' + l.amount; }).join(';');
  var want = 'Logo design=450;Cards=120;Extra changes=90;Ink=3.02;Discount=-50';
  if (got !== want) throw new Error('planQuote_ lines mismatch:\n got  ' + got + '\n want ' + want);
  if (p.skipped.join(',') !== '6,7') throw new Error('skipped mismatch: ' + p.skipped.join(','));
  if (p.subtotal !== 613.02 || p.tax !== 49.04 || p.total !== 662.06) throw new Error('totals mismatch: ' + [p.subtotal, p.tax, p.total]);
  if (!planQuote_([], 'abc').error || !planQuote_([], 120).error || planQuote_([], '').rate !== 0) throw new Error('tax rate check mismatch');
  if (round2_(-2.345) !== -2.35 || round2_(1.005) !== 1.01) throw new Error('round2_ mismatch');
  var info = readInfo_([['from', 'A'], ['TO ', 'B'], ['Tax rate %', 5], ['Other', 'x']]);
  if (info['From'] !== 'A' || info['To'] !== 'B' || info['Tax rate %'] !== 5 || info['Notes'] !== '') throw new Error('readInfo_ mismatch');
  var pct = readInfo_([['Tax rate %', 0.08]], [['Tax rate %', '8%']]);
  if (planQuote_([], pct['Tax rate %']).rate !== 8) throw new Error('percent-formatted tax rate mismatch');
  var lay = layoutQuote_(info, p);
  if (lay.rows[lay.totalsRow + 1][4] !== 662.06 || lay.rows[lay.headerRow - 1][0] !== 'Item' || lay.notesRow !== 0) throw new Error('layout mismatch');
  if (checkHeaders_(LINE_HEADERS) !== '' || checkHeaders_(['Item']) === '') throw new Error('header check mismatch');
  console.log('selfCheck ok');
  return 'ok';
}
