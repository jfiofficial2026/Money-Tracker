/**
 * MONEY TRACKER v7 - Google Sheets cloud sync (Gold / Beige / Brown theme)
 * ------------------------------------------------------------------------
 * 1. Change SECRET_KEY below to your own secret (same key you type in the app).
 * 2. Deploy > New deployment > Web app
 *    Execute as: Me | Who has access: Anyone > Deploy > Authorize access.
 * 3. Copy the Web App URL (ends with /exec) and paste it in the app Settings.
 *
 * Tabs created automatically:
 *   Summary, Transactions (newest on top), Monthly, Debts, and hidden "_data".
 * Do NOT edit or delete the hidden "_data" tab. The other tabs are rebuilt on
 * every sync, so edit your data in the app, not in the Sheet.
 *
 * Built for big data: the full backup is split into many cells (no 50,000
 * character limit problem), and every tab is trimmed to the exact size of
 * your data so you do not waste the Google Sheets cell limit.
 */
const SECRET_KEY = 'PALITAN-MO-ITO';

const DATA_SHEET = '_data';
const CHUNK = 45000;               // one cell can hold max 50,000 characters
const TAB_ORDER = ['Summary', 'Transactions', 'Monthly', 'Debts'];

/* Theme colors */
const C = {
  header: '#7A5230',   // warm brown
  headerText: '#FFF8EC',
  band1: '#FFFFFF',    // white
  band2: '#FBF3E0',    // light beige
  gold: '#C9A227',
  mustard: '#D9A92B',
  ochre: '#CC7722',
  camel: '#C19A6B',
  tan: '#D2B48C',
  pearl: '#E6E6E3',    // pearl gray
  silver: '#C3C6CB',
  text: '#3B2A1A',
  green: '#2E7D32', greenBg: '#E8F3E4',
  red: '#B3261E', redBg: '#FBE9E7',
  grayBg: '#F1F0EC'
};

/* Column setup per tab: width, type ('money' | 'date' | 'datetime' | 'text' | 'num') */
const LAYOUT = {
  Summary:      [[190, 'text'], [170, 'money']],
  Transactions: [[150, 'datetime'], [115, 'text'], [220, 'text'], [100, 'text'], [120, 'money'], [130, 'money']],
  Monthly:      [[100, 'text'], [130, 'money'], [130, 'money'], [130, 'money']],
  Debts:        [[170, 'text'], [110, 'text'], [115, 'money'], [115, 'money'], [115, 'money'], [110, 'money'], [75, 'num'], [115, 'date'], [230, 'text'], [200, 'text']]
};

/* ====================== web app ====================== */
function doGet(e) {
  try {
    if (!e || !e.parameter || e.parameter.token !== SECRET_KEY) return out({ ok: false, error: 'Wrong secret key' });
    return out({ ok: true, data: readData() });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const body = JSON.parse(e.postData.contents);
    if (body.token !== SECRET_KEY) return out({ ok: false, error: 'Wrong secret key' });
    if (body.data) writeData(body.data);
    if (body.sheets) {
      const cur = body.sheets._cur || '₱';
      TAB_ORDER.forEach(name => { if (body.sheets[name]) writeTab(name, body.sheets[name], cur); });
      arrangeTabs();
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ====================== hidden full backup ====================== */
function readData() {
  const sh = SpreadsheetApp.getActive().getSheetByName(DATA_SHEET);
  if (!sh || sh.getLastRow() < 1) return null;
  const text = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]).join('');
  return text ? JSON.parse(text) : null;
}

function writeData(data) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) { sh = ss.insertSheet(DATA_SHEET); }
  const text = JSON.stringify(data), rows = [];
  for (let i = 0; i < text.length; i += CHUNK) rows.push([text.slice(i, i + CHUNK)]);
  if (!rows.length) rows.push(['']);
  fitSize(sh, rows.length, 1);
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
  if (!sh.isSheetHidden()) sh.hideSheet();
}

/* ====================== readable tabs ====================== */
function writeTab(name, rows, cur) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const layout = LAYOUT[name] || [];
  const width = Math.max(layout.length, Math.max.apply(null, rows.map(r => r.length)));
  const n = rows.length;
  let sh = ss.getSheetByName(name);
  const isNew = !sh;
  if (!sh) sh = ss.insertSheet(name);

  // 1) clean values (dates become real dates so the Sheet can sort/filter them)
  const data = rows.map((r, i) => {
    const a = [];
    for (let c = 0; c < width; c++) {
      let v = r[c] === undefined || r[c] === null ? '' : r[c];
      if (i > 0 && layout[c]) {
        const t = layout[c][1];
        if (t === 'datetime' && v) v = toDate(v, tz, true);
        else if (t === 'date' && v) v = toDate(v, tz, false);
      }
      a.push(v);
    }
    return a;
  });

  // 2) size the tab exactly (+ keeps the file small even with lots of data)
  sh.getBandings().forEach(b => b.remove());
  if (sh.getFilter()) sh.getFilter().remove();
  fitSize(sh, Math.max(n, 2), width);
  sh.clear();

  // 3) number formats BEFORE values, so text like "2026-12" is not changed
  const body = n - 1;
  if (body > 0) {
    layout.forEach((col, c) => {
      const rg = sh.getRange(2, c + 1, body, 1);
      const t = col[1];
      if (t === 'money') rg.setNumberFormat(moneyFmt(cur));
      else if (t === 'datetime') rg.setNumberFormat('mmm d, yyyy  h:mm am/pm');
      else if (t === 'date') rg.setNumberFormat('mmm d, yyyy');
      else if (t === 'num') rg.setNumberFormat('0');
      else rg.setNumberFormat('@');
    });
  }
  sh.getRange(1, 1, n, width).setValues(data);

  // 4) look & feel
  const all = sh.getRange(1, 1, n, width);
  all.setFontFamily('Arial').setFontSize(10).setFontColor(C.text).setVerticalAlignment('middle');
  sh.getRange(1, 1, 1, width)
    .setBackground(C.header).setFontColor(C.headerText).setFontWeight('bold')
    .setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(1, 32);
  sh.setFrozenRows(1);
  if (name === 'Transactions' || name === 'Debts') sh.setFrozenColumns(1);
  layout.forEach((col, c) => {
    sh.setColumnWidth(c + 1, col[0]);
    if (body > 0 && (col[1] === 'money' || col[1] === 'num')) sh.getRange(2, c + 1, body, 1).setHorizontalAlignment('right');
  });
  const band = all.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
  band.setHeaderRowColor(C.header).setFirstRowColor(C.band1).setSecondRowColor(C.band2);
  all.setBorder(true, true, true, true, false, false, C.camel, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1, 1, 1, width).setBorder(null, null, true, null, null, null, C.gold, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setTabColor({ Summary: C.gold, Transactions: C.mustard, Monthly: C.ochre, Debts: C.camel }[name] || C.tan);
  if (isNew) sh.setHiddenGridlines(true);
  if (body > 0 && name !== 'Summary') all.createFilter();   // sort/filter buttons on the header

  // 5) colors per tab
  const rules = [];
  if (body > 0) {
    if (name === 'Transactions') {
      const type = sh.getRange(2, 2, body, 1);
      rules.push(rule(type, 'Income', C.green, C.greenBg));
      rules.push(rule(type, 'Expense', C.red, C.redBg));
      rules.push(rule(type, 'Balance update', '#6B6B66', C.grayBg));
      sh.getRange(2, 2, body, 1).setHorizontalAlignment('center').setFontWeight('bold');
      sh.getRange(2, 5, body, 1).setFontWeight('bold');
    }
    if (name === 'Monthly') {
      sh.getRange(2, 2, body, 1).setFontColor(C.green);
      sh.getRange(2, 3, body, 1).setFontColor(C.red);
      sh.getRange(2, 4, body, 1).setFontWeight('bold');
      sh.getRange(2, 1, body, 1).setHorizontalAlignment('center').setFontWeight('bold');
    }
    if (name === 'Debts') {
      const kind = sh.getRange(2, 2, body, 1), status = sh.getRange(2, 9, body, 1);
      rules.push(rule(kind, 'I owe', C.red, C.redBg));
      rules.push(rule(kind, 'Owed to me', C.green, C.greenBg));
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextContains('Overdue')
        .setFontColor(C.red).setBold(true).setRanges([status]).build());
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextContains('✓')
        .setFontColor(C.green).setRanges([status]).build());
      kind.setHorizontalAlignment('center').setFontWeight('bold');
      sh.getRange(2, 5, body, 1).setFontWeight('bold');
    }
    if (name === 'Summary') {
      sh.getRange(2, 1, body, 1).setFontWeight('bold');
      sh.getRange(2, 2, body, 1).setFontWeight('bold').setFontSize(11);
      sh.getRange(2, 1, 1, 2).setBackground('#F6E7B4').setFontSize(12);   // Balance row in gold
      sh.getRange(n, 2).setNumberFormat('@').setHorizontalAlignment('right').setFontWeight('normal').setFontColor('#8A7358');
    }
  }
  sh.setConditionalFormatRules(rules);
}

/* ====================== helpers ====================== */
function rule(range, text, font, bg) {
  return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text)
    .setFontColor(font).setBackground(bg).setRanges([range]).build();
}

function moneyFmt(cur) {
  const s = String(cur || '₱').replace(/"/g, '');
  return '"' + s + '"#,##0.00;[Red]-"' + s + '"#,##0.00;"' + s + '"0.00';
}

function toDate(v, tz, withTime) {
  if (v instanceof Date) return v;
  const s = String(v).trim().replace('T', ' ');
  try {
    if (withTime && /^\d{4}-\d{2}-\d{2} \d{1,2}:\d{2}/.test(s)) return Utilities.parseDate(s.slice(0, 16), tz, 'yyyy-MM-dd HH:mm');
    if (/^\d{4}-\d{2}-\d{2}/.test(s)) return Utilities.parseDate(s.slice(0, 10), tz, 'yyyy-MM-dd');
  } catch (e) {}
  return s;
}

/* Make the tab exactly rows x cols so empty cells don't eat the 10-million-cell limit */
function fitSize(sh, rows, cols) {
  const mr = sh.getMaxRows(), mc = sh.getMaxColumns();
  if (mr < rows) sh.insertRowsAfter(mr, rows - mr);
  else if (mr > rows) sh.deleteRows(rows + 1, mr - rows);
  if (mc < cols) sh.insertColumnsAfter(mc, cols - mc);
  else if (mc > cols) sh.deleteColumns(cols + 1, mc - cols);
}

/* Put the tabs in order and remove the default empty "Sheet1" */
function arrangeTabs() {
  const ss = SpreadsheetApp.getActive();
  TAB_ORDER.forEach((name, i) => {
    const sh = ss.getSheetByName(name);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  ['Sheet1', 'Sheet 1'].forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh && ss.getSheets().length > 1 && sh.getLastRow() === 0) ss.deleteSheet(sh);
  });
  const first = ss.getSheetByName('Summary');
  if (first) ss.setActiveSheet(first);
}

/* Optional: run this once from the editor to test without the app */
function testSetup() {
  writeTab('Summary', [['Item', 'Amount'], ['Balance', 1000], ['Updated', '2026-12-12 20:00']], '₱');
  arrangeTabs();
}
