/**
 * DAILY SHOP SALES  -  Google Apps Script (container-bound to the Google Sheet)
 *
 * Sheets created by setup():
 *   UAE / OMAN : one row per shop per day (rows are pre-created in shop order, blank until the shop posts)
 *   Targets    : admin types the daily target per shop (one row per date, one column per shop code)
 *   Shops      : country / code / name, in the order rows are created
 *   Users      : username / password / shop code / active  (admin managed)
 *   Config     : edit window, back-date days, history days, POS labels, currency
 */

var TZ = 'Asia/Dubai';            // UAE and Oman are both UTC+4
var SHEET_ROWS_TAIL = 600;        // how many latest rows to scan when building a shop's history

// Column numbers (1-based) in UAE / OMAN sheets
var C = { DATE:1, COUNTRY:2, CODE:3, SHOP:4, TOTAL:5, POS1:6, POS2:7, OTHERS:8, QTY:9, INV:10,
          CASH:11, CARD:12, CASHP:13, CARDP:14, POS1P:15, POS2P:16, OTHP:17,
          IPC:18, ATV:19, ASP:20, TARGET:21, ACH:22, SUBMITTED:23, UPDATED:24,
          WEEK:25, WFROM:26, WTO:27, WTGT:28, WSALES:29, WACH:30, POS3:31, POS3P:32 };

var SHOP_LIST = [
  ['UAE','TO','TAHERI OKADH'],
  ['UAE','NS','NEW SARA PLAZA'],
  ['UAE','SA','SARA ARABIAN'],
  ['UAE','HS','HUSSAINI SHARJAH'],
  ['UAE','MM','SARA MANAR MALL'],
  ['OMAN','NF','AVENUES MALL'],
  ['OMAN','AK','AL KHOUD'],
  ['OMAN','SB','SEEB MALL'],
  ['OMAN','QCC','QURUM CITY CENTER'],
  ['OMAN','CCM','CITY CENTER MUSCAT'],
  ['OMAN','SCC','SOHAR CITY CENTER'],
  ['OMAN','NQ','NAQIYA FASHION']
];

var CONFIG_DEFAULTS = [
  ['EDIT_MINUTES', 30,       'Minutes a shop can edit after FIRST submission of a day'],
  ['BACKDATE_DAYS', 1,       'How many days back a shop may post (1 = today + yesterday, for the "forgot at night" case)'],
  ['HISTORY_DAYS', 30,       'Days shown in the shop history view'],
  ['UAE_POS1', 'ADIB',       'Label for POS-1 in UAE'],
  ['UAE_POS2', 'PAYMOB',     'Label for POS-2 in UAE'],
  ['OMAN_POS1', 'BOM',       'Label for POS-1 in Oman'],
  ['OMAN_POS2', 'AB',        'Label for POS-2 in Oman'],
  ['UAE_POS3', '',           'Optional 3rd card label for UAE (blank = not used)'],
  ['OMAN_POS3', 'Tap N Go',  '3rd card label for Oman (blank = not used)'],
  ['UAE_OTHERS', 'Others',   'Name of the optional amount (UAE). Hidden on the image when blank'],
  ['OMAN_OTHERS', 'Others',  'Name of the optional amount (Oman). Hidden on the image when blank'],
  ['UAE_CURRENCY', 'AED',    ''],
  ['OMAN_CURRENCY', 'OMR',   '']
];

/* ------------------------------------------------------------------ */
/*  Web app entry  (JSON API - the screen lives in the Sara Sales site) */
/* ------------------------------------------------------------------ */
// Spreadsheet "Daily Sales". Used if this script is NOT bound to the sheet.
var SHEET_ID = '1wdTqQxkDQqiLVdLDAagM6PzV3VJ3p8fy6Ub-SDO4hlo';

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function api_(p) {
  try {
    var td = todayStr_(), extra = ['rows_' + td, 'rows_' + addDays_(td, -1)];
    if (p.action === 'save' && p.entry && p.entry.date) {
      try { var pl = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(String(p.token).split('.')[0])).getDataAsString()); extra.push('rows_' + p.entry.date, 'rn_' + p.entry.date + '_' + pl.c); } catch (x) { /* verified later */ }
    }
    prime_(extra);
    switch (String(p.action || '')) {
      case 'ping':   return { ok: true, data: 'Daily Sales API is running' };
      case 'login':  return { ok: true, data: login(p.username, p.password) };
      case 'state':  return { ok: true, data: getState(p.token) };
      case 'save':   return { ok: true, data: saveEntry(p.token, p.entry) };
      case 'logout': return { ok: true, data: logout(p.token) };
      default: throw new Error('Unknown action');
    }
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  }
}

// GET is health-check only, so passwords never travel in a URL.
function doGet() { return json_(api_({ action: 'ping' })); }

function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (x) { /* empty body */ }
  return json_(api_(p));
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Sales App')
    .addItem('Setup / repair sheets', 'setup')
    .addItem("Create today's rows now", 'dailyCreateRows')
    .addItem('Extend Targets dates (+31 days)', 'extendTargetDates')
    .addItem('Apply Config/Users changes now', 'applyChangesNow')
    .addItem('Check targets (why is a target missing?)', 'checkTargets')
    .addToUi();
}

/* ------------------------------------------------------------------ */
/*  Helpers                                                            */
/* ------------------------------------------------------------------ */
function sheet_(name) { var k = 'sh_' + name; return MEMO_[k] || (MEMO_[k] = ss_().getSheetByName(name)); }

function ss_() {
  if (MEMO_.ss) return MEMO_.ss;
  var a = null;
  try { a = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { /* standalone script */ }
  return (MEMO_.ss = a || SpreadsheetApp.openById(SHEET_ID));
}

function todayStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function fmtDate_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }

function addDays_(ds, n) {
  var p = ds.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

function dateObj_(ds) { var p = ds.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }

function labelDate_(ds) { return Utilities.formatDate(dateObj_(ds), TZ, 'dd-MMM-yy'); }

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  var n = Number(v);
  return isNaN(n) ? null : n;
}

var MEMO_ = {};
function cached_(key, ttl, fn) {
  if (MEMO_[key] !== undefined) return MEMO_[key];
  var c = CacheService.getScriptCache(), v = MEMO_.primed ? MEMO_.primed[key] : undefined;
  if (v === undefined) v = c.get(key);
  if (v) { try { return (MEMO_[key] = JSON.parse(v)); } catch (e) { /* re-read */ } }
  var r = fn(); MEMO_[key] = r;
  try { c.put(key, JSON.stringify(r), ttl); } catch (e) { /* too big: skip */ }
  return r;
}
/** Run from the menu after editing Config / Shops / Users, to apply changes instantly (otherwise <= 2 min). */
/** One cache call for everything a request needs (instead of ~7 separate gets). */
function prime_(extra) { MEMO_.primed = CacheService.getScriptCache().getAll(['users', 'secret', 'cfg', 'shops', 'targets'].concat(extra || [])); }
function clearCaches_() { MEMO_ = {}; CacheService.getScriptCache().removeAll(['cfg', 'shops', 'users']); }
function applyChangesNow() { clearCaches_(); }

function config_() { return cached_('cfg', 120, configRead_); }

function configRead_() {
  var cfg = {};
  CONFIG_DEFAULTS.forEach(function (r) { cfg[r[0]] = r[1]; });
  var sh = ss_().getSheetByName('Config');
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0] !== '' && (r[1] !== '' || /_POS3$/.test(String(r[0]).trim()))) cfg[String(r[0]).trim()] = r[1];
    });
  }
  return {
    editMinutes: Number(cfg.EDIT_MINUTES) || 30,
    backdateDays: cfg.BACKDATE_DAYS === '' ? 1 : Number(cfg.BACKDATE_DAYS),
    historyDays: Number(cfg.HISTORY_DAYS) || 30,
    raw: cfg
  };
}

function shops_() { return cached_('shops', 120, shopsRead_); }

function users_() {
  return cached_('users', 120, function () {
    var sh = ss_().getSheetByName('Users');
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().filter(function (r) { return r[0] !== '' && r[1] !== ''; }).map(function (r) {
      return { u: String(r[0]).trim().toLowerCase(), p: String(r[1]), c: String(r[2]).trim(), a: String(r[3]).trim().toUpperCase() !== 'NO' };
    });
  });
}

function shopsRead_() {
  var sh = ss_().getSheetByName('Shops');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(function (r) { return r[0] && r[1] && r[2]; })
    .map(function (r) {
      return { country: String(r[0]).trim().toUpperCase(), code: String(r[1]).trim(), name: String(r[2]).trim() };
    });
}

function shopByCode_(code) {
  var l = shops_();
  for (var i = 0; i < l.length; i++) if (l[i].code === code) return l[i];
  return null;
}

/* ------------------------------------------------------------------ */
/*  One-time setup (run from the "Sales App" menu or the editor)       */
/* ------------------------------------------------------------------ */
function setup() {
  clearCaches_();
  var ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);

  var order = ['UAE', 'OMAN', 'Targets', 'Shops', 'Users', 'Config'];
  order.forEach(function (n) { if (!ss.getSheetByName(n)) ss.insertSheet(n); });
  var def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);

  seedConfig_();
  seedShops_();
  seedUsers_();
  seedTargets_();
  buildDataSheet_('UAE');
  buildDataSheet_('OMAN');
  installTrigger_();

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { ensureRows_(todayStr_()); } finally { lock.releaseLock(); }

  try {
    SpreadsheetApp.getUi().alert('Setup complete.\n\nUsers sheet has the generated passwords.\nNow deploy: Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).');
  } catch (e) { /* run from editor without UI */ }
}

function seedConfig_() {
  var sh = ss_().getSheetByName('Config');
  if (sh.getLastRow() > 1) {                       // existing sheet: add any new keys
    var have = {}; sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
    var add = CONFIG_DEFAULTS.filter(function (r) { return !have[r[0]]; });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
    return;
  }
  sh.getRange(1, 1, 1, 3).setValues([['KEY', 'VALUE', 'NOTE']]).setFontWeight('bold').setBackground('#d9d9d9');
  sh.getRange(2, 1, CONFIG_DEFAULTS.length, 3).setValues(CONFIG_DEFAULTS);
  sh.setColumnWidth(1, 160); sh.setColumnWidth(3, 520);
  sh.setFrozenRows(1);
}

function seedShops_() {
  var sh = ss_().getSheetByName('Shops');
  if (sh.getLastRow() > 1) return;
  sh.getRange(1, 1, 1, 3).setValues([['COUNTRY', 'CODE', 'SHOP NAME']]).setFontWeight('bold').setBackground('#d9d9d9');
  sh.getRange(2, 1, SHOP_LIST.length, 3).setValues(SHOP_LIST);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 3);
}

function seedUsers_() {
  var sh = ss_().getSheetByName('Users');
  if (sh.getLastRow() > 1) return;
  sh.getRange(1, 1, 1, 4).setValues([['USERNAME', 'PASSWORD', 'SHOP CODE', 'ACTIVE (YES/NO)']])
    .setFontWeight('bold').setBackground('#d9d9d9');
  var chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  var rows = SHOP_LIST.map(function (s) {
    var pw = ''; for (var i = 0; i < 6; i++) pw += chars.charAt(Math.floor(Math.random() * chars.length));
    return [s[1].toLowerCase(), pw, s[1], 'YES'];
  });
  sh.getRange(2, 2, 500, 1).setNumberFormat('@');          // keep passwords as text
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 4);
}

function seedTargets_() {
  var sh = ss_().getSheetByName('Targets');
  var codes = shops_().map(function (s) { return s.code; });
  sh.getRange(1, 1, 1, codes.length + 1).setValues([['DATE'].concat(codes)])
    .setFontWeight('bold').setBackground('#fff2cc');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  if (sh.getLastRow() > 1) return;
  var today = todayStr_();
  var rows = [];
  for (var i = 0; i < 31; i++) rows.push([dateObj_(addDays_(today, i))]);
  sh.getRange(2, 1, rows.length, 1).setValues(rows).setNumberFormat('dd-mmm-yy');
  sh.getRange(1, 1).setNote('Admin: type each shop\'s target next to the date. Exact date match is used.');
}

function extendTargetDates() {
  var sh = ss_().getSheetByName('Targets');
  var last = sh.getLastRow();
  var lastDate = last > 1 ? sh.getRange(last, 1).getValue() : null;
  var start = (lastDate instanceof Date) ? addDays_(fmtDate_(lastDate), 1) : todayStr_();
  var rows = [];
  for (var i = 0; i < 31; i++) rows.push([dateObj_(addDays_(start, i))]);
  sh.getRange(last + 1, 1, rows.length, 1).setValues(rows).setNumberFormat('dd-mmm-yy');
}

function buildDataSheet_(country) {
  var sh = ss_().getSheetByName(country);
  var cfg = config_().raw;
  var p1 = cfg[country + '_POS1'], p2 = cfg[country + '_POS2'];
  var headers = ['DATE', 'COUNTRY', 'CODE', 'SHOP',
    'TOTAL SALES VALUE', 'CARD (' + p1 + ') POS', 'CARD (' + p2 + ') POS', 'OTHERS', 'TOTAL QTY', 'TOTAL INVOICES',
    'CASH', 'TOTAL CARD', 'CASH %', 'CARD %', 'POS-1 % OF CARD', 'POS-2 % OF CARD', 'OTHERS %',
    'IPC', 'ATV', 'ASP', 'TARGET', 'ACHVD %', 'FIRST SUBMITTED', 'LAST UPDATED',
    'WEEK', 'WEEK FROM', 'WEEK TO', 'WEEK TARGET', 'WEEK SALES TO DATE', 'WEEK ACHVD %',
    'CARD (' + (cfg[country + '_POS3'] || 'POS-3') + ') POS', 'POS-3 % OF CARD'];
  var h = sh.getRange(1, 1, 1, headers.length);
  h.setValues([headers]).setFontWeight('bold').setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  sh.getRange(1, 1, 1, 4).setBackground('#d9d9d9');
  sh.getRange(1, C.TOTAL, 1, 6).setBackground('#fff2cc');     // inputs entered by the shop
  sh.getRange(1, C.CASH, 1, 12).setBackground('#d9ead3');     // calculated by sheet
  sh.getRange(1, C.SUBMITTED, 1, 2).setBackground('#d9d9d9');
  sh.getRange(1, C.POS3).setBackground('#fff2cc');           // 3rd card input (Oman: Tap N Go)
  sh.getRange(1, C.POS3P).setBackground('#d9ead3');
  sh.getRange(1, C.WEEK, 1, 6).setBackground('#cfe2f3');     // weekly target block (calculated)
  sh.getRange(1, C.WEEK).setNote('Weeks: W1 = day 1-7. The extra days of the month go to W2, then W3, then W4 (28d: 7/7/7/7, 29d: 7/8/7/7, 30d: 7/8/8/7, 31d: 7/8/8/8). Week target = sum of the daily targets in the Targets sheet.');
  backfillWeeks_(sh);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);
  sh.setRowHeight(1, 42);
  sh.getRange(1, C.SUBMITTED).setNote('Set by the app on first save. Edit window counts from here. Admin: clear this cell to re-open the day for another edit window.');
}

function installTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyCreateRows') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyCreateRows').timeBased().everyDays(1).atHour(0).nearMinute(5).create();
}

/** Time-driven: pre-creates the blank rows for today, in shop order. */
function dailyCreateRows() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { ensureRows_(todayStr_()); CacheService.getScriptCache().put('rows_' + todayStr_(), '1', 21600); } finally { lock.releaseLock(); }
}

/* ------------------------------------------------------------------ */
/*  Row creation                                                       */
/* ------------------------------------------------------------------ */
/** Week block (columns Y:AD). W1 = 1-7; extra days of the month go to W2, W3, W4 in that order. */
function weekFormulasFor_(r) {
  var A = '$A' + r, L = 'DAY(EOMONTH(' + A + ',0))', Y = '$Y' + r, Z = '$Z' + r, AA = '$AA' + r;
  var w2 = '(14+(' + L + '>28))', w3 = '(21+(' + L + '>28)+(' + L + '>29))';
  var sp = 'SUMPRODUCT((Targets!$A$2:$A$2000>=' + Z + ')*(Targets!$A$2:$A$2000<=' + AA + ')*(Targets!$B$1:$Z$1=$C' + r + ')*Targets!$B$2:$Z$2000)';
  return [
    '=IF(DAY(' + A + ')<=7,1,IF(DAY(' + A + ')<=' + w2 + ',2,IF(DAY(' + A + ')<=' + w3 + ',3,4)))',                       // Y  week no
    '=DATE(YEAR(' + A + '),MONTH(' + A + '),CHOOSE(' + Y + ',1,8,' + w2 + '+1,' + w3 + '+1))',                         // Z  from
    '=DATE(YEAR(' + A + '),MONTH(' + A + '),CHOOSE(' + Y + ',7,' + w2 + ',' + w3 + ',' + L + '))',                     // AA to
    '=IFERROR(IF(' + sp + '=0,"",' + sp + '),"")',                                                                     // AB week target
    '=IF($E' + r + '="","",SUMIFS($E:$E,$C:$C,$C' + r + ',$A:$A,">="&' + Z + ',$A:$A,"<="&' + A + '))',               // AC sales from week start to this date
    '=IF(OR($E' + r + '="",$AB' + r + '="",$AB' + r + '=0),"",$AC' + r + '/$AB' + r + ')'                              // AD achvd %
  ];
}

function pos3Formula_(r) { return '=IF($E' + r + '="","",IF($L' + r + '=0,0,N($AE' + r + ')/$L' + r + '))'; }

/** Adds / refreshes the calculated columns on every existing row (run by setup). */
function backfillWeeks_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var n = last - 1, f = [];
  for (var r = 2; r <= last; r++) f.push(weekFormulasFor_(r));
  sh.getRange(2, C.WEEK, n, 6).setFormulas(f);
  var f2 = [], f3 = [];
  for (var q = 2; q <= last; q++) { f2.push(formulasFor_(q)); f3.push([pos3Formula_(q)]); }
  sh.getRange(2, C.CASH, n, 12).setFormulas(f2);        // total card now includes the 3rd card
  sh.getRange(2, C.POS3P, n, 1).setFormulas(f3);
  formatWeeks_(sh, 2, n);
  sh.getRange(2, C.ACH, n, 1).setNumberFormat('0.00%');
}

function formatWeeks_(sh, start, n) {
  sh.getRange(start, C.WEEK, n, 1).setNumberFormat('0');
  sh.getRange(start, C.WFROM, n, 2).setNumberFormat('dd-mmm');
  sh.getRange(start, C.WTGT, n, 2).setNumberFormat('#,##0.000');
  sh.getRange(start, C.WACH, n, 1).setNumberFormat('0.00%');
  sh.getRange(start, C.POS3, n, 1).setNumberFormat('#,##0.000');
  sh.getRange(start, C.POS3P, n, 1).setNumberFormat('0.00%');
}

function formulasFor_(r) {
  var E = '$E' + r, F = '$F' + r, G = '$G' + r, H = '$H' + r, I = '$I' + r, J = '$J' + r;
  var K = '$K' + r, L = '$L' + r, U = '$U' + r;
  var tgt = 'INDEX(Targets!$B$2:$Z$2000,MATCH($A' + r + ',Targets!$A$2:$A$2000,0),MATCH($C' + r + ',Targets!$B$1:$Z$1,0))';
  return [
    '=IF(' + E + '="","",' + E + '-' + L + ')',                                          // K cash
    '=IF(' + E + '="","",N(' + F + ')+N(' + G + ')+N(' + H + ')+N($AE' + r + '))',          // L total card (incl. 3rd card)
    '=IF(' + E + '="","",IF(' + E + '=0,0,' + K + '/' + E + '))',                         // M cash %
    '=IF(' + E + '="","",IF(' + E + '=0,0,' + L + '/' + E + '))',                         // N card %
    '=IF(' + E + '="","",IF(' + L + '=0,0,N(' + F + ')/' + L + '))',                      // O pos1 % of card
    '=IF(' + E + '="","",IF(' + L + '=0,0,N(' + G + ')/' + L + '))',                      // P pos2 % of card
    '=IF(' + E + '="","",IF(' + E + '=0,0,N(' + H + ')/' + E + '))',                      // Q others % of total
    '=IF(OR(' + E + '="",N(' + J + ')=0),"",' + I + '/' + J + ')',                        // R IPC
    '=IF(OR(' + E + '="",N(' + J + ')=0),"",' + E + '/' + J + ')',                        // S ATV
    '=IF(OR(' + E + '="",N(' + I + ')=0),"",' + E + '/' + I + ')',                        // T ASP
    '=IFERROR(IF(' + tgt + '="","",' + tgt + '),"")',                                     // U target
    '=IF(OR(' + E + '="",' + U + '=""),"",IF(' + U + '=0,"",' + E + '/' + U + '))'        // V achvd %
  ];
}

/** Creates the missing blank rows for a date, in Shops-sheet order. Caller must hold the lock. */
function ensureRows_(ds) {
  var ss = ss_();
  var shops = shops_();
  var added = false;
  ['UAE', 'OMAN'].forEach(function (country) {
    var sh = ss.getSheetByName(country);
    if (!sh) return;
    var list = shops.filter(function (s) { return s.country === country; });
    var last = sh.getLastRow();
    var existing = {};
    if (last > 1) {
      var from = Math.max(2, last - 399);
      sh.getRange(from, 1, last - from + 1, 3).getValues().forEach(function (r) {
        if (r[0] instanceof Date && fmtDate_(r[0]) === ds) existing[r[2]] = true;
      });
    }
    var missing = list.filter(function (s) { return !existing[s.code]; });
    if (!missing.length) return;

    var start = last + 1, n = missing.length;
    var need = start + n - 1;
    if (need > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows() + 200);

    sh.getRange(start, 1, n, 4).setValues(missing.map(function (s) {
      return [dateObj_(ds), country, s.code, s.name];
    }));
    sh.getRange(start, C.CASH, n, 12).setFormulas(missing.map(function (s, i) { return formulasFor_(start + i); }));
    sh.getRange(start, C.WEEK, n, 6).setFormulas(missing.map(function (s, i) { return weekFormulasFor_(start + i); }));
    sh.getRange(start, C.POS3P, n, 1).setFormulas(missing.map(function (s, i) { return [pos3Formula_(start + i)]; }));
    formatWeeks_(sh, start, n);

    sh.getRange(start, C.DATE, n, 1).setNumberFormat('dd-mmm-yy');
    sh.getRange(start, C.TOTAL, n, 4).setNumberFormat('#,##0.000');
    sh.getRange(start, C.QTY, n, 2).setNumberFormat('#,##0');
    sh.getRange(start, C.CASH, n, 2).setNumberFormat('#,##0.000');
    sh.getRange(start, C.CASHP, n, 5).setNumberFormat('0%');
    sh.getRange(start, C.IPC, n, 1).setNumberFormat('0.0');
    sh.getRange(start, C.ATV, n, 3).setNumberFormat('#,##0.000');
    sh.getRange(start, C.ACH, n, 1).setNumberFormat('0.00%');
    sh.getRange(start, C.SUBMITTED, n, 2).setNumberFormat('dd-mmm-yy hh:mm');
    added = true;
  });
  if (added) SpreadsheetApp.flush();
}

function findRow_(sh, ds, code) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var from = Math.max(2, last - 399);
  var v = sh.getRange(from, 1, last - from + 1, 3).getValues();
  for (var i = v.length - 1; i >= 0; i--) {
    if (v[i][0] instanceof Date && fmtDate_(v[i][0]) === ds && v[i][2] === code) return i + from;
  }
  return 0;
}

/* ------------------------------------------------------------------ */
/*  Login / long-lived signed session (no storage needed, survives days) */
/* ------------------------------------------------------------------ */
var SESSION_DAYS = 180;

function secret_() {
  if (MEMO_.secret) return MEMO_.secret;
  var c = CacheService.getScriptCache(), v = (MEMO_.primed && MEMO_.primed.secret) || c.get('secret');
  if (!v) {
    var P = PropertiesService.getScriptProperties();
    v = P.getProperty('SESSION_SECRET');
    if (!v) { v = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('SESSION_SECRET', v); }
    c.put('secret', v, 21600);
  }
  return (MEMO_.secret = v);
}
function sig_(t) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(t, secret_())); }
function fp_(pw) { return sig_('pw:' + pw).substring(0, 10); }   // password change => old sessions stop working

function makeToken_(u) {
  var pl = Utilities.base64EncodeWebSafe(JSON.stringify({ u: u.u, c: u.c, p: fp_(u.p), e: Date.now() + SESSION_DAYS * 864e5 }), Utilities.Charset.UTF_8);
  return pl + '.' + sig_(pl);
}

function auth_(token) {
  var bad = new Error('SESSION_EXPIRED');
  var parts = String(token || '').split('.');
  if (parts.length !== 2 || sig_(parts[0]) !== parts[1]) throw bad;
  var pl;
  try { pl = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (e) { throw bad; }
  if (!pl.e || Date.now() > pl.e) throw bad;
  var u = users_().filter(function (x) { return x.u === pl.u; })[0];
  if (!u || !u.a || fp_(u.p) !== pl.p) throw bad;      // removed, deactivated or password changed
  return { u: u.u, code: u.c };
}

function login(username, password) {
  username = String(username || '').trim().toLowerCase();
  password = String(password || '');
  var cache = CacheService.getScriptCache(), fk = 'f_' + username, fails = Number(cache.get(fk) || 0);
  if (fails >= 5) throw new Error('Too many wrong attempts. Try again in 10 minutes.');
  var u = users_().filter(function (x) { return x.u === username && x.p === password && x.a; })[0];
  if (!u || !shopByCode_(u.c)) { cache.put(fk, String(fails + 1), 600); throw new Error('Wrong username or password'); }
  cache.remove(fk);
  var token = makeToken_(u);
  return { token: token, state: buildState_(u.c) };
}

function logout() { return true; }   // the app simply forgets its token

/* ------------------------------------------------------------------ */
/*  State for the app                                                  */
/* ------------------------------------------------------------------ */
function getState(token) { return buildState_(auth_(token).code); }

/** Rows for a date exist? (remembered 6h, so most calls skip the sheet scan entirely) */
function ensureCached_(ds, haveLock) {
  var c = CacheService.getScriptCache();
  if ((MEMO_.primed && MEMO_.primed['rows_' + ds]) || c.get('rows_' + ds)) return;
  var lock = null;
  if (!haveLock) { lock = LockService.getScriptLock(); lock.waitLock(30000); }
  try { ensureRows_(ds); c.put('rows_' + ds, '1', 21600); } finally { if (lock) lock.releaseLock(); }
}

/** Menu tool: shows exactly what the app finds in the Targets sheet for today. */
function checkTargets() {
  var ui = SpreadsheetApp.getUi(), ss = ss_(), tsh = ss.getSheetByName('Targets');
  if (!tsh) { ui.alert('Sheet named "Targets" not found.\nTabs here: ' + ss.getSheets().map(function (x) { return x.getName(); }).join(', ')); return; }
  clearCaches_();
  var today = todayStr_(), v = tsh.getDataRange().getValues(), hdr = v[0], nDates = 0, nText = 0, hit = 0;
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] instanceof Date) { nDates++; if (fmtDate_(v[i][0]) === today) hit = i + 1; }
    else if (v[i][0] !== '') nText++;
  }
  var lines = ['Today (script): ' + today, 'Header codes: ' + hdr.slice(1).filter(String).join(', '),
    'Rows with real dates: ' + nDates + (nText ? '   (TEXT dates ignored: ' + nText + ' - retype them as dates)' : ''),
    hit ? 'Row for today found: sheet row ' + hit : 'NO row for today in the Targets sheet', ''];
  var tg = targets_()[today] || {};
  shops_().forEach(function (s) {
    var sh = ss.getSheetByName(s.country), row = sh ? findRow_(sh, today, s.code) : 0;
    var u = row ? sh.getRange(row, C.TARGET).getValue() : 'no row';
    lines.push(s.code + ':  app target = ' + (tg[s.code] !== undefined ? tg[s.code] : 'MISSING') + '   |   sheet column U = ' + (u === '' ? 'blank' : u));
  });
  ui.alert('Targets check', lines.join('\n'), ui.ButtonSet.OK);
}

/** Daily targets from the Targets sheet: { 'yyyy-MM-dd': { TO: 4200, NS: ... } } (last ~80 days + future), cached 2 min. */
function targets_() {
  return cached_('targets', 120, function () {
    var sh = sheet_('Targets'), last = sh ? sh.getLastRow() : 0;
    if (last < 2) return {};
    var v = sh.getRange(1, 1, last, Math.max(2, sh.getLastColumn())).getValues(), hdr = v[0], out = {}, minDs = addDays_(todayStr_(), -80);
    for (var i = 1; i < v.length; i++) {
      if (!(v[i][0] instanceof Date)) continue;
      var ds = fmtDate_(v[i][0]);
      if (ds < minDs) continue;
      var o = {};
      for (var c = 1; c < hdr.length; c++) {
        var x = v[i][c];
        if (hdr[c] !== '' && x !== '' && x !== null && !isNaN(Number(x))) o[String(hdr[c]).trim()] = Number(x);
      }
      out[ds] = o;
    }
    return out;
  });
}

function nextMonth_(ym) { var y = +ym.slice(0, 4), m = +ym.slice(5) + 1; if (m > 12) { m = 1; y++; } return y + '-' + (m < 10 ? '0' : '') + m; }

function buildState_(code) {
  var shop = shopByCode_(code);
  if (!shop) throw new Error('Shop not found: ' + code);
  var cfg = config_(), today = todayStr_(), allowed = [];
  for (var i = 0; i <= cfg.backdateDays; i++) allowed.push(addDays_(today, -i));
  for (var a = allowed.length - 1; a >= 0; a--) ensureCached_(allowed[a], false);

  var firstDs = addDays_(today, -(cfg.historyDays - 1)), monthStart = firstDs.slice(0, 8) + '01';
  var sh = sheet_(shop.country), last = sh.getLastRow(), map = {}, rn = {}, hasRn = false;
  var perDay = shops_().filter(function (x) { return x.country === shop.country; }).length;
  if (last > 1) {
    var span = Math.round((dateObj_(today) - dateObj_(monthStart)) / 864e5) + 1;     // back to the 1st of the oldest month shown
    var from = Math.max(2, last - (perDay * (span + 3) + 20) + 1);
    sh.getRange(from, 1, last - from + 1, 32).getValues().forEach(function (r, idx) {
      if (r[2] === shop.code && r[0] instanceof Date) {
        var k = fmtDate_(r[0]);
        map[k] = r;
        if (allowed.indexOf(k) >= 0) { rn['rn_' + k + '_' + shop.code] = String(from + idx); hasRn = true; }
      }
    });
  }
  if (hasRn) CacheService.getScriptCache().putAll(rn, 21600);
  var tg = targets_(), nowMs = Date.now(), days = [];
  for (var d = 0; d < cfg.historyDays; d++) {
    var ds = addDays_(today, -d);
    days.push(dayObj_(ds, map[ds], cfg, nowMs, allowed.indexOf(ds) >= 0, tg[ds] && tg[ds][shop.code] !== undefined ? tg[ds][shop.code] : undefined));
  }
  var series = {};
  for (var ym = monthStart.slice(0, 7); ym <= today.slice(0, 7); ym = nextMonth_(ym)) {      // [sales, target] for every day of each month shown
    var len = new Date(+ym.slice(0, 4), +ym.slice(5), 0).getDate(), arr = [];
    for (var dd = 1; dd <= len; dd++) {
      var k2 = ym + '-' + (dd < 10 ? '0' : '') + dd, rr = map[k2];
      var sv = rr && rr[C.TOTAL - 1] !== '' && rr[C.TOTAL - 1] !== null ? num_(rr[C.TOTAL - 1]) : null;
      var tv = tg[k2] && tg[k2][shop.code] !== undefined ? tg[k2][shop.code] : null;
      arr.push([sv, tv]);
    }
    series[ym] = arr;
  }
  var raw = cfg.raw;
  return {
    series: series,
    shop: { code: shop.code, name: shop.name, country: shop.country, currency: raw[shop.country + '_CURRENCY'] || '',
            pos1Label: String(raw[shop.country + '_POS1']), pos2Label: String(raw[shop.country + '_POS2']),
            pos3Label: String(raw[shop.country + '_POS3'] || '').trim(), othersLabel: String(raw[shop.country + '_OTHERS'] || '').trim() || 'Others', dp: shop.country === 'UAE' ? 0 : 3 },
    serverNow: nowMs, today: today, editMinutes: cfg.editMinutes,
    dates: allowed.map(function (ds, i) { return { date: ds, label: labelDate_(ds), tag: i === 0 ? 'Today' : (i === 1 ? 'Yesterday' : i + ' days ago') }; }),
    days: days
  };
}

function dayObj_(ds, r, cfg, nowMs, inWindow, tgt) {
  var o = { date: ds, label: labelDate_(ds), posted: false, inWindow: inWindow, lockAt: null,
    total: null, pos1: null, pos2: null, pos3: null, others: null, qty: null, inv: null,
    cash: null, card: null, cashPct: null, cardPct: null, pos1Pct: null, pos2Pct: null, pos3Pct: null, othersPct: null,
    ipc: null, atv: null, asp: null, target: null, ach: null, submittedAt: null, updatedAt: null, updatedLabel: '' };
  if (!r) { if (tgt !== undefined) o.target = tgt; return o; }
  o.posted = !(r[C.TOTAL - 1] === '' || r[C.TOTAL - 1] === null);
  o.target = num_(r[C.TARGET - 1]);
  if (o.posted) {
    o.total = num_(r[C.TOTAL - 1]); o.pos1 = num_(r[C.POS1 - 1]) || 0; o.pos2 = num_(r[C.POS2 - 1]) || 0;
    o.pos3 = num_(r[C.POS3 - 1]) || 0; o.pos3Pct = num_(r[C.POS3P - 1]);
    o.others = num_(r[C.OTHERS - 1]) || 0; o.qty = num_(r[C.QTY - 1]); o.inv = num_(r[C.INV - 1]);
    o.cash = num_(r[C.CASH - 1]); o.card = num_(r[C.CARD - 1]);
    o.cashPct = num_(r[C.CASHP - 1]); o.cardPct = num_(r[C.CARDP - 1]);
    o.pos1Pct = num_(r[C.POS1P - 1]); o.pos2Pct = num_(r[C.POS2P - 1]); o.othersPct = num_(r[C.OTHP - 1]);
    o.ipc = num_(r[C.IPC - 1]); o.atv = num_(r[C.ATV - 1]); o.asp = num_(r[C.ASP - 1]); o.ach = num_(r[C.ACH - 1]);
  }
  var sub = r[C.SUBMITTED - 1], upd = r[C.UPDATED - 1];
  if (sub instanceof Date) { o.submittedAt = sub.getTime(); o.lockAt = o.submittedAt + cfg.editMinutes * 60000; }
  if (upd instanceof Date) { o.updatedAt = upd.getTime(); o.updatedLabel = Utilities.formatDate(upd, TZ, 'h:mm a'); }
  if (tgt !== undefined) { o.target = tgt; if (o.posted && o.total !== null) o.ach = tgt ? o.total / tgt : null; }
  return o;
}

/* ------------------------------------------------------------------ */
/*  Save  (returns only the changed day - much faster than a full state) */
/* ------------------------------------------------------------------ */
function parseNum_(v, label, required) {
  if (v === null || v === undefined || String(v).trim() === '') { if (required) throw new Error(label + ' is required'); return 0; }
  var n = Number(v);
  if (!isFinite(n) || n < 0) throw new Error(label + ' must be a number (0 or more)');
  return Math.round(n * 1000) / 1000;
}

function saveEntry(token, e) {
  var s = auth_(token);
  var cfg = config_(), shop = shopByCode_(s.code), today = todayStr_(), ds = String((e && e.date) || '');
  var okDate = false;
  for (var i = 0; i <= cfg.backdateDays; i++) if (addDays_(today, -i) === ds) okDate = true;
  if (!okDate) throw new Error('This date cannot be posted or edited.');

  var total = parseNum_(e.total, 'Total sales', true), pos1 = parseNum_(e.pos1, 'POS-1 sale', false),
      pos2 = parseNum_(e.pos2, 'POS-2 sale', false),
      pos3 = String(cfg.raw[shop.country + '_POS3'] || '').trim() ? parseNum_(e.pos3, 'POS-3 sale', false) : 0, others = parseNum_(e.others, 'Others', false),
      qty = parseNum_(e.qty, 'Total quantity', true), inv = parseNum_(e.inv, 'Total invoices', true);
  if (qty % 1 !== 0 || inv % 1 !== 0) throw new Error('Quantity and invoices must be whole numbers.');
  if (total > 0 && (qty < 1 || inv < 1)) throw new Error('Quantity and invoices must be at least 1 when there are sales.');

  ensureCached_(ds, false);                       // locks only on the rare first call of a day
  var sh = sheet_(shop.country), cache = CacheService.getScriptCache();
  var rk = 'rn_' + ds + '_' + shop.code, row = Number((MEMO_.primed && MEMO_.primed[rk]) || cache.get(rk) || 0), r = null;
  if (row) {                                      // remembered row: verify with the single read we need anyway
    r = sh.getRange(row, 1, 1, 32).getValues()[0];
    if (!(r[0] instanceof Date) || fmtDate_(r[0]) !== ds || r[2] !== shop.code) { row = 0; r = null; }
  }
  if (!row) {
    row = findRow_(sh, ds, shop.code);
    if (!row) throw new Error('Row not found. Please contact admin.');
    r = sh.getRange(row, 1, 1, 32).getValues()[0];
    cache.put(rk, String(row), 21600);
  }

  var now = new Date(), sub = r[C.SUBMITTED - 1];
  if (sub instanceof Date && now.getTime() > sub.getTime() + cfg.editMinutes * 60000) {
    throw new Error('Locked: the ' + cfg.editMinutes + '-minute edit window is over. Please contact admin.');
  }
  sh.getRange(row, C.TOTAL, 1, 6).setValues([[total, pos1, pos2, others, qty, inv]]);
  if (String(cfg.raw[shop.country + '_POS3'] || '').trim()) sh.getRange(row, C.POS3).setValue(pos3);
  sh.getRange(row, C.SUBMITTED, 1, 2).setValues([[sub instanceof Date ? sub : now, now]]);

  // same maths as the sheet formulas, so we don't have to wait for a re-read
  var tgm = targets_()[ds], tgt = tgm && tgm[shop.code] !== undefined ? tgm[shop.code] : num_(r[C.TARGET - 1]);
  var card = pos1 + pos2 + pos3 + others, cash = total - card, o = r.slice();
  o[C.TOTAL - 1] = total; o[C.POS1 - 1] = pos1; o[C.POS2 - 1] = pos2; o[C.POS3 - 1] = pos3; o[C.POS3P - 1] = card ? pos3 / card : 0; o[C.OTHERS - 1] = others; o[C.QTY - 1] = qty; o[C.INV - 1] = inv;
  o[C.CASH - 1] = cash; o[C.CARD - 1] = card;
  o[C.CASHP - 1] = total ? cash / total : 0; o[C.CARDP - 1] = total ? card / total : 0;
  o[C.POS1P - 1] = card ? pos1 / card : 0; o[C.POS2P - 1] = card ? pos2 / card : 0; o[C.OTHP - 1] = total ? others / total : 0;
  o[C.IPC - 1] = inv ? qty / inv : ''; o[C.ATV - 1] = inv ? total / inv : ''; o[C.ASP - 1] = qty ? total / qty : '';
  o[C.ACH - 1] = tgt ? total / tgt : '';
  o[C.SUBMITTED - 1] = sub instanceof Date ? sub : now; o[C.UPDATED - 1] = now;
  return { day: dayObj_(ds, o, cfg, now.getTime(), true, tgt === null ? undefined : tgt), serverNow: now.getTime() };
}
