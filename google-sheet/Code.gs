/**
 * Lottery Credit Book – Google Sheet backend
 * Paste this whole file into Extensions → Apps Script (Code.gs) of your Google Sheet.
 * Then run "setup" once, and deploy as a Web app (Execute as: Me, Who has access: Anyone).
 */
var APP_URL = 'https://raw.githubusercontent.com/MalinduPerera200/lottery-credit-app/main/update/index.html';

// sheet name -> [field, header, type]   type: id | text | num | bool
var TABLES = {
  sellers: { sheet: 'Sellers', cols: [
    ['id', 'ID', 'id'], ['name', 'Name', 'text'], ['phone', 'Phone', 'text'], ['area', 'Area', 'text'],
    ['comm', 'Commission', 'num'], ['opening', 'Opening balance', 'num'], ['active', 'Active', 'bool'],
    ['ord', 'Order', 'num'], ['created', 'Created', 'text']] },
  issues: { sheet: 'Tickets', cols: [
    ['id', 'ID', 'id'], ['date', 'Date', 'text'], ['sellerId', 'Seller ID', 'id'], ['sold', 'Sold', 'num'],
    ['comm', 'Commission', 'num'], ['price', 'Price', 'num'], ['issued', 'Issued (old)', 'num'], ['returned', 'Returned (old)', 'num']],
    extra: [['Seller', function (r, S) { return sName(r, S); }],
            ['Amount', function (r) { var s = r.sold != null ? r.sold : Math.max(0, (r.issued || 0) - (r.returned || 0)); return round2(s * ((r.price || 0) - (r.comm || 0))); }]] },
  payments: { sheet: 'Payments', cols: [
    ['id', 'ID', 'id'], ['date', 'Date', 'text'], ['sellerId', 'Seller ID', 'id'], ['cash', 'Cash', 'num'], ['win', 'Win tickets', 'num']],
    extra: [['Seller', function (r, S) { return sName(r, S); }], ['Total', function (r) { return round2((r.cash || 0) + (r.win || 0)); }]] },
  expenses: { sheet: 'Expenses', cols: [
    ['id', 'ID', 'id'], ['date', 'Date', 'text'], ['sellerId', 'Seller ID', 'id'], ['reason', 'Reason', 'text'], ['amount', 'Amount', 'num']],
    extra: [['Seller', function (r, S) { return sName(r, S); }]] }
};
var TYPES = ['sellers', 'issues', 'payments', 'expenses'];

function round2(n) { return Math.round((+n || 0) * 100) / 100; }
function sName(r, S) { var s = S[r.sellerId]; return s ? s.name : ''; }
function ss() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')); }

/* ---------------- setup ---------------- */
function setup() {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var P = PropertiesService.getScriptProperties();
  P.setProperty('SHEET_ID', book.getId());
  TYPES.forEach(function (t) { headerFor(t); });
  sheetNamed('Settings', ['Key', 'Value']);
  sheetNamed('_Deleted', ['Type', 'ID', 'Updated', 'Synced']);
  sheetNamed('Balances', ['Seller', 'Sold (all)', 'Due (incl. old credit)', 'Paid', 'Expenses', 'Balance']);
  var def = book.getSheetByName('Sheet1'); if (def && def.getLastRow() === 0 && book.getSheets().length > 1) book.deleteSheet(def);
  if (!P.getProperty('KEY')) P.setProperty('KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  UrlFetchApp.fetch(APP_URL, { muteHttpExceptions: true }); // asks permission to load the app screen
  Logger.log('SYNC KEY: ' + P.getProperty('KEY'));
  return 'Setup done. Your sync key: ' + P.getProperty('KEY');
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Lottery Credit Book').addItem('Show sync key', 'showKey').addToUi();
}
function showKey() {
  SpreadsheetApp.getUi().alert('Sync key: ' + PropertiesService.getScriptProperties().getProperty('KEY'));
}
function sheetNamed(name, headers) {
  var sh = ss().getSheetByName(name) || ss().insertSheet(name);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function headerFor(t) {
  var T = TABLES[t];
  var h = T.cols.map(function (c) { return c[1]; }).concat((T.extra || []).map(function (e) { return e[0]; })).concat(['Updated', 'Synced']);
  var sh = sheetNamed(T.sheet, h);
  // ids, dates and timestamps are kept as plain text so Sheets does not change them
  T.cols.forEach(function (c, i) { if (c[2] === 'id' || c[2] === 'text') sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
  sh.getRange(1, h.length - 1, sh.getMaxRows(), 2).setNumberFormat('@');
  return sh;
}

/* ---------------- web version ---------------- */
function doGet() {
  var c = CacheService.getScriptCache(), html = c.get('html');
  if (!html) {
    html = UrlFetchApp.fetch(APP_URL + '?t=' + Date.now()).getContentText();
    try { c.put('html', html, 600); } catch (e) {}
  }
  html = html.replace('<head>', '<head><script>window.GAS_MODE=true;</script>');
  return HtmlService.createHtmlOutput(html).setTitle('Lottery Credit Book')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------- sync API (phone uses POST, web uses google.script.run) ---------------- */
function doPost(e) {
  var out;
  try { out = api(JSON.parse(e.postData.contents)); } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function api(req) {
  var key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (!req || !key || req.key !== key) return { ok: false, error: 'Wrong sync key' };
  if (req.ping) return { ok: true, now: Date.now() };
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var now = Date.now(), push = req.push || {}, since = +req.since || 0;
    var data = {}, changed = {};
    TYPES.forEach(function (t) { data[t] = readTable(t); });
    var dels = readDeleted(), settings = readSettings();

    // 1. apply tombstones (deletions)
    (push.deleted || []).forEach(function (d) {
      if (!TABLES[d.t]) return;
      var cur = data[d.t][d.id];
      if (cur && (+cur.u || 0) > (+d.u || 0)) return; // newer edit wins
      if (cur) { delete data[d.t][d.id]; changed[d.t] = true; }
      var k = d.t + ':' + d.id, old = dels[k];
      if (!old || (+old.u || 0) < (+d.u || 0)) { dels[k] = { t: d.t, id: d.id, u: +d.u || now, s: now }; changed._del = true; }
    });
    // 2. apply records (newer "u" wins)
    TYPES.forEach(function (t) {
      (push[t] || []).forEach(function (r) {
        if (r == null || r.id == null) return;
        var cur = data[t][r.id], tomb = dels[t + ':' + r.id];
        if (cur && (+cur.u || 0) >= (+r.u || 0)) return;
        if (tomb && (+tomb.u || 0) >= (+r.u || 0)) return;
        var o = clean(t, r); o.u = +r.u || now; o.s = now;
        data[t][r.id] = o; changed[t] = true;
        if (tomb) { delete dels[t + ':' + r.id]; changed._del = true; }
      });
    });
    if (push.settings && (+push.settings.u || 0) > (+settings.u || 0)) {
      settings = { price: +push.settings.price || 40, bizName: push.settings.bizName || '', u: +push.settings.u, s: now };
      writeSettings(settings);
    }
    var S = data.sellers;
    TYPES.forEach(function (t) { if (changed[t] || (t !== 'sellers' && changed.sellers)) writeTable(t, data[t], S); });
    if (changed._del) writeDeleted(dels);
    if (changed.sellers || changed.issues || changed.payments || changed.expenses) writeBalances(data);

    // 3. send back everything that changed on the server after "since"
    var res = { ok: true, now: now, deleted: [] };
    TYPES.forEach(function (t) {
      res[t] = [];
      for (var id in data[t]) { var r = data[t][id]; if ((+r.s || 0) > since) res[t].push(r); }
    });
    for (var k in dels) if ((+dels[k].s || 0) > since) res.deleted.push(dels[k]);
    if ((+settings.s || 0) > since) res.settings = settings;
    return res;
  } finally { lock.releaseLock(); }
}

function clean(t, r) {
  var o = {};
  TABLES[t].cols.forEach(function (c) {
    var v = r[c[0]];
    if (v === undefined || v === null || v === '') return;
    if (c[2] === 'id' || c[2] === 'num') v = +v;
    if (c[2] === 'bool') v = !!v;
    if (c[2] === 'text') v = String(v);
    o[c[0]] = v;
  });
  return o;
}

function readTable(t) {
  var T = TABLES[t], sh = ss().getSheetByName(T.sheet) || headerFor(t);
  var out = {}, n = sh.getLastRow();
  if (n < 2) return out;
  var w = T.cols.length + (T.extra || []).length + 2;
  var vals = sh.getRange(2, 1, n - 1, w).getValues();
  vals.forEach(function (row) {
    if (row[0] === '' || row[0] === null) return;
    var r = {};
    T.cols.forEach(function (c, i) {
      var v = row[i];
      if (v === '' || v === null) return;
      if (c[2] === 'id' || c[2] === 'num') v = +v;
      else if (c[2] === 'bool') v = (v === true || String(v).toUpperCase() === 'TRUE');
      else if (v instanceof Date) v = Utilities.formatDate(v, 'Asia/Colombo', 'yyyy-MM-dd');
      else v = String(v);
      r[c[0]] = v;
    });
    r.u = +row[w - 2] || 0; r.s = +row[w - 1] || 0;
    out[r.id] = r;
  });
  return out;
}

function writeTable(t, map, S) {
  var T = TABLES[t], sh = ss().getSheetByName(T.sheet) || headerFor(t);
  var w = T.cols.length + (T.extra || []).length + 2;
  var list = Object.keys(map).map(function (k) { return map[k]; });
  list.sort(function (a, b) {
    if (t === 'sellers') return ((a.ord != null ? a.ord : 1e9) - (b.ord != null ? b.ord : 1e9)) || String(a.name).localeCompare(String(b.name));
    return String(a.date).localeCompare(String(b.date)) || sName(a, S).localeCompare(sName(b, S));
  });
  var rows = list.map(function (r) {
    var row = T.cols.map(function (c) { var v = r[c[0]]; if (v === undefined || v === null) return ''; return (c[2] === 'id' || c[2] === 'text') ? String(v) : v; });
    (T.extra || []).forEach(function (e) { row.push(e[1](r, S)); });
    row.push(String(r.u || ''), String(r.s || ''));
    return row;
  });
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, w).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, w).setValues(rows);
}

function readDeleted() {
  var sh = sheetNamed('_Deleted', ['Type', 'ID', 'Updated', 'Synced']), n = sh.getLastRow(), out = {};
  if (n < 2) return out;
  sh.getRange(2, 1, n - 1, 4).getValues().forEach(function (r) { if (r[0]) out[r[0] + ':' + (+r[1])] = { t: String(r[0]), id: +r[1], u: +r[2], s: +r[3] }; });
  return out;
}
function writeDeleted(dels) {
  var sh = sheetNamed('_Deleted', ['Type', 'ID', 'Updated', 'Synced']);
  sh.getRange(1, 2, sh.getMaxRows(), 3).setNumberFormat('@');
  var rows = Object.keys(dels).map(function (k) { var d = dels[k]; return [d.t, String(d.id), String(d.u), String(d.s)]; });
  var last = sh.getLastRow(); if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
}
function readSettings() {
  var sh = sheetNamed('Settings', ['Key', 'Value']), n = sh.getLastRow(), o = {};
  if (n >= 2) sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { if (r[0]) o[r[0]] = r[1]; });
  return { price: +o.price || 40, bizName: o.bizName ? String(o.bizName) : '', u: +o._updated || 0, s: +o._synced || 0 };
}
function writeSettings(st) {
  var sh = sheetNamed('Settings', ['Key', 'Value']);
  sh.getRange(2, 2, 4, 1).setNumberFormat('@');
  var last = sh.getLastRow(); if (last > 1) sh.getRange(2, 1, last - 1, 2).clearContent();
  sh.getRange(2, 1, 4, 2).setValues([['price', String(st.price)], ['bizName', st.bizName], ['_updated', String(st.u)], ['_synced', String(st.s)]]);
}
function writeBalances(data) {
  var sh = sheetNamed('Balances', ['Seller', 'Sold (all)', 'Due (incl. old credit)', 'Paid', 'Expenses', 'Balance']);
  var B = {};
  for (var id in data.sellers) B[id] = { s: data.sellers[id], sold: 0, due: +data.sellers[id].opening || 0, paid: 0, exp: 0 };
  for (var k in data.issues) { var i = data.issues[k], b = B[i.sellerId]; if (!b) continue; var n = i.sold != null ? i.sold : Math.max(0, (i.issued || 0) - (i.returned || 0)); b.sold += n; b.due += n * ((i.price || 0) - (i.comm || 0)); }
  for (var p in data.payments) { var x = data.payments[p], bb = B[x.sellerId]; if (bb) bb.paid += (x.cash || 0) + (x.win || 0); }
  for (var e in data.expenses) { var y = data.expenses[e], be = B[y.sellerId]; if (be) be.exp += y.amount || 0; }
  var rows = Object.keys(B).map(function (k) { return B[k]; })
    .sort(function (a, b) { return ((a.s.ord != null ? a.s.ord : 1e9) - (b.s.ord != null ? b.s.ord : 1e9)) || String(a.s.name).localeCompare(String(b.s.name)); })
    .map(function (b) { return [b.s.name, b.sold, round2(b.due), round2(b.paid), round2(b.exp), round2(b.due - b.paid - b.exp)]; });
  var last = sh.getLastRow(); if (last > 1) sh.getRange(2, 1, last - 1, 6).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);
  sh.getRange(2, 3, Math.max(rows.length, 1), 4).setNumberFormat('#,##0.00');
}
