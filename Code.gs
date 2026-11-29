/* Waqid sync. Paste into Apps Script of the Google Sheet. Deploy as Web app:
   Execute as: Me. Who has access: Anyone. Then run setup() once and set the key. */
var SNAP = '_snapshot', PREV = '_snapshot_prev', CHUNK = 40000;

function setup() { // run once: creates the key. Read it in Project settings > Script properties (never logged), paste it into the app once.
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SYNC_KEY')) p.setProperty('SYNC_KEY', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
}
function rotateKey() { // replaces the key; the old key stops working at once. Read the new one in Script properties
  PropertiesService.getScriptProperties().setProperty('SYNC_KEY', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out({ ok: true, app: 'waqid-sync' }); }

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: 'bad_request' }); }
  var props = PropertiesService.getScriptProperties();
  var ownerKey = props.getProperty('SYNC_KEY'), clientKey = props.getProperty('CLIENT_KEY'), role = '';
  if (typeof req.key === 'string' && req.key) { if (ownerKey && req.key === ownerKey) role = 'owner'; else if (clientKey && req.key === clientKey) role = 'client'; }
  if (!role) return out({ ok: false, error: 'unauthorized' });
  if (role === 'client') return clientAppend_(req); // the client key can only add rows; it never reaches the code below
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rev = readRev_(ss);
    if (req.action === 'ping') return out({ ok: true, rev: rev });
    if (req.action === 'pull') return out({ ok: true, rev: rev, db: readSnap_(ss, SNAP) });
    if (req.action === 'inbox_pull') return out(inboxPull_(ss, 200));
    if (req.action === 'inbox_ack') return out(inboxAck_(ss, req.items));
    if (req.action === 'push') {
      var db = req.db, merged = false;
      if (!db || !Array.isArray(db.clients) || !Array.isArray(db.contracts) || !Array.isArray(db.bills) || !Array.isArray(db.journal)) return out({ ok: false, error: 'bad_data' });
      if (+req.baseRev !== rev) { // the phone is behind. If the only newer versions came from the server-side import, merge them into the phone's data instead of refusing
        var m = mergeStale_(ss, +req.baseRev, rev, db);
        if (!m) return out({ ok: false, error: 'conflict', rev: rev });
        db = m; merged = true;
      }
      var feed = commit_(ss, db, rev + 1);
      return out({ ok: true, rev: rev + 1, feed: feed, merged: merged });
    }
    return out({ ok: false, error: 'unknown_action' });
  } finally { lock.releaseLock(); }
}


function commit_(ss, db, rev) { // writes the snapshot, the readable tabs and the finance workbook
  var cur = readSnap_(ss, SNAP);
  if (cur) writeSnap_(ss, PREV, cur, readRev_(ss)); // keep the previous version as a safety copy
  writeSnap_(ss, SNAP, db, rev);
  writeTable_(ss, 'عملاء', ['الاسم', 'الهاتف', 'الجهة', 'العنوان', 'تاريخ الاتفاق', 'تاريخ الانتهاء', 'ملاحظات', 'ملاحظة النظام'], db.clients, ['name', 'phone', 'entity', 'address', 'agreeDate', 'endDate', 'notes', 'clientDeleted']);
  writeTable_(ss, 'عقود', null, db.contracts, null);
  writeTable_(ss, 'مستخلصات', null, db.bills, null);
  writeTable_(ss, 'حركات', null, db.journal, null);
  writeTable_(ss, 'خدمات', ['الخدمة'], (db.services || []).map(function (s) { return { s: s }; }), ['s']);
  var feed = null;
  try { feed = feedWorkbook_(db); } catch (fx) { feed = { error: String(fx && fx.message || fx).slice(0, 200) }; } // a feed problem never blocks the sync
  return feed;
}

function sheet_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }
function readRev_(ss) { var s = ss.getSheetByName(SNAP); return s ? (+s.getRange(1, 1).getValue() || 0) : 0; }
function writeSnap_(ss, name, db, rev) {
  var s = sheet_(ss, name); s.clear();
  var txt = JSON.stringify(db), rows = [[rev]];
  for (var i = 0; i < txt.length; i += CHUNK) rows.push([txt.substr(i, CHUNK)]);
  s.getRange(1, 1, rows.length, 1).setValues(rows);
  if (name === SNAP) s.hideSheet();
}
function readSnap_(ss, name) {
  var s = ss.getSheetByName(name); if (!s) return null;
  var n = s.getLastRow(); if (n < 2) return null;
  var v = s.getRange(2, 1, n - 1, 1).getValues(), t = '';
  for (var i = 0; i < v.length; i++) t += v[i][0];
  try { return JSON.parse(t); } catch (x) { return null; }
}
function writeTable_(ss, name, headers, rows, keys) {
  if (!keys) { // use the union of fields of the records
    var set = {}; rows.forEach(function (r) { Object.keys(r).forEach(function (k) { if (k.charAt(0) !== '_') set[k] = 1; }); });
    keys = Object.keys(set); headers = keys;
  }
  if (!headers.length) { headers = ['(فارغ)']; keys = []; rows = []; }
  var s = sheet_(ss, name); s.clear();
  var data = [headers].concat(rows.map(function (r) { return keys.map(function (k) { var v = r[k]; return v === undefined || v === null ? '' : v; }); }));
  s.getRange(1, 1, data.length, headers.length).setValues(data);
  s.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0D1B2A').setFontColor('#C9A84C');
  s.setRightToLeft(true); s.setFrozenRows(1);
}


/* ---- Client inbox: a separate key that can only ADD rows. It cannot read, change or delete anything. ----
   Owner controls (run from the Apps Script editor, read the key in Project settings > Script properties):
   createClientKey()  makes the client key (does nothing if one exists)
   rotateClientKey()  replaces it; the old client key stops at once
   revokeClientKey()  deletes it; the client can no longer send. The owner key SYNC_KEY is never touched. */
function createClientKey() { var p = PropertiesService.getScriptProperties(); if (!p.getProperty('CLIENT_KEY')) rotateClientKey(); }
function rotateClientKey() { PropertiesService.getScriptProperties().setProperty('CLIENT_KEY', 'c' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '')); }
function revokeClientKey() { PropertiesService.getScriptProperties().deleteProperty('CLIENT_KEY'); }

var INBOX = {
  clients: { sheet: 'وارد_عملاء', head: ['الاسم', 'الهاتف', 'الجهة', 'العنوان', 'تاريخ الاتفاق', 'تاريخ الانتهاء', 'ملاحظات'], keys: ['name', 'phone', 'entity', 'address', 'agreeDate', 'endDate', 'notes'], num: [] },
  contracts: { sheet: 'وارد_عقود', head: ['اسم المشروع', 'العميل', 'نوع الخدمة', 'تاريخ العقد', 'الحالة', 'قيمة العقد', 'نسبة المحتجز', 'ملاحظات'], keys: ['name', 'client', 'service', 'date', 'status', 'value', 'retention', 'notes'], num: ['value', 'retention'] },
  bills: { sheet: 'وارد_مستخلصات', head: ['المشروع', 'البند', 'الرقم', 'التاريخ', 'مدة السداد', 'القيمة', 'ملاحظات'], keys: ['project', 'item', 'no', 'date', 'days', 'value', 'notes'], num: ['days', 'value'] },
  journal: { sheet: 'وارد_حركات', head: ['التاريخ', 'النوع', 'المشروع', 'البند', 'المبلغ', 'طريقة الدفع', 'رقم المستند', 'ملاحظات'], keys: ['date', 'type', 'project', 'item', 'amount', 'method', 'docNo', 'notes'], num: ['amount'] }
};
var LIMITS = { events: 50, perMinute: 20, rowsPerSheet: 20000, text: 500 };

function clientAppend_(req) {
  if (req.action !== 'append') return out({ ok: false, error: 'forbidden' });
  var ev = req.events;
  if (!Array.isArray(ev) || ev.length > LIMITS.events) return out({ ok: false, error: 'bad_data' });
  var cache = CacheService.getScriptCache(), n = +(cache.get('cl_rate') || 0);
  if (n >= LIMITS.perMinute) return out({ ok: false, error: 'rate' });
  cache.put('cl_rate', String(n + 1), 60);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), byKind = {}, accepted = 0, now = new Date();
    for (var i = 0; i < ev.length; i++) {
      var e = ev[i], k = e && INBOX[e.kind] ? e.kind : null;
      if (!k || (e.op !== 'upsert' && e.op !== 'delete') || !/^[A-Za-z0-9_-]{6,40}$/.test(String(e.evid)) || !/^[A-Za-z0-9_-]{4,40}$/.test(String(e.id))) continue;
      var cfg = INBOX[k], row = [now, e.evid, e.op === 'delete' ? 'حذف' : 'إضافة/تعديل', e.id], rec = e.rec && typeof e.rec === 'object' ? e.rec : {};
      for (var j = 0; j < cfg.keys.length; j++) row.push(e.op === 'delete' ? '' : cell_(rec[cfg.keys[j]], cfg.num.indexOf(cfg.keys[j]) >= 0));
      (byKind[k] = byKind[k] || []).push(row);
    }
    for (var kind in byKind) {
      var cf = INBOX[kind], s = inboxSheet_(ss, cf), last = s.getLastRow(), seen = {};
      if (last + byKind[kind].length > LIMITS.rowsPerSheet) return out({ ok: false, error: 'full' });
      if (last > 1) s.getRange(2, 2, last - 1, 1).getValues().forEach(function (v) { seen[v[0]] = 1; });
      var rows = byKind[kind].filter(function (r) { if (seen[r[1]]) return false; seen[r[1]] = 1; return true; });
      if (!rows.length) continue;
      var at = last + 1, w = rows[0].length;
      for (var c = 2; c <= w; c++) { // text columns get plain-text format, so nothing typed by the client can run as a formula
        var kn = c > 4 ? cf.keys[c - 5] : ''; if (cf.num.indexOf(kn) < 0) s.getRange(at, c, rows.length, 1).setNumberFormat('@');
      }
      s.getRange(at, 1, rows.length, 1).setValues(rows.map(function (r) { return [r[0]]; }));
      s.getRange(at, 2, rows.length, w - 1).setValues(rows.map(function (r) { return r.slice(1); }));
      accepted += rows.length;
    }
    return out({ ok: true, n: accepted });
  } finally { lock.releaseLock(); }
}
function cell_(v, isNum) {
  if (isNum) { var x = parseFloat(v); return isFinite(x) ? x : ''; }
  return v === undefined || v === null ? '' : String(v).slice(0, LIMITS.text);
}
function inboxSheet_(ss, cf) {
  var s = ss.getSheetByName(cf.sheet);
  if (!s) {
    s = ss.insertSheet(cf.sheet);
    var head = ['وقت الاستلام', 'رقم الحدث', 'العملية', 'معرف السجل'].concat(cf.head);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0D1B2A').setFontColor('#C9A84C');
    s.setRightToLeft(true); s.setFrozenRows(1);
  }
  return s;
}


/* ---- Import (owner only): the app reads the events nobody has imported yet, merges them, then confirms. ----
   Rows stay in the inbox tabs as a log. The last column gets the import time once the app has confirmed. */
var MARK = 'تم الاستيراد';
function markCol_(cf) { return 5 + cf.keys.length; }
function inboxPull_(ss, limit) {
  var events = [], more = false;
  for (var kind in INBOX) {
    var cf = INBOX[kind], s = ss.getSheetByName(cf.sheet); if (!s) continue;
    var last = s.getLastRow(), mc = markCol_(cf); if (last < 2) continue;
    if (s.getRange(1, mc).getValue() !== MARK) s.getRange(1, mc).setValue(MARK).setFontWeight('bold').setBackground('#0D1B2A').setFontColor('#C9A84C');
    var marks = s.getRange(2, mc, last - 1, 1).getValues(), first = -1;
    for (var i = 0; i < marks.length; i++) if (marks[i][0] === '') { first = i; break; }
    if (first < 0) continue;
    var rows = s.getRange(2 + first, 1, last - 1 - first, mc - 1).getValues();
    for (var r = 0; r < rows.length; r++) {
      if (marks[first + r][0] !== '') continue;
      if (events.length >= limit) { more = true; break; }
      var row = rows[r], rec = {};
      if (row[2] !== 'حذف') for (var j = 0; j < cf.keys.length; j++) { var v = row[4 + j]; rec[cf.keys[j]] = (v instanceof Date) ? Utilities.formatDate(v, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd') : v; }
      events.push({ kind: kind, evid: String(row[1]), op: row[2] === 'حذف' ? 'delete' : 'upsert', id: String(row[3]), rec: rec });
    }
  }
  return { ok: true, events: events, more: more };
}
function inboxAck_(ss, items) {
  if (!Array.isArray(items) || items.length > 500) return { ok: false, error: 'bad_data' };
  var by = {}, n = 0; items.forEach(function (it) { if (it && INBOX[it.kind] && typeof it.evid === 'string') (by[it.kind] = by[it.kind] || {})[it.evid] = 1; });
  for (var kind in by) {
    var cf = INBOX[kind], s = ss.getSheetByName(cf.sheet); if (!s) continue;
    var last = s.getLastRow(), mc = markCol_(cf); if (last < 2) continue;
    var ids = s.getRange(2, 2, last - 1, 1).getValues(), marks = s.getRange(2, mc, last - 1, 1).getValues(), now = new Date();
    for (var i = 0; i < ids.length; i++) if (by[kind][String(ids[i][0])] && marks[i][0] === '') { s.getRange(2 + i, mc).setValue(now); n++; }
  }
  return { ok: true, n: n };
}


/* ---- Optional: keep the owner's finance workbook (Google Sheets copy) in step with the app. ----
   Set the Script property WORKBOOK_ID to the workbook's id to turn it on; delete the property to turn it off.
   After each owner push, the yellow input columns are rewritten from the app data (values only).
   Formulas, lists, styles and the dashboard are never touched. The app is the source of truth: anything typed
   by hand into those yellow columns is replaced at the next push. */
var FEED = {
  'العملاء': { cap: 100, data: 'clients', f: [['B', 'name', 's'], ['C', 'phone', 's'], ['D', 'entity', 's'], ['E', 'address', 's'], ['F', 'agreeDate', 'd'], ['G', 'endDate', 'd'], ['H', 'notes', 's']] },
  'العقود': { cap: 100, data: 'contracts', f: [['B', 'name', 's'], ['C', 'client', 's'], ['D', 'service', 's'], ['E', 'date', 'd'], ['F', 'status', 's'], ['G', 'value', 'n'], ['H', 'retention', 'p'], ['U', 'notes', 's']] },
  'المستخلصات': { cap: 300, data: 'bills', f: [['B', 'project', 's'], ['C', 'item', 's'], ['D', 'no', 's'], ['E', 'date', 'd'], ['F', 'days', 'n'], ['G', 'value', 'n'], ['H', 'notes', 's']] },
  'الحركات': { cap: 1000, data: 'journal', f: [['B', 'date', 'd'], ['C', 'type', 's'], ['D', 'project', 's'], ['E', 'item', 's'], ['F', 'amount', 'n'], ['G', 'method', 's'], ['H', 'docNo', 's'], ['I', 'notes', 's']] }
};
function feedVal_(v, kind, tz) {
  if (v === undefined || v === null || v === '') return '';
  if (kind === 'n') { var n = Number(v); return isNaN(n) ? '' : n; }
  if (kind === 'p') { var q = Number(v); return isNaN(q) ? '' : q / 100; }
  if (kind === 'd') { return /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? Utilities.parseDate(String(v), tz, 'yyyy-MM-dd') : String(v); }
  return String(v);
}
function feedWorkbook_(db) {
  var id = PropertiesService.getScriptProperties().getProperty('WORKBOOK_ID');
  if (!id) return { skipped: true };
  var wb = SpreadsheetApp.openById(id), tz = wb.getSpreadsheetTimeZone(), rep = {};
  Object.keys(FEED).forEach(function (name) {
    var spec = FEED[name], sh = wb.getSheetByName(name); if (!sh) throw new Error('sheet missing: ' + name);
    var rows = db[spec.data] || []; if (rows.length > spec.cap) throw new Error(name + ': ' + rows.length + ' rows exceed ' + spec.cap);
    spec.f.forEach(function (c) {
      var rng = sh.getRange(c[0] + '7:' + c[0] + (6 + spec.cap));
      rng.clearDataValidations(); // the converted workbook's dependent dropdowns (OFFSET named lists) do not work in Google Sheets and would refuse valid values; the app is the only writer here
      rng.clearContent();
      if (!rows.length) return;
      var vals = rows.map(function (r) { return [feedVal_(r[c[1]], c[2], tz)]; });
      var part = sh.getRange(c[0] + '7:' + c[0] + (6 + rows.length));
      part.setValues(vals);
    });
    rep[name] = rows.length;
  });
  var ls = wb.getSheetByName('القوائم');
  if (ls && Array.isArray(db.services)) { var sv = []; for (var k = 0; k < 12; k++) sv.push([db.services[k] || '']); ls.getRange('B5:B16').setValues(sv); rep['services'] = Math.min(12, db.services.length); }
  SpreadsheetApp.flush();
  return { ok: true, rows: rep };
}

/* ---- Server-side import: no phone, no app, nothing to press. ----
   A 5-minute timer reads the client's new rows, merges them into the owner data with the same rules as the app
   (inbox core below), writes the sheet tabs and the finance workbook, confirms the rows, and emails Omar counts only.
   Client deletes are only marked and wait for Omar's approval in the app. Run installNotify() once to start the timer. */
var SRVLOG = '_srvlog', KINDS = ['clients', 'contracts', 'bills', 'journal'];
function installNotify() {
  ScriptApp.getProjectTriggers().forEach(function (t) { var h = t.getHandlerFunction(); if (h === 'notifyNewEntries' || h === 'serverImport') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('serverImport').timeBased().everyMinutes(5).create();
}
function recMap_(db) {
  var m = {}; KINDS.forEach(function (k) { (db[k] || []).forEach(function (r) { if (r && r._id) m[k + ':' + r._id] = JSON.stringify(r); }); }); return m;
}
function srvRevs_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('SRVREVS') || '[]'); } catch (x) { return []; } }
function serverImport() {
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), tot = { added: 0, updated: 0, flagged: 0, review: 0, pending: 0 };
    for (var round = 0; round < 5; round++) {
      var rev = readRev_(ss), db = readSnap_(ss, SNAP); if (!db) return { skipped: 'no_snapshot' };
      var j = inboxPull_(ss, 200); if (!j.events.length) break;
      var before = recMap_(db), logHead = db.log && db.log[0] ? JSON.stringify(db.log[0]) : '';
      var r = WaqidInbox.apply(db, j.events);
      Object.keys(tot).forEach(function (k) { tot[k] += r[k]; });
      if (r.added + r.updated + r.flagged + r.review) {
        var after = recMap_(db), rows = [];
        KINDS.forEach(function (k) { (db[k] || []).forEach(function (x) { var key = k + ':' + x._id; if (x._id && after[key] !== before[key]) rows.push([rev + 1, k, after[key]]); }); });
        for (var q = 0; q < Math.min(50, (db.log || []).length); q++) { if (JSON.stringify(db.log[q]) === logHead) break; rows.push([rev + 1, 'log', JSON.stringify(db.log[q])]); }
        commit_(ss, db, rev + 1);
        var s = sheet_(ss, SRVLOG), keep = s.getLastRow() ? s.getRange(1, 1, s.getLastRow(), 3).getValues() : [];
        keep = keep.concat(rows).slice(-400); s.clear(); s.getRange(1, 1, keep.length, 3).setValues(keep); s.hideSheet();
        var p = PropertiesService.getScriptProperties(), rv = srvRevs_(); rv.push(rev + 1); p.setProperty('SRVREVS', JSON.stringify(rv.slice(-60)));
      }
      if (r.ackable.length) inboxAck_(ss, r.ackable);
      if (!j.more || !r.ackable.length) break;
    }
    var n = tot.added + tot.updated + tot.flagged + tot.review;
    if (n) {
      var lines = ['تم استيراد إدخالات العميل تلقائياً إلى بياناتك وإلى شيت النظام المالي. لا تحتاج لفعل شيء.', 'إضافة: ' + tot.added, 'تعديل: ' + tot.updated];
      if (tot.flagged) lines.push('طلبات حذف من العميل بانتظار موافقتك في التطبيق: ' + tot.flagged);
      if (tot.review) lines.push('بحاجة لمراجعتك في التطبيق: ' + tot.review);
      try { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'واقد: تم استيراد ' + n + ' إدخال من العميل', lines.join('\n') + '\n\nhttps://accounting-capsule.github.io/waqid-app/'); } catch (mx) {}
    }
    return tot;
  } finally { lock.releaseLock(); }
}
function mergeStale_(ss, baseRev, rev, db) {
  if (!(baseRev >= 0) || baseRev >= rev) return null;
  var revs = srvRevs_(); for (var v = baseRev + 1; v <= rev; v++) if (revs.indexOf(v) < 0) return null; // someone else wrote in between: a real conflict
  var s = ss.getSheetByName(SRVLOG), cur = readSnap_(ss, SNAP); if (!s || !cur || !s.getLastRow()) return null;
  var rows = s.getRange(1, 1, s.getLastRow(), 3).getValues(), logAdd = [];
  db.trash = db.trash || []; db.log = db.log || []; db.services = db.services || []; db.inboxApplied = db.inboxApplied || []; db.inboxReview = db.inboxReview || [];
  rows.forEach(function (row) {
    if (+row[0] <= baseRev) return;
    var rec; try { rec = JSON.parse(row[2]); } catch (x) { return; }
    if (row[1] === 'log') { logAdd.push(rec); return; }
    var arr = db[row[1]]; if (!Array.isArray(arr) || !rec || !rec._id) return;
    if (db.trash.some(function (t) { return t.kind === row[1] && t.rec && t.rec._id === rec._id; })) return; // the owner already deleted it on the phone
    for (var i = 0; i < arr.length; i++) if (arr[i]._id === rec._id) { arr[i] = rec; return; }
    arr.push(rec);
  });
  db.log = logAdd.concat(db.log).slice(0, 300);
  var seen = {}; db.inboxApplied.forEach(function (e) { seen[e] = 1; }); (cur.inboxApplied || []).forEach(function (e) { if (!seen[e]) db.inboxApplied.push(e); });
  var rs = {}; db.inboxReview.forEach(function (e) { rs[e.evid] = 1; }); (cur.inboxReview || []).forEach(function (e) { if (!rs[e.evid]) db.inboxReview.push(e); });
  (cur.services || []).forEach(function (x) { if (db.services.indexOf(x) < 0 && db.services.length < 12) db.services.push(x); });
  return db;
}

/* ---- Inbox core (a copy of inbox.js from the app; the same merge rules run here and on the phone) ---- */
/* Waqid inbox import: merges the client's events (from the office sheet inbox tabs) into the app data.
   Adds new records, updates edited ones, and only MARKS client deletes ("محذوف من العميل"). Nothing is removed until the owner approves. */
(function (root) {
  const ORDER = ['clients', 'contracts', 'bills', 'journal'];
  const FIELDS = { clients: ['name', 'phone', 'entity', 'address', 'agreeDate', 'endDate', 'notes'], contracts: ['name', 'client', 'service', 'date', 'status', 'value', 'retention', 'notes'], bills: ['project', 'item', 'no', 'date', 'days', 'value', 'notes'], journal: ['date', 'type', 'project', 'item', 'amount', 'method', 'docNo', 'notes'] };
  const NUM = { clients: [], contracts: ['value', 'retention'], bills: ['days', 'value'], journal: ['amount'] };
  const LABEL = { clients: 'عميل', contracts: 'عقد / مشروع', bills: 'مستخلص / دفعة', journal: 'حركة' };
  const TITLE = { clients: x => x.name, contracts: x => x.name, bills: x => `${x.item || ''} ${x.no ? '#' + x.no : ''}`.trim() + ' · ' + (x.project || ''), journal: x => `${x.item || ''} · ${x.date || ''}` };
  const FLAG = 'محذوف من العميل';
  const ID = /^[A-Za-z0-9_-]{4,40}$/, EV = /^[A-Za-z0-9_-]{6,40}$/;
  function clean(kind, rec) {
    const o = {}; rec = rec && typeof rec === 'object' ? rec : {};
    FIELDS[kind].forEach(k => {
      let v = rec[k]; if (v === undefined || v === null) v = '';
      if (NUM[kind].includes(k)) { const n = parseFloat(v); v = isFinite(n) ? n : (k === 'retention' ? 0 : (k === 'days' ? 30 : '')); } else v = String(v).slice(0, 500);
      o[k] = v;
    });
    return o;
  }
  function apply(db, events, now) {
    now = now || new Date().toISOString();
    ORDER.forEach(k => { db[k] = db[k] || []; }); db.trash = db.trash || []; db.log = db.log || []; db.services = db.services || [];
    db.inboxApplied = db.inboxApplied || []; db.inboxReview = db.inboxReview || [];
    const done = new Set(db.inboxApplied);
    const res = { added: 0, updated: 0, flagged: 0, review: 0, already: 0, superseded: 0, pending: 0, ackable: [] };
    const log = (what, kind, rec) => { db.log.unshift({ t: now, what, kind: LABEL[kind], name: TITLE[kind](rec) }); db.log = db.log.slice(0, 300); };
    const good = (events || []).filter(e => e && ORDER.includes(e.kind) && (e.op === 'upsert' || e.op === 'delete') && EV.test(String(e.evid)) && ID.test(String(e.id)));
    good.sort((a, b) => ORDER.indexOf(a.kind) - ORDER.indexOf(b.kind)); // clients first, so contracts and bills find their parent
    const finish = e => { db.inboxApplied.push(e.evid); done.add(e.evid); res.ackable.push({ kind: e.kind, evid: e.evid }); };
    const toReview = (e, reason, rec) => { db.inboxReview.push({ t: now, kind: e.kind, id: e.id, evid: e.evid, reason, rec }); res.review++; finish(e); };
    const last = {}; good.forEach((e, n) => { last[e.kind + ':' + e.id] = n; }); // several events for one record: only the newest counts, older ones are history
    good.forEach((e, n) => {
      if (done.has(e.evid)) { res.already++; res.ackable.push({ kind: e.kind, evid: e.evid }); return; }
      if (last[e.kind + ':' + e.id] !== n) { res.superseded++; finish(e); return; }
      const arr = db[e.kind], i = arr.findIndex(r => r._id === e.id);
      if (e.op === 'delete') {
        if (i >= 0 && !arr[i].clientDeleted) { arr[i].clientDeleted = FLAG; res.flagged++; log('طلب حذف من العميل', e.kind, arr[i]); }
        finish(e); return;
      }
      const rec = clean(e.kind, e.rec);
      if (i < 0 && db.trash.some(t => t.kind === e.kind && t.rec && t.rec._id === e.id)) return toReview(e, 'سبق حذفه من المكتب', rec);
      if (e.kind === 'contracts' && !db.clients.some(c => c.name === rec.client)) { res.pending++; return; }
      if (e.kind === 'bills' && !db.contracts.some(c => c.name === rec.project)) { res.pending++; return; }
      if (e.kind === 'journal' && rec.type !== 'مصروف عمومي' && !db.contracts.some(c => c.name === rec.project)) { res.pending++; return; }
      if (i < 0 && e.kind === 'clients' && db.clients.some(c => c.name === rec.name)) return toReview(e, 'عميل بنفس الاسم موجود بالفعل', rec);
      if (i < 0 && e.kind === 'contracts' && db.contracts.some(c => c.name === rec.name)) return toReview(e, 'مشروع بنفس الاسم موجود بالفعل', rec);
      if (i < 0 && e.kind === 'clients' && !rec.name) return toReview(e, 'بدون اسم', rec);
      if (e.kind === 'contracts' && rec.service && !db.services.includes(rec.service) && db.services.length < 12) db.services.push(rec.service);
      if (i >= 0) {
        const old = arr[i];
        if (e.kind === 'clients' && old.name !== rec.name) db.contracts.forEach(c => { if (c.client === old.name) c.client = rec.name; });
        if (e.kind === 'contracts' && old.name !== rec.name) { db.bills.forEach(b => { if (b.project === old.name) b.project = rec.name; }); db.journal.forEach(j => { if (j.project === old.name) j.project = rec.name; }); }
        const same = FIELDS[e.kind].every(k => old[k] === rec[k]) && !old.clientDeleted;
        Object.assign(old, rec); delete old.clientDeleted;
        if (!same) { res.updated++; log('تعديل من العميل', e.kind, old); }
      } else { arr.push(Object.assign({ _id: e.id }, rec)); res.added++; log('إضافة من العميل', e.kind, rec); }
      finish(e);
    });
    db.inboxApplied = db.inboxApplied.slice(-3000);
    return res;
  }
  const flagged = db => ORDER.reduce((a, k) => a.concat((db[k] || []).map((x, i) => ({ kind: k, i, x })).filter(r => r.x.clientDeleted)), []);
  if (typeof module !== 'undefined') module.exports = { apply, flagged, FLAG, LABEL, TITLE }; else root.WaqidInbox = { apply, flagged, FLAG, LABEL, TITLE };
})(this);

function selfTest() { // pure in-memory check of the import core; writes nothing
  var db = { clients: [], contracts: [], bills: [], journal: [], services: [] };
  var r = WaqidInbox.apply(db, [{ kind: 'clients', evid: 'selftest1', op: 'upsert', id: 'selftest1', rec: { name: 'x' } }]);
  if (r.added !== 1 || db.clients.length !== 1) throw new Error('selfTest failed');
  return 'ok';
}
