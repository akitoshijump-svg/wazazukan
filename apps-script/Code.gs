/**
 * Nawatobi Wazazukan - record store (Google Apps Script)
 * Paste all of this into the spreadsheet's Extensions > Apps Script,
 * then deploy as a web app (Execute as: Me, Who has access: Anyone).
 * Kids' records go to the hidden "_players" tab, settings to "_config".
 * This file uses only ASCII letters on purpose, so copying cannot break it.
 */
var P_SHEET = '_players', C_SHEET = '_config', LOG_SHEET = '\u308f\u3056\u8a18\u9332';
var P_HEAD = ['id', 'name', 'key', 'salt', 'hash', 'data', 'updated'];
var LOG_HEAD = ['\u3067\u304d\u305f\u65e5', '\u306a\u307e\u3048', '\u6280', '\u3051\u3044\u3068\u3046', '\u30ec\u30d9\u30eb', '\u3067\u304d\u305f\u3053\u3068', '\u30dd\u30a4\u30f3\u30c8', '\u3042\u3044\u307c\u3046\u306e\u6bb5\u968e', '\u9001\u3063\u305f\u65e5\u6642'];
var TOKEN_SEC = 21600;

function doGet() { return out_({ok: true, app: 'wazazukan'}); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    return out_(handle_(q));
  } catch (err) {
    return out_({ok: false, reason: 'error', msg: String(err && err.message || err)});
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function sheet_(name, head, hide) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); if (head) s.appendRow(head); if (hide) s.hideSheet(); }
  return s;
}

function str_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }
function key_(n) { return str_(n, 40).replace(/\s+/g, ' ').normalize('NFKC').toLowerCase(); }
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function hash_(salt, pin) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8)); }
function salt_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function pinOk_(pin, re) { return typeof pin === 'string' && re.test(pin); }

// ----
function cfg_() {
  var s = sheet_(C_SHEET, ['key', 'value'], true), v = s.getDataRange().getValues(), o = {};
  for (var i = 1; i < v.length; i++) { try { o[v[i][0]] = JSON.parse(v[i][1]); } catch (x) {} }
  return o;
}
function setCfg_(k, val) {
  var s = sheet_(C_SHEET, ['key', 'value'], true), v = s.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === k) { s.getRange(i + 1, 2).setValue(JSON.stringify(val)); return; }
  s.appendRow([k, JSON.stringify(val)]);
}

// ----
function rows_() {
  var s = sheet_(P_SHEET, P_HEAD, true), v = s.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) if (v[i][0]) out.push({row: i + 1, id: String(v[i][0]), name: String(v[i][1]), key: String(v[i][2]), salt: String(v[i][3] || ''), hash: String(v[i][4] || ''), data: v[i][5]});
  return out;
}
function find_(list, f) { for (var i = 0; i < list.length; i++) if (f(list[i])) return list[i]; return null; }
function pub_(r) {
  var d = {}; try { d = JSON.parse(r.data || '{}'); } catch (x) {}
  return {id: r.id, name: r.name, buddy: d.buddy || '', rec: d.rec || {}, sent: d.sent || {}, best: d.best || 0, carry: d.carry || 0, hasPin: !!r.hash};
}
function writeRow_(r) {
  var s = sheet_(P_SHEET, P_HEAD, true);
  s.getRange(r.row, 1, 1, 7).setValues([[r.id, r.name, r.key, r.salt, r.hash, r.data, new Date()]]);
}
function addRow_(name, salt, hash) {
  var s = sheet_(P_SHEET, P_HEAD, true), id = 'p' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  s.appendRow([id, name, key_(name), salt || '', hash || '', JSON.stringify({rec: {}, sent: {}}), new Date()]);
  return find_(rows_(), function (x) { return x.id === id; });
}
function cleanData_(d) {
  d = d || {};
  var rec = {}, r = d.rec || {};
  Object.keys(r).slice(0, 600).forEach(function (tid) {
    if (!/^[a-z0-9_-]{1,40}$/i.test(tid)) return;
    var m = r[tid] || {}, o = {};
    ['1', '2', '3', '4', '5'].forEach(function (k) { if (typeof m[k] === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(m[k])) o[k] = m[k]; });
    if (typeof m.name === 'string') o.name = str_(m.name, 60);
    if (typeof m.lv === 'number') o.lv = m.lv;
    rec[tid] = o;
  });
  var sent = {}; Object.keys(d.sent || {}).slice(0, 3000).forEach(function (k) { if (/^[a-z0-9_|-]{1,50}$/i.test(k)) sent[k] = 1; });
  return JSON.stringify({buddy: str_(d.buddy, 12), rec: rec, sent: sent, best: Math.max(0, Math.min(77, d.best | 0)), carry: Math.max(0, d.carry | 0)});
}

// ----
function newTok_(o) { var t = Utilities.getUuid().replace(/-/g, ''); CacheService.getScriptCache().put('tok_' + t, JSON.stringify(o), TOKEN_SEC); return t; }
function tok_(t) { if (typeof t !== 'string' || !/^[a-f0-9]{32}$/.test(t)) return null; var v = CacheService.getScriptCache().get('tok_' + t); return v ? JSON.parse(v) : null; }
function canEdit_(t, id) { var o = tok_(t); return !!o && (o.kind === 't' || (o.kind === 'p' && o.id === id)); }
function isT_(t) { var o = tok_(t); return !!o && o.kind === 't'; }

// ----
function locked_(k) { return !!CacheService.getScriptCache().get('lock_' + k); }
function miss_(k) {
  var c = CacheService.getScriptCache(), n = (Number(c.get('miss_' + k)) || 0) + 1;
  if (n >= 5) { c.put('lock_' + k, '1', 30); c.remove('miss_' + k); return true; }
  c.put('miss_' + k, String(n), 600); return false;
}

function appendLog_(rows) {
  if (!rows || !rows.length) return;
  var s = sheet_(LOG_SHEET, LOG_HEAD, false), clean = rows.slice(0, 200).map(function (r) {
    return (r || []).slice(0, 9).map(function (v) { return typeof v === 'number' ? v : str_(v, 80).replace(/^[=+\-@]/, "'$&"); });
  });
  s.getRange(s.getLastRow() + 1, 1, clean.length, 9).setValues(clean.map(function (r) { while (r.length < 9) r.push(''); return r; }));
}

function handle_(q) {
  var op = q.op, c, list, r;
  if (op === 'init') { c = cfg_(); return {ok: true, custom: c.custom || [], regLock: !!c.regLock, hasTeacher: !!c.teacher}; }
  if (op === 'me') { var o = tok_(q.token); if (!o || o.kind !== 'p') return {ok: false, reason: 'token'}; r = find_(rows_(), function (x) { return x.id === o.id; }); return r ? {ok: true, player: pub_(r)} : {ok: false, reason: 'token'}; }
  if (op === 'login' || op === 'register') {
    var name = str_(q.name, 20).replace(/\s+/g, ' '), k = key_(name);
    if (!name) return {ok: false, reason: 'name'};
    if (!pinOk_(q.pin, /^\d{4}$/)) return {ok: false, reason: 'pin'};
    if (locked_(k)) return {ok: false, reason: 'locked'};
    list = rows_(); r = find_(list, function (x) { return x.key === k; }); c = cfg_();
    if (op === 'login') {
      if (!r) return {ok: false, reason: 'notfound', regLock: !!c.regLock};
      if (!r.hash) return {ok: false, reason: 'setpin', name: r.name};
      if (hash_(r.salt, q.pin) !== r.hash) return {ok: false, reason: miss_(k) ? 'locked' : 'wrong'};
    } else {
      if (r && r.hash) return {ok: false, reason: 'exists'};
      var salt = salt_(), h = hash_(salt, q.pin);
      if (r) { r.salt = salt; r.hash = h; writeRow_(r); }
      else { if (c.regLock) return {ok: false, reason: 'closed'}; r = addRow_(name, salt, h); }
    }
    return {ok: true, token: newTok_({kind: 'p', id: r.id}), player: pub_(r)};
  }
  if (op === 'save') {
    if (!canEdit_(q.token, q.id)) return {ok: false, reason: 'token'};
    list = rows_(); r = find_(list, function (x) { return x.id === q.id; });
    if (!r) return {ok: false, reason: 'gone'};
    if (q.name != null) {
      var nn = str_(q.name, 20).replace(/\s+/g, ' '), nk = key_(nn);
      if (!nn) return {ok: false, reason: 'name'};
      if (find_(list, function (x) { return x.key === nk && x.id !== r.id; })) return {ok: false, reason: 'taken'};
      r.name = nn; r.key = nk;
    }
    if (q.data) r.data = cleanData_(q.data);
    writeRow_(r); appendLog_(q.log);
    return {ok: true};
  }
  if (op === 'setpin') {
    if (!canEdit_(q.token, q.id) || !pinOk_(q.pin, /^\d{4}$/)) return {ok: false, reason: 'token'};
    r = find_(rows_(), function (x) { return x.id === q.id; }); if (!r) return {ok: false, reason: 'gone'};
    r.salt = salt_(); r.hash = hash_(r.salt, q.pin); writeRow_(r); return {ok: true};
  }
  if (op === 't_init' || op === 't_login') {
    if (!pinOk_(q.tpin, /^\d{4,8}$/)) return {ok: false, reason: 'pin'};
    if (locked_('__t')) return {ok: false, reason: 'locked'};
    c = cfg_();
    if (op === 't_init') { if (c.teacher) return {ok: false, reason: 'exists'}; var ts = salt_(); setCfg_('teacher', {s: ts, h: hash_(ts, q.tpin)}); c = cfg_(); }
    else if (!c.teacher || hash_(c.teacher.s, q.tpin) !== c.teacher.h) return {ok: false, reason: miss_('__t') ? 'locked' : 'wrong'};
    return {ok: true, token: newTok_({kind: 't'}), players: rows_().map(pub_), custom: c.custom || [], regLock: !!c.regLock};
  }
  if (op.indexOf('t_') === 0 && !isT_(q.token)) return {ok: false, reason: 'token'};
  if (op === 't_reset' || op === 't_delete') {
    r = find_(rows_(), function (x) { return x.id === q.id; }); if (!r) return {ok: true};
    if (op === 't_reset') { r.salt = ''; r.hash = ''; writeRow_(r); }
    else sheet_(P_SHEET, P_HEAD, true).deleteRow(r.row);
    return {ok: true};
  }
  if (op === 't_add') {
    var an = str_(q.name, 20).replace(/\s+/g, ' '); if (!an) return {ok: false, reason: 'name'};
    if (find_(rows_(), function (x) { return x.key === key_(an); })) return {ok: false, reason: 'taken'};
    return {ok: true, player: pub_(addRow_(an, '', ''))};
  }
  if (op === 't_meta') {
    var cust = (Array.isArray(q.custom) ? q.custom : []).slice(0, 300).map(function (t) {
      return {id: str_(t.id, 40).replace(/[^a-z0-9_-]/gi, ''), n: str_(t.n, 40), g: [1, 2, 3, 4, 5, 9].indexOf(t.g) >= 0 ? t.g : 9, l: Math.max(0, Math.min(8, Number(t.l) || 0)), memo: str_(t.memo, 60)};
    }).filter(function (t) { return t.id && t.n; });
    setCfg_('custom', cust); setCfg_('regLock', !!q.regLock); return {ok: true};
  }
  if (op === 't_import') {
    var ps = Array.isArray(q.players) ? q.players.slice(0, 500) : [], old = rows_(), s = sheet_(P_SHEET, P_HEAD, true);
    if (s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1);
    ps.forEach(function (p) {
      var nm = str_(p.name, 20); if (!nm) return;
      var prev = find_(old, function (x) { return x.id === p.id; });
      var id = /^[a-z0-9_-]{1,40}$/i.test(p.id || '') ? p.id : 'p' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
      s.appendRow([id, nm, key_(nm), prev ? prev.salt : '', prev ? prev.hash : '', cleanData_(p), new Date()]);
    });
    return {ok: true};
  }
  return {ok: false, reason: 'op'};
}
