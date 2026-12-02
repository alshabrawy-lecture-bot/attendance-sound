var INVITE = 'CHANGE-THIS-TO-A-LONG-SECRET-OF-YOUR-OWN';
var CODE_TTL_MS = 95 * 1000;
var TOKEN_TTL_MS = 12 * 3600 * 1000;
var REMEMBER_TTL_MS = 3650 * 24 * 3600 * 1000;
var HEADERS = ['Time (Cairo)', 'Session', 'Lecture', 'Doctor', 'Name', 'University ID', 'Faculty', 'Year', 'Device', 'Result'];

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
var PRE_OK_ = false;
function doGet(e) { return out_({ ok: true, service: 'attendance-sound-api', v: 45 }); }
function doPost(e) {
  try {
    var r = JSON.parse(e.postData.contents), a = r.args || [];
    if (r.fn === 'status') return out_(statusFast_(a[0], a[1]));
    if (r.fn === 'micLog') return out_(micLog_(a[0]));
    if (r.fn === 'submit') {
      // v27: validate the sound code at the moment the request arrives (before queueing for the lock), so a code that rotates while the request waits does not reject a student who sent a valid one.
      try { var s0 = get_('S_' + clean_(a[0], 20)), c0 = String(a[6]).toLowerCase(), n0 = Date.now(); PRE_OK_ = !!(s0 && s0.active && s0.sound && (s0.codes || []).some(function (c) { return c.c === c0 && n0 - c.t < CODE_TTL_MS; })); } catch (e0) { PRE_OK_ = false; }
    }
    if (r.fn === 'submit') return out_(submitLF_(a));
    var lock = LockService.getScriptLock(); lock.waitLock(45000);
    try {
      switch (r.fn) {
        case 'signup': return out_(signup(a[0], a[1], a[2], a[3], a[4]));
        case 'login': return out_(login(a[0], a[1], a[2]));
        case 'logout': return out_(logout(a[0]));
        case 'deleteAccount': return out_(deleteAccount(a[0], a[1]));
        case 'startSession': return out_(startSession(a[0], a[1], a[2]));
        case 'stopSession': return out_(stopSession(a[0], a[1]));
        case 'setSound': return out_(setSound(a[0], a[1], a[2]));
        case 'code': return out_(code(a[0], a[1]));
        case 'status': return out_(status(a[0], a[1]));
        case 'mySessions': return out_(mySessions(a[0]));
        case 'exportRows': return out_(exportRows(a[0], a[1]));
        case 'exportCsv': return out_(exportCsv(a[0], a[1]));
        case 'sessionInfo': return out_(sessionInfo(a[0]));
        case 'submit': return out_(submit(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8]));
        case 'deleteSessionRows': return out_(deleteSessionRows(a[0], a[1]));
        case 'resetLock': return out_(resetLock(a[0], a[1]));
        case 'issueCode': return out_(issueCode(a[0], a[1]));
        case 'listCodes': return out_(listCodes(a[0]));
        case 'micStats': return out_(micStats(a[0]));
        case 'googleLogin': return out_(googleLogin(a[0], a[1], a[2]));
        case 'tokenRemote': return out_(tokenRemote(a[0], a[1], a[2]));
        case 'forgotPassword': return out_(forgotPassword(a[0]));
        case 'resetPassword': return out_(resetPassword(a[0], a[1], a[2]));
        case 'resetRemote': return out_(resetRemote(a[0], a[1], a[2]));
        case 'micReset': return out_(micReset(a[0]));
        case 'revokeCode': return out_(revokeCode(a[0], a[1]));
        case 'wipeOnce': return out_(wipeOnce(a[0]));
        case 'signupRouted': return out_(signupRouted(a[0], a[1], a[2], a[3], a[4]));
        case 'loginRouted': return out_(loginRouted(a[0], a[1], a[2]));
        case 'signupRemote': return out_(signupRemote(a[0], a[1], a[2], a[3], a[4]));
        case 'loginRemote': return out_(loginRemote(a[0], a[1], a[2]));
        case 'countUsers': return out_(countUsers(a[0]));
        case 'setConfig': return out_(setConfig(a[0], a[1], a[2]));
        case 'purgeTemp': return out_(purgeTemp(a[0], a[1]));
        case 'setOwnServer': return out_(setOwnServer(a[0], a[1]));
        case 'getOwnServer': return out_(getOwnServer(a[0]));
        case 'clearOwnServer': return out_(clearOwnServer(a[0]));
      }
    } finally { lock.releaseLock(); }
    return out_({ ok: false, msg: 'unknown' });
  } catch (err) { return out_({ ok: false, msg: 'server error' }); }
}

function props_() { return PropertiesService.getScriptProperties(); }
function get_(k) { var v = props_().getProperty(k); return v ? JSON.parse(v) : null; }
function set_(k, v) { props_().setProperty(k, JSON.stringify(v)); }
function clean_(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 80); }
function now_() { return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm:ss'); }

function sheet_() {
  var p = props_(), id = p.getProperty('SHEET_ID'), ss;
  if (id) { ss = SpreadsheetApp.openById(id); }
  else {
    ss = SpreadsheetApp.create('Attendance - sound code');
    ss.getSheets()[0].setName('Attendance').appendRow(HEADERS);
    p.setProperty('SHEET_ID', ss.getId());
  }
  var shx = ss.getSheetByName('Attendance');
  if (!p.getProperty('FMT28')) { try { shx.getRange('A:J').setNumberFormat('@'); p.setProperty('FMT28', '1'); } catch (e) {} }
  return shx;
}
function log_(s, name, sid, fac, yr, dev, result, reason) {
  var c = CacheService.getScriptCache(), q = JSON.parse(c.get('PQ') || '{"t":0,"r":[]}');
  if (!q.r.length) q.t = Date.now();
  q.r.push([now_(), s.id, s.lecture, s.doctorName, name, String(sid), fac, yr, dev.slice(0, 6), result]);
  if (q.r.length >= 10 || Date.now() - q.t >= 20000) { writeRows_(q.r); c.remove('PQ'); }
  else c.put('PQ', JSON.stringify(q), 21600);
}
function writeRows_(rows) {
  if (!rows.length) return;
  rows = rows.map(function (x) { return x.slice(0, HEADERS.length); });
  var sh = sheet_();
  var r = sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length);
  r.setNumberFormat('@'); r.setValues(rows);
}
function flush_() {
  var c = CacheService.getScriptCache(), raw = c.get('PQ');
  if (!raw) return;
  var q = JSON.parse(raw);
  writeRows_(q.r); c.remove('PQ');
}
function sweep_() {
  var p = props_(), all = p.getProperties(), keep = {}, cut = Date.now() - 3 * 24 * 3600 * 1000, old = {}, n = 0;
  Object.keys(all).forEach(function (k) {
    var m = /^S_([0-9a-f]{10})$/.exec(k);
    if (m) { try { var s = JSON.parse(all[k]); if (!s.active && (s.started || 0) < cut) old[m[1]] = 1; } catch (e) {} }
  });
  Object.keys(all).forEach(function (k) {
    var m = /^(?:ID|DV|P|FP|CR)_([0-9a-f]{10})_/.exec(k);
    if (m && old[m[1]]) { n++; } else keep[k] = all[k];
  });
  if (n > 0) p.setProperties(keep, true);
  return n;
}

function hash_(salt, pw) {
  var h = salt + '|' + pw;
  for (var i = 0; i < 600; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt));
  }
  return h;
}
function tooMany_(key) {
  var c = CacheService.getScriptCache(), n = Number(c.get(key) || 0);
  return n >= 8;
}
function fail_(key) {
  var c = CacheService.getScriptCache(), n = Number(c.get(key) || 0);
  c.put(key, String(n + 1), 600);
}
function signup(invite, username, name, password, remember) {
  if (tooMany_('sg')) return { ok: false, msg: 'محاولات كتير. جرب بعد شوية' };
  invite = clean_(invite, 40);
  var rec0 = invite ? get_('IC_' + invite) : null;
  if (!rec0 || rec0.used || rec0.revoked) { fail_('sg'); return { ok: false, msg: 'كود الدعوة غلط أو اتستخدم قبل كده' }; }
  username = clean_(username, 64).toLowerCase();
  name = clean_(name, 60);
  if (!/^[a-z0-9_.@+-]{3,64}$/.test(username)) return { ok: false, msg: 'اسم المستخدم 3 حروف على الأقل: حروف إنجليزي وأرقام و @ و . و _ و - و +' };
  if (!name) return { ok: false, msg: 'اكتب اسمك' };
  if (String(password || '').length < 8) return { ok: false, msg: 'كلمة السر لازم 8 حروف على الأقل' };
  {
    var rec = get_('IC_' + invite);
    if (!rec || rec.used || rec.revoked) { fail_('sg'); return { ok: false, msg: 'كود الدعوة غلط أو اتستخدم قبل كده' }; }
    if (get_('U_' + username)) return { ok: false, msg: 'اسم المستخدم ده مستخدم' };
    var salt = Utilities.getUuid();
    set_('U_' + username, { name: name, salt: salt, hash: hash_(salt, password) });
    rec.used = now_(); rec.usedBy = username; set_('IC_' + invite, rec);
  }
  return makeToken_(username, name, remember);
}
function ownerOk_(key) {
  if (tooMany_('ow')) return false;
  if (String(key) !== INVITE) { fail_('ow'); return false; }
  return true;
}
function issueCode(key, label) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  var c = 'dr-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  set_('IC_' + c, { label: clean_(label, 40), created: now_(), used: null, revoked: false });
  return { ok: true, code: c };
}
function listCodes(key) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  var all = props_().getProperties(), out = [];
  Object.keys(all).forEach(function (k) { if (k.indexOf('IC_') === 0) { var r = JSON.parse(all[k]); out.push({ code: k.slice(3), label: r.label, created: r.created, used: r.used, usedBy: r.usedBy || '', revoked: !!r.revoked }); } });
  out.sort(function (a, b) { return a.created < b.created ? 1 : -1; });
  return { ok: true, codes: out };
}
function revokeCode(key, code) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  var r = get_('IC_' + clean_(code, 40)); if (!r) return { ok: false, msg: 'الكود مش موجود' };
  r.revoked = true; set_('IC_' + clean_(code, 40), r); return { ok: true };
}
function makeToken_(username, name, remember) {
  var t = Utilities.getUuid() + Utilities.getUuid();
  set_('T_' + t, { u: username, exp: Date.now() + (remember ? REMEMBER_TTL_MS : TOKEN_TTL_MS) });
  return { ok: true, token: t, name: name, username: username };
}
function login(username, password, remember) {
  username = clean_(username, 64).toLowerCase();
  var key = 'lg_' + username;
  if (tooMany_(key)) return { ok: false, msg: 'محاولات كتير. جرب بعد 10 دقايق' };
  var u = get_('U_' + username);
  if (!u || hash_(u.salt, String(password || '')) !== u.hash) { fail_(key); return { ok: false, msg: 'اسم المستخدم أو كلمة السر غلط' }; }
  return makeToken_(username, u.name, remember);
}
function logout(token) {
  if (token) props_().deleteProperty('T_' + token);
  return { ok: true };
}
function deleteAccount(token, password) {
  var d = auth_(token); if (!d) return BAD;
  var u = get_('U_' + d.username);
  if (!u || hash_(u.salt, String(password || '')) !== u.hash) return { ok: false, msg: 'كلمة السر غلط' };
  props_().deleteProperty('U_' + d.username); props_().deleteProperty('T_' + token); props_().deleteProperty('OS_' + d.username);
  return { ok: true };
}
function auth_(token) {
  var t = get_('T_' + token);
  if (!t || t.exp < Date.now()) return null;
  var u = get_('U_' + t.u);
  return u ? { username: t.u, name: u.name } : null;
}
var BAD = { ok: false, msg: 'سجل دخول تاني', auth: false };

function startSession(token, lecture, withSound) {
  var d = auth_(token); if (!d) return BAD;
  flush_();
  try { sweep_(); } catch (e) {}
  var list = get_('L_' + d.username) || [];
  list.forEach(function (sid) { var s = get_('S_' + sid); if (s && s.active) { s.active = false; s.stopped = Date.now(); try { s.count = presentRows_(sid).length; } catch (e) {} set_('S_' + sid, s); } });
  var s = { id: Utilities.getUuid().replace(/-/g, '').slice(0, 10), doctor: d.username, doctorName: d.name,
    lecture: clean_(lecture, 80) || 'Lecture', started: Date.now(), active: true, sound: false, codes: [], count: 0 };
  // v37: one round trip start. When the page asks for it (withSound), the session opens with sound on and returns the first code, so playback starts right away.
  var firstCode = null;
  if (withSound) { s.sound = true; firstCode = ''; for (var ci = 0; ci < 6; ci++) firstCode += Math.floor(Math.random() * 16).toString(16); s.codes = [{ c: firstCode, t: Date.now() }]; }
  set_('S_' + s.id, s);
  list.push(s.id); set_('L_' + d.username, list.slice(-30));
  return firstCode ? { ok: true, session: s.id, code: firstCode, sound: true } : { ok: true, session: s.id };
}
function own_(token, sid) {
  var d = auth_(token); if (!d) return { err: BAD };
  var s = get_('S_' + sid);
  if (!s || s.doctor !== d.username) return { err: { ok: false, msg: 'الجلسة مش موجودة' } };
  return { s: s, d: d };
}
// v36: notes for the doctor (shown under the attendance list and at the bottom of the Excel). Computed on demand from this session's logged cheating rows; the raw sheet rows are never deleted.
// Rule A: if the TARGET ID (the typed ID) is PRESENT from a device that is not itself a cheating device, the attempt is dropped from the notes. Rule B: otherwise it is kept.
// A target who registers himself later makes his rows disappear; the result is final once the lecture closes. Works the same for a lecture that is never closed.
function ar_(t) { return String(t).replace(/\(typed name, ID unknown\)/, '(الاسم اللي كتبه، رقمه مش معروف)').replace(/\(name unknown\)/g, '(الاسم مش معروف)').replace(/\(ID /g, '(الرقم ').replace(/^ID /, 'الرقم '); }
// v39: clean note sentence, no reason. Attacker = registered name/ID when known. Target = registered name if known, else the name the attacker typed.
function noteLine_(time, atkRaw, typedName, tid, regName) {
  var a = String(atkRaw), an = '', ai = '', mm;
  if ((mm = /^(.*) \(ID (\d+)\)$/.exec(a))) { an = mm[1]; ai = mm[2]; }
  else if ((mm = /^ID (\d+) \(name unknown\)$/.exec(a))) { ai = mm[1]; }
  var left = (an || ai) ? 'حاول الطالب ' + (an || '(الاسم غير معروف)') + '، الرقم الجامعي ' + (ai || '(غير معروف)') : 'حاول طالب غير معروف (لم يسجّل قبل كده)';
  var tn = regName || typedName || '(الاسم غير معروف)';
  return time + ' | ' + left + '، تسجيل الطالب ' + tn + '، الرقم الجامعي ' + tid;
}
function notesFrom_(srows, sid) {
  var present = {}, susp = {}, cheat = [];
  srows.forEach(function (r) {
    if (r[1] !== sid) return; var st = String(r[9]), id = String(r[5]).replace(/^'/, ''), d = parseDev_(r[8]).d;
    if (st.indexOf('PRESENT') === 0) { if (!present[id]) present[id] = { d: d, n: String(r[4]) }; }
    else if (st.indexOf('REJECTED: ID bound to another device') === 0 || st.indexOf('REJECTED: device bound to another ID') === 0 || st.indexOf('REJECTED: same computer') === 0) {
      cheat.push(r); if (st.indexOf('REJECTED: ID bound to another device') !== 0) susp[d.slice(0, 12)] = 1;
    }
  });
  var out = [], seen = {};
  cheat.forEach(function (r) {
    var st = String(r[9]), t = String(r[5]).replace(/^'/, ''), pr = present[t];
    if (pr && !susp[pr.d.slice(0, 12)]) return; // rule A
    var m = /attacker: (.*?) \| target: /.exec(st), atk = m ? m[1] : (String(r[4]) + ' (typed name, ID unknown)');
    var text = noteLine_(String(r[0]).slice(11, 16), atk, String(r[4]), t, pr ? pr.n : '');
    if (seen[text]) return; seen[text] = 1; out.push(text);
  });
  return out;
}
function notes_(sid) { try { flush_(); var sh = sheet_(), n = sh.getLastRow(); if (n < 2) return []; return notesFrom_(sh.getRange(2, 1, n - 1, 10).getDisplayValues(), sid); } catch (e) { return []; } }
function stopSession(token, sid) {
  var o = own_(token, sid); if (o.err) return o.err;
  flush_();
  o.s.active = false; o.s.sound = false; o.s.stopped = Date.now(); try { o.s.count = presentRows_(sid).length; } catch (e) {} set_('S_' + sid, o.s);
  return { ok: true };
}
function setSound(token, sid, on) {
  var o = own_(token, sid); if (o.err) return o.err;
  if (!o.s.active) return { ok: false, msg: 'الجلسة موقوفة' };
  o.s.sound = !!on; if (!on) o.s.codes = []; set_('S_' + sid, o.s);
  return { ok: true, sound: o.s.sound };
}
function code(token, sid) {
  var o = own_(token, sid); if (o.err) return o.err;
  var s = o.s; if (!s.active) return { ok: false, msg: 'الجلسة موقوفة' };
  if (!s.sound) return { ok: false, msg: 'الصوت متوقف' };
  var now = Date.now(), c = '';
  for (var i = 0; i < 6; i++) c += Math.floor(Math.random() * 16).toString(16);
  s.codes = [{ c: c, t: now }].concat((s.codes || []).slice(0, 1)); set_('S_' + sid, s); // v27 (user approved): the latest code and the one before it are valid; older ones are rejected
  return { ok: true, code: c };
}
function presentRows_(sid) {
  flush_();
  var sh = sheet_(), n = sh.getLastRow(); if (n < 2) return [];
  var rows = sh.getRange(2, 1, n - 1, HEADERS.length).getDisplayValues();
  return rows.filter(function (r) { return r[1] === sid && String(r[9]).indexOf('PRESENT') === 0; });
}
function statusFast_(token, sid) {
  // v27: no global lock and no sheet write: read the pending buffer and the sheet, merge, de-duplicate.
  var o = own_(token, sid); if (o.err) return o.err;
  var c = CacheService.getScriptCache(), raw = c.get('PQ'), pend = [];
  try { pend = raw ? (JSON.parse(raw).r || []) : []; } catch (e) { pend = []; }
  var sh = sheet_(), n = sh.getLastRow(), srows = n < 2 ? [] : sh.getRange(2, 1, n - 1, HEADERS.length).getDisplayValues();
  var seen = {}, rows = [];
  srows.concat(pend.map(function (x) { return x.map(String); })).forEach(function (r) {
    if (r[1] !== sid || String(r[9]).indexOf('PRESENT') !== 0) return;
    var k = String(r[5]).replace(/^'/, ''); if (seen[k]) return; seen[k] = 1;
    rows.push({ time: r[0], name: r[4], id: k, faculty: r[6], year: r[7] });
  });
  var nts = []; try { nts = notesFrom_(srows, sid); } catch (e) {}
  return { ok: true, active: o.s.active, sound: !!o.s.sound, lecture: o.s.lecture, started: o.s.started, count: rows.length, rows: rows, notes: nts };
}
function status(token, sid) {
  var o = own_(token, sid); if (o.err) return o.err;
  var rows = presentRows_(sid).map(function (r) { return { time: r[0], name: r[4], id: r[5].replace(/^'/, ''), faculty: r[6], year: r[7] }; });
  return { ok: true, active: o.s.active, sound: !!o.s.sound, lecture: o.s.lecture, started: o.s.started, count: rows.length, rows: rows, notes: notes_(sid) };
}
function mySessions(token) {
  var d = auth_(token); if (!d) return BAD;
  var list = (get_('L_' + d.username) || []).slice().reverse().map(function (sid) {
    var s = get_('S_' + sid); if (s && s.active) { try { s.count = presentRows_(sid).length; } catch (e) {} } return s && { id: sid, lecture: s.lecture, started: s.started, active: s.active, count: s.count };
  }).filter(Boolean);
  return { ok: true, sessions: list };
}
function csvCell_(v) { v = String(v == null ? '' : v); if (/^[=+\-@]/.test(v)) v = "'" + v; return '"' + v.replace(/"/g, '""') + '"'; }
function exportRows(token, sid) {
  var o = own_(token, sid); if (o.err) return o.err;
  var rows = presentRows_(sid).map(function (r) { return { time: r[0].replace(/^'/, ''), name: r[4], id: r[5].replace(/^'/, ''), faculty: r[6], year: r[7] }; });
  return { ok: true, lecture: o.s.lecture, started: o.s.started, doctor: o.s.doctorName, rows: rows, notes: notes_(sid) };
}
function exportCsv(token, sid) {
  var o = own_(token, sid); if (o.err) return o.err;
  var lines = [['Time', 'Lecture', 'Name', 'University ID', 'Faculty', 'Year'].map(csvCell_).join(',')];
  presentRows_(sid).forEach(function (r) { lines.push([r[0], r[2], r[4], r[5].replace(/^'/, ''), r[6], r[7]].map(csvCell_).join(',')); });
  return { ok: true, csv: lines.join('\r\n'), filename: 'attendance-' + o.s.lecture.replace(/[^\w\u0600-\u06FF-]+/g, '_') + '-' + sid + '.csv' };
}
function sessionInfo(sid) {
  var s = get_('S_' + clean_(sid, 20));
  if (!s) return { ok: false, msg: 'الرابط ده مش شغال' };
  return { ok: true, lecture: s.lecture, doctor: s.doctorName, active: s.active };
}

// ---- v28: lock-free submit. The sheet is an ordered log (appendRow is atomic). Each registration is appended as PENDING, then checked
// against EARLIER rows of the same session only (same ID / same device / same private-mode computer). Earliest row wins, deterministically.
function rowAppend_(row) { sheet_().appendRow(row.map(String)); }
function logRow_(s, name, id, fac, yr, dev, result) { rowAppend_([now_(), s.id, s.lecture, s.doctorName, name, String(id), fac, yr, dev.slice(0, 12) + '|', result]); }
function parseDev_(cell) { var i = String(cell).indexOf('|'); return i < 0 ? { d: String(cell), f: '' } : { d: String(cell).slice(0, i), f: String(cell).slice(i + 1) }; }
function who_(sid, id) { // v34: name of the PRESENT registrant of this ID in this session (used only to annotate cheating rows)
  try { var sh = sheet_(), n = sh.getLastRow(), from = Math.max(2, n - 2999), v = sh.getRange(from, 1, n - from + 1, 10).getDisplayValues();
    for (var i = 0; i < v.length; i++) { if (v[i][1] === sid && String(v[i][5]).replace(/^'/, '') === String(id) && String(v[i][9]).indexOf('PRESENT') === 0) return String(v[i][4]); } } catch (e) {}
  return '';
}
function nm_(name, id) { return name ? name + ' (ID ' + id + ')' : 'ID ' + id + ' (name unknown)'; }
function atk_(sid, dev, name, p) { var bd = p.getProperty('DV_' + sid + '_' + dev); return bd ? nm_(who_(sid, bd), bd) : (name ? name + ' (typed name, ID unknown)' : 'unknown'); }
function submitLF_(a) {
  var sid = clean_(a[0], 20), name = clean_(a[1], 60), id = clean_(a[2], 20).replace(/\D/g, ''), faculty = clean_(a[3], 60), year = clean_(a[4], 20), dev = clean_(a[5], 80), codeIn = a[6], fp = clean_(a[7], 40);
  var s = get_('S_' + sid);
  if (!s) return { ok: false, msg: 'الجلسة مش موجودة' };
  if (!s.active) return { ok: false, msg: 'المحاضرة اتقفلت' };
  if (!name || !id || !faculty || !year || dev.length < 8) return { ok: false, msg: 'كمّل كل البيانات' };
  if (!s.sound) { return { ok: false, msg: 'الصوت اتوقف. التسجيل مقفول دلوقتي' }; }
  var now = Date.now(), cin = String(codeIn).toLowerCase();
  var valid = (s.codes || []).some(function (c) { return c.c === cin && now - c.t < CODE_TTL_MS; });
  if (!valid) { return { ok: false, msg: 'الكود غلط أو انتهى. اسمع الصوت تاني' }; }
  var MSG_ID = 'الرقم الجامعي ده متسجل من موبايل تاني في المحاضرة دي. التسجيل بيتم من موبايل الطالب نفسه.';
  var MSG_DEV = 'تسجيل حضور زميلك ليس مساعدة له، بل غش وخيانة للأمانة. سجّل حضورك أنت فقط.';
  var MSG_PRIV = 'التسجيل من الوضع الخفي غير مسموح. افتح الموقع من المتصفح العادي وسجّل حضورك بنفسك.';
  var p = props_(), boundDev = p.getProperty('ID_' + sid + '_' + id), boundId = p.getProperty('DV_' + sid + '_' + dev);
  if (boundDev && boundDev !== dev) { logRow_(s, name, id, faculty, year, dev, 'REJECTED: ID bound to another device | attacker: ' + atk_(sid, dev, name, p) + ' | target: ' + nm_(who_(sid, id), id)); return { ok: false, msg: MSG_ID }; }
  if (boundId && boundId !== id) { logRow_(s, name, id, faculty, year, dev, 'REJECTED: device bound to another ID | attacker: ' + nm_(who_(sid, boundId), boundId) + ' | target: ' + nm_(who_(sid, id), id)); return { ok: false, msg: MSG_DEV }; }
  var priv = fp && fp.charAt(0) === 'p', fk = fp ? fp.slice(1, 17) : '';
  if (p.getProperty('P_' + sid + '_' + id)) return { ok: true, msg: 'اتسجل قبل كده ✅' };
  // v29: store the FULL device string (not truncated) so the sheet comparison matches the property checks exactly.
  var nonce = Utilities.getUuid().slice(0, 8), mark = 'PENDING|' + nonce;
  rowAppend_([now_(), sid, s.lecture, s.doctorName, name, String(id), faculty, year, dev + '|' + (priv ? 'p' : '') + fk, mark]);
  var sh = sheet_(), decision = null, miss = 0;
  for (var tries = 0; tries < 14 && !decision; tries++) {
    var n = sh.getLastRow(), from = Math.max(2, n - 2999), vals = sh.getRange(from, 1, n - from + 1, 10).getDisplayValues(), mine = -1, wait = false;
    for (var i = 0; i < vals.length; i++) { if (vals[i][9] === mark) { mine = i; break; } }
    if (mine < 0) { if (miss < 5) { miss++; Utilities.sleep(1200); continue; } break; } // v30: read-back can lag the append under load; retry ~6s, then fail closed (the block below resolves our mark)
    for (var j = 0; j < mine && !decision; j++) {
      var r = vals[j]; if (r[1] !== sid) continue;
      var st = String(r[9]), pend = st.indexOf('PENDING') === 0, pres = st.indexOf('PRESENT') === 0;
      if (!pend && !pres) continue;
      var rid = String(r[5]).replace(/^'/, ''), rd = parseDev_(r[8]), rpriv = rd.f.charAt(0) === 'p', rfk = rpriv ? rd.f.slice(1) : rd.f;
      var sameId = rid === id, sameDev = rd.d === dev;
      var conflict = null;
      if (sameId && sameDev) conflict = 'dup';
      else if (sameId) conflict = 'id';
      else if (sameDev) conflict = 'dev';
      else if (priv && rpriv && fk && rfk === fk) conflict = 'priv';
      if (!conflict) continue;
      if (pend) { var stale = false; try { stale = Date.now() - Utilities.parseDate(String(r[0]), 'Africa/Cairo', 'yyyy-MM-dd HH:mm:ss').getTime() > 120000; } catch (pe) {} if (stale) { try { var stc = sh.getRange(from + j, 1, 1, 10); if (stc.getCell(1, 10).getDisplayValue() === st) stc.clearContent(); } catch (se) {} continue; } wait = true; continue; } // v30: a PENDING older than 120s is stuck (its writer already failed); resolve it so it cannot block anyone
      if (conflict === 'dup') decision = { ok: true, msg: 'اتسجل قبل كده ✅', res: 'CLEAR' };
      else if (conflict === 'id') decision = { ok: false, msg: MSG_ID, res: 'REJECTED: ID bound to another device | attacker: ' + atk_(sid, dev, name, p) + ' | target: ' + nm_(String(r[4]), rid) };
      else if (conflict === 'dev') decision = { ok: false, msg: MSG_DEV, res: 'REJECTED: device bound to another ID | attacker: ' + nm_(String(r[4]), rid) + ' | target: ' + nm_(who_(sid, id), id) };
      else decision = { ok: false, msg: MSG_PRIV, res: 'REJECTED: same computer (private mode), another ID | attacker: ' + nm_(String(r[4]), rid) + ' | target: ' + nm_(who_(sid, id), id) };
    }
    if (!decision && !wait) decision = { ok: true, msg: 'تم تسجيل حضورك ✅', res: 'PRESENT' };
    if (!decision) Utilities.sleep(800);
    else if (mine >= 0) {
      var rowNo = from + mine, cell = sh.getRange(rowNo, 10);
      if (cell.getDisplayValue() !== mark) { rowNo = -1; var v2 = sh.getRange(from, 10, n - from + 1, 1).getDisplayValues(); for (var k = 0; k < v2.length; k++) { if (v2[k][0] === mark) { rowNo = from + k; break; } } cell = rowNo > 0 ? sh.getRange(rowNo, 10) : null; }
      if (cell && decision.res === 'CLEAR') sh.getRange(cell.getRow(), 1, 1, 10).clearContent(); else if (cell && decision.res) cell.setValue(decision.res);
    }
  }
  if (!decision) { // earlier conflicting row never settled, or (v30) our own row never appeared: fail closed and resolve our mark so a retry is never blocked
    try {
      var n3 = sh.getLastRow(), from3 = Math.max(2, n3 - 2999), v3 = sh.getRange(from3, 10, n3 - from3 + 1, 1).getDisplayValues();
      for (var q = 0; q < v3.length; q++) { if (v3[q][0] === mark) { sh.getRange(from3 + q, 1, 1, 10).clearContent(); break; } }
    } catch (e3) {}
    return { ok: false, msg: 'server error' };
  }
  if (decision.res === 'PRESENT') {
    var upd = {}; upd['ID_' + sid + '_' + id] = dev; upd['DV_' + sid + '_' + dev] = id; upd['P_' + sid + '_' + id] = '1';
    if (fp) { var fkk = 'FP_' + sid + '_' + fp.slice(1); if (!p.getProperty(fkk)) upd[fkk] = id + '|' + String(name).replace(/\|/g, ' ').slice(0, 60); }
    p.setProperties(upd);
  }
  return { ok: decision.ok, msg: decision.msg };
}
function submit(sid, name, id, faculty, year, dev, codeIn, fp) {
  sid = clean_(sid, 20); name = clean_(name, 60); id = clean_(id, 20).replace(/\D/g, '');
  faculty = clean_(faculty, 60); year = clean_(year, 20); dev = clean_(dev, 80); fp = clean_(fp, 40);
  var s = get_('S_' + sid);
  if (!s) return { ok: false, msg: 'الجلسة مش موجودة' };
  if (!s.active) return { ok: false, msg: 'المحاضرة اتقفلت' };
  if (!name || !id || !faculty || !year || dev.length < 8) return { ok: false, msg: 'كمّل كل البيانات' };
  if (!s.sound) { return { ok: false, msg: 'الصوت اتوقف. التسجيل مقفول دلوقتي' }; }
  var now = Date.now();
  var valid = PRE_OK_ || (s.codes || []).some(function (c) { return c.c === String(codeIn).toLowerCase() && now - c.t < CODE_TTL_MS; });
  if (!valid) { return { ok: false, msg: 'الكود غلط أو انتهى. اسمع الصوت تاني' }; }
  var p = props_(), boundDev = p.getProperty('ID_' + sid + '_' + id), boundId = p.getProperty('DV_' + sid + '_' + dev);
  if (boundDev && boundDev !== dev) { log_(s, name, id, faculty, year, dev, 'REJECTED: ID bound to another device'); return { ok: false, msg: 'الرقم الجامعي ده متسجل من موبايل تاني في المحاضرة دي. التسجيل بيتم من موبايل الطالب نفسه بس' }; }
  if (boundId && boundId !== id) { log_(s, name, id, faculty, year, dev, 'REJECTED: device bound to another ID'); return { ok: false, msg: 'تسجيل حضور زميلك ليس مساعدة له، بل غش وخيانة للأمانة. سجّل حضورك أنت فقط.' }; }
  // v17: fp prefix p = desktop + private-mode suspected (strict block on collision); d = desktop normal; m = mobile. Key ignores prefix.
  if (fp && fp.charAt(0) === 'p') {
    var fprev = p.getProperty('FP_' + sid + '_' + fp.slice(1));
    if (fprev && fpId_(fprev) !== id) { log_(s, name, id, faculty, year, dev, 'REJECTED: same computer (private mode), another ID'); return { ok: false, msg: 'التسجيل من الوضع الخفي غير مسموح. افتح الموقع من المتصفح العادي وسجّل حضورك بنفسك.' }; }
  }
  var upd = {}; upd['ID_' + sid + '_' + id] = dev; upd['DV_' + sid + '_' + dev] = id;
  if (p.getProperty('P_' + sid + '_' + id)) { p.setProperties(upd); return { ok: true, msg: 'اتسجل قبل كده ✅' }; }
  upd['P_' + sid + '_' + id] = '1';
  var flag = 'PRESENT', reason = '';
  if (fp) {
    var fk = 'FP_' + sid + '_' + fp.slice(1), prev = p.getProperty(fk);
    if (prev && fpId_(prev) !== id) { /* v20: no suspicious flag, kept simple */ }
    else if (!prev) upd[fk] = id + '|' + String(name).replace(/\|/g, ' ').slice(0, 60);
  }
  s.count = (s.count || 0) + 1; upd['S_' + sid] = JSON.stringify(s);
  p.setProperties(upd);
  log_(s, name, id, faculty, year, dev, flag, reason);
  return { ok: true, msg: 'تم تسجيل حضورك ✅' };
}
// v31: owner-only purge of load-test residue from the property store. Dry-run by default; commit deletes ONLY temp keys.
function purgeTemp(key, commit) {
  if (!ownerOk_(key)) return { ok: false, msg: '\u0645\u0641\u062a\u0627\u062d \u0627\u0644\u0645\u0627\u0644\u0643 \u063a\u0644\u0637' };
  var p = props_(), all = p.getProperties(), keys = Object.keys(all), tmpSids = {}, i, m;
  for (i = 0; i < keys.length; i++) {
    m = /^S_([0-9a-f]{10})$/.exec(keys[i]);
    if (m) { try { var s = JSON.parse(all[keys[i]]); if (/^tmp/i.test(String(s.doctor || '')) || /^TMP/.test(String(s.lecture || '')) || /^TMP/.test(String(s.doctorName || ''))) tmpSids[m[1]] = 1; } catch (e) {} }
  }
  var del = {};
  for (i = 0; i < keys.length; i++) {
    var k = keys[i];
    if ((m = /^(?:ID|DV|P|FP|CR)_([0-9a-f]{10})_/.exec(k)) && tmpSids[m[1]]) { del[k] = 1; continue; }
    if ((m = /^S_([0-9a-f]{10})$/.exec(k)) && tmpSids[m[1]]) { del[k] = 1; continue; }
    if (/^L_tmp/i.test(k)) { del[k] = 1; continue; }
    if ((m = /^HOME_(.+)$/.exec(k)) && /^tmp/i.test(m[1])) { del[k] = 1; continue; }
    if (/^IC_(.+)$/.test(k)) { try { var r = JSON.parse(all[k]); if (/^TMP/.test(String(r.label || '')) || /^tmp/i.test(String(r.usedBy || ''))) del[k] = 1; } catch (e) {} continue; }
    if ((m = /^U_(.+)$/.exec(k)) && /^tmp/i.test(m[1])) { del[k] = 1; continue; }
    if (/^T_(.+)$/.test(k)) { try { var t = JSON.parse(all[k]); if (/^tmp/i.test(String(t.u || ''))) del[k] = 1; } catch (e) {} }
  }
  var delKeys = Object.keys(del);
  if (!commit) return { ok: true, dry: true, totalKeys: keys.length, approxBytes: JSON.stringify(all).length, tmpSessions: Object.keys(tmpSids).length, wouldDelete: delKeys.length };
  var keep = {};
  for (i = 0; i < keys.length; i++) { if (!del[keys[i]]) keep[keys[i]] = all[keys[i]]; }
  p.setProperties(keep, true);
  var bs2 = backends_(), bc = {};
  if (bs2) {
    var nLoc = 0;
    Object.keys(keep).forEach(function (k) { var m2 = /^U_(.+)$/.exec(k); if (m2 && !/^tmp/i.test(m2[1])) nLoc++; });
    for (i = 0; i < bs2.length; i++) {
      var bid = String(bs2[i].id), n2 = -1;
      if (bid === meId_()) n2 = nLoc;
      else { try { var cu = remote_(bs2[i].url, 'countUsers', [bs2[i].invite || '']); if (cu && cu.ok) n2 = cu.users - (cu.tmpUsers || 0); } catch (e2) {} }
      if (n2 >= 0) { p.setProperty('BC_' + bid, String(n2)); bc[bid] = n2; }
    }
  }
  return { ok: true, deleted: delKeys.length, remaining: Object.keys(keep).length, approxBytesAfter: JSON.stringify(keep).length, bc: bc };
}

function meId_() { return props_().getProperty('BACKEND_ID') || '1'; }
function backends_() { try { var b = JSON.parse(props_().getProperty('BACKENDS') || 'null'); return (b && b.length) ? b : null; } catch (e) { return null; } }
function backendById_(id) { var b = backends_() || []; for (var i = 0; i < b.length; i++) if (String(b[i].id) === String(id)) return b[i]; return null; }
function remote_(url, fn, args) {
  var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'text/plain;charset=utf-8', payload: JSON.stringify({ fn: fn, args: args }), muteHttpExceptions: true });
  try { return JSON.parse(r.getContentText()); } catch (e) { return { ok: false, msg: 'server error' }; }
}
// v32: routed signup. No BACKENDS property = behaves exactly like v31 signup. Otherwise picks the least-loaded
// backend (BC_<id> counters), creates the account there via its owner-keyed remote fn, and records HOME_<username>.
// The invite code is marked used on the router only AFTER the satellite confirms.
function signupRouted(invite, username, name, password, remember) {
  if (!EMAIL_RE_.test(clean_(username, 64).toLowerCase())) return { ok: false, msg: 'اكتب إيميل صحيح' }; // v43: new doctor accounts use an email as the login
  if (tooMany_('sg')) return { ok: false, msg: '\u0645\u062d\u0627\u0648\u0644\u0627\u062a \u0643\u062a\u064a\u0631. \u062c\u0631\u0628 \u0628\u0639\u062f \u0634\u0648\u064a\u0629' };
  var bs = backends_();
  if (!bs) { var r0 = signup(invite, username, name, password, remember); if (r0.ok) r0.backend = meId_(); return r0; }
  var inv = clean_(invite, 40), rec0 = inv ? get_('IC_' + inv) : null;
  if (!rec0 || rec0.used || rec0.revoked) { fail_('sg'); return { ok: false, msg: '\u0643\u0648\u062f \u0627\u0644\u062f\u0639\u0648\u0629 \u063a\u0644\u0637 \u0623\u0648 \u0627\u062a\u062e\u062f\u0645 \u0642\u0628\u0644 \u0643\u062f\u0647' }; }
  username = clean_(username, 64).toLowerCase();
  name = clean_(name, 60);
  if (!/^[a-z0-9_.@+-]{3,64}$/.test(username)) return { ok: false, msg: '\u0627\u0633\u0645 \u0627\u0644\u0645\u0633\u062a\u062e\u062f\u0645 3 \u062d\u0631\u0648\u0641 \u0639\u0644\u0649 \u0627\u0644\u0623\u0642\u0644' };
  if (!name) return { ok: false, msg: '\u0627\u0643\u062a\u0628 \u0627\u0633\u0645\u0643' };
  if (String(password || '').length < 8) return { ok: false, msg: '\u0643\u0644\u0645\u0629 \u0627\u0644\u0633\u0631 \u0644\u0627\u0632\u0645 8 \u062d\u0631\u0648\u0641 \u0639\u0644\u0649 \u0627\u0644\u0623\u0642\u0644' };
  if (get_('U_' + username) || get_('HOME_' + username)) return { ok: false, msg: '\u0627\u0633\u0645 \u0627\u0644\u0645\u0633\u062a\u062e\u062f\u0645 \u062f\u0647 \u0645\u0633\u062a\u062e\u062f\u0645' };
  var p = props_(), pick = null, best = -1, i;
  for (i = 0; i < bs.length; i++) { var c = Number(p.getProperty('BC_' + bs[i].id) || 0); if (best < 0 || c < best) { best = c; pick = bs[i]; } }
  if (!pick || String(pick.id) === meId_()) {
    var rl = signup(inv, username, name, password, remember);
    if (rl.ok) { p.setProperty('BC_' + meId_(), String(best + 1)); rl.backend = meId_(); }
    return rl;
  }
  var rr = remote_(pick.url, 'signupRemote', [pick.invite || '', username, name, password, remember]);
  if (!rr.ok) {
    if (rr.msg && rr.msg !== 'server error') return { ok: false, msg: rr.msg };
    return { ok: false, msg: '\u0641\u064a \u0632\u062d\u0645\u0629 \u062f\u0644\u0648\u0642\u062a\u064a\u060c \u062c\u0631\u0628 \u062a\u0627\u0646\u064a' };
  }
  var rec = get_('IC_' + inv); if (rec) { rec.used = now_(); rec.usedBy = username; set_('IC_' + inv, rec); }
  set_('HOME_' + username, String(pick.id));
  p.setProperty('BC_' + pick.id, String(best + 1));
  rr.backend = String(pick.id);
  return rr;
}
// v32: routed login. Doctors with a HOME_ record authenticate on their home backend; everyone else (all existing
// accounts) falls through to the local v31 login untouched.
function loginRouted(username, password, remember) {
  var un = clean_(username, 64).toLowerCase();
  var home = get_('HOME_' + un);
  if (home && String(home) !== meId_()) {
    var b = backendById_(home);
    if (b) { var rr = remote_(b.url, 'loginRemote', [b.invite || '', un, password, remember]); if (rr.ok) rr.backend = String(home); return rr; }
  }
  var r = login(username, password, remember); if (r.ok) r.backend = meId_(); return r;
}
// v32 satellite-side fns (authenticated by THIS backend's owner key, which only the router holds).
function signupRemote(key, username, name, password, remember) {
  if (!ownerOk_(key)) return { ok: false, msg: '\u0645\u0641\u062a\u0627\u062d \u0627\u0644\u0645\u0627\u0644\u0643 \u063a\u0644\u0637' };
  username = clean_(username, 64).toLowerCase();
  name = clean_(name, 60);
  if (!/^[a-z0-9_.@+-]{3,64}$/.test(username)) return { ok: false, msg: '\u0627\u0633\u0645 \u0627\u0644\u0645\u0633\u062a\u062e\u062f\u0645 \u063a\u0644\u0637' };
  if (!name) return { ok: false, msg: '\u0627\u0643\u062a\u0628 \u0627\u0633\u0645\u0643' };
  if (String(password || '').length < 8) return { ok: false, msg: '\u0643\u0644\u0645\u0629 \u0627\u0644\u0633\u0631 \u0644\u0627\u0632\u0645 8 \u062d\u0631\u0648\u0641 \u0639\u0644\u0649 \u0627\u0644\u0623\u0642\u0644' };
  if (get_('U_' + username)) return { ok: false, msg: '\u0627\u0633\u0645 \u0627\u0644\u0645\u0633\u062a\u062e\u062f\u0645 \u062f\u0647 \u0645\u0633\u062a\u062e\u062f\u0645' };
  var salt = Utilities.getUuid();
  set_('U_' + username, { name: name, salt: salt, hash: hash_(salt, password) });
  return makeToken_(username, name, remember);
}
function loginRemote(key, username, password, remember) {
  if (!ownerOk_(key)) return { ok: false, msg: '\u0645\u0641\u062a\u0627\u062d \u0627\u0644\u0645\u0627\u0644\u0643 \u063a\u0644\u0637' };
  return login(username, password, remember);
}
function countUsers(key) {
  if (!ownerOk_(key)) return { ok: false, msg: '\u0645\u0641\u062a\u0627\u062d \u0627\u0644\u0645\u0627\u0644\u0643 \u063a\u0644\u0637' };
  var all = props_().getProperties(), n = 0, tmp = 0;
  Object.keys(all).forEach(function (k) { var m = /^U_(.+)$/.exec(k); if (m) { n++; if (/^tmp/i.test(m[1])) tmp++; } });
  return { ok: true, users: n, tmpUsers: tmp };
}
// v32: owner-keyed script-property setter, so backend registry/counters are config (rollback = delete BACKENDS), not code.
function setConfig(key, name, value) {
  if (!ownerOk_(key)) return { ok: false, msg: '\u0645\u0641\u062a\u0627\u062d \u0627\u0644\u0645\u0627\u0644\u0643 \u063a\u0644\u0637' };
  name = clean_(name, 40);
  if (!/^[A-Z][A-Z0-9_]{1,39}$/.test(name)) return { ok: false, msg: '\u0627\u0633\u0645 \u063a\u0644\u0637' };
  if (value === null || value === undefined || value === '') props_().deleteProperty(name); else props_().setProperty(name, String(value));
  return { ok: true };
}
function wipeOnce(invite) {
  var p = props_();
  if (invite !== INVITE || p.getProperty('WIPED6')) return { ok: false };
  var keep = p.getProperty('SHEET_ID'); p.deleteAllProperties();
  if (keep) { p.setProperty('SHEET_ID', keep); var sh = sheet_(); sh.clear(); sh.appendRow(HEADERS); }
  p.setProperty('WIPED6', '1');
  return { ok: true };
}

function resetLock(invite, username) {
  if (invite !== INVITE) return { ok: false };
  var c = CacheService.getScriptCache();
  c.remove('lg_' + clean_(username, 64).toLowerCase()); c.remove('sg');
  return { ok: true };
}

function deleteSessionRows(token, sid) {
  var o = own_(token, sid); if (o.err) return o.err;
  flush_();
  var sh = sheet_(), n = sh.getLastRow(), del = 0;
  if (n < 2) return { ok: true, deleted: 0 };
  var col = sh.getRange(2, 2, n - 1, 1).getDisplayValues();
  for (var i = col.length - 1; i >= 0; i--) { if (col[i][0] === sid) { sh.deleteRow(i + 2); del++; } }
  return { ok: true, deleted: del };
}

function fpId_(v) { var i = String(v).indexOf('|'); return i < 0 ? String(v) : String(v).slice(0, i); }
function fpName_(v) { var i = String(v).indexOf('|'); return i < 0 ? 'ID ' + String(v) : String(v).slice(i + 1); }

// v42: anonymous microphone diagnostics. Counters only (no names, IDs, IPs, user agents). Values are mapped to fixed lists, so the number of keys stays small. Lock-free so it never queues behind registrations.
function micLog_(o) {
  try {
    o = o || {};
    function pick(v, L, d) { v = String(v || ''); return L.indexOf(v) >= 0 ? v : d; }
    var n = pick(o.n, ['OK', 'NotAllowedError', 'NotFoundError', 'NotReadableError', 'OverconstrainedError', 'SecurityError', 'AbortError', 'TypeError', 'NoMediaDevices', 'AudioCtxStuck', 'Other'], 'Other');
    var b = pick(o.b, ['Chrome', 'Safari', 'Samsung', 'Firefox', 'Edge', 'Opera', 'Xiaomi', 'UC', 'Facebook', 'Instagram', 'WhatsApp', 'OtherInApp', 'Other'], 'Other');
    var os = pick(o.o, ['Android', 'iOS', 'Windows', 'Mac', 'Other'], 'Other');
    var pm = pick(o.p, ['granted', 'prompt', 'denied', 'na'], 'na');
    var st = pick(o.s, ['first', 'retry', 'fallback'], 'first');
    var v = Math.max(0, Math.min(999, parseInt(o.v, 10) || 0));
    var key = 'ML_' + [n, b, os, v, pm, st, o.c ? 1 : 0, o.f ? 1 : 0].join('|');
    var p = props_(), cur = parseInt(p.getProperty(key) || '0', 10) || 0;
    p.setProperty(key, String(cur + 1));
    p.setProperty('MLT_' + key.slice(3), Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm'));
  } catch (e) {}
  return { ok: true };
}
function micStats(key) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  var all = props_().getProperties(), rows = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('ML_') !== 0) return;
    var f = k.slice(3).split('|');
    rows.push({ err: f[0], browser: f[1], os: f[2], ver: f[3], perm: f[4], stage: f[5], secure: f[6], iframe: f[7], n: parseInt(all[k], 10) || 0, last: all['MLT_' + k.slice(3)] || '' });
  });
  rows.sort(function (a, b) { return b.n - a.n; });
  return { ok: true, rows: rows };
}
function micReset(key) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  var p = props_(), all = p.getProperties(), n = 0;
  Object.keys(all).forEach(function (k) { if (k.indexOf('ML_') === 0 || k.indexOf('MLT_') === 0) { p.deleteProperty(k); n++; } });
  return { ok: true, deleted: n };
}

// v43: doctor email accounts + forgot password. New signups use an email as the username (old usernames keep working).
// Reset codes are emailed by the router backend only (script's own mail quota), hashed at rest, 15 min expiry, 5 tries.
var EMAIL_RE_ = /^[a-z0-9_.+-]+@[a-z0-9-]+(\.[a-z0-9-]+)+$/;
function authMail() { return MailApp.getRemainingDailyQuota(); } // run once from the editor to grant the mail permission
function revokeTokens_(username) {
  var p = props_(), all = p.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('T_') === 0) { try { if (JSON.parse(all[k]).u === username) p.deleteProperty(k); } catch (e) {} } });
}
function forgotPassword(email) {
  var e = clean_(email, 64).toLowerCase();
  if (!EMAIL_RE_.test(e)) return { ok: false, msg: 'اكتب إيميل صحيح' };
  var GEN = { ok: true, msg: 'لو الإيميل ده مسجّل عندنا هيوصلك كود على بريدك خلال دقيقة. شوف الـ Spam كمان.' };
  if (tooMany_('fp_' + e)) return { ok: false, msg: 'محاولات كتير. جرب بعد 10 دقايق' };
  fail_('fp_' + e);
  var home = get_('HOME_' + e), loc = get_('U_' + e);
  if (!home && !loc) return GEN;
  var p = props_(), day = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyyMMdd'), dk = 'FPD_' + day, dn = Number(p.getProperty(dk) || 0);
  if (dn >= 40) return { ok: false, msg: 'الخدمة مشغولة دلوقتي، جرب بكرة' };
  var hex = Utilities.getUuid().replace(/-/g, ''), code = ('000000' + (parseInt(hex.slice(0, 8), 16) % 1000000)).slice(-6), salt = Utilities.getUuid();
  set_('RC_' + e, { salt: salt, h: hash_(salt, code), exp: Date.now() + 15 * 60 * 1000, tries: 0 });
  try {
    MailApp.sendEmail({ to: e, subject: 'كود تغيير كلمة السر - بوابة الشبراوي', name: 'بوابة الشبراوي', noReply: true,
      body: 'كود تغيير كلمة السر: ' + code + '\n\nالكود صالح 15 دقيقة ويستخدم مرة واحدة.\nلو إنت ما طلبتش تغيير كلمة السر تجاهل الرسالة دي، وحسابك زي ما هو.\n\nبوابة الشبراوي' });
    p.setProperty(dk, String(dn + 1));
  } catch (x) { p.deleteProperty('RC_' + e); return { ok: false, msg: 'مقدرناش نبعت الإيميل دلوقتي، جرب بعد شوية' }; }
  return GEN;
}
function resetPassword(email, code, newPw) {
  var e = clean_(email, 64).toLowerCase(), BAD = { ok: false, msg: 'الكود غلط أو انتهى' };
  if (!EMAIL_RE_.test(e)) return BAD;
  if (tooMany_('rp_' + e)) return { ok: false, msg: 'محاولات كتير. جرب بعد 10 دقايق' };
  var rc = get_('RC_' + e);
  if (!rc || rc.exp < Date.now() || rc.tries >= 5) { if (rc) props_().deleteProperty('RC_' + e); fail_('rp_' + e); return BAD; }
  if (String(newPw || '').length < 8) return { ok: false, msg: 'كلمة السر لازم 8 حروف على الأقل' };
  if (hash_(rc.salt, String(code == null ? '' : code).trim()) !== rc.h) { rc.tries++; set_('RC_' + e, rc); fail_('rp_' + e); return BAD; }
  var home = get_('HOME_' + e);
  if (home && String(home) !== meId_()) {
    var b = backendById_(home);
    if (!b) return { ok: false, msg: 'جرب تاني بعد شوية' };
    var rr = remote_(b.url, 'resetRemote', [b.invite || '', e, newPw]);
    if (!rr.ok) return { ok: false, msg: 'جرب تاني بعد شوية' };
  } else {
    var u = get_('U_' + e); if (!u) return BAD;
    var salt = Utilities.getUuid(); u.salt = salt; u.hash = hash_(salt, newPw); set_('U_' + e, u); revokeTokens_(e);
  }
  props_().deleteProperty('RC_' + e);
  return { ok: true, msg: 'اتغيّرت كلمة السر. ادخل بيها دلوقتي.' };
}
function resetRemote(key, username, newPw) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  username = clean_(username, 64).toLowerCase();
  var u = get_('U_' + username); if (!u) return { ok: false, msg: 'مش موجود' };
  if (String(newPw || '').length < 8) return { ok: false, msg: 'قصيرة' };
  var salt = Utilities.getUuid(); u.salt = salt; u.hash = hash_(salt, newPw); set_('U_' + username, u); revokeTokens_(username);
  return { ok: true };
}

// v44: Sign in with Google (identity only). The ID token is verified by Google's tokeninfo endpoint on the router backend.
var GCID_ = '1030300702804-5qpcrr64fdvk8a3esat791vnkchiidkm.apps.googleusercontent.com';
function authUrl() { return UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=x', { muteHttpExceptions: true }).getResponseCode(); } // run once from the editor to grant the permission
function googleLogin(idToken, invite, remember) {
  if (tooMany_('gl')) return { ok: false, msg: 'محاولات كتير. جرب بعد شوية' };
  fail_('gl');
  var BAD = { ok: false, msg: 'مقدرناش نتأكد من حساب جوجل. جرب تاني' };
  var t = String(idToken || '');
  if (t.length < 100 || t.length > 4000) return BAD;
  var p;
  try {
    var resp = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(t), { muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) return BAD;
    p = JSON.parse(resp.getContentText());
  } catch (e) { return BAD; }
  if (!p || p.aud !== GCID_ || (p.iss !== 'accounts.google.com' && p.iss !== 'https://accounts.google.com') || String(p.email_verified) !== 'true' || Number(p.exp) * 1000 < Date.now()) return BAD;
  var email = clean_(p.email, 64).toLowerCase();
  if (!EMAIL_RE_.test(email)) return BAD;
  var name = clean_(p.name || email.split('@')[0], 60), rem = remember !== false;
  var home = get_('HOME_' + email), loc = get_('U_' + email), r;
  if (home && String(home) !== meId_()) {
    var b = backendById_(home);
    if (!b) return { ok: false, msg: 'جرب تاني بعد شوية' };
    r = remote_(b.url, 'tokenRemote', [b.invite || '', email, rem]);
    if (r.ok) r.backend = String(home);
    return r.ok ? r : { ok: false, msg: 'جرب تاني بعد شوية' };
  }
  if (loc) { r = makeToken_(email, loc.name, rem); r.backend = meId_(); return r; }
  if (!clean_(invite, 40)) return { ok: false, needInvite: true, email: email, name: name, msg: 'حساب جديد: اكتب كود الدعوة' };
  var pw = Utilities.getUuid() + Utilities.getUuid();
  return signupRouted(invite, email, name, pw, rem);
}
function tokenRemote(key, username, remember) {
  if (!ownerOk_(key)) return { ok: false, msg: 'مفتاح المالك غلط' };
  username = clean_(username, 64).toLowerCase();
  var u = get_('U_' + username); if (!u) return { ok: false, msg: 'مش موجود' };
  return makeToken_(username, u.name, remember !== false);
}

// v45: the doctor's own server URL (phase 1: validate and store only; sessions still run on the shared servers)
function ownUrlOk_(u) {
  var p = 'https://script.google.com/macros/s/', q = '/exec';
  if (u.indexOf(p) !== 0 || u.slice(-q.length) !== q) return false;
  var id = u.slice(p.length, u.length - q.length);
  return id.length >= 20 && id.length <= 200 && /^[A-Za-z0-9_-]+$/.test(id);
}
function setOwnServer(token, url) {
  var d = auth_(token); if (!d) return BAD;
  if (tooMany_('os')) return { ok: false, msg: 'محاولات كتير. جرب بعد شوية' };
  url = String(url || '').trim();
  if (!ownUrlOk_(url)) { fail_('os'); return { ok: false, msg: 'الرابط لازم يبقى رابط نشر Apps Script وينتهي بـ /exec' }; }
  var j = null;
  try {
    var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (resp.getResponseCode() === 200) j = JSON.parse(resp.getContentText());
  } catch (e) { return { ok: false, msg: 'مقدرناش نوصل للسيرفر ده دلوقتي' }; }
  if (!j || j.service !== 'attendance-sound-api') { fail_('os'); return { ok: false, msg: 'السيرفر ده مش شغال أو مش نسخة بوابة الشبراوي. اتأكد إن النشر "أي شخص" وإنك نسخت الكود كامل' }; }
  if (!(Number(j.v) >= 45)) return { ok: false, msg: 'نسخة الكود قديمة. انسخ الكود الجديد وانشر إصدار جديد' };
  set_('OS_' + d.username, { url: url, v: Number(j.v), checked: now_() });
  return { ok: true, url: url, v: Number(j.v) };
}
function getOwnServer(token) {
  var d = auth_(token); if (!d) return BAD;
  var o = get_('OS_' + d.username);
  return o ? { ok: true, url: o.url, v: o.v, checked: o.checked } : { ok: true, url: '' };
}
function clearOwnServer(token) {
  var d = auth_(token); if (!d) return BAD;
  props_().deleteProperty('OS_' + d.username);
  return { ok: true };
}
