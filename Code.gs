/**
 * CARE-Tour · Responsible Visitor Quiz – Google Apps Script backend
 *
 * Sheets (created automatically):
 *   Results – one row per finished quiz. Type x in "Hidden" to remove a row from the public leaderboard.
 *             Rows hidden automatically by the anti-abuse rules show "auto: <reason>".
 *   Blocked – devices blocked automatically or by staff. To block a device by hand, copy its Device ID
 *             from Results into a new row here; to unblock, delete the row.
 *
 * Anti-abuse (no IP addresses are available to Apps Script, so a random device ID stored in the
 * browser plus a coarse browser fingerprint are used):
 *   1. Every quiz needs a one-time start token; a result is only accepted with an unused token,
 *      within 30 minutes, and not faster than physically possible.
 *   2. Rate limits per device, per fingerprint, per nickname and for the whole quiz.
 *   3. "Suspicious" games (almost all wrong, mostly timed out, or one answer pattern repeated) are
 *      saved but hidden; a device with several suspicious games is blocked for 24 hours.
 *   4. Blocked devices cannot start the quiz.
 */
var SHEET_NAME = 'Results';
var BLOCK_SHEET = 'Blocked';
var QTIME = 30;                                  // seconds per question (must match index.html)
var MIN_T = 1;                                   // fastest time counted for the speed bonus (s)
var ANSWER_KEY = [2, 1, 1, 2, 3, 1, 1, 2, 0, 2, 1, 1, 2, 1, 1]; // correct option index per question (must match index.html)
var HOTELS = ['inci', 'kabile', 'other'];
var LANGS = ['tr', 'bg', 'en'];

// ---- Anti-abuse settings (change here if needed) ----
var LIMITS = {
  startsPerDevicePerHour: 15,     // new games one device may start per hour (families share one phone)
  startsPerFingerprintPerHour: 30, // looser: many guests can have the same phone model
  globalStartsPerMinute: 120,     // emergency brake for the whole quiz
  savesPerDevicePer6h: 10,        // results from one device that go on the leaderboard per 6 h
  savesPerNickPer6h: 5,           // results under one nickname (all devices) on the leaderboard per 6 h
  sameNickSameDevicePer6h: 1,     // the same nickname on the same device: only the first game counts
  suspiciousToBlock: 5,           // suspicious games before a device is blocked
  blockHours: 24
};
var BAD_WORDS = [];               // optional: lower-case words that are not allowed in nicknames, e.g. ['word1', 'word2']

var COL = { time: 0, nick: 1, hotel: 2, lang: 3, score: 4, correct: 5, dur: 6, hidden: 7, device: 8, q0: 9 };
var H = 3600; // seconds in an hour; CacheService keeps values at most 6 hours

function doGet() {
  // The quiz page itself is hosted on GitHub Pages; this address only receives results (doPost).
  return ContentService.createTextOutput(
    'CARE-Tour Responsible Visitor Quiz – the results service is running.\n' +
    'Quiz: https://care-tour.github.io/');
}

/**
 * JSON API for the quiz page when it is hosted outside Google (GitHub Pages, the hotels' websites…).
 * The page sends POST requests with a JSON body: {"action":"start","cid":…,"fp":…} or {"action":"submit", …payload}.
 * Answers are {"ok":true,"data":…} or {"ok":false,"error":"blocked|rate|invalid-token|too-fast|busy|…"}.
 */
function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'start') out = { ok: true, data: startToken(body.cid, body.fp, body.nick) };
    else if (body.action === 'submit') out = { ok: true, data: submitResult(body) };
    else if (body.action === 'adminLogin') out = { ok: true, data: adminLogin(body) };
    else if (body.action === 'adminData') out = { ok: true, data: adminData(body) };
    else if (body.action === 'adminHide') out = { ok: true, data: adminHide(body) };
    else if (body.action === 'adminBlock') out = { ok: true, data: adminBlock(body) };
    else out = { ok: false, error: 'unknown-action' };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err).slice(0, 60) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- sheets ---------------- */
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    var head = ['Timestamp', 'Nickname', 'Hotel', 'Language', 'Score', 'Correct', 'DurationSec', 'Hidden', 'Device ID'];
    for (var i = 1; i <= ANSWER_KEY.length; i++) head.push('Q' + i + ' answer', 'Q' + i + ' sec');
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');
  }
  return sh;
}
function blockSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(BLOCK_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BLOCK_SHEET);
    sh.appendRow(['Device ID / Fingerprint', 'Blocked until', 'Reason', 'Added']);
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------------- small helpers ---------------- */
function cache_() { return CacheService.getScriptCache(); }
function cleanId_(v) { return String(v || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 64); }
function toInt_(v, min, max, dflt) {
  var n = Number(v);
  if (v === null || v === undefined || v === '' || !isFinite(n)) return dflt;
  return Math.max(min, Math.min(max, Math.round(n)));
}
/** Increments a counter that expires ttl seconds after it was first created. Returns the new value. */
function bump_(key, ttl) {
  var c = cache_(), raw = c.get(key), now = Date.now(), obj;
  obj = raw ? JSON.parse(raw) : { n: 0, exp: now + ttl * 1000 };
  obj.n++;
  var left = Math.max(1, Math.round((obj.exp - now) / 1000));
  c.put(key, JSON.stringify(obj), Math.min(21600, left));
  return obj.n;
}
function count_(key) { var raw = cache_().get(key); return raw ? JSON.parse(raw).n : 0; }

/** Map of blocked ids -> until (ms). Re-read from the Blocked sheet at most once a minute. */
function blocked_() {
  var c = cache_(), raw = c.get('blocked');
  if (raw) return JSON.parse(raw);
  var map = {}, now = Date.now();
  blockSheet_().getDataRange().getValues().slice(1).forEach(function (r) {
    var id = String(r[0]).trim(); if (!id) return;
    var until = r[1] instanceof Date ? r[1].getTime() : (r[1] ? new Date(r[1]).getTime() : 0);
    if (!until || isNaN(until)) until = now + 3650 * 24 * H * 1000;   // no date = permanent
    if (until > now) map[id] = until;
  });
  c.put('blocked', JSON.stringify(map), 60);
  return map;
}
function block_(id, reason) {
  if (!id) return;
  var until = new Date(Date.now() + LIMITS.blockHours * H * 1000);
  blockSheet_().appendRow([id, until, reason, new Date()]);
  cache_().remove('blocked');
}
function isBlocked_(ids) {
  var map = blocked_(), now = Date.now();
  return ids.some(function (id) { return id && map[id] && map[id] > now; });
}

/* ---------------- public API ---------------- */

/** Called when a player presses Start. Returns a one-time token, or throws 'blocked' / 'rate'. */
function cleanNick_(s) {
  var nick = String(s || '').replace(/[<>"'`]/g, '').replace(/\s+/g, ' ').trim().slice(0, 20);
  var low = nick.toLowerCase();
  if (nick.length < 2 || BAD_WORDS.some(function (w) { return w && low.indexOf(w) > -1; })) nick = 'Guest';
  return nick;
}
function sameNickKey_(cid, nick) { return 'dn_' + cid + '_' + cleanNick_(nick).toLowerCase().replace(/[^a-z0-9\u00c0-\u024f\u0400-\u04ff]/g, ''); }

function startToken(cid, fp, nick) {
  cid = cleanId_(cid); fp = cleanId_(fp);
  if (!cid) throw new Error('rate');
  if (isBlocked_([cid, fp && 'fp:' + fp])) throw new Error('blocked');
  if (nick && count_(sameNickKey_(cid, nick)) >= LIMITS.sameNickSameDevicePer6h) throw new Error('same-nick');
  if (bump_('g_start', 60) > LIMITS.globalStartsPerMinute) throw new Error('rate');
  if (bump_('d_start_' + cid, H) > LIMITS.startsPerDevicePerHour) throw new Error('rate');
  if (fp && bump_('f_start_' + fp, H) > LIMITS.startsPerFingerprintPerHour) throw new Error('rate');
  var id = Utilities.getUuid();
  cache_().put('tok_' + id, JSON.stringify({ t: Date.now(), cid: cid, fp: fp }), 1800);
  return id;
}

function score_(answers, times) {
  var s = 0, c = 0;
  for (var i = 0; i < ANSWER_KEY.length; i++) {
    if (answers[i] === ANSWER_KEY[i]) {
      c++;
      var t = Number(times[i]); if (!isFinite(t)) t = QTIME;
      t = Math.min(QTIME, Math.max(MIN_T, t));
      s += 500 + Math.round(500 * (QTIME - t) / QTIME);
    }
  }
  return { score: s, correct: c };
}

/** Returns a reason string if the game looks like spam, otherwise ''. */
function suspicious_(answers, times, correct, elapsed) {
  var n = ANSWER_KEY.length;
  var timeouts = answers.filter(function (a) { return a === -1; }).length;
  if (timeouts >= n - 2) return 'mostly timed out';
  if (correct === 0) return 'all answers wrong';
  var same = answers.every(function (a) { return a === answers[0]; });
  if (same) return 'same answer everywhere';
  var sum = times.reduce(function (a, b) { return a + b; }, 0);
  if (elapsed + 5 < sum) return 'impossible timing';
  return '';
}

/** Called from the page: google.script.run.submitResult(payload) */
function submitResult(p) {
  p = p || {};
  var c = cache_();
  var key = 'tok_' + cleanId_(p.token);
  var tok = c.get(key);
  if (!tok) throw new Error('invalid-token');
  c.remove(key);                                                   // a token can be used once
  tok = JSON.parse(tok);
  var cid = tok.cid, fp = tok.fp;
  if (isBlocked_([cid, fp && 'fp:' + fp])) throw new Error('blocked');
  var elapsed = (Date.now() - tok.t) / 1000;
  if (elapsed < ANSWER_KEY.length * MIN_T) throw new Error('too-fast');

  var nick = cleanNick_(p.nickname);
  if (/^[=+\-@\t\r]/.test(nick)) nick = "'" + nick;               // no spreadsheet formulas
  var hotel = HOTELS.indexOf(p.hotel) > -1 ? p.hotel : 'other';
  var lang = LANGS.indexOf(p.lang) > -1 ? p.lang : 'en';
  var answers = [], times = [];
  for (var i = 0; i < ANSWER_KEY.length; i++) {
    answers.push(toInt_((p.answers || [])[i], -1, 3, -1));
    var t = Number((p.times || [])[i]);
    times.push(isFinite(t) ? Math.min(QTIME, Math.max(0, Math.round(t * 10) / 10)) : QTIME);
  }
  var r = score_(answers, times);                                  // never trust a score from the browser

  // ---- anti-abuse decision: save visible, save hidden, or block ----
  var hidden = '';
  var why = suspicious_(answers, times, r.correct, elapsed);
  if (why) {
    hidden = 'auto: ' + why;
    var sd = bump_('d_sus_' + cid, 6 * H);
    var sf = fp ? bump_('f_sus_' + fp, 6 * H) : 0;
    if (sd >= LIMITS.suspiciousToBlock) block_(cid, 'repeated suspicious games');
    if (sf >= LIMITS.suspiciousToBlock * 3) block_('fp:' + fp, 'repeated suspicious games (fingerprint)');
  } else {
    if (count_(sameNickKey_(cid, nick)) >= LIMITS.sameNickSameDevicePer6h) hidden = 'auto: same nickname again on this device';
    else if (bump_('d_save_' + cid, 6 * H) > LIMITS.savesPerDevicePer6h) hidden = 'auto: too many plays from this device';
    else if (bump_('n_save_' + nick.toLowerCase(), 6 * H) > LIMITS.savesPerNickPer6h) hidden = 'auto: nickname used too often';
  }

  var row = [new Date(), nick, hotel, lang, r.score, r.correct, Math.round(elapsed), hidden, cid];
  for (var j = 0; j < ANSWER_KEY.length; j++) row.push(answers[j], times[j]);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('busy');
  try {
    sheet_().appendRow(row);
    c.remove('stats');
  } finally {
    lock.releaseLock();
  }
  if (!hidden) bump_(sameNickKey_(cid, nick), 6 * H);
  var out = getStats(hidden ? null : r.score);
  out.counted = !hidden;                                           // false: result saved but not on the leaderboard
  return out;
}

/** Leaderboard and statistics. myScore marks the player who has just finished (newest row with that score). */
function getStats(myScore) {
  var c = cache_();
  var base = null, cached = c.get('stats');
  if (cached) base = JSON.parse(cached);
  if (!base) {
    var values = sheet_().getDataRange().getValues();
    values.shift();
    var n = ANSWER_KEY.length, rows = [], hist = {};
    var correctPerQ = []; for (var q = 0; q < n; q++) correctPerQ.push(0);
    var hotels = { inci: { n: 0, sum: 0 }, kabile: { n: 0, sum: 0 } };
    values.forEach(function (v) {
      if (String(v[COL.hidden]).trim()) return;                    // hidden by staff or by anti-abuse
      var score = Number(v[COL.score]) || 0;
      rows.push({ nickname: String(v[COL.nick]).replace(/^'/, ''), hotel: String(v[COL.hotel]), score: score,
                  t: v[COL.time] instanceof Date ? v[COL.time].getTime() : 0 });
      hist[score] = (hist[score] || 0) + 1;
      for (var k = 0; k < n; k++) if (Number(v[COL.q0 + 2 * k]) === ANSWER_KEY[k]) correctPerQ[k]++;
      if (hotels[v[COL.hotel]]) { hotels[v[COL.hotel]].n++; hotels[v[COL.hotel]].sum += score; }
    });
    rows.sort(function (a, b) { return b.score - a.score || b.t - a.t; }); // newest first on equal scores
    base = {
      total: rows.length,
      hist: hist,
      top: rows.slice(0, 10).map(function (r) { return { nickname: r.nickname, hotel: r.hotel, score: r.score }; }),
      perQ: correctPerQ.map(function (x) { return rows.length ? Math.round(100 * x / rows.length) : 0; }),
      hotels: {
        inci: { n: hotels.inci.n, avg: hotels.inci.n ? Math.round(hotels.inci.sum / hotels.inci.n) : 0 },
        kabile: { n: hotels.kabile.n, avg: hotels.kabile.n ? Math.round(hotels.kabile.sum / hotels.kabile.n) : 0 }
      }
    };
    try { c.put('stats', JSON.stringify(base), 60); } catch (e) { /* too large to cache: fine */ }
  }
  var out = { total: base.total, top: base.top, perQ: base.perQ, hotels: base.hotels, rank: null };
  if (typeof myScore === 'number') {
    var higher = 0;
    Object.keys(base.hist).forEach(function (s) { if (Number(s) > myScore) higher += base.hist[s]; });
    out.rank = higher + 1;
    out.top = base.top.map(function (r, i) {
      return { nickname: r.nickname, hotel: r.hotel, score: r.score, me: i === out.rank - 1 };
    });
  }
  return out;
}


/* ---------------- admin panel (care-tour.github.io/admin.html) ----------------
 * One shared password, kept in Project Settings → Script properties → ADMIN_PASSWORD (not in this code).
 * Login gives a token that lives 4 hours. After 8 wrong passwords in 15 minutes, login is closed for 15 minutes.
 */
var ADMIN = { tokenSec: 4 * H, maxFails: 8, failWindowSec: 15 * 60 };

function adminPw_() { return PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD') || ''; }
function sameStr_(a, b) {                                            // compare without an early exit
  a = String(a); b = String(b);
  var d = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}
function adminLogin(p) {
  var pw = adminPw_();
  if (pw.length < 10) throw new Error('admin-not-set');            // set a strong password first
  if (count_('adm_fail') >= ADMIN.maxFails) throw new Error('locked');
  Utilities.sleep(400);
  if (!sameStr_(String(p.pw || ''), pw)) { bump_('adm_fail', ADMIN.failWindowSec); throw new Error('wrong'); }
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');   // 64 chars
  cache_().put('adm_t_' + token, '1', ADMIN.tokenSec);
  return { token: token, ttl: ADMIN.tokenSec };
}
function adminCheck_(p) {
  var t = cleanId_(p.token);
  if (!t || !cache_().get('adm_t_' + t)) throw new Error('auth');
}
/** All rows for the panel. Every row carries its sheet row number and timestamp so edits hit the right row. */
function adminData(p) {
  adminCheck_(p);
  var values = sheet_().getDataRange().getValues();
  values.shift();
  var rows = values.map(function (v, i) {
    var r = v.map(function (x) { return x instanceof Date ? x.getTime() : x; });
    r.unshift(i + 2);                                                 // sheet row number
    return r;
  });
  var bl = blocked_(), blocked = Object.keys(bl).map(function (k) { return [k, bl[k]]; });
  return { rows: rows, key: ANSWER_KEY, qtime: QTIME, blocked: blocked, now: Date.now() };
}
function adminRow_(p) {
  var sh = sheet_(), row = toInt_(p.row, 2, sh.getLastRow(), 0);
  if (!row) throw new Error('row');
  var v = sh.getRange(row, 1, 1, COL.q0).getValues()[0];
  var t = v[COL.time] instanceof Date ? v[COL.time].getTime() : 0;
  if (t !== Number(p.t)) throw new Error('changed');               // the sheet changed since the panel loaded
  return { sh: sh, row: row, v: v };
}
function adminHide(p) {
  adminCheck_(p);
  var r = adminRow_(p);
  var val = p.hide ? 'admin: hidden' : '';
  r.sh.getRange(r.row, COL.hidden + 1).setValue(val);
  cache_().remove('stats');
  return { hidden: val };
}
function adminBlock(p) {
  adminCheck_(p);
  var r = adminRow_(p), id = cleanId_(r.v[COL.device]);
  if (!id) throw new Error('row');
  blockSheet_().appendRow([id, '', 'admin', new Date()]);           // empty date = permanent
  cache_().remove('blocked');
  return { device: id };
}
