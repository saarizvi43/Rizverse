/** @OnlyCurrentDoc */
/**
 * Wortschatz Trainer: back end for the GitHub Pages app.
 * Paste this into Extensions → Apps Script of the "Wortschatz Trainer – Daten" sheet,
 * then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 * PINs are stored only as salted hashes. Each player can write only their own data.
 */

/* ===== EDIT THESE TWO LINES before deploying ===== */
var ADMIN_NAME = '';            // your player name, e.g. 'Saad'. Only this player can change the word list.
var ALLOWED_NAMES = [];         // everyone allowed to register, e.g. ['Saad', 'Bushra']
/* ================================================== */
var MAX_PLAYERS = 2;            // hard cap on accounts
var TOKEN_DAYS = 180;           // sign-ins expire after this many days
var MAX_FAILS = 5, LOCK_MIN = 15;

var TABS = {words: 'Words', attempts: 'Attempts', daily: 'Daily', players: 'Players', state: 'State'};
var DOM_IN = {'everyday': 'alltag', 'fach elektrotechnik': 'elektro', 'alltag': 'alltag', 'elektro': 'elektro'};
var POS_IN = {noun: 'n', verb: 'v', adjective: 'adj', adverb: 'adv', preposition: 'prep', conjunction: 'conj', pronoun: 'pron', number: 'num', phrase: 'phr'};
var POS_OUT = {n: 'noun', v: 'verb', adj: 'adjective', adv: 'adverb', prep: 'preposition', conj: 'conjunction', pron: 'pronoun', num: 'number', phr: 'phrase'};
var MODE_NAMES = {1: 'German → English', 2: 'English → German', 3: 'der / die / das'};
var CHUNK = 45000;

function doGet(e) { return route_((e && e.parameter) || {}); }
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (x) {}
  return route_(body);
}
function route_(b) {
  try {
    var f = API[b.action];
    if (!f) return out_({ok: false, error: 'Unknown action'});
    var res = f(b) || {};
    res.ok = true;
    return out_(res);
  } catch (err) {
    return out_({ok: false, error: String((err && err.message) || err)});
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- helpers ---------- */
function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(k) { var s = ss_().getSheetByName(TABS[k]); if (!s) throw new Error('Missing tab: ' + TABS[k]); return s; }
function values_(k) { var v = sheet_(k).getDataRange().getValues(); var h = v.shift(); return {h: h, v: v}; }
function col_(h, name) { var i = h.indexOf(name); if (i < 0) throw new Error('Missing column: ' + name); return i; }
function secret_() {
  var p = PropertiesService.getScriptProperties(), s = p.getProperty('WST_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('WST_SECRET', s); }
  return s;
}
function hash_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function sig_(pid) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(pid, secret_())).replace(/=+$/, ''); }
function ver_(pid) { return PropertiesService.getScriptProperties().getProperty('ver:' + pid) || '1'; }
function token_(pid, exp) { exp = exp || String(Date.now() + TOKEN_DAYS * 864e5); return pid + '.' + exp + '.' + sig_(pid + '.' + exp + '.' + ver_(pid)); }
function auth_(b) {
  var t = String(b.token || ''), parts = t.split('.');
  if (parts.length !== 3) throw new Error('auth');
  var pid = parts[0], exp = parts[1];
  if (!pid || Number(exp) < Date.now() || token_(pid, exp) !== t) throw new Error('auth');
  return pid;
}
function isAdmin_(pid) {
  var p = findPlayerRow_(pid);
  return !!p && !!ADMIN_NAME && String(p.r[col_(p.h, 'name')]).toLowerCase() === ADMIN_NAME.toLowerCase();
}
function requireAdmin_(b) { var pid = auth_(b); if (!isAdmin_(pid)) throw new Error('Only the admin can change the word list.'); return pid; }
/** Text written to the Sheet must never become a formula. */
function safe_(v) { if (typeof v !== 'string') return v; v = v.slice(0, 500); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function failKey_(name) { return 'fail:' + name.toLowerCase(); }
function checkLock_(name) {
  var f = json_(PropertiesService.getScriptProperties().getProperty(failKey_(name)), {n: 0, until: 0});
  if (f.until > Date.now()) throw new Error('Too many wrong PINs. Try again in ' + Math.ceil((f.until - Date.now()) / 60000) + ' minutes.');
  return f;
}
function noteFail_(name, f) {
  f.n = (f.until && f.until <= Date.now() ? 0 : f.n) + 1; f.until = 0;
  if (f.n >= MAX_FAILS) { f.until = Date.now() + LOCK_MIN * 60000; f.n = 0; }
  PropertiesService.getScriptProperties().setProperty(failKey_(name), JSON.stringify(f));
}
function clearFail_(name) { PropertiesService.getScriptProperties().deleteProperty(failKey_(name)); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Europe/Berlin'; }
function lock_() { var l = LockService.getScriptLock(); l.waitLock(25000); return l; }
function json_(s, d) { try { return s ? JSON.parse(s) : d; } catch (e) { return d; } }
function findPlayerRow_(pid) {
  var d = values_('players'), c = col_(d.h, 'player_id');
  for (var i = 0; i < d.v.length; i++) if (String(d.v[i][c]) === pid) return {row: i + 2, r: d.v[i], h: d.h};
  return null;
}
function playerList_() {
  var d = values_('players'), h = d.h;
  return d.v.filter(function (r) { return r[col_(h, 'player_id')]; }).map(function (r) {
    var s = json_(r[col_(h, 'settings_json')], {}), sm = json_(r[col_(h, 'summary_json')], {});
    return {id: String(r[col_(h, 'player_id')]), name: String(r[col_(h, 'name')]), settings: {nick: s.nick || '', goal: s.goal, goalDate: s.goalDate, focus: s.focus, masteryCount: s.masteryCount, inARow: s.inARow, minDays: s.minDays}, summary: sm};
  });
}

/* ---------- API ---------- */
var API = {
  ping: function () { return {time: new Date().toISOString()}; },

  words: function () {
    var d = values_('words'), h = d.h;
    var ix = {id: col_(h, 'id'), d: col_(h, 'domain'), cat: col_(h, 'category'), pos: col_(h, 'type'), art: col_(h, 'article'), de: col_(h, 'german'), pl: col_(h, 'plural'), en: col_(h, 'english'), ord: col_(h, 'order'), act: col_(h, 'active')};
    var rows = d.v.filter(function (r) { return r[ix.id] && r[ix.de] && r[ix.en] && String(r[ix.act]).toUpperCase() !== 'FALSE'; });
    rows.sort(function (a, b) { return (DOM_IN[String(a[ix.d]).toLowerCase()] || '').localeCompare(DOM_IN[String(b[ix.d]).toLowerCase()] || '') || (Number(a[ix.ord]) || 1e9) - (Number(b[ix.ord]) || 1e9); });
    return {words: rows.map(function (r) {
      var pos = String(r[ix.pos]).toLowerCase().trim();
      return [String(r[ix.id]), DOM_IN[String(r[ix.d]).toLowerCase().trim()] || 'alltag', String(r[ix.cat]), POS_IN[pos] || pos || 'phr', String(r[ix.art]).toLowerCase().trim(), String(r[ix.de]).trim(), String(r[ix.pl]).trim(), String(r[ix.en]).trim()];
    }), sheetUrl: ss_().getUrl()};
  },

  login: function (b) {
    var name = String(b.name || '').trim(), pin = String(b.pin || '').trim();
    if (!name || name.length > 40) throw new Error('Enter a name (up to 40 characters).');
    if (!/^\d{4,8}$/.test(pin)) throw new Error('The PIN must be 4 to 8 digits.');
    var l = lock_();
    try {
      var f = checkLock_(name);
      var d = values_('players'), h = d.h, cn = col_(h, 'name'), cp = col_(h, 'pin_hash'), ci = col_(h, 'player_id');
      var hit = null, count = 0;
      for (var i = 0; i < d.v.length; i++) { if (d.v[i][ci]) count++; if (String(d.v[i][cn]).toLowerCase() === name.toLowerCase()) hit = d.v[i]; }
      var ph = function (pid) { return hash_(secret_() + ':' + pid + ':' + pin); };
      if (hit) {
        if (b.create) throw new Error('That name is already taken. Choose “I already have a player” to sign in.');
        if (String(hit[cp]) !== ph(String(hit[ci]))) { noteFail_(name, f); throw new Error('Wrong PIN.'); }
        clearFail_(name);
        return {player_id: String(hit[ci]), name: String(hit[cn]), token: token_(String(hit[ci])), isAdmin: isAdmin_(String(hit[ci]))};
      }
      if (!b.create) { noteFail_(name, f); throw new Error('No player with that name. Choose “New player” to create one.'); }
      var allowed = ALLOWED_NAMES.map(function (n) { return String(n).toLowerCase(); });
      if (allowed.indexOf(name.toLowerCase()) < 0 || count >= MAX_PLAYERS) throw new Error('New players are closed.');
      var code = PropertiesService.getScriptProperties().getProperty('INVITE_CODE');
      if (!code || String(b.invite || '').trim().toUpperCase() !== code) { noteFail_(name, f); throw new Error('Wrong invite code.'); }
      var pid = 'p' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), now = new Date();
      var row = h.map(function (k) { return ({player_id: pid, name: safe_(name), pin_hash: ph(pid), created: now, updated: now, points: 0, mastered: 0, correct: 0, shown: 0, streak: 0, last_active: '', settings_json: '{}', summary_json: '{}'})[k]; });
      sheet_('players').appendRow(row);
      clearFail_(name);
      return {player_id: pid, name: name, token: token_(pid), created: true, isAdmin: isAdmin_(pid)};
    } finally { l.releaseLock(); }
  },

  logoutAll: function (b) {
    var pid = auth_(b), p = PropertiesService.getScriptProperties();
    p.setProperty('ver:' + pid, String(Number(ver_(pid)) + 1));
    return {done: true};
  },

  load: function (b) {
    var pid = auth_(b), p = findPlayerRow_(pid);
    if (!p) throw new Error('auth');
    return {player_id: pid, isAdmin: isAdmin_(pid), name: String(p.r[col_(p.h, 'name')]), settings: json_(p.r[col_(p.h, 'settings_json')], {}), summary: json_(p.r[col_(p.h, 'summary_json')], {}), state: readState_(pid), players: playerList_(), sheetUrl: ss_().getUrl()};
  },

  sync: function (b) {
    var pid = auth_(b), l = lock_();
    try {
      var p = findPlayerRow_(pid); if (!p) throw new Error('auth');
      var pname = String(p.r[col_(p.h, 'name')]), tz = tz_();
      var atts = Array.isArray(b.attempts) ? b.attempts.slice(0, 2000) : [];
      var added = 0;
      if (atts.length) {
        var A = sheet_('attempts'), last = A.getLastRow(), seen = {};
        if (last > 1) {
          var n = Math.min(3000, last - 1), recent = A.getRange(last - n + 1, 1, n, 5).getValues();
          recent.forEach(function (r) { if (String(r[2]) === pid) seen[new Date(r[0]).getTime() + ':' + r[4]] = 1; });
        }
        var W = wordMap_(), rows = [], perDay = {};
        atts.forEach(function (a) {
          var ts = Number(a[0]), id = String(a[1]); if (!ts || !id || seen[ts + ':' + id]) return;
          seen[ts + ':' + id] = 1;
          var dt = new Date(ts), day = Utilities.formatDate(dt, tz, 'yyyy-MM-dd'), w = W[id] || {};
          if (!W[id] || ts > Date.now() + 864e5) return;
          rows.push([dt, day, pid, safe_(pname), id, safe_(String(w.de || '')), safe_(String(w.en || '')), MODE_NAMES[a[2]] || '', a[3] ? true : false, Math.max(0, Math.min(3600, Math.round(Number(a[4]) / 100) / 10)) || 0]);
          var pd = perDay[day] = perDay[day] || {n: 0, c: 0}; pd.n++; if (a[3]) pd.c++;
        });
        if (rows.length) {
          A.getRange(A.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
          A.getRange(A.getLastRow() - rows.length + 1, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
          added = rows.length;
          updateDaily_(pid, pname, perDay, b.summary && b.summary.mastered);
        }
      } else if (b.summary && typeof b.summary.mastered === 'number') {
        var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), o = {}; o[today] = {n: 0, c: 0};
        updateDaily_(pid, pname, o, b.summary.mastered, true);
      }
      if (b.state && typeof b.state === 'object') writeState_(pid, b.state);
      var h = p.h, r = p.r.slice();
      if (b.settings) { var sj = JSON.stringify(b.settings); if (sj.length > 5000) throw new Error('Settings too large.'); r[col_(h, 'settings_json')] = sj; }
      if (b.summary) {
        var s = b.summary;
        if (JSON.stringify(s).length > 5000) throw new Error('Summary too large.');
        // points come from the server's own count of correct answers, not from the app
        var dd = values_('daily'), correctTotal = 0, shownTotal = 0;
        dd.v.forEach(function (x) { if (String(x[col_(dd.h, 'player_id')]) === pid) { correctTotal += Number(x[col_(dd.h, 'correct')]) || 0; shownTotal += Number(x[col_(dd.h, 'answers')]) || 0; } });
        s.mastered = Math.max(0, Math.min(Number(s.mastered) || 0, 100000));
        s.correct = correctTotal; s.shown = shownTotal; s.points = correctTotal + s.mastered * 10;
        r[col_(h, 'summary_json')] = JSON.stringify(s);
        r[col_(h, 'points')] = s.points || 0; r[col_(h, 'mastered')] = s.mastered || 0; r[col_(h, 'correct')] = s.correct || 0;
        r[col_(h, 'shown')] = s.shown || 0; r[col_(h, 'streak')] = s.streak || 0;
        r[col_(h, 'last_active')] = s.lastActive ? Utilities.formatDate(new Date(s.lastActive * 864e5), 'UTC', 'yyyy-MM-dd') : '';
      }
      r[col_(h, 'updated')] = new Date();
      sheet_('players').getRange(p.row, 1, 1, r.length).setValues([r]);
      return {added: added, players: playerList_()};
    } finally { l.releaseLock(); }
  },

  players: function (b) { auth_(b); return {players: playerList_()}; },

  history: function (b) {
    auth_(b);
    var pid = String(b.player_id || ''), d = values_('daily'), h = d.h, tz = tz_();
    var days = d.v.filter(function (r) { return String(r[col_(h, 'player_id')]) === pid; }).map(function (r) {
      var dt = r[col_(h, 'date')], key = dt instanceof Date ? Utilities.formatDate(dt, tz, 'yyyy-MM-dd') : String(dt);
      return [key, Number(r[col_(h, 'answers')]) || 0, Number(r[col_(h, 'correct')]) || 0, Number(r[col_(h, 'mastered')]) || 0];
    });
    var res = {days: days, recent: recent_(pid, 15)};
    if (b.withState) res.state = readState_(pid);
    return res;
  },

  addWords: function (b) {
    requireAdmin_(b);
    var list = Array.isArray(b.words) ? b.words.slice(0, 2000) : [];
    if (!list.length) return {added: 0};
    var l = lock_();
    try {
      var S = sheet_('words'), d = values_('words'), h = d.h, have = {}, maxOrd = {alltag: 0, elektro: 0};
      d.v.forEach(function (r) {
        var dom = DOM_IN[String(r[col_(h, 'domain')]).toLowerCase()] || 'alltag';
        have[dom + '|' + String(r[col_(h, 'german')]).trim()] = 1;
        maxOrd[dom] = Math.max(maxOrd[dom], Number(r[col_(h, 'order')]) || 0);
      });
      var rows = [], ids = [], stamp = Date.now().toString(36);
      list.forEach(function (w, i) {
        var dom = w.d === 'elektro' ? 'elektro' : 'alltag', de = String(w.de || '').trim(), en = String(w.en || '').trim();
        if (!de || !en || have[dom + '|' + de]) return;
        have[dom + '|' + de] = 1;
        var id = 'c' + stamp + i; ids.push(id);
        var art = ['der', 'die', 'das'].indexOf(String(w.art || '')) >= 0 ? w.art : '';
        rows.push(h.map(function (k) { return ({id: id, domain: dom === 'elektro' ? 'Fach Elektrotechnik' : 'Everyday', category: safe_(String(w.cat || 'My words')), type: POS_OUT[w.pos] || 'phrase', article: art, german: safe_(de), plural: safe_(String(w.pl || '')), english: safe_(en), order: ++maxOrd[dom], active: true})[k]; }));
      });
      if (rows.length) S.getRange(S.getLastRow() + 1, 1, rows.length, h.length).setValues(rows);
      return {added: rows.length, ids: ids};
    } finally { l.releaseLock(); }
  },

  editWord: function (b) {
    requireAdmin_(b);
    var l = lock_();
    try {
      var S = sheet_('words'), d = values_('words'), h = d.h, ci = col_(h, 'id');
      for (var i = 0; i < d.v.length; i++) if (String(d.v[i][ci]) === String(b.id)) {
        var r = d.v[i].slice(), w = b.word || {};
        if (b.hide) r[col_(h, 'active')] = false;
        else {
          if (w.de) r[col_(h, 'german')] = safe_(String(w.de)); if (w.en) r[col_(h, 'english')] = safe_(String(w.en));
          r[col_(h, 'article')] = ['der', 'die', 'das'].indexOf(String(w.art || '')) >= 0 ? w.art : ''; r[col_(h, 'plural')] = safe_(String(w.pl || ''));
          if (w.cat) r[col_(h, 'category')] = safe_(String(w.cat)); if (w.pos && POS_OUT[w.pos]) r[col_(h, 'type')] = POS_OUT[w.pos];
          if (w.d) r[col_(h, 'domain')] = w.d === 'elektro' ? 'Fach Elektrotechnik' : 'Everyday';
        }
        S.getRange(i + 2, 1, 1, r.length).setValues([r]);
        return {updated: 1};
      }
      throw new Error('Word not found.');
    } finally { l.releaseLock(); }
  }
};

/* ---------- storage details ---------- */
function wordMap_() {
  var d = values_('words'), h = d.h, m = {};
  d.v.forEach(function (r) { m[String(r[col_(h, 'id')])] = {de: (r[col_(h, 'article')] ? r[col_(h, 'article')] + ' ' : '') + r[col_(h, 'german')], en: r[col_(h, 'english')]}; });
  return m;
}
function readState_(pid) {
  var d = values_('state'), h = d.h;
  for (var i = 0; i < d.v.length; i++) if (String(d.v[i][0]) === pid) {
    var s = '';
    for (var k = 1; k <= 5; k++) s += String(d.v[i][col_(h, 'part' + k)] || '');
    return json_(s, {});
  }
  return {};
}
function writeState_(pid, obj) {
  var s = JSON.stringify(obj), parts = [];
  for (var k = 0; k < 5; k++) parts.push(s.slice(k * CHUNK, (k + 1) * CHUNK));
  if (s.length > 5 * CHUNK) throw new Error('Progress data is too large for the State tab.');
  var S = sheet_('state'), d = values_('state'), row = [pid, new Date()].concat(parts);
  for (var i = 0; i < d.v.length; i++) if (String(d.v[i][0]) === pid) {
    var cell = S.getRange(i + 2, 1, 1, row.length); cell.setNumberFormat('@'); cell.setValues([row]); return;
  }
  var r = S.getLastRow() + 1, rg = S.getRange(r, 1, 1, row.length); rg.setNumberFormat('@'); rg.setValues([row]);
}
function updateDaily_(pid, pname, perDay, mastered, onlyMastered) {
  var S = sheet_('daily'), d = values_('daily'), h = d.h, tz = tz_();
  var cp = col_(h, 'player_id'), cd = col_(h, 'date'), ca = col_(h, 'answers'), cc = col_(h, 'correct'), cr = col_(h, 'accuracy'), cm = col_(h, 'mastered');
  Object.keys(perDay).forEach(function (day) {
    var add = perDay[day], found = -1;
    for (var i = 0; i < d.v.length; i++) {
      var dv = d.v[i][cd], key = dv instanceof Date ? Utilities.formatDate(dv, tz, 'yyyy-MM-dd') : String(dv);
      if (String(d.v[i][cp]) === pid && key === day) { found = i; break; }
    }
    if (found < 0 && onlyMastered) return;
    var r = found >= 0 ? d.v[found].slice() : h.map(function () { return ''; });
    r[cp] = pid; r[col_(h, 'player')] = safe_(pname); r[cd] = day;
    r[ca] = (Number(r[ca]) || 0) + add.n; r[cc] = (Number(r[cc]) || 0) + add.c;
    r[cr] = r[ca] ? Math.round(r[cc] / r[ca] * 100) / 100 : 0;
    if (typeof mastered === 'number') r[cm] = mastered;
    if (found >= 0) { S.getRange(found + 2, 1, 1, r.length).setValues([r]); d.v[found] = r; }
    else { S.appendRow(r); d.v.push(r); S.getRange(S.getLastRow(), cd + 1).setNumberFormat('@').setValue(day); S.getRange(S.getLastRow(), cr + 1).setNumberFormat('0%'); }
  });
}
function recent_(pid, n) {
  var A = sheet_('attempts'), last = A.getLastRow(); if (last < 2) return [];
  var k = Math.min(1500, last - 1), v = A.getRange(last - k + 1, 1, k, 10).getValues(), out = [];
  var modes = {}; Object.keys(MODE_NAMES).forEach(function (m) { modes[MODE_NAMES[m]] = Number(m); });
  for (var i = v.length - 1; i >= 0 && out.length < n; i--) if (String(v[i][2]) === pid) out.push([new Date(v[i][0]).getTime(), String(v[i][4]), modes[v[i][7]] || 0, v[i][8] === true ? 1 : 0, Math.round(Number(v[i][9]) * 1000)]);
  return out;
}

/** Run this once from the editor to check the tabs and grant permissions. */
function setup() {
  Object.keys(TABS).forEach(function (k) { sheet_(k); });
  secret_();
  if (!ADMIN_NAME || !ALLOWED_NAMES.length) throw new Error('Fill in ADMIN_NAME and ALLOWED_NAMES at the top of the script first.');
  var p = PropertiesService.getScriptProperties(), code = p.getProperty('INVITE_CODE');
  if (!code) { code = Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase(); p.setProperty('INVITE_CODE', code); }
  Logger.log('All tabs found. Words: ' + (sheet_('words').getLastRow() - 1) + '.');
  Logger.log('Admin: ' + ADMIN_NAME + '. Allowed: ' + ALLOWED_NAMES.join(', ') + '. Max players: ' + MAX_PLAYERS + '.');
  Logger.log('INVITE CODE for creating a player: ' + code + '  (keep it private; run newInviteCode() to change it)');
}
function newInviteCode() { PropertiesService.getScriptProperties().deleteProperty('INVITE_CODE'); setup(); }
