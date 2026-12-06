/**
 * 보카토리 스터디 - 결과 저장 서버 (Google Apps Script)
 * 이 스크립트가 붙어 있는 구글 시트에 시험 결과와 반·학생 명단(+비밀번호)을 저장해요.
 *
 * 처음 한 번 / 코드를 바꿀 때마다: 함수 'setup' 을 골라 [실행] → 권한 허용.
 *   (setup 은 비밀번호가 없는 학생에게 4자리 비밀번호를 자동으로 만들어 줘요)
 * 그다음: [배포] → [배포 관리] → 연필 → 버전 '새 버전' → 배포. (웹 앱 URL은 그대로예요)
 *
 * 보안 규칙
 *  - 학생은 닉네임(이름)+4자리 비밀번호로 로그인해요. 5번 틀리면 10분 동안 막혀요.
 *  - 로그인하면 6시간짜리 토큰을 받고, 그 토큰으로 자기 기록만 보고 저장해요.
 *  - 명단·전체 결과는 선생님 비밀번호가 있어야 볼 수 있어요. (주소창이 아니라 POST로만 전달)
 */

var RESULT_SHEET = '결과';
var ROSTER_SHEET = '명단';
var CONFIG_SHEET = '설정';
var RESULT_HEAD = ['일시', '반', '이름', '호', '교재', 'DAY', '시험 종류', '맞은 수', '문항 수', '점수(%)', '결과', '확인 코드', '틀린 단어', 'mode', 'd', '받은 시각', 'XP', '최대 콤보'];
var MAX_FAIL = 5;
var LOCK_MIN = 10;
var TOKEN_SEC = 21600; // 6시간(캐시 최대)

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r = ss.getSheetByName(RESULT_SHEET) || ss.insertSheet(RESULT_SHEET);
  if (r.getLastRow() === 0) r.appendRow(RESULT_HEAD);
  r.getRange('A:R').setNumberFormat('@');
  r.getRange(1, 1, 1, RESULT_HEAD.length).setValues([RESULT_HEAD]);
  r.setFrozenRows(1);
  r.getRange(1, 1, 1, RESULT_HEAD.length).setFontWeight('bold').setBackground('#0E6D62').setFontColor('#FFFFFF');
  r.hideColumns(14, 2);

  var ro = ss.getSheetByName(ROSTER_SHEET) || ss.insertSheet(ROSTER_SHEET);
  if (ro.getLastRow() === 0) {
    ro.appendRow(['반', '이름', '비밀번호']);
    ro.appendRow(['예시반', '홍길동', '']);
  }
  ro.getRange('A:C').setNumberFormat('@');
  ro.getRange(1, 3).setValue('비밀번호');
  ro.setFrozenRows(1);
  ro.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#0E6D62').setFontColor('#FFFFFF');
  fillPins_(ro);

  var c = ss.getSheetByName(CONFIG_SHEET) || ss.insertSheet(CONFIG_SHEET);
  c.getRange('B:B').setNumberFormat('@');
  if (c.getLastRow() === 0) {
    c.appendRow(['항목', '값']);
    c.appendRow(['선생님 비밀번호', String(randPin_()) + String(randPin_())]);
  }
  c.getRange('B:B').setNumberFormat('@');
}

function randPin_() { return ('0000' + Math.floor(Math.random() * 10000)).slice(-4); }

// 비밀번호 칸이 비어 있는 학생에게 4자리를 만들어 넣어요 (같은 이름끼리는 겹치지 않게)
function fillPins_(ro) {
  var n = ro.getLastRow();
  if (n < 2) return;
  var rg = ro.getRange(2, 1, n - 1, 3), vals = rg.getValues(), used = {};
  vals.forEach(function (x) { var k = String(x[1]).trim().toLowerCase() + '|' + String(x[2]).trim(); used[k] = 1; });
  vals.forEach(function (x) {
    if (!String(x[0]).trim() || !String(x[1]).trim()) return;
    var p = String(x[2]).trim();
    if (/^\d{4}$/.test(p)) return;
    var key, tries = 0;
    do { p = randPin_(); key = String(x[1]).trim().toLowerCase() + '|' + p; tries++; } while (used[key] && tries < 50);
    used[key] = 1; x[2] = p;
  });
  rg.setNumberFormat('@').setValues(vals);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function teacherPw_() { return String(sheet_(CONFIG_SHEET).getRange('B2').getValue()).trim(); }

// ---- 실패 횟수 / 잠금 ----
function failState_(key) {
  var raw = CacheService.getScriptCache().get('f:' + key);
  return raw ? JSON.parse(raw) : { n: 0, until: 0 };
}
function lockedWait_(key) {
  var s = failState_(key), now = Date.now();
  return s.until > now ? Math.ceil((s.until - now) / 60000) : 0;
}
function addFail_(key) {
  var s = failState_(key);
  s.n++;
  if (s.n >= MAX_FAIL) { s.until = Date.now() + LOCK_MIN * 60000; s.n = 0; }
  CacheService.getScriptCache().put('f:' + key, JSON.stringify(s), LOCK_MIN * 60 + 60);
  return s;
}
function clearFail_(key) { CacheService.getScriptCache().remove('f:' + key); }

// ---- 선생님 확인 ----
function checkTeacher_(pw) {
  var w = lockedWait_('__teacher');
  if (w) return { ok: false, error: 'locked', wait: w };
  if (String(pw || '') !== teacherPw_()) { addFail_('__teacher'); return { ok: false, error: 'password' }; }
  clearFail_('__teacher');
  return { ok: true };
}

// ---- 명단 ----
function roster_(withPin) {
  var sh = sheet_(ROSTER_SHEET);
  var vals = sh.getDataRange().getValues().slice(1);
  var map = {}, order = [];
  vals.forEach(function (row) {
    var c = String(row[0]).trim(), n = String(row[1]).trim();
    if (!c || !n) return;
    if (!map[c]) { map[c] = { c: c, n: [], p: [] }; order.push(c); }
    map[c].n.push(n); map[c].p.push(String(row[2] || '').trim());
  });
  return order.map(function (c) { var g = map[c]; return withPin ? g : { c: g.c, n: g.n }; });
}

// ---- 결과 ----
function results_() {
  var sh = sheet_(RESULT_SHEET);
  var vals = sh.getDataRange().getDisplayValues().slice(1);
  return vals.map(function (x) {
    return { when: x[0], cls: x[1], name: x[2], v: +x[3], d: x[14], mode: x[13], score: +x[7], total: +x[8], pct: +x[9],
      pass: x[10] === '-' ? null : x[10] === '합격', code: x[11],
      xp: x[16] !== undefined && x[16] !== '' ? +x[16] : null, combo: +(x[17] || 0) };
  });
}

// ---- 학생 로그인 ----
function auth_(a) {
  var name = String((a && a.name) || '').trim().replace(/\s+/g, ' ');
  var pin = String((a && a.pin) || '').replace(/\D/g, '');
  if (!name || pin.length !== 4) return { ok: false, error: 'login' };
  var key = name.toLowerCase();
  var w = lockedWait_(key);
  if (w) return { ok: false, error: 'locked', wait: w };
  var hit = null, exists = false, hasPin = false;
  roster_(true).forEach(function (g) {
    g.n.forEach(function (n, i) {
      if (n.toLowerCase() !== key) return;
      exists = true;
      if (g.p[i]) hasPin = true;
      if (!hit && g.p[i] === pin) hit = { c: g.c, n: n };
    });
  });
  if (!hit) {
    if (exists && !hasPin) return { ok: false, error: 'nopin' };
    var s = addFail_(key);
    var left = s.until > Date.now() ? 0 : MAX_FAIL - s.n;
    if (!left) return { ok: false, error: 'locked', wait: LOCK_MIN };
    return { ok: false, error: 'bad', left: left };
  }
  clearFail_(key);
  var tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('t:' + tok, JSON.stringify(hit), TOKEN_SEC);
  return { ok: true, tok: tok, name: hit.n, cls: hit.c };
}
function who_(tok) {
  if (!tok) return null;
  var raw = CacheService.getScriptCache().get('t:' + String(tok));
  return raw ? JSON.parse(raw) : null;
}

function doGet() {
  return json_({ ok: true, app: 'vocatory' });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);

    // 학생 로그인
    if (body.auth) return json_(auth_(body.auth));

    // 선생님 전용 (읽기)
    if (body.action === 'roster' || body.action === 'results') {
      var t = checkTeacher_(body.pw);
      if (!t.ok) return json_(t);
      if (body.action === 'roster') return json_({ ok: true, roster: roster_(true) });
      var all = results_();
      if (body.since) all = all.filter(function (r) { return r.when >= body.since; });
      return json_({ ok: true, results: all });
    }

    // 학생 전용 (읽기)
    if (body.action === 'mine' || body.action === 'rank') {
      var me = who_(body.tok);
      if (!me) return json_({ ok: false, error: 'auth' });
      if (body.action === 'mine') {
        return json_({ ok: true, results: results_().filter(function (r) { return r.cls === me.c && r.name === me.n; }) });
      }
      var agg = {};
      results_().forEach(function (r) {
        if (r.cls !== me.c || (body.since && r.when < body.since)) return;
        var xp = r.xp !== null ? r.xp : (r.mode === 'retry' ? r.score * 5 : r.score * 10 + (r.pass ? 50 : 0) + (r.pct === 100 && r.total >= 10 ? 50 : 0));
        var a = agg[r.name] || (agg[r.name] = { name: r.name, xp: 0, n: 0 });
        a.xp += xp; a.n++;
      });
      var list = Object.keys(agg).map(function (k) { return agg[k]; }).sort(function (a, b) { return b.xp - a.xp; });
      return json_({ ok: true, rank: list });
    }

    // 쓰기 (잠금)
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      if (body.action === 'result') {
        var who = who_(body.tok);
        if (!who) return json_({ ok: false, error: 'auth' });
        var list2 = body.results || [];
        if (list2.length > 60) list2 = list2.slice(0, 60);
        var sh = ss.getSheetByName(RESULT_SHEET);
        if (sh.getRange(1, 17).getValue() === '') sh.getRange(1, 17, 1, 2).setValues([['XP', '최대 콤보']]);
        var existing = {};
        sh.getRange(1, 12, Math.max(sh.getLastRow(), 1), 1).getDisplayValues().forEach(function (x) { existing[x[0]] = 1; });
        var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
        var saved = [];
        list2.forEach(function (r) {
          if (!r || r.name !== who.n || String(r.cls || '') !== who.c) return; // 남의 이름으로는 저장 못 해요
          var uid = String(r.code || '');
          if (!/^[A-Za-z0-9]{4,16}$/.test(uid)) return;
          if (existing[uid]) { saved.push(r.code); return; }
          existing[uid] = 1;
          var pct = Math.max(0, Math.min(100, +r.pct || 0));
          sh.appendRow([safe_(r.when), who.c, who.n, String(+r.v || ''), safe_(r.book), safe_(r.dayLabel || String(r.d)), safe_(r.modeName || r.mode),
            String(+r.score || 0), String(+r.total || 0), String(pct), r.pass === null ? '-' : (r.pass ? '합격' : '재시험'), uid,
            safe_((r.wrongWords || []).join(', ')), safe_(r.mode), safe_(String(r.d)), now, String(r.xp == null ? '' : +r.xp || 0), String(+r.combo || 0)]);
          saved.push(r.code);
        });
        return json_({ ok: true, saved: saved });
      }
      if (body.action === 'saveRoster') {
        var t2 = checkTeacher_(body.pw);
        if (!t2.ok) return json_(t2);
        var ro = ss.getSheetByName(ROSTER_SHEET);
        var old = {};
        roster_(true).forEach(function (g) { g.n.forEach(function (n, i) { old[g.c + '|' + n] = g.p[i]; }); });
        var rows = [];
        (body.roster || []).forEach(function (g) {
          g.n.forEach(function (n, i) {
            var p = String((g.p && g.p[i]) || '').trim();
            if (!/^\d{4}$/.test(p)) p = old[g.c + '|' + n] || '';
            rows.push([safe_(g.c), safe_(n), p]);
          });
        });
        ro.getRange(2, 1, Math.max(ro.getLastRow() - 1, 1), 3).clearContent();
        if (rows.length) ro.getRange(2, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
        fillPins_(ro);
        return json_({ ok: true, count: rows.length });
      }
      if (body.action === 'setPw') {
        var t3 = checkTeacher_(body.pw);
        if (!t3.ok) return json_(t3);
        var np = String(body.newPw || '').trim();
        if (np.length < 4) return json_({ ok: false, error: 'short' });
        ss.getSheetByName(CONFIG_SHEET).getRange('B2').setNumberFormat('@').setValue(np);
        return json_({ ok: true });
      }
      return json_({ ok: false, error: 'unknown action' });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  }
}

// 시트 수식 주입 방지: =, +, -, @ 로 시작하는 글자 앞에 ' 를 붙여요
function safe_(v) {
  var s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
