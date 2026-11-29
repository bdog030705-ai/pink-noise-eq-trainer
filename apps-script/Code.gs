/**
 * 사운드 귀 훈련 — 실시간 랭킹 API (Google Sheets 연동, 무료)
 *   GET  ?mode=all|eq|comp|pitch|db|pan|reverb|delay  → TOP 10 랭킹 JSON (modes 필드에 현재 허용 모드 목록 포함)
 *   POST {name, mode, score, total, streak}
 *        → (닉네임, 모드)별 행은 하나만 유지하고, 더 높은 기록일 때만 덮어쓴 뒤 랭킹 JSON
 * 배포: 웹 앱 · 실행 주체 "나" · 액세스 권한 "모든 사용자"
 */
var SHEET_NAME = 'rankings';
var HEADERS = ['timestamp', 'name', 'mode', 'score', 'total', 'accuracy', 'streak'];
var TOP_N = 10;
var TIMEZONE = 'Asia/Seoul';
var MODES = ['eq', 'comp', 'pitch', 'db', 'pan', 'reverb', 'delay'];

/** 모드 정규화: eq / comp / pitch / db / pan / reverb / delay 만 허용, 그 외에는 eq 로 폴백 */
function normMode_(v) {
  var m = String(v == null ? '' : v).trim().toLowerCase();
  return MODES.indexOf(m) >= 0 ? m : 'eq';
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  if (String(sh.getRange(1, 1).getValue()) !== HEADERS[0]) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sh;
}

function rows_() {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i];
    var name = String(v[1] || '').trim();
    if (!name) continue;
    out.push({
      name: name,
      mode: normMode_(v[2]),
      score: Number(v[3]) || 0,
      total: Number(v[4]) || 10,
      accuracy: Number(v[5]) || 0,
      streak: Number(v[6]) || 0,
      time: (v[0] instanceof Date) ? Utilities.formatDate(v[0], TIMEZONE, 'MM-dd HH:mm') : String(v[0] || '')
    });
  }
  return out;
}

/** a 가 b 보다 더 높은 기록인가 (score → accuracy → streak 순) */
function isBetter_(a, b) {
  if (!b) return true;
  if (a.score !== b.score) return a.score > b.score;
  if (a.accuracy !== b.accuracy) return a.accuracy > b.accuracy;
  return a.streak > b.streak;
}

function top_(mode) {
  var list = rows_().filter(function (r) { return !mode || mode === 'all' || r.mode === mode; });
  var best = {};
  list.forEach(function (r) {
    var k = r.name.toLowerCase() + '|' + r.mode;
    if (isBetter_(r, best[k])) best[k] = r;
  });
  var arr = Object.keys(best).map(function (k) { return best[k]; });
  arr.sort(function (a, b) {
    return (b.score - a.score) || (b.accuracy - a.accuracy) || (b.streak - a.streak) || (a.time < b.time ? -1 : 1);
  });
  return { players: arr.length, rows: arr.slice(0, TOP_N) };
}

function reply_(obj, callback) {
  var body = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + body + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var mode = p.mode || 'all';
  try {
    var t = top_(mode);
    return reply_({ ok: true, mode: mode, modes: MODES, players: t.players, updated: Utilities.formatDate(new Date(), TIMEZONE, 'MM-dd HH:mm:ss'), ranking: t.rows }, p.callback);
  } catch (err) {
    return reply_({ ok: false, error: String(err) }, p.callback);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.tryLock(5000);
  } catch (lockErr) {
    return reply_({ ok: false, error: 'lock failed: ' + String(lockErr) });
  }
  try {
    var body = {};
    if (e && e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch (ignore) { body = {}; }
    }
    var p = (e && e.parameter) || {};
    var name = String(body.name || p.name || '').replace(/[<>\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 12);
    var mode = normMode_(body.mode !== undefined ? body.mode : p.mode);
    var total = Math.max(1, Math.min(50, Number(body.total || p.total) || 10));
    var score = Number(body.score !== undefined ? body.score : p.score);
    var streak = Math.max(0, Math.min(total, Number(body.streak || p.streak) || 0));
    if (!name) return reply_({ ok: false, error: 'name required' });
    if (!isFinite(score) || score < 0 || score > total) return reply_({ ok: false, error: 'score out of range' });
    var accuracy = Math.round(score / total * 100);
    var candidate = { score: score, accuracy: accuracy, streak: streak };
    var nameKey = name.toLowerCase();

    var sh = sheet_();
    var last = sh.getLastRow();
    var bestRow = 0;
    var best = null;
    if (last >= 2) {
      var values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
      for (var i = 0; i < values.length; i++) {
        var v = values[i];
        var rowName = String(v[1] || '').replace(/\s+/g, ' ').trim();
        if (!rowName || rowName.toLowerCase() !== nameKey) continue;
        if (normMode_(v[2]) !== mode) continue;
        var rec = {
          score: Number(v[3]) || 0,
          total: Number(v[4]) || 10,
          accuracy: Number(v[5]) || 0,
          streak: Number(v[6]) || 0
        };
        if (isBetter_(rec, best)) { best = rec; bestRow = i + 2; }
      }
    }

    var updated = false;
    if (!bestRow) {
      sh.appendRow([new Date(), name, mode, score, total, accuracy, streak]);
      updated = true;
    } else if (isBetter_(candidate, best)) {
      sh.getRange(bestRow, 1, 1, HEADERS.length).setValues([[new Date(), name, mode, score, total, accuracy, streak]]);
      updated = true;
    }

    var kept = updated ? { score: score, total: total, accuracy: accuracy, streak: streak } : best;
    var t = top_('all');
    return reply_({
      ok: true,
      updated: updated,
      saved: { name: name, mode: mode, score: kept.score, total: kept.total, accuracy: kept.accuracy, streak: kept.streak },
      players: t.players,
      ranking: t.rows
    });
  } catch (err2) {
    return reply_({ ok: false, error: String(err2) });
  } finally {
    try { lock.releaseLock(); } catch (ignore2) {}
  }
}

/** 최초 1회 실행: 시트 시간대(서울)와 열 서식 정리 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TIMEZONE);
  var sh = sheet_();
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  if (sh.getMaxRows() > 1) {
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
}
