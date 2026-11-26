/**
 * 성경 1독 체크 — 저장 전용 API (Google Apps Script)
 *
 * 화면(HTML)은 GitHub Pages가 담당하고, 이 스크립트는 "저장"만 맡습니다.
 * 외부 도메인(youngbaekim.github.io)에서 호출하므로 CORS 회피를 위해
 * JSONP 방식(?callback=...)으로 응답합니다.
 *
 * 저장 구조: 시트 "checks" — 참여자 1명당 1행
 *   A name | B map(읽은 장 인덱스 CSV) | C lastDate | D plan | E updatedAt
 *
 * ── 최초 1회 setup() 실행 → "checks" 시트 생성 ──
 *
 * API (GET, 모두 ?callback= 지원):
 *   ?action=names                              → ["이름", ...]
 *   ?action=state&name=홍길동                   → {checked:[...], lastDate, plan}
 *   ?action=toggle&name=&index=&done=&date=&plan=  → {ok, lastDate, count}
 *   ?action=plan&name=&plan=                   → {ok}
 */

var SHEET_NAME = 'checks';
var LOCK_TIMEOUT_MS = 10000;
var TOTAL_CHAPTERS = 1189;

function setup() {
  getSheet_();
  return '준비 완료: "' + SHEET_NAME + '" 시트가 생성되었습니다.';
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = p.callback || '';
  var out;
  try {
    out = route_(p);
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return reply_(out, cb);
}

/** POST도 동일 처리(혹시 모를 확장 대비) */
function doPost(e) {
  return doGet(e);
}

function route_(p) {
  var action = String(p.action || '').trim();
  if (action === 'names')  return { names: getNames_() };
  if (action === 'state')  return getState_(p.name);
  if (action === 'toggle') return toggleChapter_(p);
  if (action === 'plan')   return savePlanPref_(p.name, p.plan);
  if (action === 'ping')   return { ok: true, total: TOTAL_CHAPTERS };
  return { error: 'unknown action: ' + action };
}

function reply_(obj, cb) {
  var json = JSON.stringify(obj);
  if (cb) {
    return ContentService
      .createTextOutput(cb + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, 5)
      .setValues([['name', 'map', 'lastDate', 'plan', 'updatedAt']])
      .setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function findRow_(sh, name) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var vals = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === name) return i + 2;
  }
  return -1;
}

function getNames_() {
  var sh = getSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 1).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var n = String(vals[i][0]).trim();
    if (n) out.push(n);
  }
  out.sort();
  return out;
}

function getState_(name) {
  name = String(name || '').trim();
  var empty = { checked: [], lastDate: '', plan: '90' };
  if (!name) return empty;
  var sh = getSheet_();
  var row = findRow_(sh, name);
  if (row < 0) return empty;
  var r = sh.getRange(row, 1, 1, 5).getValues()[0];
  var map = String(r[1] || '').trim();
  var checked = map ? map.split(',').map(function (x) { return parseInt(x, 10); })
                          .filter(function (x) { return !isNaN(x); }) : [];
  return { checked: checked, lastDate: String(r[2] || ''), plan: String(r[3] || '90') };
}

function toggleChapter_(p) {
  var name = String(p.name || '').trim();
  var index = parseInt(p.index, 10);
  var done = String(p.done) === 'true' || p.done === true;
  var date = String(p.date || '').trim();
  var plan = String(p.plan || '90').trim();

  if (!name) throw new Error('이름이 필요합니다.');
  if (isNaN(index) || index < 0 || index >= TOTAL_CHAPTERS) throw new Error('잘못된 장 번호입니다.');

  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  try {
    var sh = getSheet_();
    var row = findRow_(sh, name);
    var checked, lastDate;
    if (row < 0) {
      checked = []; lastDate = '';
      row = sh.getLastRow() + 1;
      sh.getRange(row, 1).setValue(name);
    } else {
      var r = sh.getRange(row, 1, 1, 5).getValues()[0];
      var map = String(r[1] || '').trim();
      checked = map ? map.split(',').map(function (x) { return parseInt(x, 10); })
                          .filter(function (x) { return !isNaN(x); }) : [];
      lastDate = String(r[2] || '');
    }
    var set = {};
    for (var i = 0; i < checked.length; i++) set[checked[i]] = true;
    if (done) { set[index] = true; if (date) lastDate = date; }
    else { delete set[index]; }

    var arr = Object.keys(set).map(function (x) { return parseInt(x, 10); })
                    .sort(function (a, b) { return a - b; });
    sh.getRange(row, 1, 1, 5).setValues([[name, arr.join(','), lastDate, plan, new Date()]]);
    return { ok: true, lastDate: lastDate, count: arr.length };
  } finally {
    lock.releaseLock();
  }
}

function savePlanPref_(name, plan) {
  name = String(name || '').trim();
  plan = String(plan || '90').trim();
  if (!name) return { ok: false };
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  try {
    var sh = getSheet_();
    var row = findRow_(sh, name);
    if (row < 0) {
      row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 5).setValues([[name, '', '', plan, new Date()]]);
    } else {
      sh.getRange(row, 4).setValue(plan);
      sh.getRange(row, 5).setValue(new Date());
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
