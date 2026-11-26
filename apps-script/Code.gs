/**
 * 성경 1독 체크 — 저장 전용 API (Google Apps Script)  v2
 *
 * 화면(HTML)은 GitHub Pages가 담당하고, 이 스크립트는 "저장"만 맡습니다.
 * 외부 도메인(youngbaekim.github.io)에서 호출하므로 CORS 회피를 위해
 * JSONP 방식(?callback=...)으로 응답합니다.
 *
 * 저장 구조: 시트 "checks" — 참여자 1명당 1행
 *   A name | B map(읽은 장 인덱스 CSV) | C lastDate | D plan | E updatedAt
 *   F lastIndex(가장 최근 체크한 장) | G completions(회독 기록 CSV, 각 항목 '시작일~완독일')
 *   H roundStart(현재 회차 시작일 = 초기화 후 첫 체크일) | I pinHash(4자리 PIN 해시)
 *
 *   PIN: 이름별 4자리 숫자. 기록 조회·저장 시 pin 파라미터로 확인.
 *        PIN 분실 시 시트 I열을 지우면 다음 선택 때 새로 설정.
 *
 * API (GET, 모두 ?callback= 지원):
 *   ?action=names                                   → {names:[...]}
 *   ?action=state&name=                             → {checked, lastDate, plan, lastIndex, completions, roundStart}
 *   ?action=setmany&name=&indices=1,2,3&done=&date=&plan=&last=  → {ok, lastDate, lastIndex, count}
 *   ?action=toggle&name=&index=&done=&date=&plan=   → (구버전 호환) setmany와 동일
 *   ?action=complete&name=&date=                    → {ok, completions}
 *   ?action=reset&name=                             → {ok}
 *   ?action=plan&name=&plan=                        → {ok}
 *   ?action=setpin&name=&pin=                       → {ok}  (PIN 미설정 이름만, 없으면 새 참여자 생성)
 *   ※ state·setmany·complete·reset·plan 은 pin 필요 (오류: PIN_SETUP / PIN_REQUIRED / PIN_WRONG)
 */

var SHEET_NAME = 'checks';
var LOCK_TIMEOUT_MS = 10000;
var TOTAL_CHAPTERS = 1189;
var COLS = 9;
var HEADER = ['name', 'map', 'lastDate', 'plan', 'updatedAt', 'lastIndex', 'completions', 'roundStart', 'pinHash'];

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

function doPost(e) {
  return doGet(e);
}

function route_(p) {
  var action = String(p.action || '').trim();
  if (action === 'names')    return { names: getNames_() };
  if (action === 'state')    return getState_(p.name, p.pin);
  if (action === 'setpin')   return setPin_(p.name, p.pin);
  if (action === 'setmany')  return setMany_(p, String(p.indices || ''));
  if (action === 'toggle')   return setMany_(p, String(p.index || ''));
  if (action === 'complete') return addCompletion_(p.name, p.date, p.pin);
  if (action === 'reset')    return resetChecks_(p.name, p.pin);
  if (action === 'plan')     return savePlanPref_(p.name, p.plan, p.pin);
  if (action === 'ping')     return { ok: true, total: TOTAL_CHAPTERS, version: 2 };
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

/** 시트 확보 + 헤더 보정(기존 5열 시트에도 F·G열 헤더 자동 추가) */
function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.setFrozenRows(1);
  }
  var cur = sh.getRange(1, 1, 1, COLS).getValues()[0];
  var need = false;
  for (var i = 0; i < COLS; i++) if (String(cur[i]) !== HEADER[i]) need = true;
  if (need) sh.getRange(1, 1, 1, COLS).setValues([HEADER]).setFontWeight('bold');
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

function parseCsvInts_(s) {
  s = String(s || '').trim();
  if (!s) return [];
  return s.split(',').map(function (x) { return parseInt(x, 10); })
          .filter(function (x) { return !isNaN(x); });
}

function parseCsvStr_(s) {
  s = String(s || '').trim();
  if (!s) return [];
  return s.split(',').map(function (x) { return x.trim(); }).filter(function (x) { return x; });
}

/** 날짜 셀이 Date 객체로 바뀌어 있어도 yyyy-MM-dd 로 통일 */
function dateStr_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v || '');
}

function readRow_(sh, name) {
  var row = findRow_(sh, name);
  if (row < 0) {
    return { row: -1, checked: [], lastDate: '', plan: '90', lastIndex: -1, completions: [], roundStart: '', pinHash: '' };
  }
  var r = sh.getRange(row, 1, 1, COLS).getValues()[0];
  var li = parseInt(r[5], 10);
  return {
    row: row,
    checked: parseCsvInts_(r[1]),
    lastDate: dateStr_(r[2]),
    plan: String(r[3] || '90'),
    lastIndex: isNaN(li) ? -1 : li,
    completions: parseCsvStr_(r[6]),
    roundStart: dateStr_(r[7]),
    pinHash: String(r[8] || '')
  };
}

/** 행 쓰기 — 텍스트 서식(@)으로 저장해 숫자·날짜 자동변환 방지 */
function writeRow_(sh, d, name) {
  var row = d.row > 0 ? d.row : sh.getLastRow() + 1;
  var rng = sh.getRange(row, 1, 1, COLS);
  rng.setNumberFormat('@');
  rng.setValues([[
    name,
    d.checked.join(','),
    d.lastDate || '',
    d.plan || '90',
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
    String(d.lastIndex == null ? -1 : d.lastIndex),
    d.completions.join(','),
    d.roundStart || '',
    d.pinHash || ''
  ]]);
  d.row = row;
  return d;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** PIN 해시 (이름과 함께 해시해 같은 번호라도 사람마다 값이 다름) */
function pinHash_(name, pin) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    'bible-check|' + name + '|' + pin, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(raw);
}

function validPin_(pin) {
  return /^\d{4}$/.test(String(pin || ''));
}

/** PIN 확인: 통과하면 아무것도 하지 않고, 아니면 오류 */
function checkPin_(d, name, pin) {
  if (!d.pinHash) throw new Error('PIN_SETUP');
  pin = String(pin || '');
  if (!pin) throw new Error('PIN_REQUIRED');
  if (pinHash_(name, pin) !== d.pinHash) throw new Error('PIN_WRONG');
}

/** PIN 설정: PIN이 없는 이름만 가능 (새 참여자면 행 생성) */
function setPin_(name, pin) {
  name = String(name || '').trim();
  pin = String(pin || '').trim();
  if (!name) throw new Error('이름이 필요합니다.');
  if (!validPin_(pin)) throw new Error('PIN은 숫자 4자리입니다.');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    if (d.pinHash) throw new Error('PIN_EXISTS');
    d.pinHash = pinHash_(name, pin);
    writeRow_(sh, d, name);
    return { ok: true };
  });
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

function getState_(name, pin) {
  name = String(name || '').trim();
  if (!name) return { checked: [], lastDate: '', plan: '90', lastIndex: -1, completions: [], roundStart: '' };
  var d = readRow_(getSheet_(), name);
  checkPin_(d, name, pin);
  return { checked: d.checked, lastDate: d.lastDate, plan: d.plan,
           lastIndex: d.lastIndex, completions: d.completions, roundStart: d.roundStart };
}

/** 여러 장을 한 번에 체크/해제 (드래그 일괄 저장) */
function setMany_(p, indicesCsv) {
  var name = String(p.name || '').trim();
  var done = String(p.done) === 'true' || p.done === true;
  var date = String(p.date || '').trim();
  var plan = String(p.plan || '').trim();
  var last = parseInt(p.last, 10);
  if (!name) throw new Error('이름이 필요합니다.');

  var idx = parseCsvInts_(indicesCsv).filter(function (x) { return x >= 0 && x < TOTAL_CHAPTERS; });
  if (!idx.length) throw new Error('잘못된 장 번호입니다.');

  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, p.pin);
    var set = {};
    d.checked.forEach(function (x) { set[x] = true; });
    idx.forEach(function (x) { if (done) set[x] = true; else delete set[x]; });
    d.checked = Object.keys(set).map(function (x) { return parseInt(x, 10); })
                      .sort(function (a, b) { return a - b; });
    if (done) {
      if (date) d.lastDate = date;
      if (!d.roundStart && date) d.roundStart = date;   // 초기화 후 첫 체크일
      d.lastIndex = (!isNaN(last) && last >= 0 && last < TOTAL_CHAPTERS) ? last : idx[idx.length - 1];
    }
    if (plan) d.plan = plan;
    writeRow_(sh, d, name);
    return { ok: true, lastDate: d.lastDate, lastIndex: d.lastIndex, count: d.checked.length, roundStart: d.roundStart };
  });
}

/** 완독 일자 추가 */
function addCompletion_(name, date, pin) {
  name = String(name || '').trim();
  date = String(date || '').trim();
  if (!name) throw new Error('이름이 필요합니다.');
  if (!date) date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    // 회독 기록 = '시작일~완독일' (시작일 없으면 완독일만)
    d.completions.push(d.roundStart ? (d.roundStart + '~' + date) : date);
    writeRow_(sh, d, name);
    return { ok: true, completions: d.completions };
  });
}

/** 새 회독 시작: 체크·회차 시작일 비움(완독 기록·플랜·마지막 읽은 날은 유지) */
function resetChecks_(name, pin) {
  name = String(name || '').trim();
  if (!name) throw new Error('이름이 필요합니다.');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    d.checked = [];
    d.lastIndex = -1;
    d.roundStart = '';
    writeRow_(sh, d, name);
    return { ok: true };
  });
}

function savePlanPref_(name, plan, pin) {
  name = String(name || '').trim();
  plan = String(plan || '90').trim();
  if (!name) return { ok: false };
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    d.plan = plan;
    writeRow_(sh, d, name);
    return { ok: true };
  });
}
