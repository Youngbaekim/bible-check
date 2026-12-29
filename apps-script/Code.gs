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
 *   J archived(보관 처리 일시: 값이 있으면 목록에서 숨김. 지우면 복구)
 *   K extra(추가 스케줄 기록 JSON: {스케줄ID:{m:'항목CSV', s:시작일, l:마지막읽은날, li:마지막항목, c:[완독기록]}})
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
 *   ?action=rename&name=&pin=&newName=             → {ok, name}
 *   ?action=changepin&name=&pin=&newPin=            → {ok}
 *   ?action=archive&name=&pin=                      → {ok}  (보관: 시트에 남기고 목록에서 숨김)
 *   ?action=addcomp&name=&pin=&start=&end=          → {ok, completions}  (완독 기록 직접 추가, 항목 끝에 '~m')
 *   ?action=delcomp&name=&pin=&index=               → {ok, completions}  (직접 추가한 기록만 삭제)
 *   ?action=xset&name=&pin=&sched=&items=1,2&done=&date=&last=  → {ok, extra}  (추가 스케줄 체크/해제)
 *   ?action=xcomplete&name=&pin=&sched=&date=       → {ok, extra}  (추가 스케줄 완독 기록)
 *   ?action=xreset&name=&pin=&sched=                → {ok, extra}  (추가 스케줄 새로 시작)
 *   ?action=setstart&name=&pin=&date=               → {ok, roundStart}  (기본 플랜 시작일 지정, 빈 값=첫 체크일)
 *   ?action=xstart&name=&pin=&sched=&date=          → {ok, extra}  (추가 스케줄 시작일 지정)
 *   ※ state·setmany·complete·reset·plan·rename·changepin·archive 는 pin 필요
 *
 *   [관리자] 비밀번호는 코드에 두지 않고 '스크립트 속성' ADMIN_PW 에 저장 (프로젝트 설정 → 스크립트 속성)
 *   ?action=adminlist&pw=                           → {users:[{name,count,plan,lastDate,lastIndex,roundStart,completions,hasPin,archived}]}
 *   ?action=adminstate&pw=&name=                    → {checked,lastDate,plan,lastIndex,completions,roundStart}  (읽기 전용)
 *   ?action=adminresetpin&pw=&name=                 → {ok}  (PIN 비우기 → 다음 선택 때 새로 설정)
 *   ?action=adminrestore&pw=&name=                  → {ok}  (보관 해제)
 *   ?action=adminsetpin&pw=&name=&pin=              → {ok}  (관리자가 새 PIN 직접 지정)
 *   'admin' 은 참여자 이름으로 쓸 수 없음 (NAME_RESERVED)
 *   (오류: PIN_SETUP / PIN_REQUIRED / PIN_WRONG / ADMIN_OFF / ADMIN_WRONG / NO_USER)
 */

var SHEET_NAME = 'checks';
var LOCK_TIMEOUT_MS = 10000;
var TOTAL_CHAPTERS = 1189;
var COLS = 11;
var HEADER = ['name', 'map', 'lastDate', 'plan', 'updatedAt', 'lastIndex', 'completions', 'roundStart', 'pinHash', 'archived', 'extra'];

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
  if (action === 'rename')   return renameUser_(p.name, p.pin, p.newName);
  if (action === 'changepin') return changePin_(p.name, p.pin, p.newPin);
  if (action === 'archive')  return archiveUser_(p.name, p.pin);
  if (action === 'addcomp')  return addManualCompletion_(p.name, p.pin, p.start, p.end);
  if (action === 'delcomp')  return delManualCompletion_(p.name, p.pin, p.index);
  if (action === 'setmany')  return setMany_(p, String(p.indices || ''));
  if (action === 'toggle')   return setMany_(p, String(p.index || ''));
  if (action === 'complete') return addCompletion_(p.name, p.date, p.pin);
  if (action === 'reset')    return resetChecks_(p.name, p.pin);
  if (action === 'plan')     return savePlanPref_(p.name, p.plan, p.pin);
  if (action === 'setstart')  return setStart_(p.name, p.pin, p.date);
  if (action === 'xstart')    return xStart_(p.name, p.pin, p.sched, p.date);
  if (action === 'xset')      return xSet_(p);
  if (action === 'xcomplete') return xComplete_(p.name, p.pin, p.sched, p.date);
  if (action === 'xreset')    return xReset_(p.name, p.pin, p.sched);
  if (action === 'adminlist')     return adminList_(p.pw);
  if (action === 'adminstate')    return adminState_(p.pw, p.name);
  if (action === 'adminresetpin') return adminResetPin_(p.pw, p.name);
  if (action === 'adminrestore')  return adminRestore_(p.pw, p.name);
  if (action === 'adminsetpin')   return adminSetPin_(p.pw, p.name, p.pin);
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
    return { row: -1, checked: [], lastDate: '', plan: '90', lastIndex: -1, completions: [], roundStart: '', pinHash: '', archived: '', extra: {} };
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
    pinHash: String(r[8] || ''),
    archived: String(r[9] || ''),
    extra: parseExtra_(r[10])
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
    d.pinHash || '',
    d.archived || '',
    extraStr_(d.extra)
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
  if (isReserved_(name)) throw new Error('NAME_RESERVED');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    if (d.pinHash) throw new Error('PIN_EXISTS');
    d.pinHash = pinHash_(name, pin);
    writeRow_(sh, d, name);
    return { ok: true };
  });
}

/** 이름 변경: PIN 확인 → 새 이름(중복 불가)으로 바꾸고 PIN 해시를 새 이름 기준으로 다시 계산 */
function renameUser_(name, pin, newName) {
  name = String(name || '').trim();
  newName = String(newName || '').trim().replace(/\s+/g, ' ');
  if (!name || !newName) throw new Error('이름이 필요합니다.');
  if (newName.length > 20) throw new Error('이름은 20자 이내입니다.');
  if (isReserved_(newName)) throw new Error('NAME_RESERVED');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    if (newName !== name) {
      var low = newName.toLowerCase(), last = sh.getLastRow();
      if (last >= 2) {
        var vals = sh.getRange(2, 1, last - 1, 1).getValues();
        for (var i = 0; i < vals.length; i++) {
          var n = String(vals[i][0]).trim();
          if (n !== name && n.toLowerCase() === low) throw new Error('NAME_EXISTS');
        }
      }
    }
    d.pinHash = pinHash_(newName, String(pin));
    writeRow_(sh, d, newName);
    return { ok: true, name: newName };
  });
}

/** PIN 변경 */
function changePin_(name, pin, newPin) {
  name = String(name || '').trim();
  if (!validPin_(newPin)) throw new Error('PIN은 숫자 4자리입니다.');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    d.pinHash = pinHash_(name, String(newPin));
    writeRow_(sh, d, name);
    return { ok: true };
  });
}

/** 보관(삭제 대신): 기록은 남기고 목록에서 숨김. 복구는 시트 J열을 지우면 됨 */
function archiveUser_(name, pin) {
  name = String(name || '').trim();
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    d.archived = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    writeRow_(sh, d, name);
    return { ok: true };
  });
}

/** 회독 기록을 완독일 순으로 정렬 (항목: '완독일' | '시작일~완독일' | '시작일~완독일~m') */
function sortCompletions_(arr) {
  var endOf = function (x) { var p = String(x).split('~'); return p.length > 1 ? p[1] : p[0]; };
  arr.sort(function (a, b) { return endOf(a) < endOf(b) ? -1 : endOf(a) > endOf(b) ? 1 : 0; });
  return arr;
}

/** 완독 기록 직접 추가 */
function addManualCompletion_(name, pin, start, end) {
  name = String(name || '').trim();
  start = String(start || '').trim(); end = String(end || '').trim();
  var re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(start) || !re.test(end) || start > end) throw new Error('BAD_DATES');
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (end > today) throw new Error('BAD_DATES');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    d.completions.push(start + '~' + end + '~m');
    sortCompletions_(d.completions);
    writeRow_(sh, d, name);
    return { ok: true, completions: d.completions };
  });
}

/** 직접 추가한 완독 기록만 삭제 */
function delManualCompletion_(name, pin, index) {
  name = String(name || '').trim();
  var i = parseInt(index, 10);
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    if (isNaN(i) || i < 0 || i >= d.completions.length) throw new Error('BAD_INDEX');
    if (!/~m$/.test(String(d.completions[i]))) throw new Error('NOT_MANUAL');
    d.completions.splice(i, 1);
    writeRow_(sh, d, name);
    return { ok: true, completions: d.completions };
  });
}

// ───────── 관리자 ─────────
var ADMIN_ID = 'admin';
function isReserved_(name) { return String(name || '').trim().toLowerCase() === ADMIN_ID; }
function adminCheck_(pw) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PW');
  if (!real) throw new Error('ADMIN_OFF');                 // 스크립트 속성 미설정 시 관리자 기능 꺼짐
  if (String(pw || '') !== String(real)) throw new Error('ADMIN_WRONG');
}
function adminList_(pw) {
  adminCheck_(pw);
  var sh = getSheet_(), last = sh.getLastRow(), out = [];
  if (last < 2) return { users: out };
  var vals = sh.getRange(2, 1, last - 1, COLS).getValues();
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i], name = String(r[0]).trim();
    if (!name) continue;
    var li = parseInt(r[5], 10);
    out.push({
      name: name,
      count: parseCsvInts_(r[1]).length,
      plan: String(r[3] || ''),
      lastDate: dateStr_(r[2]),
      lastIndex: isNaN(li) ? -1 : li,
      roundStart: dateStr_(r[7]),
      completions: parseCsvStr_(r[6]).length,
      hasPin: !!String(r[8] || ''),
      archived: String(r[9] || ''),
      x: extraSummary_(parseExtra_(r[10]))
    });
  }
  return { users: out };
}
function adminState_(pw, name) {
  adminCheck_(pw);
  name = String(name || '').trim();
  var d = readRow_(getSheet_(), name);
  if (d.row < 0) throw new Error('NO_USER');
  return { checked: d.checked, lastDate: d.lastDate, plan: d.plan, lastIndex: d.lastIndex,
           completions: d.completions, roundStart: d.roundStart, extra: d.extra };
}
function adminResetPin_(pw, name) {
  adminCheck_(pw);
  name = String(name || '').trim();
  return withLock_(function () {
    var sh = getSheet_(), d = readRow_(sh, name);
    if (d.row < 0) throw new Error('NO_USER');
    d.pinHash = '';
    writeRow_(sh, d, name);
    return { ok: true };
  });
}
function adminSetPin_(pw, name, pin) {
  adminCheck_(pw);
  name = String(name || '').trim();
  pin = String(pin || '').trim();
  if (!validPin_(pin)) throw new Error('PIN은 숫자 4자리입니다.');
  return withLock_(function () {
    var sh = getSheet_(), d = readRow_(sh, name);
    if (d.row < 0) throw new Error('NO_USER');
    d.pinHash = pinHash_(name, pin);
    writeRow_(sh, d, name);
    return { ok: true };
  });
}
function adminRestore_(pw, name) {
  adminCheck_(pw);
  name = String(name || '').trim();
  return withLock_(function () {
    var sh = getSheet_(), d = readRow_(sh, name);
    if (d.row < 0) throw new Error('NO_USER');
    d.archived = '';
    writeRow_(sh, d, name);
    return { ok: true };
  });
}

// ───────── 추가 스케줄(PRS 등): 기본 1,189장 기록과 별도로 스케줄마다 따로 저장 ─────────
function parseExtra_(v) {
  var s = String(v || '').trim();
  if (!s) return {};
  try { var o = JSON.parse(s); return (o && typeof o === 'object') ? o : {}; } catch (e) { return {}; }
}
function extraStr_(o) {
  if (!o) return '';
  var keys = Object.keys(o);
  return keys.length ? JSON.stringify(o) : '';
}
function extraSummary_(o) {
  var out = {};
  Object.keys(o || {}).forEach(function (k) {
    var x = o[k] || {};
    out[k] = { n: parseCsvInts_(x.m).filter(function (i) { return i < 100000; }).length, s: x.s || '', l: x.l || '', c: (x.c || []).length };
  });
  return out;
}
function schedId_(sched) {
  sched = String(sched || '').trim();
  if (!/^[a-z0-9]{1,16}$/.test(sched)) throw new Error('BAD_SCHED');
  return sched;
}
function schedOf_(d, sched) {
  var x = d.extra[sched] || {};
  return { m: String(x.m || ''), s: x.s || '', l: x.l || '', li: (x.li == null ? -1 : x.li), c: x.c || [] };
}
function xSet_(p) {
  var name = String(p.name || '').trim();
  var sched = schedId_(p.sched);
  var done = String(p.done) === 'true' || p.done === true;
  var date = String(p.date || '').trim();
  var last = parseInt(p.last, 10);
  var idx = parseCsvInts_(p.items).filter(function (x) { return x >= 0 && x < 10000000; });   // 장 단위 키(100000+) 포함
  if (!idx.length) throw new Error('잘못된 항목 번호입니다.');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, p.pin);
    var x = schedOf_(d, sched), set = {};
    parseCsvInts_(x.m).forEach(function (i) { set[i] = true; });
    idx.forEach(function (i) { if (done) set[i] = true; else delete set[i]; });
    x.m = Object.keys(set).map(function (i) { return parseInt(i, 10); }).sort(function (a, b) { return a - b; }).join(',');
    if (done) {
      if (date) x.l = date;
      if (!x.s && date) x.s = date;
      x.li = isNaN(last) ? idx[idx.length - 1] : last;
    }
    d.extra[sched] = x;
    writeRow_(sh, d, name);
    return { ok: true, extra: d.extra };
  });
}
function xComplete_(name, pin, sched, date) {
  name = String(name || '').trim(); sched = schedId_(sched);
  date = String(date || '').trim() || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    var x = schedOf_(d, sched);
    x.c.push(x.s ? (x.s + '~' + date) : date);
    sortCompletions_(x.c);
    d.extra[sched] = x;
    writeRow_(sh, d, name);
    return { ok: true, extra: d.extra };
  });
}
function xReset_(name, pin, sched) {
  name = String(name || '').trim(); sched = schedId_(sched);
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    var x = schedOf_(d, sched);
    x.m = ''; x.s = ''; x.li = -1;
    d.extra[sched] = x;
    writeRow_(sh, d, name);
    return { ok: true, extra: d.extra };
  });
}

/** 시작일 지정 (yyyy-MM-dd, 빈 값이면 첫 체크일이 시작일) */
function startDate_(date) {
  date = String(date || '').trim();
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('BAD_DATES');
  return date;
}
function setStart_(name, pin, date) {
  name = String(name || '').trim(); date = startDate_(date);
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    d.roundStart = date;
    writeRow_(sh, d, name);
    return { ok: true, roundStart: d.roundStart };
  });
}
function xStart_(name, pin, sched, date) {
  name = String(name || '').trim(); sched = schedId_(sched); date = startDate_(date);
  return withLock_(function () {
    var sh = getSheet_();
    var d = readRow_(sh, name);
    checkPin_(d, name, pin);
    var x = schedOf_(d, sched);
    x.s = date;
    d.extra[sched] = x;
    writeRow_(sh, d, name);
    return { ok: true, extra: d.extra };
  });
}

function getNames_() {
  var sh = getSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, COLS).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var n = String(vals[i][0]).trim();
    if (n && !String(vals[i][9] || '').trim()) out.push(n);   // J열(보관)이 비어 있는 이름만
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
           lastIndex: d.lastIndex, completions: d.completions, roundStart: d.roundStart, extra: d.extra };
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
    sortCompletions_(d.completions);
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
