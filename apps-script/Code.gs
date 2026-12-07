/**
 * 모바일 청첩장 방명록 — Google Apps Script
 * 스프레드시트 > 확장 프로그램 > Apps Script 에 이 코드를 붙여넣고 웹 앱으로 배포하세요.
 *
 * 시트 구조 (처음 실행하면 자동 생성):
 *   A: 작성일시 | B: 이름 | C: 메시지 | D: 숨김
 * D열(숨김)에 아무 글자나 적으면 그 메시지는 청첩장에서 안 보입니다. (스팸·악성 글 관리용)
 *
 * 명예의 전당 시트 (3.14초 퍼펙트 이륙, 처음 등록될 때 자동 생성):
 *   A: 등록일시 | B: 이름 | C: 숨김 | D: 기기ID
 * C열(숨김)에 아무 글자나 적으면 명예의 전당에서 빠집니다. 등록할 때마다 한 줄씩 쌓이고, 같은 폰에서 같은 이름은 한 번만 올라가요.
 *
 * 참석여부 시트 (탑승권 체크인, 자동 생성):
 *   A: 최종수정 | B: 이름 | C: 참석 | D: 인원 | E: 식사 | F: 기기ID
 *   같은 폰에서 다시 보내면 새 줄이 아니라 그 줄이 수정돼요.
 * 참석집계 시트: 회신이 올 때마다 총 회신·참석·불참·참석 인원·식사 인원이 자동으로 다시 계산돼요.
 *
 * 사진댓글 시트 (갤러리 사진·동영상 댓글, 자동 생성):
 *   A: 작성일시 | B: 사진ID | C: 이름 | D: 댓글 | E: 숨김 | F: 기기ID
 *   E열(숨김)에 아무 글자나 적으면 그 댓글은 청첩장에서 안 보여요.
 */

const SHEET_NAME = '방명록';
const FAME_SHEET = '명예의전당';
const RSVP_SHEET = '참석여부';
const SUM_SHEET = '참석집계';
const CMT_SHEET = '사진댓글';
const CMT_MAX = 50;
const NAME_MAX = 10;
const MSG_MAX = 50;
const LIST_MAX = 300;          // 청첩장에 내려주는 최대 개수
const DAILY_LIMIT = 500;       // 하루 최대 등록 수 (도배 방지용 안전장치)

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['작성일시', '이름', '메시지', '숨김']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 글자 수는 이모지까지 한 글자로 셉니다
function clip_(s, max) {
  return Array.from(String(s || '').trim().replace(/\s+/g, ' ')).slice(0, max).join('');
}

// 시트에서 수식으로 실행되지 않도록 (=, +, -, @ 로 시작하는 값)
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function list_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getValues()
    .filter(r => r[0] && !r[3])
    .map(r => ({ at: new Date(r[0]).toISOString(), name: String(r[1]), msg: String(r[2]) }))
    .reverse()
    .slice(0, LIST_MAX);
}


// ── 명예의 전당
function fameSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(FAME_SHEET);
  if (!sh) {
    sh = ss.insertSheet(FAME_SHEET);
    sh.appendRow(['등록일시', '이름', '숨김', '기기ID']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// 기기ID는 밖으로 내보내지 않고, 요청한 본인 줄에만 me 표시
function fameList_(dev) {
  const sh = fameSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getValues()
    .filter(r => r[0] && r[1] && !r[2])
    .map(r => ({ at: new Date(r[0]).toISOString(), name: String(r[1]).replace(/^'/, ''), me: !!dev && String(r[3]) === dev }));
}

// 등록할 때마다 한 줄씩 추가 (같은 기기에서 같은 이름은 한 번만)
function fameAdd_(d) {
  const name = clip_(d.name, 20) || '소중한 하객님';
  const dev = clip_(d.dev, 40);
  if (!dev) return json_({ ok: false, error: 'empty' });
  const cache = CacheService.getScriptCache();
  const key = 'fame-' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const cnt = Number(cache.get(key) || 0);
  if (cnt >= DAILY_LIMIT) return json_({ ok: false, error: 'limit' });
  const sh = fameSheet_();
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, 4).getValues();
  const saved = safe_(name);
  const dup = rows.some(r => String(r[3]) === dev && (String(r[1]) === saved || String(r[1]) === name));
  if (!dup) {
    sh.appendRow([new Date(), saved, '', dev]);
    cache.put(key, String(cnt + 1), 60 * 60 * 24);
  }
  return json_({ ok: true, list: fameList_(dev) });
}

// ── 체크인(참석 여부)
function rsvpSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(RSVP_SHEET);
  if (!sh) {
    sh = ss.insertSheet(RSVP_SHEET);
    sh.appendRow(['최종수정', '이름', '참석', '인원', '식사', '기기ID']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rsvpSummary_() {
  const sh = rsvpSheet_();
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, 6).getValues().filter(r => r[0]);
  const yes = rows.filter(r => r[2] === '참석');
  const sum = {
    replies: rows.length,
    attend: yes.length,
    absent: rows.length - yes.length,
    people: yes.reduce((a, r) => a + (Number(r[3]) || 0), 0),
    meal: yes.filter(r => r[4] === '식사함').reduce((a, r) => a + (Number(r[3]) || 0), 0)
  };
  // 참석집계 시트 갱신
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s2 = ss.getSheetByName(SUM_SHEET);
  if (!s2) s2 = ss.insertSheet(SUM_SHEET);
  s2.getRange(1, 1, 7, 2).setValues([
    ['항목', '값'],
    ['총 회신', sum.replies],
    ['참석 회신', sum.attend],
    ['불참 회신', sum.absent],
    ['참석 인원 합계 (4명 이상은 4로 계산)', sum.people],
    ['식사 인원', sum.meal],
    ['마지막 갱신', new Date()]
  ]);
  return sum;
}

function rsvpSave_(d) {
  const name = clip_(d.name, 20) || '소중한 하객님';
  const go = d.go === '불참' ? '불참' : '참석';
  const pax = go === '참석' ? Math.min(4, Math.max(1, Number(d.pax) || 1)) : 0;
  const meal = go === '참석' ? (d.meal === '식사 안 함' ? '식사 안 함' : '식사함') : '';
  const dev = clip_(d.dev, 40);
  if (!dev) return json_({ ok: false, error: 'empty' });

  const cache = CacheService.getScriptCache();
  const key = 'rsvp-' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const cnt = Number(cache.get(key) || 0);
  if (cnt >= DAILY_LIMIT) return json_({ ok: false, error: 'limit' });
  cache.put(key, String(cnt + 1), 60 * 60 * 24);

  const sh = rsvpSheet_();
  const last = sh.getLastRow();
  const devs = last < 2 ? [] : sh.getRange(2, 6, last - 1, 1).getValues().map(r => String(r[0]));
  const row = [new Date(), safe_(name), go, pax, meal, dev];
  const i = devs.indexOf(dev);
  if (i >= 0) sh.getRange(i + 2, 1, 1, 6).setValues([row]);
  else sh.appendRow(row);
  return json_({ ok: true });
}

// ── 사진별 댓글
function cmtSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CMT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CMT_SHEET);
    sh.appendRow(['작성일시', '사진ID', '이름', '댓글', '숨김', '기기ID']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function cmtList_() {
  const sh = cmtSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 5).getValues()
    .filter(r => r[0] && r[1] && r[3] && !r[4])
    .map(r => ({ at: new Date(r[0]).toISOString(), p: String(r[1]), name: String(r[2]).replace(/^'/, ''), msg: String(r[3]).replace(/^'/, '') }))
    .slice(-1500);
}

function cmtAdd_(d) {
  const p = String(d.p || '').replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 20);
  const name = clip_(d.name, 20) || '소중한 하객님';
  const msg = clip_(d.msg, CMT_MAX);
  if (!p || !msg) return json_({ ok: false, error: 'empty' });
  const cache = CacheService.getScriptCache();
  const key = 'cmt-' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const cnt = Number(cache.get(key) || 0);
  if (cnt >= DAILY_LIMIT) return json_({ ok: false, error: 'limit' });
  cache.put(key, String(cnt + 1), 60 * 60 * 24);
  cmtSheet_().appendRow([new Date(), p, safe_(name), safe_(msg), '', clip_(d.dev, 40)]);
  return json_({ ok: true, list: cmtList_() });
}

// 조회: GET  (?type=fame 이면 명예의 전당, ?type=cmt 면 사진 댓글)
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.type === 'cmt') return json_({ ok: true, list: cmtList_() });
    if (e && e.parameter && e.parameter.type === 'fame') return json_({ ok: true, list: fameList_(String(e.parameter.dev || '')) });
    return json_({ ok: true, list: list_() });
  } catch (err) {
    return json_({ ok: false, error: 'read_failed' });
  }
}

// 등록: POST (body = JSON 문자열, Content-Type: text/plain)
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (d.type === 'fame') return fameAdd_(d);
    if (d.type === 'cmt') return cmtAdd_(d);
    if (d.type === 'rsvp') { const res = rsvpSave_(d); rsvpSummary_(); return res; }

    // 숨은 칸이 채워져 있으면 봇 → 저장하지 않고 성공처럼 응답
    if (d.hp) return json_({ ok: true, list: list_() });

    const name = clip_(d.name, NAME_MAX);
    const msg = clip_(d.msg, MSG_MAX);
    if (!name || !msg) return json_({ ok: false, error: 'empty' });

    // 하루 등록 수 제한
    const cache = CacheService.getScriptCache();
    const key = 'cnt-' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
    const cnt = Number(cache.get(key) || 0);
    if (cnt >= DAILY_LIMIT) return json_({ ok: false, error: 'limit' });
    cache.put(key, String(cnt + 1), 60 * 60 * 24);

    sheet_().appendRow([new Date(), safe_(name), safe_(msg), '']);
    return json_({ ok: true, list: list_() });
  } catch (err) {
    return json_({ ok: false, error: 'write_failed' });
  } finally {
    lock.releaseLock();
  }
}
