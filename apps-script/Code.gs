/**
 * 10학년 시험 대비 · 응원 보드 서버
 *
 * 구글 시트에 붙여서 쓰는 코드예요. 설정 방법은 저장소의 README.md를 보세요.
 * - '응원' 탭: 친구들이 올린 응원이 한 줄씩 쌓여요.
 *   D열(숨김)에 아무 글자나 적으면 그 응원은 사이트에서 안 보여요. 줄을 지워도 돼요.
 * - '공지' 탭: A2 칸에 적은 글이 사이트 맨 위 공지로 떠요. 지우면 공지도 사라져요.
 */

const CHEER_SHEET = '응원';
const NOTICE_SHEET = '공지';
const MAX_NAME = 12;
const MAX_MSG = 100;
const LIST_LIMIT = 200;
const COOLDOWN_SEC = 20;
// 이 말이 들어간 응원은 올라가지 않아요. 필요하면 더 추가하세요.
const BLOCK = ['시발', '씨발', '씨빨', 'ㅅㅂ', 'ㅆㅂ', '병신', 'ㅂㅅ', '개새', '좆', '존나', '지랄', '닥쳐', '꺼져', '미친놈', '미친년', '애미', '느금', 'fuck', 'shit'];

function doGet() {
  return out_({ ok: true, notice: readNotice_(), cheers: readCheers_() });
}

function doPost(e) {
  let body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return out_({ ok: false, error: 'bad_request' });
  }
  const name = clean_(body.name).slice(0, MAX_NAME);
  const msg = clean_(body.msg).slice(0, MAX_MSG);
  const dev = String(body.dev || '').replace(/[^a-z0-9]/gi, '').slice(0, 40);
  if (!msg) return out_({ ok: false, error: 'empty' });

  const squashed = (name + msg).toLowerCase().replace(/\s+/g, '');
  if (BLOCK.some(function (w) { return squashed.indexOf(w) >= 0; })) return out_({ ok: false, error: 'blocked' });

  const cache = CacheService.getScriptCache();
  if (dev && cache.get('cd_' + dev)) return out_({ ok: false, error: 'too_fast' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_(CHEER_SHEET).appendRow([new Date(), asText_(name), asText_(msg), '']);
  } finally {
    lock.releaseLock();
  }
  if (dev) cache.put('cd_' + dev, '1', COOLDOWN_SEC);
  return out_({ ok: true, notice: readNotice_(), cheers: readCheers_() });
}

function readCheers_() {
  const sh = sheet_(CHEER_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - 499);
  const rows = sh.getRange(start, 1, last - start + 1, 4).getValues();
  const list = [];
  for (let i = rows.length - 1; i >= 0 && list.length < LIST_LIMIT; i--) {
    const r = rows[i];
    if (!String(r[2]).trim() || String(r[3]).trim()) continue; // 빈 줄이거나 숨김 표시가 있으면 건너뛰기
    const at = r[0] instanceof Date ? r[0].toISOString() : '';
    list.push({ id: String(start + i), name: String(r[1]), msg: String(r[2]), at: at });
  }
  return list;
}

function readNotice_() {
  return String(sheet_(NOTICE_SHEET).getRange('A2').getValue() || '').slice(0, 300);
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name === CHEER_SHEET) {
      sh.appendRow(['시간', '이름', '응원 한마디', '숨김 (아무 글자나 적으면 사이트에서 숨겨져요)']);
      sh.setFrozenRows(1);
    } else {
      sh.getRange('A1').setValue('아래 A2 칸에 공지를 적으면 사이트 맨 위에 떠요. 지우면 공지도 사라져요.');
    }
  }
  return sh;
}

function clean_(s) {
  return String(s == null ? '' : s).replace(/[\u0000-\u0009\u000B-\u001F\u007F]/g, '').trim();
}

// =, +, -, @ 로 시작하는 글이 시트에서 수식으로 바뀌지 않게 막아요.
function asText_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 처음 한 번 실행하세요. '응원'과 '공지' 탭을 만들고 권한을 허락받아요. */
function setup() {
  sheet_(CHEER_SHEET);
  sheet_(NOTICE_SHEET);
}
