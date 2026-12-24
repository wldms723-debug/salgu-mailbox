/**
 * 📮 살구 우체통 · 살구 광장 질문·알림 접수 — Google Apps Script 웹앱 (Code.gs · v2.6)
 *
 * ── 설치 (5분) ─────────────────────────────────────────────────────────────
 *  1) 구글 시트 '살구 우체통 질문·알림 접수'
 *     https://docs.google.com/spreadsheets/d/117fDVTrAXhWSN_UOIGIGWQPGYCHtS-JqGskxRupMvwQ/edit
 *     에서 상단 메뉴 [확장 프로그램] → [Apps Script]
 *  2) 기본으로 열린 Code.gs 내용을 모두 지우고, 이 파일 내용 전체를 붙여넣기 → 💾 저장
 *  3) 오른쪽 위 [배포] → [배포 관리] → 현재 배포 옆 ✏️(수정) → 버전: [새 버전] → [배포]
 *        (처음 배포라면 [배포] → [새 배포] → 유형 톱니 [웹 앱] · 실행 계정: 나 · 액세스 권한: 모든 사용자)
 *  4) index.html 의 ENDPOINT_URL 은 이미 이 웹 앱 URL로 맞춰져 있어요. (수정 불필요)
 *  5) 브라우저로 웹 앱 URL을 열었을 때 {"ok":true,"service":"salgu-mailbox",...} 가 보이면 정상!
 *     URL 끝에 ?action=list 를 붙였을 때 {"ok":true,"questions":[...]} 가 보이면 광장 연동 OK!
 *
 * ── 동작 ───────────────────────────────────────────────────────────────────
 *  · doPost(e) : 질문 한 통을 받아 시트 첫 번째 탭에 한 줄 append
 *      A 접수일시 | B 닉네임 | C 질문 내용 | D 이메일 | E 연락처
 *      F 개인정보 동의 | G 광고 수신 동의 | H 모집 알림 신청 | I 처리상태
 *      J 광장 공개 | K 캐릭터 | L 답변 | M 답변 시각
 *  · doGet(e)  : action=list 이면 '광장 공개' 행만 JSON { ok:true, questions:[...] } 로 반환
 *                (이메일·연락처는 절대 응답에 넣지 않습니다!)
 *                그 외에는 {"ok":true, service:"salgu-mailbox", ...} 연결 확인용 JSON
 *  · 받는 데이터 : index.html 이 보내는 JSON 문자열(text/plain) — 폼 인코딩도 허용
 *  · 시간대      : Asia/Seoul 기준 'yyyy-MM-dd HH:mm:ss'
 *  · 처리상태    : 새 편지는 항상 'NEW'
 *  · v2.6 (2026-12-24) : 이메일·휴대폰 번호는 모집(오픈) 알림 신청·광고성 정보 수신 신청에만 쓰므로
 *      알림·광고를 신청한 경우에만 둘 중 하나를 필수로 검증합니다. (광장 공개 질문은 연락처 없이 접수 가능)
 *      · 시트 열 구조(A~M 13열)와 파라미터 이름은 v2.5와 동일합니다.
 */

var SHEET_ID  = '117fDVTrAXhWSN_UOIGIGWQPGYCHtS-JqGskxRupMvwQ'; // '살구 우체통 질문·알림 접수'
var SHEET_NAME = '';       // 비워 두면 첫 번째 탭(시트1)을 사용합니다
var TIMEZONE  = 'Asia/Seoul';

var HEADERS = [
  '접수일시',        // A
  '닉네임',          // B
  '질문 내용',       // C
  '이메일',          // D
  '연락처',          // E
  '개인정보 동의',   // F
  '광고 수신 동의',  // G
  '모집 알림 신청',  // H
  '처리상태',        // I
  '광장 공개',       // J  TRUE / FALSE (광장에 공개할지)
  '캐릭터',          // K  h|skin|hair|hairColor|eyes|top|topColor|acc
  '답변',            // L  살구언니의 답장
  '답변 시각'        // M  yyyy-MM-dd HH:mm:ss
];

var DEFAULT_NICKNAME = '익명의 이웃';
var STATUS_NEW = 'NEW';
var COLUMN_COUNT = HEADERS.length;   // 13

var MAX_QUESTION = 1000;
var MAX_NICKNAME = 20;
var MAX_EMAIL = 120;
var MAX_PHONE = 20;
var MAX_NOTIFY = 120;
var MAX_AVATAR = 200;

/* list 응답에서 찾을 시트 헤더 이름 (공백·대소문자 무시) */
var LIST_HEAD_KEYS = {
  created:    ['접수일시', '작성시각', '작성일', '날짜', 'created_at', 'createdat', 'sent_at', 'sentat'],
  nickname:   ['닉네임', '별명', 'nickname', 'alias'],
  question:   ['질문내용', '질문', 'question'],
  publish:    ['광장공개', 'publish_plaza', 'publishplaza', '공개', 'publish'],
  avatar:     ['캐릭터', 'avatar'],
  reply:      ['답변', 'reply'],
  replied_at: ['답변시각', 'replied_at', 'repliedat']
};

/* ───────────────────────────────────────────────────────────── 기본 응답 ── */

/** 웹 앱 URL을 브라우저로 열어 봤을 때의 연결 확인용 응답 / 광장 질문 목록 */
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';

  if (action === 'list') {
    try {
      return jsonOut_({ ok: true, questions: listPublicQuestions_() });
    } catch (err) {
      return jsonOut_({
        ok: false,
        questions: [],
        error: '질문 목록을 불러오지 못했어요: ' + (err && err.message ? err.message : String(err))
      });
    }
  }

  return jsonOut_({
    ok: true,
    service: 'salgu-mailbox',
    message: '살구 우체통 웹앱이 살아 있어요. 📮'
  });
}

/** 질문 편지 한 통 접수 */
function doPost(e) {
  try {
    var data = readPayload_(e);
    var letter = normalize_(data);

    var error = validate_(letter);
    if (error) {
      return jsonOut_({ ok: false, error: error });
    }

    var sheet = getSheet_();
    appendLetter_(sheet, letter);

    return jsonOut_({
      ok: true,
      message: '편지가 살구 우체통에 쏙 들어갔어요! 💌'
    });
  } catch (err) {
    return jsonOut_({
      ok: false,
      error: '저장하지 못했어요: ' + (err && err.message ? err.message : String(err))
    });
  }
}

/** 시트 편집기에서 직접 실행해 시트 연결을 점검할 때 (선택) */
function setupSheet() {
  var sheet = getSheet_();
  Logger.log('연결 OK · 탭: %s · 마지막 행: %s', sheet.getName(), sheet.getLastRow());
  return sheet.getName();
}

/* ─────────────────────────────────────────────────────────────── 시트 ── */

function openSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    ss = SpreadsheetApp.openById(SHEET_ID);
  }
  if (!ss) {
    throw new Error('스프레드시트를 열 수 없어요. SHEET_ID를 확인해 주세요.');
  }

  var sheet = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : null;
  if (!sheet) {
    sheet = ss.getSheets()[0];
  }
  if (!sheet) {
    throw new Error('시트 탭을 찾을 수 없어요.');
  }
  return sheet;
}

function getSheet_() {
  var sheet = openSheet_();
  ensureHeaders_(sheet);
  return sheet;
}

function ensureHeaders_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) {
    sheet.getRange(1, 1, 1, COLUMN_COUNT).setValues([HEADERS]);
    sheet.getRange(1, 1, 1, COLUMN_COUNT).setFontWeight('bold');
    sheet.setFrozenRows(1);
    return;
  }
  /* 기존 시트에 빠진 헤더가 있으면 빈 칸만 채웁니다 (기존 헤더·데이터는 건드리지 않음) */
  var head = sheet.getRange(1, 1, 1, COLUMN_COUNT).getValues()[0];
  var changed = false;
  for (var i = 0; i < COLUMN_COUNT; i++) {
    if (String(head[i] == null ? '' : head[i]).replace(/^\s+|\s+$/g, '') === '') {
      head[i] = HEADERS[i];
      changed = true;
    }
  }
  if (changed) {
    sheet.getRange(1, 1, 1, COLUMN_COUNT).setValues([head]);
  }
}

function appendLetter_(sheet, letter) {
  var row = [
    nowText_(),
    cellSafe_(letter.nickname || DEFAULT_NICKNAME),
    cellSafe_(letter.question),
    cellSafe_(letter.email),
    cellSafe_(letter.phone),
    letter.privacy ? '동의' : '미동의',
    letter.ads ? '동의' : '미동의',
    notifyText_(letter),
    STATUS_NEW,
    letter.publishPlaza ? 'TRUE' : 'FALSE',
    cellSafe_(letter.avatar),
    '',
    ''
  ];

  /* 여러 명이 동시에 보내도 줄이 겹치지 않게 잠금 */
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var nextRow = Math.max(sheet.getLastRow() + 1, 2);
    var range = sheet.getRange(nextRow, 1, 1, COLUMN_COUNT);
    range.setNumberFormat('@');     // 수식으로 해석되지 않도록 텍스트 서식
    range.setValues([row]);
  } finally {
    lock.releaseLock();
  }
}

function notifyText_(letter) {
  var parts = [];
  if (letter.notifyBlog) {
    parts.push('살블챌 (블로그)');
  }
  if (letter.notifyStory) {
    parts.push('살스챌 (인스타/스토리)');
  }
  if (!parts.length && letter.notify) {
    parts.push(letter.notify);     // 'notify' 문자열만 온 경우(구버전/수동 테스트) 호환
  }
  return parts.length ? parts.join(', ') : '신청 안 함';
}

/* ────────────────────────────────────────────────── 광장 공개 질문 목록 ── */

/**
 * '광장 공개' 가 TRUE/Y/1/O/공개/체크 인 행만 광장용 JSON 배열로 돌려줍니다.
 * 응답에는 id·nickname·question·avatar·publish_plaza·reply·replied_at·created_at 만 담고
 * 이메일·연락처·동의 여부 같은 비공개 정보는 절대 넣지 않습니다.
 */
function listPublicQuestions_() {
  var sheet = openSheet_();
  var range = sheet.getDataRange();
  var values = range.getValues();
  var displayValues = range.getDisplayValues();
  if (values.length < 2) { return []; }

  var head = values.shift();
  displayValues.shift();
  var idx = findListColumns_(head);
  if (idx.question < 0) { return []; }

  var out = [];
  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var dRow = displayValues[r] || [];
    if (!row) { continue; }

    var pubRaw = idx.publish >= 0 ? row[idx.publish] : false;
    if (!publishTruthy_(pubRaw)) { continue; }

    var question = cleanText_(row[idx.question], 0);
    if (!question) { continue; }

    var nickname = idx.nickname >= 0 ? cleanText_(row[idx.nickname], MAX_NICKNAME) : '';
    if (!nickname) { nickname = DEFAULT_NICKNAME; }

    var avatar = idx.avatar >= 0 ? cleanText_(row[idx.avatar], MAX_AVATAR) : '';
    var reply = idx.reply >= 0 ? cleanText_(row[idx.reply], 0) : '';
    /* 날짜 형식 칸을 getValues()로 읽으면 시트 시간대(UTC 등)와 Apps Script 시간대 차이로 +9시간 밀릴 수 있어
       시트에 보이는 문자열 그대로(getDisplayValues) 우선 사용합니다. */
    var repliedAt = idx.replied_at >= 0 ? cleanText_(dRow[idx.replied_at], 40) : '';
    var createdAt = idx.created >= 0 ? cleanText_(dRow[idx.created], 40) : '';

    out.push({
      id: 'r' + (r + 2),              // 시트 행 번호 기반 고정 id
      nickname: nickname,
      question: question,
      avatar: avatar,
      publish_plaza: true,
      reply: reply,
      replied_at: repliedAt,
      created_at: createdAt
    });
  }
  return out;
}

function findListColumns_(head) {
  var norm = function (v) {
    return String(v == null ? '' : v).replace(/\s+/g, '').toLowerCase();
  };
  var lookup = {};
  for (var c = 0; c < head.length; c++) {
    var key = norm(head[c]);
    if (key && !Object.prototype.hasOwnProperty.call(lookup, key)) {
      lookup[key] = c;
    }
  }
  var find = function (names) {
    for (var i = 0; i < names.length; i++) {
      var k = norm(names[i]);
      if (Object.prototype.hasOwnProperty.call(lookup, k)) { return lookup[k]; }
    }
    return -1;
  };
  return {
    created:    find(LIST_HEAD_KEYS.created),
    nickname:   find(LIST_HEAD_KEYS.nickname),
    question:   find(LIST_HEAD_KEYS.question),
    publish:    find(LIST_HEAD_KEYS.publish),
    avatar:     find(LIST_HEAD_KEYS.avatar),
    reply:      find(LIST_HEAD_KEYS.reply),
    replied_at: find(LIST_HEAD_KEYS.replied_at)
  };
}

/** 시트 체크박스(true/false)·'TRUE'/'Y'/'1'/'O'/'공개' 문자열을 모두 허용 */
function publishTruthy_(v) {
  if (v === true) { return true; }
  if (v === 1) { return true; }
  if (typeof v === 'string') {
    var s = v.replace(/^\s+|\s+$/g, '').toLowerCase();
    return s === 'true' || s === 'y' || s === 'yes' || s === '1' || s === 'o' || s === '공개' || s === 'checked' || s === '체크';
  }
  return false;
}

function dateText_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  }
  return cleanText_(v, 40);
}

function nowText_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

/* ────────────────────────────────────────────────────── 입력 데이터 읽기 ── */

/**
 * index.html은 본문을 JSON 문자열(text/plain)로 보냅니다.
 *  - e.postData.contents : "{\"nickname\":\"...\", ...}"
 *  - e.parameter         : application/x-www-form-urlencoded 로 보낸 경우 Apps Script가 자동 파싱
 * 둘 다 받을 수 있게 처리합니다.
 */
function readPayload_(e) {
  var raw = '';
  if (e && e.postData && typeof e.postData.contents === 'string') {
    raw = e.postData.contents;
  }

  if (raw) {
    // 1) JSON 문자열
    try {
      var parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return parsed;
      }
    } catch (err) {
      // JSON이 아니면 아래에서 폼 인코딩으로 시도
    }

    // 2) a=1&b=2 형태의 폼 인코딩 문자열
    if (raw.indexOf('=') !== -1) {
      var out = {};
      raw.split('&').forEach(function (pair) {
        if (!pair) { return; }
        var idx = pair.indexOf('=');
        var key = idx === -1 ? pair : pair.substring(0, idx);
        var val = idx === -1 ? '' : pair.substring(idx + 1);
        try {
          out[decodeURIComponent(key.replace(/\+/g, ' '))] =
            decodeURIComponent(val.replace(/\+/g, ' '));
        } catch (err2) {
          out[key] = val;
        }
      });
      if (Object.keys(out).length) { return out; }
    }
  }

  return (e && e.parameter) ? e.parameter : {};
}

function pick_(obj, keys) {
  if (!obj) { return undefined; }
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (Object.prototype.hasOwnProperty.call(obj, k) && obj[k] !== undefined && obj[k] !== null) {
      return obj[k];
    }
  }
  return undefined;
}

function truthy_(v) {
  if (v === true) { return true; }
  if (v === 1) { return true; }
  if (typeof v === 'string') {
    var s = v.replace(/^\s+|\s+$/g, '').toLowerCase();
    return s === 'true' || s === '1' || s === 'on' || s === 'yes' || s === 'y' || s === '동의';
  }
  return false;
}

/** 눈에 안 보이는 제어문자 제거 + 앞뒤 공백 정리 (+ 최대 길이 자르기) */
function cleanText_(v, max) {
  if (v === undefined || v === null) { return ''; }
  var s = String(v);
  s = s.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  s = s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '');
  s = s.replace(/^\s+|\s+$/g, '');
  if (max && s.length > max) {
    s = s.substring(0, max);
  }
  return s;
}

function normalize_(data) {
  data = data || {};
  return {
    nickname: cleanText_(pick_(data, ['nickname', 'nick']), MAX_NICKNAME),
    question: cleanText_(pick_(data, ['question', 'content', 'message']), 0), // 길이 초과는 validate에서 안내
    email: cleanText_(pick_(data, ['email', 'mail']), MAX_EMAIL),
    phone: cleanText_(pick_(data, ['phone', 'tel', 'contact']), MAX_PHONE),
    privacy: truthy_(pick_(data, ['privacy', 'consent_privacy', 'privacy_agree'])),
    ads: truthy_(pick_(data, ['ads', 'consent_ads', 'ads_agree', 'marketing'])),
    notifyBlog: truthy_(pick_(data, ['notify_blog', 'notifyBlog', 'salblog'])),
    notifyStory: truthy_(pick_(data, ['notify_story', 'notifyStory', 'salstory'])),
    notify: cleanText_(pick_(data, ['notify']), MAX_NOTIFY),
    publishPlaza: truthy_(pick_(data, ['publish_plaza', 'publishPlaza', 'plaza', '광장 공개', '광장공개'])),
    avatar: cleanText_(pick_(data, ['avatar', '캐릭터', 'character']), MAX_AVATAR)
  };
}

function validate_(letter) {
  if (!letter.question) {
    return '질문 내용이 비어 있어요.';
  }
  if (letter.question.length > MAX_QUESTION) {
    return '질문은 ' + MAX_QUESTION + '자 이내로 적어 주세요.';
  }
  /* v2.6: 이메일·휴대폰 번호는 모집 알림·광고성 소식 신청에만 쓰므로,
     알림·광고 수신을 신청한 경우에만 둘 중 하나를 필수로 확인합니다. */
  var wantsNotify = !!(letter.ads || letter.notifyBlog || letter.notifyStory || letter.notify);
  if (wantsNotify && !letter.email && !letter.phone) {
    return '모집 알림·소식을 신청하시면 이메일과 휴대폰 번호 중 하나를 적어 주세요.';
  }
  if (letter.email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(letter.email)) {
    return '이메일 주소 형식을 확인해 주세요.';
  }
  if (letter.phone && !/^[0-9+\-()\s]{8,20}$/.test(letter.phone)) {
    return '휴대폰 번호 형식을 확인해 주세요.';
  }
  if (!letter.privacy) {
    return '개인정보 수집·이용 동의가 필요해요.';
  }
  return '';
}

/** '='로 시작하는 글자가 수식으로 해석되지 않게 앞에 작은따옴표를 붙입니다. */
function cellSafe_(text) {
  if (!text) { return ''; }
  return text.charAt(0) === '=' ? "'" + text : text;
}

/* ───────────────────────────────────────────────────────── 응답 출력 ── */

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
