/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  세종대왕의 우리말 맞춤법 — Google Sheets 연동용 Apps Script (v1.0)
 * ═══════════════════════════════════════════════════════════════════════════
 *  준비 (처음 한 번만, 3단계)
 *   1) 구글 스프레드시트를 하나 만들고 → 상단 [확장 프로그램] → [Apps Script]
 *   2) 편집기의 기존 내용을 모두 지우고 이 코드를 그대로 붙여넣고 저장(Ctrl+S)
 *   3) 오른쪽 위 [배포] → [새 배포] → 톱니바퀴에서 유형 '웹 앱'
 *        · 설명: 우리말 맞춤법 시트 연동
 *        · 실행 계정: 나
 *        · 액세스 권한: 모든 사용자   ← 이렇게 해야 학생 태블릿·앱에서 저장돼요
 *      → [배포] → 권한 승인 → 나오는 웹 앱 URL(…/exec)을 복사
 *      → 앱의 ⚙️ 설정 → 📗 구글 스프레드시트 연동 → '웹 앱 URL' 칸에 붙여넣고 [연결 테스트]
 *
 *  ※ 코드를 고친 뒤에는 [배포] → [배포 관리] → 연필(수정) → 버전 '새 버전' → [배포]
 *     로 다시 배포해야 앱에 반영돼요. (같은 URL 그대로 써요)
 *
 *  보안 토큰을 쓰려면 아래 SECRET_TOKEN 에 원하는 문자열을 넣고,
 *  앱의 '보안 토큰' 칸에도 똑같이 넣어요. 비워 두면 토큰 없이 동작해요.
 * ═══════════════════════════════════════════════════════════════════════════
 */

var SECRET_TOKEN = '';       // 예: 'sjsheet-my-class-secret' — 비워 두면 토큰 검사 안 함
var SPREADSHEET_ID = '';     // 비워 두면 이 스크립트가 붙어 있는 구글 시트를 사용해요

var APP_NAME = 'sejong-spelling';
var APP_VERSION = '1.0';
var SHEET_NAMES = ['이번 판 요약', '학생별 기록', '자주 틀린 단어'];

/** 시트를 처음 만들 때 넣는 머리글. 앱이 headers 를 보내 주면 그 머리글을 먼저 써요. */
var DEFAULT_HEADERS = {
  '이번 판 요약': ['판 ID', '판 이름', '종류', '시험 코드', '학교', '학년', '반', '판 일시', '참여 학생', '평균 점수', '최고 점수', '최고 학생', '가장 많이 틀린 낱말', '저장 시각'],
  '학생별 기록': ['판 ID', '판 이름', '순위', '학교', '학년', '반', '번호', '이름', '맞힌 문항', '전체 문항', '정답률(%)', '힌트', '틀린 낱말', '시각', '비고', '저장 시각'],
  '자주 틀린 단어': ['판 ID', '판 이름', '순위', '바른 낱말', '자주 쓴 오답', '틀린 형태들', '틀린 횟수', '틀린 학생 수', '틀린 학생', '저장 시각']
};

/* ───────────────────────── 연결 테스트 (GET) ───────────────────────── */
function doGet(e) {
  return jsonOut_({
    ok: true,
    app: APP_NAME,
    version: APP_VERSION,
    sheets: SHEET_NAMES,
    tokenRequired: SECRET_TOKEN !== '',
    time: new Date().toISOString(),
    message: '세종대왕의 우리말 맞춤법 — 구글 시트 연동 서버가 살아 있어요.'
  });
}

/* ───────────────────────── 저장 · 연결 테스트 (POST) ─────────────────────────
 * 앱은 CORS 사전 요청(preflight)을 피하려고 Content-Type: text/plain 으로
 * JSON 문자열을 보내요. 그래서 e.postData.contents 를 JSON.parse 해서 읽어요.
 *   { action: 'ping', token: '...' }
 *   { action: 'saveRound', token: '...', roundId: 'exam:4321', savedAt: '...',
 *     overwrite: false,
 *     sheets: { '이번 판 요약': { headers: [...], rows: [[...]] },
 *               '학생별 기록': { headers: [...], rows: [[...]] },
 *               '자주 틀린 단어': { headers: [...], rows: [[...]] } } }
 */
function doPost(e) {
  try {
    var payload = parsePayload_(e);
    if (!payload || typeof payload !== 'object') {
      return jsonOut_({ ok: false, error: 'bad_request', message: '요청 내용(JSON)을 읽을 수 없어요.' });
    }
    if (SECRET_TOKEN !== '' && String(payload.token || '') !== String(SECRET_TOKEN)) {
      return jsonOut_({ ok: false, error: 'unauthorized', message: '보안 토큰이 맞지 않아요.' });
    }
    var action = String(payload.action || '').trim();
    if (action === 'ping') {
      return jsonOut_({
        ok: true,
        app: APP_NAME,
        version: APP_VERSION,
        sheets: SHEET_NAMES,
        tokenRequired: SECRET_TOKEN !== '',
        time: new Date().toISOString(),
        message: '연결 성공!'
      });
    }
    if (action === 'saveRound') {
      return jsonOut_(handleSaveRound_(payload));
    }
    return jsonOut_({ ok: false, error: 'unknown_action', message: '알 수 없는 요청이에요: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err && err.message ? err.message : err) });
  }
}

/* ───────────────────────── 시트에 판 저장 ───────────────────────── */
function handleSaveRound_(payload) {
  var roundId = String(payload.roundId || '').trim();
  var savedAt = String(payload.savedAt || new Date().toISOString());
  if (!roundId) {
    return { ok: false, error: 'missing_round_id', message: 'roundId가 없어요.' };
  }
  var ss = getSpreadsheet_();
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(30000);
    locked = true;
  } catch (lockErr) {
    return { ok: false, error: 'busy', message: '시트가 다른 저장을 처리 중이에요. 잠시 뒤 다시 시도해 주세요.' };
  }
  try {
    ensureSheets_(ss);
    /* 중복 방지: '이번 판 요약' 시트의 첫째 열(판 ID)에 같은 roundId 가 이미 있으면 덮어쓰지 않아요. */
    var summarySh = ss.getSheetByName(SHEET_NAMES[0]);
    var existing = findRoundRowNumbers_(summarySh, roundId);
    if (existing.length && !payload.overwrite) {
      return {
        ok: true, duplicated: true, roundId: roundId, savedAt: savedAt,
        sheets: SHEET_NAMES, added: {},
        message: '이미 시트에 저장된 판이에요 (같은 판 ID). 덮어쓰지 않았어요.'
      };
    }
    if (existing.length && payload.overwrite) {
      SHEET_NAMES.forEach(function (name) {
        var sh = ss.getSheetByName(name);
        if (sh) removeRoundRows_(sh, roundId);
      });
    }
    var added = {};
    var total = 0;
    SHEET_NAMES.forEach(function (name) {
      var sh = ss.getSheetByName(name);
      var spec = (payload.sheets && payload.sheets[name]) ? payload.sheets[name] : null;
      var rows = (spec && Array.isArray(spec.rows)) ? spec.rows : [];
      if (!rows.length) { added[name] = 0; return; }
      var width = Math.max(sh.getLastColumn() || 0, 1);
      var clean = rows.map(function (r) { return padRow_(r, width); });
      sh.getRange(sh.getLastRow() + 1, 1, clean.length, width).setValues(clean);
      added[name] = clean.length;
      total += clean.length;
    });
    return {
      ok: true, duplicated: false, roundId: roundId, savedAt: savedAt,
      sheets: SHEET_NAMES, added: added, totalRows: total,
      message: '저장 완료'
    };
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (releaseErr) {} }
  }
}

/* ───────────────────────── 도우미 ───────────────────────── */
function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function parsePayload_(e) {
  if (!e) return null;
  var raw = (e.postData && e.postData.contents != null) ? e.postData.contents : null;
  if (raw != null) {
    if (typeof raw === 'object') return raw;
    var s = String(raw).trim();
    if (s) {
      try { return JSON.parse(s); } catch (err) {}
    }
  }
  try {
    if (e.parameter && e.parameter.payload) return JSON.parse(String(e.parameter.payload));
  } catch (err2) {}
  return null;
}

function getSpreadsheet_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create('세종대왕의 우리말 맞춤법 기록');
  return ss;
}

function ensureSheets_(ss) {
  SHEET_NAMES.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      var headers = DEFAULT_HEADERS[name];
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      var head = sh.getRange(1, 1, 1, headers.length);
      head.setFontWeight('bold');
      head.setBackground('#F6E7C8');
      head.setFontColor('#5A2A1A');
      sh.setFrozenRows(1);
    }
  });
}

function findRoundRowNumbers_(sh, roundId) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 1).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === roundId) out.push(i + 2);
  }
  return out;
}

function removeRoundRows_(sh, roundId) {
  var rows = findRoundRowNumbers_(sh, roundId);
  for (var i = rows.length - 1; i >= 0; i--) sh.deleteRow(rows[i]);
}

function padRow_(row, width) {
  var out = [];
  var src = Array.isArray(row) ? row : [row];
  for (var i = 0; i < width; i++) {
    var v = i < src.length ? src[i] : '';
    out.push(v == null ? '' : v);
  }
  return out;
}

/* ───────────────────────── 편집기에서 직접 실행해 보는 함수 ─────────────────────────
 * Apps Script 편집기에서 setup 을 한 번 실행하면 시트 3개와 머리글이 미리 만들어져요. (선택)
 */
function setup() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  return '시트 3개 준비 완료: ' + SHEET_NAMES.join(', ');
}

function testPing() {
  var res = doPost({ postData: { contents: JSON.stringify({ action: 'ping', token: SECRET_TOKEN }) } });
  return res.getContent();
}
