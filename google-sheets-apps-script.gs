/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  세종대왕의 우리말 맞춤법 — Google Sheets 연동용 Apps Script (v1.1 · v10.8-off)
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
 *  ※ v1.1 (v10.8-off)에서 달라진 점
 *     · 시험이나 실력 테스트를 치르지 않아도 학생 현황을 저장할 수 있어요.
 *       - 앱이 type:'snapshot' (action:'saveSnapshot') 요청을 보내면
 *         '학생현황' 시트를 학교·학년·반·번호·이름 기준으로 추가/갱신(upsert)하고
 *         '오답TOP10' 시트를 최신 내용으로 다시 써요.
 *     · 기존 시험 판 저장(saveRound)과 시트 3개('이번 판 요약'·'학생별 기록'·'자주 틀린 단어')는
 *       그대로 호환돼요.
 *
 *  보안 토큰을 쓰려면 아래 SECRET_TOKEN 에 원하는 문자열을 넣고,
 *  앱의 '보안 토큰' 칸에도 똑같이 넣어요. 비워 두면 토큰 없이 동작해요.
 * ═══════════════════════════════════════════════════════════════════════════
 */

var SECRET_TOKEN = '';       // 예: 'sjsheet-my-class-secret' — 비워 두면 토큰 검사 안 함
var SPREADSHEET_ID = '';     // 비워 두면 이 스크립트가 붙어 있는 구글 시트를 사용해요

var APP_NAME = 'sejong-spelling';
var APP_VERSION = '1.1';

/* 기존 시험 판 저장(saveRound)이 쓰는 시트 3개 — 이름과 순서를 바꾸지 마세요. */
var SHEET_NAMES = ['이번 판 요약', '학생별 기록', '자주 틀린 단어'];
/* v1.1: 시험 없이 저장하는 전체 현황(snapshot)이 쓰는 시트 2개 */
var SNAPSHOT_SHEET_NAMES = ['학생현황', '오답TOP10'];
var ALL_SHEET_NAMES = SHEET_NAMES.concat(SNAPSHOT_SHEET_NAMES);

/** 시트를 처음 만들 때 넣는 머리글. 앱이 headers 를 보내 주면 그 머리글을 먼저 써요. */
var DEFAULT_HEADERS = {
  '이번 판 요약': ['판 ID', '판 이름', '종류', '시험 코드', '학교', '학년', '반', '판 일시', '참여 학생', '평균 점수', '최고 점수', '최고 학생', '가장 많이 틀린 낱말', '저장 시각'],
  '학생별 기록': ['판 ID', '판 이름', '순위', '학교', '학년', '반', '번호', '이름', '맞힌 문항', '전체 문항', '정답률(%)', '힌트', '틀린 낱말', '시각', '비고', '저장 시각'],
  '자주 틀린 단어': ['판 ID', '판 이름', '순위', '바른 낱말', '자주 쓴 오답', '틀린 형태들', '틀린 횟수', '틀린 학생 수', '틀린 학생', '저장 시각'],
  '학생현황': ['학교', '학년', '반', '번호', '이름', '총점', '배우기(쌍)', '빈칸 정답', '쓰기 정답', '오답 낱말', '오답 졸업', '도장 수', '획득 도장', '최근 활동', '저장 시각'],
  '오답TOP10': ['순위', '바른 낱말', '자주 쓴 오답', '틀린 횟수', '틀린 학생 수', '틀린 학생', '저장 시각']
};

/* ───────────────────────── 연결 테스트 (GET) ───────────────────────── */
function doGet(e) {
  return jsonOut_({
    ok: true,
    app: APP_NAME,
    version: APP_VERSION,
    sheets: ALL_SHEET_NAMES,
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
 *   { action: 'saveSnapshot', type: 'snapshot', token: '...', sentAt: '...',
 *     school: '전주부설초', grade: 2, classNum: '1',
 *     students: [{ num, name, school, grade, classNum, points, learned, quizCorrect,
 *                  writeCorrect, wrong, graduated, stampCount, stamps: [...], lastActiveAt }],
 *     wrongTop10: [{ rank, word, wrong, grade, count, students, names: [...] }] }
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
        sheets: ALL_SHEET_NAMES,
        tokenRequired: SECRET_TOKEN !== '',
        time: new Date().toISOString(),
        message: '연결 성공!'
      });
    }
    if (action === 'saveRound') {
      return jsonOut_(handleSaveRound_(payload));
    }
    /* v1.1: 시험 없이 저장하는 전체 현황 — type:'snapshot' 만 와도 처리해요 */
    if (action === 'saveSnapshot' || payload.type === 'snapshot') {
      return jsonOut_(handleSaveSnapshot_(payload));
    }
    return jsonOut_({ ok: false, error: 'unknown_action', message: '알 수 없는 요청이에요: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err && err.message ? err.message : err) });
  }
}

/* ───────────────────────── 시트에 판 저장 (기존 saveRound — 그대로 호환) ───────────────────────── */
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

/* ───────────────────────── v1.1: 전체 현황(snapshot) 저장 · 학생현황 upsert + 오답TOP10 갱신 ─────────────────────────
 * · 시험/테스트 판이 0개여도 학생마다 '학생현황' 시트에 한 줄씩 만들어요.
 * · 이미 있는 학생은 (학교·학년·반·번호·이름) 이 같으면 새 줄을 또 만들지 않고 그 줄을 갱신해요.
 * · '오답TOP10' 시트는 저장할 때마다 머리글 아래를 지우고 최신 TOP 10 으로 다시 써요.
 */
function handleSaveSnapshot_(payload) {
  var sentAt = String(payload.sentAt || new Date().toISOString());
  var students = Array.isArray(payload.students) ? payload.students : [];
  var wrongTop10 = Array.isArray(payload.wrongTop10) ? payload.wrongTop10 : [];
  var snapSchool = String(payload.school || '').trim();
  var snapGrade = (payload.grade == null) ? '' : String(payload.grade).trim();
  var snapClass = (payload.classNum == null) ? '' : String(payload.classNum).trim();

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

    /* ① 학생현황 — 학교·학년·반·번호·이름 기준 upsert */
    var listSh = ss.getSheetByName('학생현황');
    var listCols = headerColumns_(listSh, '학생현황');
    var rowOfKey = {};
    var lastRow = listSh.getLastRow();
    if (lastRow >= 2) {
      var vals = listSh.getRange(2, 1, lastRow - 1, listCols.width).getValues();
      for (var i = 0; i < vals.length; i++) {
        var k0 = snapshotRowKey_(vals[i], listCols.col);
        if (k0) rowOfKey[k0] = i + 2;
      }
    }
    var added = 0, updated = 0, toAppend = [];
    students.forEach(function (st) {
      if (!st || typeof st !== 'object') return;
      var recSchool = String(st.school || snapSchool || '').trim();
      var recGrade = (st.grade == null || st.grade === '') ? snapGrade : String(st.grade).trim();
      var recClass = (st.classNum == null || st.classNum === '') ? snapClass : String(st.classNum).trim();
      var num = String(st.num == null ? '' : st.num).trim();
      var name = String(st.name == null ? '' : st.name).trim();
      if (!num && !name) return;
      var key = [recSchool, recGrade, recClass, num, name].join('|');
      var obj = {
        '학교': recSchool, '학년': recGrade, '반': recClass, '번호': num, '이름': name,
        '총점': numOrZero_(st.points), '배우기(쌍)': numOrZero_(st.learned),
        '빈칸 정답': numOrZero_(st.quizCorrect), '쓰기 정답': numOrZero_(st.writeCorrect),
        '오답 낱말': numOrZero_(st.wrong), '오답 졸업': numOrZero_(st.graduated),
        '도장 수': numOrZero_(st.stampCount),
        '획득 도장': Array.isArray(st.stamps) ? st.stamps.join(', ') : String(st.stamps || ''),
        '최근 활동': st.lastActiveAt || '',
        '저장 시각': sentAt
      };
      var arr = rowToHeaderOrder_(obj, listCols.header);
      if (rowOfKey[key]) {
        listSh.getRange(rowOfKey[key], 1, 1, listCols.width).setValues([arr]);
        updated++;
      } else {
        toAppend.push(arr);
        rowOfKey[key] = 0;   /* 같은 요청 안에서 같은 학생이 또 나와도 새 줄을 두 번 만들지 않아요 */
        added++;
      }
    });
    if (toAppend.length) {
      listSh.getRange(listSh.getLastRow() + 1, 1, toAppend.length, listCols.width).setValues(toAppend);
    }

    /* ② 오답TOP10 — 머리글 아래를 지우고 최신 TOP 10 다시 쓰기 */
    var topSh = ss.getSheetByName('오답TOP10');
    var topCols = headerColumns_(topSh, '오답TOP10');
    if (topSh.getLastRow() > 1) {
      topSh.getRange(2, 1, topSh.getLastRow() - 1, topCols.width).clearContent();
    }
    var topRows = wrongTop10.slice(0, 10).map(function (w, idx) {
      var wObj = {
        '순위': Number(w && w.rank) || (idx + 1),
        '바른 낱말': String((w && w.word) || '').trim(),
        '자주 쓴 오답': String((w && w.wrong) || '').trim(),
        '틀린 횟수': numOrZero_(w && w.count),
        '틀린 학생 수': numOrZero_(w && w.students),
        '틀린 학생': Array.isArray(w && w.names) ? w.names.join(', ') : String((w && w.names) || ''),
        '저장 시각': sentAt
      };
      return rowToHeaderOrder_(wObj, topCols.header);
    });
    if (topRows.length) {
      topSh.getRange(2, 1, topRows.length, topCols.width).setValues(topRows);
    }

    return {
      ok: true, type: 'snapshot', snapshotId: String(payload.snapshotId || ''), sentAt: sentAt,
      sheets: ALL_SHEET_NAMES, students: students.length, added: added, updated: updated,
      wrongTop10: topRows.length,
      message: '저장 완료 — 학생 ' + added + '명 추가 · ' + updated + '명 갱신 · 오답 TOP ' + topRows.length + '개'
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
  ALL_SHEET_NAMES.forEach(function (name) {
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

/* 머리글 줄을 읽어 열 번호를 찾아요. 빠진 머리글이 있으면 줄 끝에 덧붙여요. */
function headerColumns_(sh, name) {
  var def = DEFAULT_HEADERS[name] || [];
  var width = Math.max(sh.getLastColumn(), 1);
  var head = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var have = {};
  head.forEach(function (h) { if (h) have[h] = true; });
  var missing = def.filter(function (h) { return !have[h]; });
  if (missing.length) {
    if (sh.getLastRow() === 0 || (head.length === 1 && !head[0])) {
      sh.getRange(1, 1, 1, def.length).setValues([def]);
      width = def.length; head = def.slice();
    } else {
      sh.getRange(1, width + 1, 1, missing.length).setValues([missing]);
      width = width + missing.length; head = head.concat(missing);
    }
  }
  var col = {};
  head.forEach(function (h, i) { if (h && !col[h]) col[h] = i + 1; });
  return { width: Math.max(sh.getLastColumn() || 0, width, 1), header: head, col: col };
}

function rowToHeaderOrder_(obj, header) {
  return header.map(function (h) {
    var v = obj[String(h).trim()];
    return v == null ? '' : v;
  });
}

function numOrZero_(v) {
  var n = Number(v);
  return isFinite(n) ? n : 0;
}

/* 학생현황 시트의 한 줄에서 upsert 기준 키(학교|학년|반|번호|이름)를 만들어요. */
function snapshotRowKey_(row, col) {
  function cell(name) {
    var c = col[name];
    if (!c) return '';
    var v = row[c - 1];
    return String(v == null ? '' : v).trim();
  }
  var num = cell('번호'), name = cell('이름');
  if (!num && !name) return '';
  return [cell('학교'), cell('학년'), cell('반'), num, name].join('|');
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
 * Apps Script 편집기에서 setup 을 한 번 실행하면 시트 5개와 머리글이 미리 만들어져요. (선택)
 */
function setup() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  return '시트 ' + ALL_SHEET_NAMES.length + '개 준비 완료: ' + ALL_SHEET_NAMES.join(', ');
}

function testPing() {
  var res = doPost({ postData: { contents: JSON.stringify({ action: 'ping', token: SECRET_TOKEN }) } });
  return res.getContent();
}
