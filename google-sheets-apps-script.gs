/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  세종대왕의 우리말 맞춤법 — Google Sheets 연동용 Apps Script (v2.0 · v10.9-off)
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
 *  ※ 시트를 새로고침(F5)하면 상단 메뉴에 [👑 우리말 맞춤법] 이 생겨요.
 *     메뉴가 안 보이면 새로고침을 한 번 해 주세요. (onOpen 메뉴)
 *
 *  ── v2.0 (v10.9-off)에서 새로 붙은 것 ─────────────────────────────────────
 *   [신규 1] 월별 자동 누적 — '_기록_YYYY-MM' 탭 (Asia/Seoul 기준, 예: _기록_2027-01)
 *        · saveRound(우리말 과거시험 판) 나 saveSnapshot(전체 현황) 이 오면
 *          그 달의 '_기록_YYYY-MM' 탭을 자동으로 만들고 누적 행을 append 해요.
 *          (기록시각, 유형, 학교, 학년, 반, 번호, 이름, 총점, 배우기, 빈칸, 쓰기,
 *           오답, 졸업, 연습건수, 도장수)
 *          · 유형 '현황' = 전체 현황(snapshot) 저장 행 — 총점은 앱의 누적 점수
 *          · 유형 '시험' = 우리말 과거시험 판(saveRound) 행 — 총점은 그 판에서 맞힌 문항 수
 *   [신규 2] '연습기록' 탭 — snapshot 의 recentSentences(연습하기: 문장 따라 쓰기·문장 만들기)를
 *        중복 없이 누적해요. (시각, 번호, 이름, 낱말, 모드, 작성 문장)
 *        같은 (시각·이름·낱말·모드) 행이 이미 있으면 건너뛰어요.
 *   [신규 3] 상단 메뉴 [👑 우리말 맞춤법]
 *        · 📊 우리반 대시보드 만들기 / 갱신  → setupDashboard()
 *            - '_대쉬보드_집계' 탭: 학생현황·오답TOP10·연습기록·_기록_YYYY-MM 기반 수식 집계
 *            - '우리반 대시보드' 탭: 격자선 숨김 · KPI 스코어카드 4장 +
 *              2×2 차트 4종(콤보·도넛·세로 막대·가로 막대) 자동 생성
 *        · 🗂️ 기본 시트 준비  → setup()
 *
 *  ── v1.1 그대로 100% 호환 ───────────────────────────────────────────────
 *   · saveRound : '이번 판 요약' · '학생별 기록' · '자주 틀린 단어' 3개 탭 + 같은 roundId 중복 방지 + overwrite
 *   · saveSnapshot : '학생현황'(학교·학년·반·번호·이름 기준 upsert) · '오답TOP10'(지우고 최신 TOP 10 다시 쓰기)
 *   · SECRET_TOKEN 검사 · doGet(ping) · Content-Type: text/plain JSON 본문 그대로
 *
 *  보안 토큰을 쓰려면 아래 SECRET_TOKEN 에 원하는 문자열을 넣고,
 *  앱의 '보안 토큰' 칸에도 똑같이 넣어요. 비워 두면 토큰 없이 동작해요.
 * ═══════════════════════════════════════════════════════════════════════════
 */

var SECRET_TOKEN = '';       // 예: 'sjsheet-my-class-secret' — 비워 두면 토큰 검사 안 함
var SPREADSHEET_ID = '';     // 비워 두면 이 스크립트가 붙어 있는 구글 시트를 사용해요

var APP_NAME = 'sejong-spelling';
var APP_VERSION = '2.0';
var TZ = 'Asia/Seoul';

/* 기존 시험 판 저장(saveRound)이 쓰는 시트 3개 — 이름과 순서를 바꾸지 마세요. */
var SHEET_NAMES = ['이번 판 요약', '학생별 기록', '자주 틀린 단어'];
/* v1.1: 시험 없이 저장하는 전체 현황(snapshot)이 쓰는 시트 + v2.0 연습기록 */
var SNAPSHOT_SHEET_NAMES = ['학생현황', '오답TOP10', '연습기록'];
var PRACTICE_SHEET = '연습기록';
var ALL_SHEET_NAMES = SHEET_NAMES.concat(SNAPSHOT_SHEET_NAMES);

/* v2.0: 월별 자동 누적 탭 · 대시보드 관련 이름 */
var MONTH_SHEET_PREFIX = '_기록_';
var AGG_SHEET = '_대쉬보드_집계';
var DASH_SHEET = '우리반 대시보드';
var MENU_NAME = '👑 우리말 맞춤법';

/* v2.0: 월별 누적 탭 머리글 15칸 — 순서를 바꾸지 마세요. */
var MONTH_HEADERS = ['기록시각', '유형', '학교', '학년', '반', '번호', '이름', '총점', '배우기', '빈칸', '쓰기', '오답', '졸업', '연습건수', '도장수'];

/* 대시보드 팔레트 — 연파스텔 배경 + 딥네이비 + 민트그린 */
var PALETTE = {
  bg: '#F7F8FF',
  card: '#FFFFFF',
  navy: '#2F618B',
  deep: '#0F4973',
  mint: '#3EC08A',
  soft: '#EAF1FA',
  line: '#C9D8EA',
  sub: '#5B6B82',
  ink: '#1F2D3D'
};

/** 시트를 처음 만들 때 넣는 머리글. 앱이 headers 를 보내 주면 그 머리글을 먼저 써요. */
var DEFAULT_HEADERS = {
  '이번 판 요약': ['판 ID', '판 이름', '종류', '시험 코드', '학교', '학년', '반', '판 일시', '참여 학생', '평균 점수', '최고 점수', '최고 학생', '가장 많이 틀린 낱말', '저장 시각'],
  '학생별 기록': ['판 ID', '판 이름', '순위', '학교', '학년', '반', '번호', '이름', '맞힌 문항', '전체 문항', '정답률(%)', '힌트', '틀린 낱말', '시각', '비고', '저장 시각'],
  '자주 틀린 단어': ['판 ID', '판 이름', '순위', '바른 낱말', '자주 쓴 오답', '틀린 형태들', '틀린 횟수', '틀린 학생 수', '틀린 학생', '저장 시각'],
  '학생현황': ['학교', '학년', '반', '번호', '이름', '총점', '배우기(쌍)', '빈칸 정답', '쓰기 정답', '오답 낱말', '오답 졸업', '도장 수', '획득 도장', '최근 활동', '저장 시각'],
  '오답TOP10': ['순위', '바른 낱말', '자주 쓴 오답', '틀린 횟수', '틀린 학생 수', '틀린 학생', '저장 시각'],
  '연습기록': ['시각', '번호', '이름', '낱말', '모드', '작성 문장']
};

/* ───────────────────────── 시트 메뉴 (v2.0) ───────────────────────── */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu(MENU_NAME)
      .addItem('📊 우리반 대시보드 만들기 / 갱신', 'setupDashboard')
      .addItem('🗂️ 기본 시트 준비', 'setup')
      .addToUi();
  } catch (err) {
    /* 편집기에서 직접 실행할 때처럼 UI 가 없으면 조용히 넘어가요. */
  }
}

/* ───────────────────────── 연결 테스트 (GET) ───────────────────────── */
function doGet(e) {
  return jsonOut_({
    ok: true,
    app: APP_NAME,
    version: APP_VERSION,
    sheets: ALL_SHEET_NAMES,
    tokenRequired: SECRET_TOKEN !== '',
    time: new Date().toISOString(),
    dashboard: true,
    features: ['monthlyLog', 'practiceLog', 'dashboard', 'menu'],
    message: '세종대왕의 우리말 맞춤법 — 구글 시트 연동 서버 v' + APP_VERSION + ' 가 살아 있어요.'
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
 *                  writeCorrect, wrong, graduated, stampCount, stamps: [...], practiceCount,
 *                  recentSentences: [...], lastActiveAt }],
 *     wrongTop10: [{ rank, word, wrong, grade, count, students, names: [...] }],
 *     recentSentences: [{ num, name, mode: 'trace'|'make', itemId, word, text, createdAt }] }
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
        dashboard: true,
        features: ['monthlyLog', 'practiceLog', 'dashboard', 'menu'],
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

/* ───────────────────────── 시트에 판 저장 (기존 saveRound — 그대로 호환 + v2.0 월별 누적) ───────────────────────── */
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

    /* v2.0: 이 판을 그 달의 '_기록_YYYY-MM' 탭에도 누적해요. (유형 '시험') */
    var monthAdded = 0, monthSheetName = '';
    try {
      var roundMonthRows = monthRowsFromRound_(payload.sheets && payload.sheets['학생별 기록'], savedAt);
      if (roundMonthRows.length) {
        var mr = appendMonthRows_(ss, monthKeyOf_(savedAt), roundMonthRows);
        monthAdded = mr.added;
        monthSheetName = mr.sheet;
      }
    } catch (monthErr) {
      /* 월별 기록은 부가 기능 — 실패해도 기존 저장 결과는 그대로 돌려줘요. */
    }

    return {
      ok: true, duplicated: false, roundId: roundId, savedAt: savedAt,
      sheets: SHEET_NAMES, added: added, totalRows: total,
      monthSheet: monthSheetName, monthRows: monthAdded,
      message: '저장 완료' + (monthAdded ? ' · ' + monthSheetName + ' 에 ' + monthAdded + '줄 누적' : '')
    };
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (releaseErr) {} }
  }
}

/* ───────────────────────── v1.1: 전체 현황(snapshot) 저장 · 학생현황 upsert + 오답TOP10 갱신
 * v2.0: + 월별 '_기록_YYYY-MM' 누적(유형 '현황') + '연습기록' 탭(중복 없이 누적)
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

    /* ③ v2.0: 월별 '_기록_YYYY-MM' 누적 (유형 '현황') */
    var monthAdded = 0, monthSheetName = '';
    try {
      var monthRows = monthRowsFromSnapshot_(students, {
        sentAt: sentAt, school: snapSchool, grade: snapGrade, classNum: snapClass
      });
      if (monthRows.length) {
        var mr = appendMonthRows_(ss, monthKeyOf_(sentAt), monthRows);
        monthAdded = mr.added;
        monthSheetName = mr.sheet;
      }
    } catch (monthErr) {
      /* 월별 기록은 부가 기능 — 실패해도 학생현황·오답TOP10 저장 결과는 그대로 돌려줘요. */
    }

    /* ④ v2.0: '연습기록' 탭 — recentSentences 를 중복 없이 누적 */
    var practiceAdded = 0, practiceSkipped = 0;
    try {
      var recentSentences = Array.isArray(payload.recentSentences) ? payload.recentSentences : [];
      var pr = appendPracticeRecords_(ss, recentSentences, sentAt);
      practiceAdded = pr.added;
      practiceSkipped = pr.skipped;
    } catch (prErr) {
      /* 연습기록도 부가 기능 — 실패해도 나머지 저장 결과는 그대로 돌려줘요. */
    }

    return {
      ok: true, type: 'snapshot', snapshotId: String(payload.snapshotId || ''), sentAt: sentAt,
      sheets: ALL_SHEET_NAMES, students: students.length, added: added, updated: updated,
      wrongTop10: topRows.length,
      monthSheet: monthSheetName, monthRows: monthAdded,
      practiceAdded: practiceAdded, practiceSkipped: practiceSkipped,
      message: '저장 완료 — 학생 ' + added + '명 추가 · ' + updated + '명 갱신 · 오답 TOP ' + topRows.length + '개'
        + (monthAdded ? ' · ' + monthSheetName + ' ' + monthAdded + '줄' : '')
        + (practiceAdded ? ' · 연습기록 ' + practiceAdded + '줄' : '')
    };
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (releaseErr) {} }
  }
}

/* ═════════════════════ v2.0: 월별 자동 누적 (_기록_YYYY-MM) ═════════════════════ */
function monthSheetName_(monthKey) {
  return MONTH_SHEET_PREFIX + String(monthKey || '');
}

/* Asia/Seoul 기준 'YYYY-MM' — 예: '2027-01' */
function monthKeyOf_(value) {
  var d = toDate_(value);
  return kstFormat_(d, 'yyyy-MM');
}

function isMonthSheetName_(name) {
  return /^_기록_\d{4}-\d{2}$/.test(String(name || ''));
}

function listMonthSheets_(ss) {
  var names = [];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var n = sheets[i].getName();
    if (isMonthSheetName_(n)) names.push(n);
  }
  names.sort();
  return names;
}

/* 그 달의 '_기록_YYYY-MM' 탭을 (없으면) 만들고 머리글 15칸을 넣어요. */
function ensureMonthSheet_(ss, monthKey) {
  var name = monthSheetName_(monthKey);
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, MONTH_HEADERS.length).setValues([MONTH_HEADERS]);
    var head = sh.getRange(1, 1, 1, MONTH_HEADERS.length);
    head.setFontWeight('bold');
    head.setBackground('#DCE8F5');
    head.setFontColor(PALETTE.deep);
    sh.setFrozenRows(1);
  }
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor(PALETTE.navy); } catch (e0) {}
  return sh;
}

/* 월별 누적 행을 append 하고 { sheet, added } 를 돌려줘요. */
function appendMonthRows_(ss, monthKey, rows) {
  var name = monthSheetName_(monthKey);
  if (!rows || !rows.length) return { sheet: name, added: 0 };
  var sh = ensureMonthSheet_(ss, monthKey);
  var width = Math.max(sh.getLastColumn() || 0, MONTH_HEADERS.length);
  var clean = rows.map(function (r) { return padRow_(r, width); });
  sh.getRange(sh.getLastRow() + 1, 1, clean.length, width).setValues(clean);
  return { sheet: name, added: clean.length };
}

/* snapshot(students[]) → 월별 누적 행들 (유형 '현황') */
function monthRowsFromSnapshot_(students, opts) {
  opts = opts || {};
  var when = kstFormat_(opts.sentAt || new Date(), 'yyyy-MM-dd HH:mm:ss');
  var out = [];
  (students || []).forEach(function (st) {
    if (!st || typeof st !== 'object') return;
    var name = String(st.name == null ? '' : st.name).trim();
    var num = String(st.num == null ? '' : st.num).trim();
    if (!num && !name) return;
    var school = String(st.school || opts.school || '').trim();
    var grade = (st.grade == null || st.grade === '') ? String(opts.grade || '').trim() : String(st.grade).trim();
    var classNum = (st.classNum == null || st.classNum === '') ? String(opts.classNum || '').trim() : String(st.classNum).trim();
    out.push([
      when, '현황', school, grade, classNum, num, name,
      numOrZero_(st.points), numOrZero_(st.learned), numOrZero_(st.quizCorrect), numOrZero_(st.writeCorrect),
      numOrZero_(st.wrong), numOrZero_(st.graduated),
      numOrZero_(st.practiceCount),
      numOrZero_(st.stampCount)
    ]);
  });
  return out;
}

/* saveRound 의 '학생별 기록' rows → 월별 누적 행들 (유형 '시험', 총점=맞힌 문항 수) */
function monthRowsFromRound_(spec, savedAt) {
  var rows = (spec && Array.isArray(spec.rows)) ? spec.rows : [];
  if (!rows.length) return [];
  var headers = (spec && Array.isArray(spec.headers) && spec.headers.length) ? spec.headers : DEFAULT_HEADERS['학생별 기록'];
  var col = {};
  headers.forEach(function (h, i) { col[String(h == null ? '' : h).trim()] = i; });
  function cell(row, name) {
    var i = col[name];
    if (i == null) return '';
    var v = row[i];
    return v == null ? '' : v;
  }
  var when = kstFormat_(savedAt || new Date(), 'yyyy-MM-dd HH:mm:ss');
  var out = [];
  rows.forEach(function (r) {
    if (!Array.isArray(r)) return;
    var name = String(cell(r, '이름')).trim();
    var num = String(cell(r, '번호')).trim();
    if (!name && !num) return;
    var wrongWords = String(cell(r, '틀린 낱말')).trim();
    var wrongN = wrongWords ? wrongWords.split(/[,;·\/]/).filter(function (s) { return String(s).trim() !== ''; }).length : 0;
    out.push([
      when, '시험', String(cell(r, '학교')).trim(), String(cell(r, '학년')).trim(), String(cell(r, '반')).trim(),
      num, name,
      numOrZero_(cell(r, '맞힌 문항')), '', '', '', wrongN, '', '', ''
    ]);
  });
  return out;
}

/* ═════════════════════ v2.0: 연습기록 탭 (중복 없이 누적) ═════════════════════ */
function practiceModeLabel_(mode) {
  return (String(mode || '') === 'make') ? '문장 만들기' : '따라 쓰기';
}

/* 중복 판별 키 — 시트에 저장된 (시각·이름·낱말·모드) 로 만들어요. */
function practiceRowKey_(when, name, word, modeLabel) {
  return [String(when == null ? '' : when).trim(),
    String(name == null ? '' : name).trim(),
    String(word == null ? '' : word).trim(),
    String(modeLabel == null ? '' : modeLabel).trim()].join('\u0001');
}

/* recentSentences 를 '연습기록' 탭에 중복 없이 append → { added, skipped, sheet } */
function appendPracticeRecords_(ss, sentences, sentAtFallback) {
  var list = Array.isArray(sentences) ? sentences : [];
  if (!list.length) return { added: 0, skipped: 0, sheet: PRACTICE_SHEET };
  var sh = ss.getSheetByName(PRACTICE_SHEET);
  if (!sh) sh = ss.insertSheet(PRACTICE_SHEET);
  var cols = headerColumns_(sh, PRACTICE_SHEET);
  var seen = {};
  var last = sh.getLastRow();
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, cols.width).getValues();
    for (var i = 0; i < vals.length; i++) {
      var row = vals[i];
      var k = practiceRowKey_(pieceAt_(row, cols.col, '시각'), pieceAt_(row, cols.col, '이름'),
        pieceAt_(row, cols.col, '낱말'), pieceAt_(row, cols.col, '모드'));
      seen[k] = true;
    }
  }
  var toAppend = [], added = 0, skipped = 0, seenId = {};
  list.forEach(function (e) {
    if (!e || typeof e !== 'object') return;
    var name = String(e.name == null ? '' : e.name).trim();
    var word = String(e.word == null ? '' : e.word).trim();
    var text = String(e.text == null ? '' : e.text);
    if (!name && !word && !text) return;
    var modeLabel = practiceModeLabel_(e.mode);
    var when = kstFormat_(e.createdAt || sentAtFallback || new Date(), 'yyyy-MM-dd HH:mm:ss');
    var key = practiceRowKey_(when, name, word, modeLabel);
    /* 같은 요청 안에서 두 번 나와도 한 줄만 */
    var idKey = e.id ? ('id:' + String(e.id)) : '';
    if (seen[key] || (idKey && seenId[idKey])) { skipped++; return; }
    seen[key] = true;
    if (idKey) seenId[idKey] = true;
    toAppend.push([
      when,
      String(e.num == null ? '' : e.num).trim(),
      name, word, modeLabel, text
    ]);
    added++;
  });
  if (toAppend.length) {
    var width = Math.max(sh.getLastColumn() || 0, cols.width);
    var clean = toAppend.map(function (r) { return padRow_(r, width); });
    sh.getRange(sh.getLastRow() + 1, 1, clean.length, width).setValues(clean);
  }
  return { added: added, skipped: skipped, sheet: PRACTICE_SHEET };
}

function pieceAt_(row, col, name) {
  var c = col[name];
  if (!c) return '';
  var v = row[c - 1];
  return v == null ? '' : v;
}

/* ═════════════════════ v2.0: 원클릭 대시보드 (setupDashboard) ═════════════════════ */
function setupDashboard() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var nowText = kstFormat_(new Date(), 'yyyy-MM-dd HH:mm');
  ensureMonthSheet_(ss, monthKeyOf_(new Date()));
  var monthSheets = listMonthSheets_(ss);
  buildAggregateSheet_(ss, nowText, monthSheets);
  var chartCount = buildDashboardSheet_(ss, nowText);
  return '👑 우리반 대시보드를 만들었어요 — KPI 스코어카드 4장 + 차트 ' + chartCount + '종 (' + DASH_SHEET + ' · ' + AGG_SHEET + ')';
}

/* '_대쉬보드_집계' — 수식으로만 채워요. */
function buildAggregateSheet_(ss, nowText, monthSheets) {
  var sh = ss.getSheetByName(AGG_SHEET);
  if (!sh) sh = ss.insertSheet(AGG_SHEET);
  try { if (typeof sh.clear === 'function') sh.clear(); } catch (e0) {}
  try { if (typeof sh.setHiddenGridlines === 'function') sh.setHiddenGridlines(false); } catch (e1) {}
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor('#8FA8BF'); } catch (e2) {}
  try {
    sh.setColumnWidth(1, 230); sh.setColumnWidth(2, 140); sh.setColumnWidth(3, 140); sh.setColumnWidth(4, 120);
  } catch (e3) {}

  var months = (monthSheets || []).slice();
  var monthRows = [];
  for (var i = 0; i < months.length; i++) {
    var m = months[i];
    var q = "'" + m + "'";
    monthRows.push([
      m.replace(MONTH_SHEET_PREFIX, ''),
      '=IFERROR(COUNTA(' + q + '!$A$2:$A),0)',
      '=IFERROR(ROUND(AVERAGEIF(' + q + '!$B$2:$B,"현황",' + q + '!$H$2:$H),1),0)',
      '=IFERROR(SUMIF(' + q + '!$B$2:$B,"현황",' + q + '!$M$2:$M),0)'
    ]);
  }

  var grid = [];
  function put(rowNo, arr) { grid[rowNo - 1] = arr; }   /* 1-based rowNo */

  put(1, ['📊 우리반 대시보드 집계표 — 자동 계산 (수식은 그대로 두세요)', '', '', '']);
  put(2, ['갱신 시각', nowText, '', '']);

  put(4, ['① 핵심 지표 (KPI)', '', '', '']);
  put(5, ['항목', '값', '기준', '']);
  put(6, ['참여 학생 수', "=IFERROR(COUNTA('학생현황'!$E$2:$E),0)", '학생현황 · 이름 칸', '']);
  put(7, ['학급 평균 점수', "=IFERROR(ROUND(AVERAGE('학생현황'!$F$2:$F),1),0)", '학생현황 · 총점 평균', '']);
  put(8, ['총 연습 문장 수', "=IFERROR(COUNTA('연습기록'!$F$2:$F),0)", '연습기록 · 작성 문장', '']);
  put(9, ['획득 도장 합계', "=IFERROR(SUM('학생현황'!$L$2:$L),0)", '학생현황 · 도장 수 합계', '']);

  put(11, ['② 월별 학습량 · 평균 점수  (월별 _기록_YYYY-MM 탭에서 집계)', '', '', '']);
  put(12, ['월', '기록 건수', '평균 점수', '오답 졸업']);
  for (var r = 0; r < monthRows.length; r++) put(13 + r, monthRows[r]);
  if (!monthRows.length) put(13, ['(아직 월별 기록이 없어요)', 0, 0, 0]);
  var monthLastRow = 13 + Math.max(1, monthRows.length) - 1;

  put(30, ['③ 활동 유형 비중 (배우기 · 빈칸 · 쓰기 · 연습)', '', '', '']);
  put(31, ['활동', '횟수', '', '']);
  put(32, ['배우기', "=IFERROR(SUM('학생현황'!$G$2:$G),0)", '', '']);
  put(33, ['빈칸 정답', "=IFERROR(SUM('학생현황'!$H$2:$H),0)", '', '']);
  put(34, ['쓰기 정답', "=IFERROR(SUM('학생현황'!$I$2:$I),0)", '', '']);
  put(35, ['연습 문장', '=$B$8', '', '']);

  put(37, ['④ 학생별 총점 TOP 10 (학생현황)', '', '', '']);
  put(38, ['이름', '총점', '', '']);
  put(39, ["=IFERROR(QUERY('학생현황'!$E$2:$F, \"select E, F where E is not null order by F desc limit 10\", 0), \"\")", '', '', '']);

  put(50, ['⑤ 자주 틀리는 낱말 TOP 10 (오답TOP10)', '', '', '']);
  put(51, ['바른 낱말', '틀린 횟수', '', '']);
  put(52, ["=IFERROR(QUERY('오답TOP10'!$B$2:$D, \"select B, D where B is not null order by D desc limit 10\", 0), \"\")", '', '', '']);

  var maxRow = 62;
  var data = [];
  for (var rr = 0; rr < maxRow; rr++) data.push(grid[rr] || ['', '', '', '']);
  sh.getRange(1, 1, maxRow, 4).setValues(data);

  /* 스타일 */
  sh.getRange(1, 1, 1, 4).merge().setFontWeight('bold').setFontSize(12).setFontColor(PALETTE.deep);
  sh.getRange(2, 1, 1, 2).setFontColor(PALETTE.sub).setFontSize(9);
  [4, 11, 30, 37, 50].forEach(function (hr) {
    sh.getRange(hr, 1, 1, 4).merge().setBackground(PALETTE.navy).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
  });
  [5, 12, 31, 38, 51].forEach(function (hr) {
    sh.getRange(hr, 1, 1, 4).setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold');
  });
  sh.getRange(6, 2, 4, 1).setFontWeight('bold').setFontColor(PALETTE.deep);
  sh.getRange(13, 1, Math.max(1, monthLastRow - 12), 4).setNumberFormat('0.#');
  sh.getRange(32, 2, 4, 1).setNumberFormat('0.#');
  sh.getRange(39, 1, 10, 2).setNumberFormat('0.#');
  sh.getRange(52, 1, 10, 2).setNumberFormat('0.#');
  return sh;
}

/* 차트 1종 추가 도우미 */
function addDashChart_(sheet, agg, opts) {
  var builder = sheet.newChart()
    .setChartType(opts.type)
    .addRange(agg.getRange(opts.range))
    .setOption('title', opts.title)
    .setOption('width', 420)
    .setOption('height', 300)
    .setOption('backgroundColor', PALETTE.card)
    .setOption('fontName', 'Noto Sans KR')
    .setOption('titleTextStyle', { color: PALETTE.deep, fontSize: 13, bold: true })
    .setOption('legend', opts.legend || { position: 'bottom', textStyle: { color: '#33475B', fontSize: 10 } })
    .setOption('colors', opts.colors);
  if (opts.pieHole != null) builder.setOption('pieHole', opts.pieHole);
  if (opts.pieSliceText) builder.setOption('pieSliceText', opts.pieSliceText);
  if (opts.series) builder.setOption('series', opts.series);
  if (opts.vAxes) builder.setOption('vAxes', opts.vAxes);
  if (opts.vAxis) builder.setOption('vAxis', opts.vAxis);
  if (opts.hAxis) builder.setOption('hAxis', opts.hAxis);
  if (opts.chartArea) builder.setOption('chartArea', opts.chartArea);
  builder.setPosition(opts.row, opts.col, opts.ox || 0, opts.oy || 0);
  sheet.insertChart(builder.build());
}

/* '우리반 대시보드' — 격자선 숨김 + KPI 스코어카드 4장 + 2×2 차트 4종 */
function buildDashboardSheet_(ss, nowText) {
  var sh = ss.getSheetByName(DASH_SHEET);
  if (!sh) sh = ss.insertSheet(DASH_SHEET);
  var oldCharts = (typeof sh.getCharts === 'function') ? sh.getCharts() : [];
  for (var c = 0; c < oldCharts.length; c++) { try { sh.removeChart(oldCharts[c]); } catch (ec) {} }
  try { if (typeof sh.clear === 'function') sh.clear(); } catch (e0) {}
  if (typeof sh.setHiddenGridlines === 'function') sh.setHiddenGridlines(true);
  else if (typeof sh.hideGridlines === 'function') sh.hideGridlines(true);
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor(PALETTE.deep); } catch (e1) {}

  var COLS = 8, LAST_ROW = 42;
  for (var cc = 1; cc <= COLS; cc++) sh.setColumnWidth(cc, 108);
  var heights = { 1: 48, 2: 22, 3: 8, 4: 26, 5: 28, 6: 28, 7: 28, 8: 20, 9: 8 };
  Object.keys(heights).forEach(function (k) { try { sh.setRowHeight(Number(k), heights[k]); } catch (eh) {} });

  /* 배경 — 연파스텔 */
  sh.getRange(1, 1, LAST_ROW, COLS).setBackground(PALETTE.bg).setFontColor(PALETTE.ink);

  /* 제목 · 부제 */
  sh.getRange(1, 1, 1, COLS).merge().setValue('👑 세종대왕의 우리말 맞춤법 · 우리반 대시보드')
    .setFontSize(20).setFontWeight('bold').setFontColor(PALETTE.deep)
    .setHorizontalAlignment('left').setVerticalAlignment('middle');

  var classLabel = dashboardClassLabel_(ss);
  sh.getRange(2, 1, 1, COLS).merge()
    .setValue(classLabel + '   ·   마지막 갱신 ' + nowText)
    .setFontSize(10).setFontColor(PALETTE.sub).setHorizontalAlignment('left').setVerticalAlignment('middle');

  /* KPI 스코어카드 4장 — label(4행) · value(5~7행) · note(8행) */
  var BS = (SpreadsheetApp.BorderStyle || {});
  var cards = [
    { col: 1, label: '👥 참여 학생 수', ref: '$B$6', unit: '명', note: '학생현황 · 이름이 있는 학생', accent: PALETTE.navy },
    { col: 3, label: '📊 학급 평균 점수', ref: '$B$7', unit: '점', note: '학생현황 · 총점 평균', accent: PALETTE.deep },
    { col: 5, label: '✍️ 총 연습 문장 수', ref: '$B$8', unit: '건', note: '연습기록 · 작성 문장', accent: PALETTE.mint },
    { col: 7, label: '🏅 획득 도장 합계', ref: '$B$9', unit: '개', note: '학생현황 · 도장 수 합계', accent: PALETTE.navy }
  ];
  cards.forEach(function (card) {
    var rngLabel = sh.getRange(4, card.col, 1, 2);
    rngLabel.merge();
    rngLabel.setValue(card.label).setBackground(card.accent).setFontColor('#FFFFFF')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
    var rngValue = sh.getRange(5, card.col, 3, 2);
    rngValue.merge();
    rngValue.setFormula("='" + AGG_SHEET + "'!" + card.ref)
      .setBackground(PALETTE.card).setFontColor(card.accent).setFontWeight('bold').setFontSize(28)
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('0.#');
    try {
      rngValue.setBorder(true, true, true, true, false, false, card.accent, BS.SOLID_MEDIUM || BS.SOLID || null);
    } catch (eb) {}
    var rngNote = sh.getRange(8, card.col, 1, 2);
    rngNote.merge();
    rngNote.setValue(card.unit + ' · ' + card.note).setBackground(PALETTE.soft).setFontColor(PALETTE.sub)
      .setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
  });

  /* 2×2 차트 4종 — '_대쉬보드_집계' 범위 참조 */
  var agg = ss.getSheetByName(AGG_SHEET);
  var monthSheets = listMonthSheets_(ss);
  var monthLast = 12 + Math.max(1, monthSheets.length);

  /* ① 콤보(막대+선) — 월별 학습량 & 평균 점수 */
  addDashChart_(sh, agg, {
    type: Charts.ChartType.COMBO,
    range: 'A12:C' + monthLast,
    title: '① 월별 학습량 · 평균 점수',
    colors: [PALETTE.navy, PALETTE.mint],
    series: {
      0: { type: 'bars', color: PALETTE.navy, targetAxisIndex: 0 },
      1: { type: 'line', color: PALETTE.mint, lineWidth: 3, pointSize: 6, targetAxisIndex: 1 }
    },
    vAxes: {
      0: { title: '기록 건수', minValue: 0, textStyle: { color: PALETTE.navy } },
      1: { title: '평균 점수', minValue: 0, textStyle: { color: '#1E7A5A' } }
    },
    row: 10, col: 1, ox: 2, oy: 2
  });

  /* ② 도넛(pieHole 0.45) — 활동 유형 비중 */
  addDashChart_(sh, agg, {
    type: Charts.ChartType.PIE,
    range: 'A31:B35',
    title: '② 활동 유형 비중',
    colors: [PALETTE.deep, PALETTE.navy, PALETTE.mint, '#9BD9BC'],
    pieHole: 0.45,
    pieSliceText: 'value',
    legend: { position: 'right', textStyle: { color: '#33475B', fontSize: 10 } },
    row: 10, col: 5, ox: 2, oy: 2
  });

  /* ③ 세로 막대 — 학생별 총점 TOP 10 */
  addDashChart_(sh, agg, {
    type: Charts.ChartType.COLUMN,
    range: 'A38:B48',
    title: '③ 학생별 총점 TOP 10',
    colors: [PALETTE.navy],
    legend: { position: 'none' },
    vAxis: { title: '총점', minValue: 0, textStyle: { color: PALETTE.sub } },
    row: 25, col: 1, ox: 2, oy: 2
  });

  /* ④ 가로 막대 — 자주 틀리는 낱말 TOP 10 */
  addDashChart_(sh, agg, {
    type: Charts.ChartType.BAR,
    range: 'A51:B61',
    title: '④ 자주 틀리는 낱말 TOP 10',
    colors: [PALETTE.mint],
    legend: { position: 'none' },
    hAxis: { title: '틀린 횟수', minValue: 0, textStyle: { color: PALETTE.sub } },
    row: 25, col: 5, ox: 2, oy: 2
  });

  /* 꼬리말 */
  sh.getRange(41, 1, 1, COLS).merge()
    .setValue('※ 월별 기록이 새로 쌓이면 👑 우리말 맞춤법 → 📊 우리반 대시보드 만들기 / 갱신 을 한 번 더 눌러 주세요.  (집계: ' + AGG_SHEET + ' · 원본: 학생현황 · 오답TOP10 · 연습기록 · _기록_YYYY-MM)')
    .setFontSize(9).setFontColor(PALETTE.sub).setHorizontalAlignment('left').setVerticalAlignment('middle');

  return 4;
}

/* 학생현황 첫 줄에서 '전주부설초 2학년 1반' 같은 학급 이름을 만들어요. */
function dashboardClassLabel_(ss) {
  try {
    var listSh = ss.getSheetByName('학생현황');
    if (!listSh) return '학생 데이터를 기다리는 중';
    var cols = headerColumns_(listSh, '학생현황');
    var last = listSh.getLastRow();
    if (last < 2) return '학생 데이터를 기다리는 중';
    var vals = listSh.getRange(2, 1, 1, cols.width).getValues()[0];
    var school = pieceAt_(vals, cols.col, '학교');
    var grade = pieceAt_(vals, cols.col, '학년');
    var cls = pieceAt_(vals, cols.col, '반');
    if (!grade && !cls && !school) return '학생 데이터를 기다리는 중';
    var parts = [];
    if (school) parts.push(String(school).trim());
    if (grade) parts.push(String(grade).trim() + '학년');
    if (cls) parts.push(String(cls).trim() + '반');
    return parts.join(' ');
  } catch (e) {
    return '학생 데이터를 기다리는 중';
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

/* ───────────────────────── 날짜 · 시간 (Asia/Seoul 고정) ───────────────────────── */
function toDate_(value) {
  if (value instanceof Date) return value;
  var d = new Date(String(value == null ? '' : value));
  return isNaN(d.getTime()) ? new Date() : d;
}

function kstFormat_(value, fmt) {
  var d = toDate_(value);
  if (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.formatDate === 'function') {
    try { return Utilities.formatDate(d, TZ, fmt); } catch (e) {}
  }
  /* Utilities 가 없는 테스트 환경용 — Asia/Seoul 은 UTC+9 (서머타임 없음) */
  var k = new Date(d.getTime() + 9 * 3600 * 1000);
  function p2(n) { return (n < 10 ? '0' : '') + n; }
  return String(fmt)
    .replace('yyyy', String(k.getUTCFullYear()))
    .replace('MM', p2(k.getUTCMonth() + 1))
    .replace('dd', p2(k.getUTCDate()))
    .replace('HH', p2(k.getUTCHours()))
    .replace('mm', p2(k.getUTCMinutes()))
    .replace('ss', p2(k.getUTCSeconds()));
}

/* ───────────────────────── 편집기에서 직접 실행해 보는 함수 ─────────────────────────
 * Apps Script 편집기에서 setup 을 한 번 실행하면 기본 시트 6개와 머리글이 미리 만들어져요. (선택)
 */
function setup() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var m = ensureMonthSheet_(ss, monthKeyOf_(new Date()));
  return '기본 시트 ' + ALL_SHEET_NAMES.length + '개 + 이번 달 기록(' + m.getName() + ') 준비 완료: ' + ALL_SHEET_NAMES.join(', ');
}

function testPing() {
  var res = doPost({ postData: { contents: JSON.stringify({ action: 'ping', token: SECRET_TOKEN }) } });
  return res.getContent();
}
