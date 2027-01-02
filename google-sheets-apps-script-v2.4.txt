/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  세종대왕의 우리말 맞춤법 — Google Sheets 연동용 Apps Script (v2.4 · v10.12-off)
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
 *          · 유형 '실시간' = 실시간 같이 풀기 방(saveRound · round.kind='live') 행 — 총점은 그 방에서 맞힌 문항 수 (v2.3)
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
 *   [신규 4 · v2.1] 학생별 NEIS 평가표 · 학생별 진단 리포트 (나이스 평가 붙여넣기용)
 *        · 메뉴 [👑 우리말 맞춤법] → [📝 학생별 NEIS 평가표 / 진단 리포트 만들기]  (setupNeis)
 *          또는 [📊 우리반 대시보드 만들기 / 갱신] 을 누르면 함께 만들어져요.
 *        · '학생별 NEIS 평가표' 탭 — 학생 1명당 1행
 *            번호 | 이름 | 학년 | 반 | 총점 | 배우기 | 빈칸 | 쓰기 | 연습건수 | 오답 | 졸업 | 도장 |
 *            잘하는 영역 | 부족한 영역 | NEIS 평가 초안(복붙용)
 *            · 부족한 영역 자동 판정 : ① 오답 미졸업(오답>0 && 졸업<오답) ② 쓰기 연습 부족(쓰기 0 또는 빈칸 대비 크게 낮음)
 *              ③ 문장 연습 부족(연습건수 0) ④ 배우기 부족(배우기<3)
 *            · NEIS 평가 초안 : 실제 수치·획득 도장·부족한 영역을 담은 평어체 2문장 (~함. / ~보임. / ~기대됨.)
 *        · '학생별 진단 리포트' 탭 — 상단 B2 학생 선택 드롭다운(데이터 확인)
 *            고르면 수식으로 자동 전환 : KPI 4장(총점·오답 졸업률·연습 문장 수·도장 수)
 *            + 영역별 활동 막대 차트 + 부족한 영역 진단 박스 + 맞춤 처방
 *            + 최근 작성 문장(연습기록 필터, 최신 5개) + 복붙용 NEIS 평어체 문장 박스
 *
 *   [v2.2] 학생별 진단 리포트 도우미 열 숨김 · 행 높이 고정
 *        · 도우미 표(I~Y 열)를 한 줄로 잘라(CLIP) 숨겨요 — 긴 문장이 리포트 행을 키우지 않아요.
 *          (숨긴 열을 보려면 시트에서 I~Y 열을 펼치면 돼요)
 *        · 1~41행 높이와 열 너비를 모두 지정해 리포트가 한눈에 들어와요.
 *        · 기능은 v2.1과 그대로 호환돼요(같은 웹 앱 URL·같은 요청 형식).
 *
 *   [v2.4패치] 🎲 우리말 마블 반영 — saveRound 의 round.kind='marble' 이면 _기록_YYYY-MM 유형을 '마블'로 남겨요
 *   [v2.3] 🔴 실시간 우리반 같이 풀기 반영
 *        · saveRound 의 round.kind 가 'live'(실시간 같이 풀기 방)이면
 *          '_기록_YYYY-MM' 누적 행의 유형을 '실시간'으로 남겨요. (총점 = 그 방에서 맞힌 문항 수)
 *        · 교사 기기의 saveSnapshot 은 실시간 결과가 반영된 학생현황 · 오답TOP10 ·
 *          학생별 NEIS 평가표 · 학생별 진단 리포트 원본을 그대로 담아요.
 *        · 요청 형식은 v2.2와 100% 호환돼요(같은 웹 앱 URL · 재배포만 해 주세요).
 *
 *   [v2.4] 📚 2022 개정 국어 학기·단원별 성적 처리
 *        · '_기록_YYYY-MM' 탭 — 맨 오른쪽에 '학기' · '단원' · '단원코드' · '단원별 정답' 열을 추가해요.
 *          v2.3 이하 15칸 시트에는 새 열을 오른쪽에 덧붙이므로 기존 열이 밀리지 않아요(100% 호환).
 *        · '단원별 기록' 탭 — 학생×단원 누적(학년·학기·단원코드·단원명·번호·이름·정답·총문항·정답률).
 *          saveRound / saveSnapshot 요청의 studentUnits(기기 기록 전체 누적)를 받아 다시 써요.
 *        · '단원별 현황' 탭 — 학년·학기·단원별 평균 정답률 · 응시 학생 수 · 정답 문항 수 +
 *          취약 단원 TOP 10(정답률 낮은 순). 저장할 때와 대시보드 갱신 때 자동으로 다시 만들어요.
 *        · '학생별 NEIS 평가표' — 1학기 정답률 · 2학기 정답률 · 단원별 정답률 · 취약 단원 열 추가(P~S).
 *          NEIS 평가 초안에도 학기별 정답률과 취약 단원 문장이 들어가요.
 *        · '학생별 진단 리포트' — 선택한 학생의 1·2학기 정답률 · 취약 단원 · 단원별 정답률 요약 박스 추가.
 *        · 메뉴 [👑 우리말 맞춤법] → [📚 단원별 현황 만들기](setupUnitStatus) 추가.
 *        · 요청 형식은 v2.3과 100% 호환돼요(같은 웹 앱 URL · 새 코드 붙여넣고 새 버전으로 재배포).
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
var APP_VERSION = '2.4';
var TZ = 'Asia/Seoul';

/* 기존 시험 판 저장(saveRound)이 쓰는 시트 3개 — 이름과 순서를 바꾸지 마세요. */
var SHEET_NAMES = ['이번 판 요약', '학생별 기록', '자주 틀린 단어'];
/* v1.1: 시험 없이 저장하는 전체 현황(snapshot)이 쓰는 시트 + v2.0 연습기록 */
var SNAPSHOT_SHEET_NAMES = ['학생현황', '오답TOP10', '연습기록'];
var PRACTICE_SHEET = '연습기록';
/* v2.4: 학기·단원별 성적 처리 — 학생×단원 누적 · 단원별 현황 */
var UNIT_SHEET = '단원별 기록';
var UNIT_STATUS_SHEET = '단원별 현황';
var ALL_SHEET_NAMES = SHEET_NAMES.concat(SNAPSHOT_SHEET_NAMES).concat([UNIT_SHEET, UNIT_STATUS_SHEET]);

/* v2.0: 월별 자동 누적 탭 · 대시보드 관련 이름 */
var MONTH_SHEET_PREFIX = '_기록_';
var AGG_SHEET = '_대쉬보드_집계';
var DASH_SHEET = '우리반 대시보드';
var MENU_NAME = '👑 우리말 맞춤법';
/* v2.1: 학생별 NEIS 평가표 · 학생별 진단 리포트 */
var NEIS_SHEET = '학생별 NEIS 평가표';
var REPORT_SHEET = '학생별 진단 리포트';
/* v2.4: P~S열 — 1학기 정답률 · 2학기 정답률 · 단원별 정답률 · 취약 단원 (기존 A~O열 그대로) */
var NEIS_HEADERS = ['번호', '이름', '학년', '반', '총점', '배우기', '빈칸', '쓰기', '연습건수', '오답', '졸업', '도장', '잘하는 영역', '부족한 영역', 'NEIS 평가 초안(복붙용)', '1학기 정답률', '2학기 정답률', '단원별 정답률', '취약 단원'];

/* v2.0: 월별 누적 탭 머리글 15칸 — 순서를 바꾸지 마세요. */
var MONTH_HEADERS = ['기록시각', '유형', '학교', '학년', '반', '번호', '이름', '총점', '배우기', '빈칸', '쓰기', '오답', '졸업', '연습건수', '도장수'];
/* v2.4: 맨 오른쪽에 덧붙이는 4칸 (v2.3 이하 시트에는 오른쪽에 자동으로 덧붙여요) */
var MONTH_EXTRA_HEADERS = ['학기', '단원', '단원코드', '단원별 정답'];
MONTH_HEADERS = MONTH_HEADERS.concat(MONTH_EXTRA_HEADERS);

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
  '연습기록': ['시각', '번호', '이름', '낱말', '모드', '작성 문장'],
  /* v2.4: 학기·단원별 성적 처리 */
  '단원별 기록': ['학년', '학기', '단원코드', '단원명', '번호', '이름', '정답', '총문항', '정답률(%)', '저장 시각'],
  '단원별 현황': ['학년', '학기', '단원코드', '단원명', '응시 학생 수', '총 문항 수', '정답 문항 수', '평균 정답률(%)', '평가']
};

/* ───────────────────────── 시트 메뉴 (v2.0) ───────────────────────── */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu(MENU_NAME)
      .addItem('📊 우리반 대시보드 만들기 / 갱신', 'setupDashboard')
      .addItem('📚 단원별 현황 만들기', 'setupUnitStatus')
      .addItem('📝 학생별 NEIS 평가표 / 진단 리포트 만들기', 'setupNeis')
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
    features: ['monthlyLog', 'practiceLog', 'dashboard', 'menu', 'neis', 'studentDashboard', 'liveRound', 'unitStats', 'unitStatus'],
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
        features: ['monthlyLog', 'practiceLog', 'dashboard', 'menu', 'neis', 'studentDashboard', 'liveRound', 'unitStats', 'unitStatus'],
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
      /* v2.4: 앱이 보낸 머리글에 새 열(학기·단원코드·단원명·단원별 정답)이 있으면 기존 시트의 맨 오른쪽에 덧붙여요 (v2.3 시트 열 밀림 0) */
      try { ensureHeadersFromSpec_(sh, spec && spec.headers); } catch (eh) {}
      var width = Math.max(sh.getLastColumn() || 0, 1);
      rows.forEach(function (r) { if (Array.isArray(r) && r.length > width) width = r.length; });
      var clean = rows.map(function (r) { return padRow_(r, width); });
      sh.getRange(sh.getLastRow() + 1, 1, clean.length, width).setValues(clean);
      added[name] = clean.length;
      total += clean.length;
    });

    /* v2.0: 이 판을 그 달의 '_기록_YYYY-MM' 탭에도 누적해요. (유형 '시험' / '실시간') — v2.4 학기·단원 4칸 포함 */
    var monthAdded = 0, monthSheetName = '';
    try {
      var roundKind = String((payload.round && payload.round.kind) || '').trim();
      var roundMonthRows = monthRowsFromRound_(payload.sheets && payload.sheets['학생별 기록'], savedAt, roundKind);
      if (roundMonthRows.length) {
        var mr = appendMonthRows_(ss, monthKeyOf_(savedAt), roundMonthRows);
        monthAdded = mr.added;
        monthSheetName = mr.sheet;
      }
    } catch (monthErr) {
      /* 월별 기록은 부가 기능 — 실패해도 기존 저장 결과는 그대로 돌려줘요. */
    }

    /* v2.4: 학생×단원 누적(studentUnits) → '단원별 기록' · '단원별 현황' 갱신 */
    var unitWritten = 0, unitStatus = false;
    try {
      if (Array.isArray(payload.studentUnits) && payload.studentUnits.length) {
        var uw = writeStudentUnits_(ss, payload.studentUnits, savedAt);
        unitWritten = uw.written || 0;
        buildUnitStatus_(ss);
        unitStatus = true;
      }
    } catch (unitErr) {}

    return {
      ok: true, duplicated: false, roundId: roundId, savedAt: savedAt,
      sheets: SHEET_NAMES, added: added, totalRows: total,
      monthSheet: monthSheetName, monthRows: monthAdded,
      unitSheet: unitWritten ? UNIT_SHEET : '', unitRows: unitWritten, unitStatusSheet: unitStatus ? UNIT_STATUS_SHEET : '',
      message: '저장 완료' + (monthAdded ? ' · ' + monthSheetName + ' 에 ' + monthAdded + '줄 누적' : '') + (unitWritten ? ' · 단원별 기록 ' + unitWritten + '줄' : '')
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

    /* ③ v2.0: 월별 '_기록_YYYY-MM' 누적 (유형 '현황') — v2.4 학기·단원 요약 포함 */
    var monthAdded = 0, monthSheetName = '';
    var unitMapRaw = Array.isArray(payload.studentUnits) ? payload.studentUnits : [];
    var unitMap = {};
    try {
      unitMapRaw.forEach(function (u) {
        if (!u || typeof u !== 'object') return;
        var uk = String(u.num == null ? '' : u.num).trim() + '|' + String(u.name == null ? '' : u.name).trim();
        if (!unitMap[uk]) unitMap[uk] = [];
        unitMap[uk].push(u);
      });
      var monthRows = monthRowsFromSnapshot_(students, {
        sentAt: sentAt, school: snapSchool, grade: snapGrade, classNum: snapClass, unitMap: unitMap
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

    /* ⑤ v2.4: 학생×단원 누적 → '단원별 기록' · '단원별 현황' */
    var unitWritten = 0, unitStatus = false;
    try {
      if (unitMapRaw.length) {
        var uw = writeStudentUnits_(ss, unitMapRaw, sentAt);
        unitWritten = uw.written || 0;
        buildUnitStatus_(ss);
        unitStatus = true;
      }
    } catch (unitErr) {}

    return {
      ok: true, type: 'snapshot', snapshotId: String(payload.snapshotId || ''), sentAt: sentAt,
      sheets: ALL_SHEET_NAMES, students: students.length, added: added, updated: updated,
      wrongTop10: topRows.length,
      monthSheet: monthSheetName, monthRows: monthAdded,
      practiceAdded: practiceAdded, practiceSkipped: practiceSkipped,
      unitSheet: unitWritten ? UNIT_SHEET : '', unitRows: unitWritten, unitStatusSheet: unitStatus ? UNIT_STATUS_SHEET : '',
      message: '저장 완료 — 학생 ' + added + '명 추가 · ' + updated + '명 갱신 · 오답 TOP ' + topRows.length + '개'
        + (monthAdded ? ' · ' + monthSheetName + ' ' + monthAdded + '줄' : '')
        + (practiceAdded ? ' · 연습기록 ' + practiceAdded + '줄' : '')
        + (unitWritten ? ' · 단원별 기록 ' + unitWritten + '줄' : '')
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

/* 그 달의 '_기록_YYYY-MM' 탭을 (없으면) 만들고 머리글 19칸을 넣어요. (v2.4) */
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
  } else {
    /* v2.4: 기존 v2.3 이하 월별 시트(15칸)에는 '학기·단원·단원코드·단원별 정답'을 맨 오른쪽에 덧붙여요 */
    ensureMonthHeaders_(sh);
  }
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor(PALETTE.navy); } catch (e0) {}
  return sh;
}
function ensureMonthHeaders_(sh) {
  var lastCol = sh.getLastColumn() || 0;
  if (!lastCol) return;
  var head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var have = {};
  head.forEach(function (h) { if (h) have[h] = true; });
  var missing = MONTH_HEADERS.filter(function (h) { return !have[h]; });
  if (!missing.length) return;
  var start = lastCol + 1;
  sh.getRange(1, start, 1, missing.length).setValues([missing]);
  try {
    var rng = sh.getRange(1, start, 1, missing.length);
    rng.setFontWeight('bold');
    rng.setBackground('#DCE8F5');
    rng.setFontColor(PALETTE.deep);
  } catch (e) {}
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

/* snapshot(students[]) → 월별 누적 행들 (유형 '현황', 19칸 · v2.4 학기/단원 요약 포함) */
function monthRowsFromSnapshot_(students, opts) {
  opts = opts || {};
  var when = kstFormat_(opts.sentAt || new Date(), 'yyyy-MM-dd HH:mm:ss');
  var unitMap = opts.unitMap || {};
  var out = [];
  (students || []).forEach(function (st) {
    if (!st || typeof st !== 'object') return;
    var name = String(st.name == null ? '' : st.name).trim();
    var num = String(st.num == null ? '' : st.num).trim();
    if (!num && !name) return;
    var school = String(st.school || opts.school || '').trim();
    var grade = (st.grade == null || st.grade === '') ? String(opts.grade || '').trim() : String(st.grade).trim();
    var classNum = (st.classNum == null || st.classNum === '') ? String(opts.classNum || '').trim() : String(st.classNum).trim();
    var rows = unitMap[num + '|' + name] || unitMap['|' + name] || [];
    var us = snapshotUnitSummaryFor_(rows);
    out.push([
      when, '현황', school, grade, classNum, num, name,
      numOrZero_(st.points), numOrZero_(st.learned), numOrZero_(st.quizCorrect), numOrZero_(st.writeCorrect),
      numOrZero_(st.wrong), numOrZero_(st.graduated),
      numOrZero_(st.practiceCount),
      numOrZero_(st.stampCount),
      us.semText, us.unitText, '', ''
    ]);
  });
  return out;
}
/* v2.4: 학생의 단원 누적 행들 → 월별 '현황' 행의 학기·단원 요약 문자열 */
function snapshotUnitSummaryFor_(rows) {
  if (!rows || !rows.length) return { semText: '', unitText: '' };
  var acc = { 1: { c: 0, t: 0 }, 2: { c: 0, t: 0 } };
  rows.forEach(function (r) {
    var k = Number(r.semester);
    if (k === 1 || k === 2) { acc[k].c += numOrZero_(r.correct); acc[k].t += numOrZero_(r.total); }
  });
  var parts = [];
  [1, 2].forEach(function (k) { if (acc[k].t > 0) parts.push(k + '학기 ' + Math.round(acc[k].c / acc[k].t * 100) + '%'); });
  var sorted = rows.slice().sort(function (a, b) { return (Number(a.semester) - Number(b.semester)) || String(a.unit).localeCompare(String(b.unit)); });
  var up = [];
  sorted.forEach(function (r) {
    if (up.length >= 4) return;
    var t = numOrZero_(r.total); if (!t) return;
    up.push((r.unit || '단원 미지정') + ' ' + Math.round(numOrZero_(r.correct) / t * 100) + '%');
  });
  if (sorted.length > 4) up.push('외 ' + (sorted.length - 4) + '단원');
  return { semText: parts.join(' · '), unitText: up.join(' · ') };
}

/* saveRound 의 '학생별 기록' rows → 월별 누적 행들 (유형 '시험', 총점=맞힌 문항 수) */
function monthRowsFromRound_(spec, savedAt, roundKind) {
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
  /* v2.3: 실시간 같이 풀기 방(round.kind === 'live')은 유형을 '실시간'으로 구분해요 · v2.4 패치: 우리말 마블(round.kind === 'marble')은 유형을 '마블'로 구분해요 */
  var logType = (String(roundKind || '').trim() === 'live') ? '실시간' : (String(roundKind || '').trim() === 'marble' ? '마블' : '시험');
  var out = [];
  rows.forEach(function (r) {
    if (!Array.isArray(r)) return;
    var name = String(cell(r, '이름')).trim();
    var num = String(cell(r, '번호')).trim();
    if (!name && !num) return;
    var wrongWords = String(cell(r, '틀린 낱말')).trim();
    var wrongN = wrongWords ? wrongWords.split(/[,;·\/]/).filter(function (s) { return String(s).trim() !== ''; }).length : 0;
    /* v2.4: 맨 오른쪽 4칸 — 학기 · 단원(단원명) · 단원코드 · 단원별 정답 */
    var semTxt = String(cell(r, '학기')).trim();
    var unitName = String(cell(r, '단원명')).trim() || String(cell(r, '단원')).trim();
    var unitCode = String(cell(r, '단원코드')).trim();
    var unitDetail = String(cell(r, '단원별 정답')).trim();
    out.push([
      when, logType, String(cell(r, '학교')).trim(), String(cell(r, '학년')).trim(), String(cell(r, '반')).trim(),
      num, name,
      numOrZero_(cell(r, '맞힌 문항')), '', '', '', wrongN, '', '', '',
      semTxt, unitName, unitCode, unitDetail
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


/* ═════════════════════ v2.4: 단원별 기록 · 단원별 현황 (2022 개정 국어 학기·단원) ═════════════════════ */
function readStudentUnits_(ss) {
  var sh = ss.getSheetByName(UNIT_SHEET);
  if (!sh) return [];
  var cols = headerColumns_(sh, UNIT_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, cols.width).getValues();
  var out = [];
  vals.forEach(function (row) {
    var name = String(pieceAt_(row, cols.col, '이름')).trim();
    var num = String(pieceAt_(row, cols.col, '번호')).trim();
    if (!name && !num) return;
    out.push({
      grade: String(pieceAt_(row, cols.col, '학년')).trim(),
      semester: numOrZero_(pieceAt_(row, cols.col, '학기')),
      unit: String(pieceAt_(row, cols.col, '단원코드')).trim(),
      unitName: String(pieceAt_(row, cols.col, '단원명')).trim(),
      num: num, name: name,
      correct: numOrZero_(pieceAt_(row, cols.col, '정답')),
      total: numOrZero_(pieceAt_(row, cols.col, '총문항'))
    });
  });
  return out;
}
/* 학생별 단원 누적 행 묶음 — { byKey: {'번호|이름': rows}, byName: {이름: rows} } */
function unitStatsByStudent_(ss) {
  var list = readStudentUnits_(ss);
  var byKey = {}, byName = {};
  list.forEach(function (u) {
    var k = u.num + '|' + u.name;
    if (!byKey[k]) byKey[k] = [];
    byKey[k].push(u);
    if (u.name) { if (!byName[u.name]) byName[u.name] = []; byName[u.name].push(u); }
  });
  return { byKey: byKey, byName: byName };
}
function studentUnitRows_(map, num, name) {
  if (!map) return [];
  var k = String(num || '') + '|' + String(name || '');
  return map.byKey[k] || map.byKey['|' + name] || (name ? (map.byName[name] || []) : []);
}
/* 1학기·2학기 정답률(%) — 응시 문항이 없으면 null */
function unitSemesterPct_(rows) {
  var acc = { 1: { c: 0, t: 0 }, 2: { c: 0, t: 0 } };
  (rows || []).forEach(function (r) {
    var k = Number(r.semester);
    if (k === 1 || k === 2) { acc[k].c += numOrZero_(r.correct); acc[k].t += numOrZero_(r.total); }
  });
  return {
    1: acc[1].t ? Math.round(acc[1].c / acc[1].t * 1000) / 10 : null,
    2: acc[2].t ? Math.round(acc[2].c / acc[2].t * 1000) / 10 : null
  };
}
function unitRowsSorted_(rows) {
  return (rows || []).slice().sort(function (a, b) {
    return (Number(a.grade) - Number(b.grade)) || (Number(a.semester) - Number(b.semester)) || String(a.unit).localeCompare(String(b.unit));
  });
}
/* 단원별 정답률 요약 문자열 — '3-2-4 4. 서로 존중하며 대화해요 80%(4/5) · ...' */
function unitSummaryText_(rows) {
  var sorted = unitRowsSorted_(rows).filter(function (r) { return numOrZero_(r.total) > 0; });
  if (!sorted.length) return '';
  var parts = sorted.slice(0, 8).map(function (r) {
    var pct = Math.round(numOrZero_(r.correct) / numOrZero_(r.total) * 100);
    return (r.unit || '단원 미지정') + (r.unitName ? ' ' + r.unitName : '') + ' ' + pct + '%(' + numOrZero_(r.correct) + '/' + numOrZero_(r.total) + ')';
  });
  if (sorted.length > 8) parts.push('외 ' + (sorted.length - 8) + '단원');
  return parts.join(' · ');
}
/* 취약 단원 — 평균 정답률 60% 미만을 낮은 순으로 */
function unitWeakRows_(rows) {
  return unitRowsSorted_(rows).filter(function (r) {
    var t = numOrZero_(r.total); if (!t) return false;
    return (numOrZero_(r.correct) / t * 100) < 60;
  }).sort(function (a, b) {
    var pa = numOrZero_(a.correct) / Math.max(1, numOrZero_(a.total)), pb = numOrZero_(b.correct) / Math.max(1, numOrZero_(b.total));
    return pa - pb;
  });
}
function weakUnitsText_(rows) {
  var weak = unitWeakRows_(rows);
  if (!weak.length) return '';
  var parts = weak.slice(0, 3).map(function (r) {
    var pct = Math.round(numOrZero_(r.correct) / numOrZero_(r.total) * 100);
    return (r.unit || '단원 미지정') + (r.unitName ? ' ' + r.unitName : '') + ' ' + pct + '%(' + numOrZero_(r.correct) + '/' + numOrZero_(r.total) + ')';
  });
  return parts.join(', ') + (weak.length > 3 ? ' 외 ' + (weak.length - 3) + '단원' : '');
}
/* payload.studentUnits → '단원별 기록' 시트에 학생×단원 누적 행을 다시 써요 */
function writeStudentUnits_(ss, list, sentAt) {
  var arr = Array.isArray(list) ? list : [];
  if (!arr.length) return { written: 0, kept: true };
  var sh = ss.getSheetByName(UNIT_SHEET);
  if (!sh) sh = ss.insertSheet(UNIT_SHEET);
  var cols = headerColumns_(sh, UNIT_SHEET);
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(cols.width, 1)).clearContent();
  var rows = arr.map(function (u) {
    if (!u || typeof u !== 'object') return null;
    var c = numOrZero_(u.correct), t = numOrZero_(u.total);
    var o = {};
    o['학년'] = String(u.grade == null ? '' : u.grade).trim();
    o['학기'] = numOrZero_(u.semester);
    o['단원코드'] = String(u.unit || '').slice(0, 12);
    o['단원명'] = String(u.unitName || '').slice(0, 80);
    o['번호'] = String(u.num == null ? '' : u.num).trim();
    o['이름'] = String(u.name == null ? '' : u.name).trim();
    o['정답'] = c;
    o['총문항'] = t;
    o['정답률(%)'] = t ? Math.round(c / t * 1000) / 10 : 0;
    o['저장 시각'] = sentAt || '';
    return rowToHeaderOrder_(o, cols.header);
  }).filter(Boolean);
  if (rows.length) {
    var width = Math.max(sh.getLastColumn() || 0, cols.width, 1);
    sh.getRange(2, 1, rows.length, width).setValues(rows.map(function (r) { return padRow_(r, width); }));
  }
  return { written: rows.length, kept: false };
}
/* '단원별 현황' — 학년·학기·단원별 평균 정답률·응시 학생 수 + 취약 단원 TOP 10 */
function buildUnitStatus_(ss) {
  ss = ss || getSpreadsheet_();
  var list = readStudentUnits_(ss);
  var map = {}, order = [];
  list.forEach(function (u) {
    var t = numOrZero_(u.total); if (!t) return;
    var key = [u.grade, u.semester, u.unit].join('|');
    if (!map[key]) { map[key] = { grade: u.grade, semester: u.semester, unit: u.unit, unitName: u.unitName, students: {}, total: 0, correct: 0 }; order.push(key); }
    var a = map[key];
    if (!a.unitName && u.unitName) a.unitName = u.unitName;
    a.total += t; a.correct += numOrZero_(u.correct);
    a.students[String(u.num || '') + '|' + String(u.name || '')] = true;
  });
  var rows = order.map(function (k) {
    var a = map[k];
    var sc = Object.keys(a.students).length;
    var pct = a.total ? Math.round(a.correct / a.total * 1000) / 10 : 0;
    return { grade: Number(a.grade) || 0, semester: Number(a.semester) || 0, unit: a.unit, unitName: a.unitName, students: sc, total: a.total, correct: a.correct, pct: pct, wrong: Math.max(0, a.total - a.correct) };
  }).sort(function (a, b) { return (a.grade - b.grade) || (a.semester - b.semester) || String(a.unit).localeCompare(String(b.unit)); });

  var sh = ss.getSheetByName(UNIT_STATUS_SHEET);
  if (!sh) sh = ss.insertSheet(UNIT_STATUS_SHEET);
  try { if (typeof sh.clear === 'function') sh.clear(); } catch (e0) {}
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor(PALETTE.mint); } catch (e1) {}

  var grid = [];
  function put(r, arr) { grid[r - 1] = arr; }
  put(1, ['📚 단원별 현황 — 2022 개정 국어 학기·단원별 정답률', '', '', '', '', '', '', '', '']);
  put(2, ['갱신 시각', kstFormat_(new Date(), 'yyyy-MM-dd HH:mm'), '', '기준: 단원별 기록(학생×단원 누적) · 응시 학생 수 = 이 단원을 푼 학생 수', '', '', '', '', '', '']);
  put(4, ['학년', '학기', '단원코드', '단원명', '응시 학생 수', '총 문항 수', '정답 문항 수', '평균 정답률(%)', '평가']);
  rows.forEach(function (r, i) {
    var label = r.pct >= 80 ? '우수' : (r.pct >= 60 ? '보통' : '취약');
    put(5 + i, [r.grade ? r.grade + '학년' : '', r.semester ? r.semester + '학기' : '', r.unit || '단원 미지정', r.unitName || '', r.students, r.total, r.correct, r.pct, label]);
  });
  if (!rows.length) put(5, ['(아직 단원별 기록이 없어요 — 앱에서 기록을 시트에 저장하면 자동으로 채워져요)', '', '', '', '', '', '', '', '']);

  var topStart = Math.max(7 + rows.length, 12);
  put(topStart, ['🔥 취약 단원 TOP ' + Math.min(10, rows.length) + ' (평균 정답률이 낮은 단원부터)', '', '', '', '', '', '', '', '']);
  put(topStart + 1, ['순위', '학년', '학기', '단원코드', '단원명', '평균 정답률(%)', '응시 학생 수', '총 문항 수', '']);
  var weak = rows.slice().sort(function (a, b) { return (a.pct - b.pct) || (b.students - a.students) || String(a.unit).localeCompare(String(b.unit)); }).slice(0, 10);
  weak.forEach(function (r, i) {
    put(topStart + 2 + i, [i + 1, r.grade ? r.grade + '학년' : '', r.semester ? r.semester + '학기' : '', r.unit || '단원 미지정', r.unitName || '', r.pct, r.students, r.total, '']);
  });
  if (!weak.length) put(topStart + 2, ['(취약 단원이 생기면 여기에 보여요)', '', '', '', '', '', '', '', '']);

  var maxRow = topStart + 12;
  var data = [];
  for (var rr = 0; rr < maxRow; rr++) data.push(padRow_(grid[rr] || [], 9));
  sh.getRange(1, 1, maxRow, 9).setValues(data);

  sh.getRange(1, 1, 1, 9).merge().setFontWeight('bold').setFontSize(12).setFontColor(PALETTE.deep);
  sh.getRange(2, 1, 1, 4).setFontColor(PALETTE.sub).setFontSize(9);
  sh.getRange(4, 1, 1, 9).setBackground(PALETTE.navy).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(topStart, 1, 1, 9).merge().setBackground(PALETTE.navy).setFontColor('#FFFFFF').setFontWeight('bold');
  sh.getRange(topStart + 1, 1, 1, 9).setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold');
  if (rows.length) {
    sh.getRange(5, 1, rows.length, 9).setVerticalAlignment('middle');
    sh.getRange(5, 8, rows.length, 1).setNumberFormat('0.#');
    rows.forEach(function (r, i) {
      var bg = r.pct < 60 ? '#FBEAE5' : (r.pct >= 80 ? '#E6F4EB' : '#FFF9E8');
      try { sh.getRange(5 + i, 8, 1, 1).setBackground(bg); } catch (eb) {}
    });
  }
  var widths = [70, 60, 90, 260, 90, 80, 90, 100, 70];
  widths.forEach(function (w, i) { try { sh.setColumnWidth(i + 1, w); } catch (ew) {} });
  try { sh.setFrozenRows(4); } catch (ef) {}
  return { rows: rows.length, weak: weak.length, sheet: UNIT_STATUS_SHEET };
}
function setupUnitStatus() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var r = buildUnitStatus_(ss);
  return '📚 단원별 현황을 만들었어요 — 단원 ' + r.rows + '개 · 취약 단원 TOP ' + r.weak + '개 (' + UNIT_STATUS_SHEET + ')';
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
  /* v2.1: 학생별 NEIS 평가표 · 학생별 진단 리포트도 함께 만들어요 */
  var neisNote = '';
  try {
    var na = setupNeisSheet();
    var nb = setupStudentDashboard();
    var nu = buildUnitStatus_(ss);
    neisNote = ' · ' + NEIS_SHEET + '(' + na.rows + '명) · ' + REPORT_SHEET + ' · ' + UNIT_STATUS_SHEET + '(' + nu.rows + '단원)';
  } catch (neisErr) {}
  return '👑 우리반 대시보드를 만들었어요 — KPI 스코어카드 4장 + 차트 ' + chartCount + '종 (' + DASH_SHEET + ' · ' + AGG_SHEET + ')' + neisNote;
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

/* v2.4: 앱 요청의 머리글 중 시트에 없는 열을 맨 오른쪽에 덧붙여요 (기존 열 순서·데이터 유지) */
function ensureHeadersFromSpec_(sh, headers) {
  var specs = (Array.isArray(headers) ? headers : []).map(function (h) { return String(h == null ? '' : h).trim(); }).filter(Boolean);
  if (!specs.length) return;
  var lastCol = sh.getLastColumn() || 0;
  var have = {};
  if (lastCol) {
    sh.getRange(1, 1, 1, lastCol).getValues()[0].forEach(function (h) { var v = String(h == null ? '' : h).trim(); if (v) have[v] = true; });
  }
  var missing = [];
  specs.forEach(function (h) { if (!have[h]) { missing.push(h); have[h] = true; } });
  if (!missing.length) return;
  if (lastCol === 0 || sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, specs.length).setValues([specs]);
    var h0 = sh.getRange(1, 1, 1, specs.length);
    h0.setFontWeight('bold'); h0.setBackground('#F6E7C8'); h0.setFontColor('#5A2A1A');
    try { sh.setFrozenRows(1); } catch (ef0) {}
    return;
  }
  var start = lastCol + 1;
  sh.getRange(1, start, 1, missing.length).setValues([missing]);
  var hr = sh.getRange(1, start, 1, missing.length);
  try { hr.setFontWeight('bold'); hr.setBackground('#F6E7C8'); hr.setFontColor('#5A2A1A'); } catch (ef1) {}
}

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

/* ═════════════════════ v2.1: 학생별 NEIS 평가표 · 학생별 진단 리포트 ═════════════════════ */
/* 나이스(NEIS) 평가(과목별 세부능력 및 특기사항·행동특성 등)에 붙여 넣을 수 있도록
 * 학생 1명당 1행으로 정리한 '학생별 NEIS 평가표' 탭과,
 * 학생을 하나 고르면 수식으로 자동 전환되는 '학생별 진단 리포트' 탭을 만들어요.
 */

/* 학생현황 시트 → [{ num, name, grade, classNum, points, learned, quiz, write, wrong, graduated, stampCount, stamps[], practice }] */
function readNeisStudents_(ss) {
  var listSh = ss.getSheetByName('학생현황');
  if (!listSh) return [];
  var cols = headerColumns_(listSh, '학생현황');
  var last = listSh.getLastRow();
  if (last < 2) return [];
  var vals = listSh.getRange(2, 1, last - 1, cols.width).getValues();
  var pracByKey = {}, pracByName = {};
  try { readPracticeCounts_(ss, pracByKey, pracByName); } catch (e) {}
  var out = [];
  vals.forEach(function (row) {
    var name = String(pieceAt_(row, cols.col, '이름')).trim();
    var num = String(pieceAt_(row, cols.col, '번호')).trim();
    if (!name && !num) return;
    var st = {
      num: num,
      name: name,
      grade: String(pieceAt_(row, cols.col, '학년')).trim(),
      classNum: String(pieceAt_(row, cols.col, '반')).trim(),
      points: numOrZero_(pieceAt_(row, cols.col, '총점')),
      learned: numOrZero_(pieceAt_(row, cols.col, '배우기(쌍)')),
      quiz: numOrZero_(pieceAt_(row, cols.col, '빈칸 정답')),
      write: numOrZero_(pieceAt_(row, cols.col, '쓰기 정답')),
      wrong: numOrZero_(pieceAt_(row, cols.col, '오답 낱말')),
      graduated: numOrZero_(pieceAt_(row, cols.col, '오답 졸업')),
      stampCount: numOrZero_(pieceAt_(row, cols.col, '도장 수')),
      stamps: String(pieceAt_(row, cols.col, '획득 도장')).split(',').map(function (s) { return String(s).trim(); }).filter(function (s) { return s !== ''; }),
      practice: 0
    };
    var key = st.num + '|' + st.name;
    st.practice = Number(pracByKey[key] || (st.num ? 0 : pracByName[st.name]) || 0);
    if (!st.practice && st.name) {
      /* 번호가 비어 있는 연습기록은 이름으로 이어 붙여요 */
      st.practice = Number(pracByKey['|' + st.name] || 0) + Number(pracByName[st.name] || 0);
    }
    out.push(st);
  });
  out.sort(function (a, b) {
    return (Number(a.grade) - Number(b.grade)) || ((Number(a.num) || 999) - (Number(b.num) || 999)) || String(a.name).localeCompare(String(b.name));
  });
  /* v2.4: '단원별 기록' 시트에서 학생별 1·2학기 정답률 · 단원별 정답률 요약 · 취약 단원을 붙여요 */
  var unitMap = null;
  try { unitMap = unitStatsByStudent_(ss); } catch (eUnit) { unitMap = null; }
  out.forEach(function (st) {
    var urows = studentUnitRows_(unitMap, st.num, st.name);
    st.unitRows = urows;
    var sem = unitSemesterPct_(urows);
    st.sem1 = sem[1]; st.sem2 = sem[2];
    st.unitSummary = unitSummaryText_(urows);
    st.weakUnits = weakUnitsText_(urows);
  });
  return out;
}

/* 연습기록 시트 → 학생별 연습 건수(번호|이름 기준, 번호가 없으면 이름 기준) */
function readPracticeCounts_(ss, pracByKey, pracByName) {
  pracByKey = pracByKey || {};
  pracByName = pracByName || {};
  var sh = ss.getSheetByName(PRACTICE_SHEET);
  if (!sh) return { byKey: pracByKey, byName: pracByName };
  var cols = headerColumns_(sh, PRACTICE_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return { byKey: pracByKey, byName: pracByName };
  var vals = sh.getRange(2, 1, last - 1, cols.width).getValues();
  vals.forEach(function (row) {
    var name = String(pieceAt_(row, cols.col, '이름')).trim();
    var num = String(pieceAt_(row, cols.col, '번호')).trim();
    if (!name && !num) return;
    var key = num + '|' + name;
    pracByKey[key] = (pracByKey[key] || 0) + 1;
    if (name) pracByName[name] = (pracByName[name] || 0) + 1;
  });
  return { byKey: pracByKey, byName: pracByName };
}

/* 잘하는 영역 — 실제 수치가 어느 정도인 영역만 강점으로 적어요. */
function neisStrongAreas_(st) {
  var out = [];
  if (st.learned >= 3) out.push('단어장 배우기 ' + st.learned + '쌍');
  if (st.quiz >= 3) out.push('빈칸 퀴즈 ' + st.quiz + '개');
  if (st.write >= 2 && (st.quiz === 0 || st.write * 2 >= st.quiz)) out.push('쓰기 문제 ' + st.write + '개');
  if (st.graduated >= 1) out.push('오답 졸업 ' + st.graduated + '개');
  if (st.practice >= 3) out.push('연습하기 ' + st.practice + '건');
  if (st.stampCount >= 3) out.push('도장 ' + st.stampCount + '개');
  /* v2.4: 학기 정답률이 높으면 강점으로 */
  if (st.sem1 != null && st.sem1 >= 80) out.push('1학기 정답률 ' + st.sem1 + '%');
  if (st.sem2 != null && st.sem2 >= 80) out.push('2학기 정답률 ' + st.sem2 + '%');
  return out;
}

/* 부족한 영역 자동 판정 — ① 오답 미졸업 ② 쓰기 연습 부족 ③ 문장 연습 부족 ④ 배우기 부족
 * 각 항목: { short: 초안 문장에 쓸 짧은 이름, detail: 표에 보여 줄 수치 포함 설명 } */
function neisWeakAreas_(st) {
  var out = [];
  /* ① 오답 미졸업이 남아 있음 */
  if (st.wrong > 0 && st.graduated < st.wrong) {
    out.push({ short: '오답 낱말 졸업', detail: '오답 낱말 졸업 (' + (st.wrong - st.graduated) + '개 남음 · 졸업 ' + st.graduated + '/' + st.wrong + ')' });
  }
  /* ② 쓰기 연습 부족 — 쓰기 0개이거나 빈칸 대비 크게 낮음(빈칸 4개 이상인데 쓰기가 절반 미만) */
  if (st.write === 0) {
    out.push({ short: '쓰기 문제 연습', detail: '쓰기 문제 연습 부족 (쓰기 0개 · 빈칸 ' + st.quiz + '개)' });
  } else if (st.quiz >= 4 && st.write * 2 < st.quiz) {
    out.push({ short: '쓰기 문제 연습', detail: '쓰기 문제 연습 부족 (쓰기 ' + st.write + '개 · 빈칸 ' + st.quiz + '개)' });
  }
  /* ③ 문장 연습 부족 */
  if (st.practice === 0) {
    out.push({ short: '연습하기 문장 연습', detail: '연습하기 문장 연습 부족 (연습 0건)' });
  }
  /* ④ 배우기 부족 */
  if (st.learned < 3) {
    out.push({ short: '단어장 배우기', detail: '단어장 배우기 부족 (' + st.learned + '쌍 / 목표 3쌍)' });
  }
  /* ⑤ v2.4: 취약 단원 (2022 개정 국어 단원 평균 정답률 60% 미만) */
  if (st.weakUnits) {
    out.push({ short: '취약 단원 보완', detail: '취약 단원 (' + st.weakUnits + ')' });
  }
  return out;
}

/* 부족한 영역에 따른 '맞춤 처방 한마디' (진단 리포트 아래에 보여 줘요) */
function neisPrescription_(weak) {
  if (!weak.length) return '부족한 영역이 없어요. 배운 낱말을 일상 문장에서 써 보며 꾸준히 다져 가세요.';
  var tips = [];
  weak.forEach(function (w) {
    if (w.short === '오답 낱말 졸업') tips.push('오답 단어장에서 “고르기·쓰기로 다시 풀기”로 연속 2회 맞혀 졸업장을 받게 하세요.');
    else if (w.short === '쓰기 문제 연습') tips.push('🎯 퀴즈 → ✍️ 쓰기 문제를 5문항씩 풀고, 초성 힌트 대신 직접 써 보게 하세요.');
    else if (w.short === '연습하기 문장 연습') tips.push('✍️ 연습하기에서 그날 배운 낱말로 “문장 따라 쓰기 → 문장 만들기”를 1개씩 해 보세요.');
    else if (w.short === '단어장 배우기') tips.push('📚 단어장에서 내 학년 낱말을 매일 3쌍씩 “공부했어요”로 표시하게 하세요.');
    else if (w.short === '취약 단원 보완') tips.push('📅 퀴즈 → 학기·단원에서 그 단원만 골라 5문항씩 다시 풀고, ✍️ 연습하기로 문장까지 써 보게 하세요.');
  });
  return tips.join(' ');
}

/* 받침 유무에 따라 '이/가' 조사를 골라요. (예: '단어장 배우기'→가, '쓰기 문제 연습'→이) */
function neisSubjectParticle_(text) {
  var t = String(text == null ? '' : text);
  if (!t) return '가';
  var c = t.charCodeAt(t.length - 1);
  var batchim = (c >= 0xAC00 && c <= 0xD7A3) ? ((c - 0xAC00) % 28 !== 0) : false;
  return batchim ? '이' : '가';
}

/* NEIS 평가 초안 — 실제 수치·획득 도장·부족한 영역을 반영한 평어체 2문장 (~함. / ~보임. / ~기대됨.) */
function neisDraft_(st, weak) {
  var hasAny = (st.points || st.learned || st.quiz || st.write || st.practice || st.stampCount);
  if (!hasAny && st.sem1 == null && st.sem2 == null) {
    return '우리말 맞춤법 학습을 시작하는 단계로 아직 학습 기록이 충분하지 않음. 단어장에서 낱말을 익히고 연습하기 문장 연습을 시작하면 바른 맞춤법 실력이 자랄 것으로 기대됨.';
  }
  var s1 = '단어장에서 맞춤법 ' + st.learned + '쌍을 배우고 빈칸 퀴즈 ' + st.quiz + '개·쓰기 문제 ' + st.write + '개를 맞혀 총점 ' + st.points + '점을 얻었으며, ';
  if (st.stamps && st.stamps.length) {
    var shown = st.stamps.slice(0, 2).map(function (s) { return "'" + s + "'"; }).join(', ');
    s1 += shown + (st.stamps.length > 2 ? ' 등' : '') + ' 도장 ' + (st.stampCount || st.stamps.length) + '개를 획득함.';
  } else {
    s1 += '아직 획득한 도장은 없으나 배운 내용을 차근차근 쌓아 가고 있음.';
  }
  /* v2.4: 학기별 정답률 (단원별 기록이 있을 때) */
  var semParts = [];
  if (st.sem1 != null) semParts.push('1학기 ' + st.sem1 + '%');
  if (st.sem2 != null) semParts.push('2학기 ' + st.sem2 + '%');
  var semLead = semParts.length ? ('학기별 정답률은 ' + semParts.join(', ') + '이며, ') : '';
  var s2;
  if (weak && weak.length) {
    var names = weak.slice(0, 2).map(function (w) { return w.short; }).join(', ');
    var more = weak.length > 2 ? ' 등' : '';
    s2 = semLead + names + more + neisSubjectParticle_(names) + ' 조금 더 필요해 보이며, 꾸준히 이어 가면 맞춤법 실력이 한층 탄탄해질 것으로 기대됨.';
    if (st.practice > 0) s2 = '연습하기에서 문장 ' + st.practice + '건을 연습했고, ' + s2;
  } else {
    s2 = (semLead ? semLead : '') + '배운 낱말을 고루 익히고 있어, 바른 우리말을 문장으로 자신 있게 표현할 것으로 기대됨.';
  }
  if (st.weakUnits) s2 += ' 취약 단원(' + st.weakUnits + ')의 낱말을 다시 익히면 좋겠음.';
  return s1 + ' ' + s2;
}
/* 학생 1명의 NEIS 평가표 한 줄을 만들어요. */
function neisProfileOf_(st) {
  var strong = neisStrongAreas_(st);
  var weak = neisWeakAreas_(st);
  return {
    strong: strong.length ? strong.join(', ') : '아직 기록이 적어요',
    weak: weak.length ? weak.map(function (w) { return w.detail; }).join(', ') : '부족한 영역 없음 (모든 영역 고루 잘함)',
    draft: neisDraft_(st, weak),
    prescribe: neisPrescription_(weak),
    weakShort: weak.map(function (w) { return w.short; }).join(', '),
    sem1: st.sem1, sem2: st.sem2,
    unitSummary: st.unitSummary || '', weakUnits: st.weakUnits || ''
  };
}

/* ── 📝 학생별 NEIS 평가표 (setupNeisSheet) ── */
function setupNeisSheet() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var students = readNeisStudents_(ss);
  var sh = ss.getSheetByName(NEIS_SHEET);
  if (!sh) sh = ss.insertSheet(NEIS_SHEET);
  try { if (typeof sh.clear === 'function') sh.clear(); } catch (e0) {}
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor(PALETTE.mint); } catch (e1) {}

  var headers = NEIS_HEADERS;
  var rows = [headers];
  students.forEach(function (st) {
    var p = neisProfileOf_(st);
    rows.push([st.num, st.name, st.grade, st.classNum, st.points, st.learned, st.quiz, st.write, st.practice, st.wrong, st.graduated, st.stampCount, p.strong, p.weak, p.draft,
      st.sem1 == null ? '' : st.sem1, st.sem2 == null ? '' : st.sem2, p.unitSummary || '', p.weakUnits || '']);
  });
  sh.getRange(1, 1, rows.length, headers.length).setValues(rows);

  var head = sh.getRange(1, 1, 1, headers.length);
  head.setBackground(PALETTE.deep).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
  try { sh.setFrozenRows(1); } catch (e2) {}
  var widths = [60, 90, 60, 60, 70, 80, 70, 70, 90, 70, 70, 70, 220, 280, 420, 90, 90, 360, 260];
  widths.forEach(function (w, i) { try { sh.setColumnWidth(i + 1, w); } catch (ew) {} });
  if (students.length) {
    sh.getRange(2, 1, students.length, headers.length).setVerticalAlignment('top').setWrap(true);
    sh.getRange(2, 5, students.length, 8).setNumberFormat('0.#');
    sh.getRange(2, 14, students.length, 1).setFontColor('#962A1E');
    sh.getRange(2, 15, students.length, 1).setFontWeight('bold').setFontColor(PALETTE.deep);
    sh.getRange(2, 13, students.length, 1).setFontColor('#1E7A46');
    /* v2.4: P~S열 — 학기 정답률 · 단원별 정답률 · 취약 단원 */
    sh.getRange(2, 16, students.length, 2).setNumberFormat('0.#').setFontWeight('bold').setFontColor(PALETTE.navy).setHorizontalAlignment('center');
    sh.getRange(2, 18, students.length, 2).setWrap(true).setVerticalAlignment('top');
    sh.getRange(2, 19, students.length, 1).setFontColor('#962A1E');
  }
  sh.getRange(1, 15, 1, 1).setNote('나이스(NEIS) 평가 입력란에 그대로 붙여넣을 수 있는 평어체 초안이에요. 학생에게 맞게 다듬어 쓰세요.');
  try { sh.getRange(1, 16, 1, 4).setNote('2022 개정 국어 학기·단원별 정답률은 「' + UNIT_SHEET + '」 탭에서 자동으로 계산돼요.'); } catch (eNote2) {}
  return { sheet: NEIS_SHEET, rows: students.length, students: students };
}

/* ── 📊 학생별 진단 리포트 (setupStudentDashboard) ──
 * 상단 B2 드롭다운에서 학생을 고르면 KPI 4장·영역별 막대 차트·부족한 영역 진단 박스·
 * 최근 작성 문장(연습기록)·복붙용 NEIS 평어체 문장이 수식으로 자동 전환돼요.
 */
function setupStudentDashboard() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var students = readNeisStudents_(ss);
  var sh = ss.getSheetByName(REPORT_SHEET);
  if (!sh) sh = ss.insertSheet(REPORT_SHEET);
  var oldCharts = (typeof sh.getCharts === 'function') ? sh.getCharts() : [];
  for (var c = 0; c < oldCharts.length; c++) { try { sh.removeChart(oldCharts[c]); } catch (ec) {} }
  try { if (typeof sh.clear === 'function') sh.clear(); } catch (e0) {}
  if (typeof sh.setHiddenGridlines === 'function') sh.setHiddenGridlines(true);
  try { if (typeof sh.setTabColor === 'function') sh.setTabColor(PALETTE.navy); } catch (e1) {}

  var COLS = 8;
  var colWidths = [110, 108, 108, 128, 128, 128, 112, 112];
  for (var cc = 1; cc <= COLS; cc++) sh.setColumnWidth(cc, colWidths[cc - 1]);
  /* 모든 행 높이를 명시적으로 지정해 도우미 표(I~Y)의 긴 문장이 리포트 행을 키우지 못하게 해요 */
  var heights = {
    1: 42, 2: 32, 3: 10,
    4: 26, 5: 30, 6: 30, 7: 22,
    8: 12,
    9: 28, 10: 24, 11: 24, 12: 24, 13: 24, 14: 24, 15: 24,
    16: 22, 17: 22, 18: 22, 19: 22, 20: 22, 21: 22, 22: 14,
    23: 32, 24: 26, 25: 30, 26: 30, 27: 50, 28: 12,
    29: 26, 30: 24, 31: 26, 32: 26, 33: 26, 34: 26, 35: 26, 36: 12,
    37: 26, 38: 32, 39: 32, 40: 32, 41: 24,
    42: 8, 43: 28, 44: 24, 45: 24, 46: 8, 47: 26, 48: 30, 49: 30, 50: 22
  };
  Object.keys(heights).forEach(function (k) { try { sh.setRowHeight(Number(k), heights[k]); } catch (eh) {} });

  sh.getRange(1, 1, 52, COLS).setBackground(PALETTE.bg).setFontColor(PALETTE.ink);

  /* 제목 */
  sh.getRange(1, 1, 1, COLS).merge().setValue('👑 학생별 진단 리포트 — 우리 반 맞춤법 학습 진단')
    .setFontSize(18).setFontWeight('bold').setFontColor(PALETTE.deep).setHorizontalAlignment('left').setVerticalAlignment('middle');

  /* 학생 선택 드롭다운 (B2) — 데이터 확인(Data validation)으로 도우미 목록을 연결 */
  sh.getRange(2, 1, 1, 1).setValue('👩‍🎓 학생 선택').setFontWeight('bold').setFontColor(PALETTE.deep).setHorizontalAlignment('left').setVerticalAlignment('middle');
  var selRange = sh.getRange(2, 2, 1, 2);
  selRange.merge();
  var firstKey = students.length ? neisChoiceKey_(students[0]) : '';
  selRange.setValue(firstKey).setBackground('#FFF8D9').setFontColor(PALETTE.deep).setFontWeight('bold').setFontSize(12)
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  try {
    sh.getRange(2, 4, 1, 5).merge().setValue('▼ B2 칸을 눌러 학생을 고르세요 — KPI·차트·진단·NEIS 문장이 저절로 바뀝니다.')
      .setFontColor(PALETTE.sub).setFontSize(9).setHorizontalAlignment('left').setVerticalAlignment('middle');
  } catch (eNote) {}

  /* 도우미 표 (열 L~Y) — 학생마다 한 줄. 이 표를 고르면 위 B2 드롭다운이 많아도 40명까지 보여 줘요. */
  var HELP_COL = 12; /* L */
  var NMAX = Math.max(students.length, 20);
  var helpStart = 4;
  sh.getRange(1, HELP_COL, 1, 18).setValue('🧰 도우미 표 (자동 계산 — 지우거나 고치지 마세요)').setFontColor(PALETTE.sub).setFontSize(9).setFontWeight('bold');
  var helpHead = ['선택키(번호 이름)', '총점', '배우기', '빈칸', '쓰기', '연습건수', '오답', '졸업', '도장', '오답졸업률', '잘하는 영역', '부족한 영역', 'NEIS 초안', '처방 한마디', '1학기 정답률', '2학기 정답률', '단원별 정답률 요약', '취약 단원'];
  sh.getRange(3, HELP_COL, 1, helpHead.length).setValues([helpHead]).setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold').setFontSize(9);

  /* 선택 위치(도우미 J2) · 선택한 학생 이름(도우미 J4) */
  /* I2 라벨, J2 수식 — 열 I(9) 라벨 · J(10) 수식 */
  sh.getRange(2, 9, 1, 1).setValue('선택 위치 →').setFontColor(PALETTE.sub).setFontSize(9).setHorizontalAlignment('right');
  sh.getRange(2, 10, 1, 1).setFormula('=IFERROR(MATCH($B$2,$L$' + helpStart + ':$L$' + (helpStart + NMAX - 1) + ',0),0)').setFontSize(9).setFontColor(PALETTE.sub);
  sh.getRange(3, 9, 1, 1).setValue('선택 학생 →').setFontColor(PALETTE.sub).setFontSize(9).setHorizontalAlignment('right');
  sh.getRange(3, 10, 1, 1).setFormula('=IFERROR(INDEX($L$' + helpStart + ':$L$' + (helpStart + NMAX - 1) + ',$J$2),"")').setFontSize(9).setFontColor(PALETTE.sub);
  sh.getRange(4, 9, 1, 1).setValue('선택 이름 →').setFontColor(PALETTE.sub).setFontSize(9).setHorizontalAlignment('right');
  sh.getRange(4, 10, 1, 1).setFormula('=IFERROR(INDEX(\'' + NEIS_SHEET + '\'!$B$2:$B$' + (NMAX + 1) + ',$J$2),"")').setFontSize(9).setFontColor(PALETTE.sub);

  var helpRows = [];
  for (var i = 0; i < NMAX; i++) {
    var hr = helpStart + i;
    var nr = 2 + i; /* '학생별 NEIS 평가표' 의 행 번호 */
    var nameCell = '\'' + NEIS_SHEET + '\'!$B$' + nr;
    var keyF = '=IF(' + nameCell + '="","",\'' + NEIS_SHEET + '\'!$A$' + nr + '&" "&' + nameCell + ')';
    var p = (i < students.length) ? neisProfileOf_(students[i]) : { prescribe: '' };
    helpRows.push([
      keyF,
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$E$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$F$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$G$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$H$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$I$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$J$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$K$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$L$' + nr + ')',
      '=IF($L' + hr + '="","",IFERROR(IF((' + '\'' + NEIS_SHEET + '\'!$J$' + nr + '+\'' + NEIS_SHEET + '\'!$K$' + nr + ')=0,0,ROUND(\'' + NEIS_SHEET + '\'!$K$' + nr + '/(\'' + NEIS_SHEET + '\'!$J$' + nr + '+\'' + NEIS_SHEET + '\'!$K$' + nr + ')*100,1)),0))',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$M$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$N$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$O$' + nr + ')',
      p.prescribe || '',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$P$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$Q$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$R$' + nr + ')',
      '=IF($L' + hr + '="","",\'' + NEIS_SHEET + '\'!$S$' + nr + ')'
    ]);
  }
  sh.getRange(helpStart, HELP_COL, NMAX, 18).setValues(helpRows).setFontSize(8).setFontColor(PALETTE.sub).setVerticalAlignment('top');
  sh.getRange(helpStart, HELP_COL + 13, NMAX, 1).setWrap(true);

  /* B2 데이터 확인(드롭다운) — 도우미 L열(선택키) */
  try {
    var rule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(sh.getRange(helpStart, HELP_COL, NMAX, 1), true)
      .setAllowInvalid(false)
      .setHelpText('학생을 고르세요')
      .build();
    selRange.setDataValidation(rule);
  } catch (dvErr) {}

  /* KPI 스코어카드 4장 — 라벨 4행 · 값 5~6행(2행 병합) · 안내 7행 */
  var BS = (SpreadsheetApp.BorderStyle || {});
  var idx = function (colLetter) { return '=IFERROR(INDEX($' + colLetter + '$' + helpStart + ':$' + colLetter + '$' + (helpStart + NMAX - 1) + ',$J$2),0)'; };
  var cards = [
    { col: 1, label: '⭐ 총점', ref: idx('M'), unit: '점', note: '학생현황 · 총점', accent: PALETTE.navy },
    { col: 3, label: '🎓 오답 졸업률', ref: idx('U'), unit: '%', note: '졸업 ÷ (오답+졸업)', accent: PALETTE.deep },
    { col: 5, label: '✍️ 연습 문장 수', ref: idx('Q'), unit: '건', note: '연습기록 · 작성 문장', accent: PALETTE.mint },
    { col: 7, label: '🏅 도장 수', ref: idx('T'), unit: '개', note: '학생현황 · 도장 수', accent: PALETTE.navy }
  ];
  cards.forEach(function (card) {
    var rngLabel = sh.getRange(4, card.col, 1, 2);
    rngLabel.merge();
    rngLabel.setValue(card.label).setBackground(card.accent).setFontColor('#FFFFFF')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
    var rngValue = sh.getRange(5, card.col, 2, 2);
    rngValue.merge();
    rngValue.setFormula(card.ref).setBackground(PALETTE.card).setFontColor(card.accent).setFontWeight('bold').setFontSize(26)
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('0.#');
    try { rngValue.setBorder(true, true, true, true, false, false, card.accent, BS.SOLID_MEDIUM || BS.SOLID || null); } catch (eb) {}
    var rngNote = sh.getRange(7, card.col, 1, 2);
    rngNote.merge();
    rngNote.setValue(card.unit + ' · ' + card.note).setBackground(PALETTE.soft).setFontColor(PALETTE.sub)
      .setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
  });

  /* 📊 영역별 활동 표 (A10:B15) + 세로 막대 차트 (D9에 배치) */
  sh.getRange(9, 1, 1, 3).merge().setValue('📊 영역별 활동 (선택 학생)').setBackground(PALETTE.navy).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
  var actHead = ['영역', '횟수'];
  var actRows = [
    ['배우기', idx('N')],
    ['빈칸 정답', idx('O')],
    ['쓰기 정답', idx('P')],
    ['오답 졸업', idx('S')],
    ['연습 문장', idx('Q')]
  ];
  sh.getRange(10, 1, 1, 2).setValues([actHead]).setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold');
  sh.getRange(11, 1, 5, 1).setValues(actRows.map(function (r) { return [r[0]]; })).setFontWeight('bold').setFontColor(PALETTE.ink);
  sh.getRange(11, 2, 5, 1).setFormulas(actRows.map(function (r) { return [r[1]]; }));
  try { sh.getRange(11, 2, 5, 1).setNumberFormat('0.#').setFontColor(PALETTE.deep).setFontWeight('bold'); } catch (ef) {}

  try {
    var builder = sh.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sh.getRange('A10:B15'))
      .setOption('title', '영역별 활동 — 선택한 학생')
      .setOption('width', 500)
      .setOption('height', 290)
      .setOption('backgroundColor', PALETTE.card)
      .setOption('fontName', 'Noto Sans KR')
      .setOption('titleTextStyle', { color: PALETTE.deep, fontSize: 13, bold: true })
      .setOption('legend', { position: 'none' })
      .setOption('colors', [PALETTE.mint])
      .setOption('vAxis', { title: '횟수', minValue: 0, textStyle: { color: PALETTE.sub } })
      .setOption('hAxis', { textStyle: { color: PALETTE.sub } });
    builder.setPosition(9, 4, 8, 0);
    sh.insertChart(builder.build());
  } catch (chartErr) {}

  /* 💪 잘하는 영역 · 🩺 부족한 영역 진단 박스 · 처방 한마디 */
  sh.getRange(23, 1, 1, 2).merge().setValue('💪 잘하는 영역').setFontWeight('bold').setFontColor('#1E7A46').setVerticalAlignment('middle');
  sh.getRange(23, 3, 1, 6).merge().setFormula(idx('V')).setBackground(PALETTE.card).setFontColor('#1E7A46').setFontWeight('bold')
    .setVerticalAlignment('middle').setHorizontalAlignment('left').setWrap(true);

  sh.getRange(24, 1, 1, COLS).merge().setValue('🩺 부족한 영역 진단 (자동 판정 — 오답 미졸업 · 쓰기 연습 · 문장 연습 · 배우기)')
    .setBackground('#962A1E').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  var weakBox = sh.getRange(25, 1, 2, COLS);
  weakBox.merge();
  weakBox.setFormula(idx('W')).setBackground('#FBEAE5').setFontColor('#5A1E12').setFontWeight('bold').setFontSize(11)
    .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('left');
  try { weakBox.setBorder(true, true, true, true, false, false, '#D9A79E', BS.SOLID || null); } catch (eb2) {}
  var rxBox = sh.getRange(27, 1, 1, COLS);
  rxBox.merge();
  rxBox.setFormula('=IF($J$2=0,"학생을 고르면 맞춤 처방이 여기에 보여요.","👉 "&IFERROR(INDEX($Y$' + helpStart + ':$Y$' + (helpStart + NMAX - 1) + ',$J$2),""))')
    .setBackground(PALETTE.card).setFontColor(PALETTE.deep).setFontSize(10).setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('left');

  /* 📝 최근 작성 문장 — 연습기록에서 선택 학생 것만 (최신 5개) */
  sh.getRange(29, 1, 1, COLS).merge().setValue('📝 최근 작성 문장 (연습기록 · 선택 학생 · 최신 5개)')
    .setBackground(PALETTE.navy).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange(30, 1, 1, 4).setValues([['시각', '낱말', '모드', '작성 문장']]).setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold').setFontSize(9);
  sh.getRange(31, 1, 1, 1).setFormula('=IFERROR(QUERY(\'' + PRACTICE_SHEET + '\'!$A$2:$F,"select A, D, E, F where C = \'"&$J$4&"\' order by A desc limit 5",0),"아직 연습기록이 없어요.")')
    .setFontSize(9).setVerticalAlignment('top').setWrap(true);
  sh.getRange(31, 4, 5, 1).setWrap(true);

  /* 📋 NEIS 평가 초안 (복붙용) */
  sh.getRange(37, 1, 1, COLS).merge().setValue('📋 NEIS 평가 초안 (복붙용 — 나이스 입력란에 그대로 붙여넣고 다듬어 쓰세요)')
    .setBackground('#1E7A46').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  var neisBox = sh.getRange(38, 1, 3, COLS);
  neisBox.merge();
  neisBox.setFormula(idx('X')).setBackground(PALETTE.card).setFontColor(PALETTE.ink).setFontWeight('bold').setFontSize(12)
    .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('left');
  try { neisBox.setBorder(true, true, true, true, false, false, '#1E7A46', BS.SOLID_MEDIUM || BS.SOLID || null); } catch (eb3) {}
  sh.getRange(41, 1, 1, COLS).merge()
    .setValue('※ NEIS(나이스) 과목별 세부능력 및 특기사항·행동특성 입력란에 붙여넣은 뒤, 학생에게 맞게 다듬어 주세요. 수치는 학생현황·연습기록·단원별 기록에서 자동으로 계산돼요.')
    .setFontSize(9).setFontColor(PALETTE.sub).setVerticalAlignment('middle');

  /* v2.4: 📈 학기별 · 단원별 정답률 (선택 학생) */
  var dispIdx = function (colLetter) {
    var ref = 'IFERROR(INDEX($' + colLetter + '$' + helpStart + ':$' + colLetter + '$' + (helpStart + NMAX - 1) + ',$J$2),"")';
    return '=IF($J$2=0,"—",IF(' + ref + '="","—",' + ref + '))';
  };
  sh.getRange(43, 1, 1, COLS).merge().setValue('📈 학기별 · 단원별 정답률 (선택 학생 · 2022 개정 국어)')
    .setBackground(PALETTE.navy).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange(44, 1, 1, 2).merge().setValue('1학기 정답률(%)').setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold').setFontSize(9).setVerticalAlignment('middle');
  sh.getRange(44, 3, 1, 2).merge().setFormula(dispIdx('Z')).setBackground(PALETTE.card).setFontWeight('bold').setFontColor(PALETTE.navy).setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('0.#');
  sh.getRange(45, 1, 1, 2).merge().setValue('2학기 정답률(%)').setBackground(PALETTE.soft).setFontColor(PALETTE.deep).setFontWeight('bold').setFontSize(9).setVerticalAlignment('middle');
  sh.getRange(45, 3, 1, 2).merge().setFormula(dispIdx('AA')).setBackground(PALETTE.card).setFontWeight('bold').setFontColor(PALETTE.navy).setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('0.#');
  sh.getRange(44, 5, 2, 1).merge().setValue('🔥 취약 단원').setBackground('#962A1E').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(44, 6, 2, 3).merge().setFormula(dispIdx('AC')).setBackground('#FBEAE5').setFontColor('#5A1E12').setFontWeight('bold').setFontSize(10).setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('left');
  sh.getRange(47, 1, 1, COLS).merge().setValue('📚 단원별 정답률 요약 (학기·단원별 정답/총문항과 정답률)')
    .setBackground('#1E7A46').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange(48, 1, 2, COLS).merge().setFormula(dispIdx('AB')).setBackground(PALETTE.card).setFontColor(PALETTE.ink).setFontSize(10).setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('left');
  sh.getRange(50, 1, 1, COLS).merge()
    .setValue('※ 학기·단원 정답률은 「' + UNIT_SHEET + '」 탭(학생×단원 누적)에서 자동 계산돼요. 기록을 시트에 저장한 뒤 [👑 우리말 맞춤법] → [📊 우리반 대시보드 만들기 / 갱신]을 누르면 최신으로 바뀌어요.')
    .setFontSize(9).setFontColor(PALETTE.sub).setVerticalAlignment('middle');

  /* 열 너비 + 도우미 표(I~Y) 줄바꿈 차단 및 숨김 처리(리포트 행이 거대해지는 문제 방지) */
  try { sh.setColumnWidth(9, 86); sh.setColumnWidth(10, 96); sh.setColumnWidth(11, 70); } catch (ew2) {}
  for (var hc = 12; hc <= 29; hc++) { try { sh.setColumnWidth(hc, 86); } catch (ew3) {} }
  var helperRng = sh.getRange(1, 9, Math.max(52, helpStart + NMAX), 21);
  helperRng.setFontColor(PALETTE.sub).setFontSize(8);
  try {
    if (SpreadsheetApp.WrapStrategy && SpreadsheetApp.WrapStrategy.CLIP) {
      helperRng.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    } else {
      helperRng.setWrap(false);
    }
  } catch (ewrap) {}
  try { if (typeof sh.hideColumns === 'function') sh.hideColumns(9, 21); } catch (ehide) {}
  /* 숨김·CLIP 이후에도 행 높이를 한 번 더 고정 */
  Object.keys(heights).forEach(function (k) { try { sh.setRowHeight(Number(k), heights[k]); } catch (eh2) {} });
  /* v2.4: 새로 붙인 도우미 Z~AC열은 줄바꿈을 잘라(CLIP) 두고 행 높이를 다시 고정 */
  try {
    var extraHelp = sh.getRange(1, 26, Math.max(52, helpStart + NMAX), 4);
    if (SpreadsheetApp.WrapStrategy && SpreadsheetApp.WrapStrategy.CLIP) extraHelp.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    else extraHelp.setWrap(false);
  } catch (ewrap2) {}
  Object.keys(heights).forEach(function (k) { try { sh.setRowHeight(Number(k), heights[k]); } catch (eh3) {} });

  return { sheet: REPORT_SHEET, students: students.length };
}

/* 드롭다운에 보이는 학생 키 — '5 김민수' (번호가 없으면 이름만) */
function neisChoiceKey_(st) {
  return (st.num ? (st.num + ' ') : '') + (st.name || '');
}

/* 메뉴: 📝 학생별 NEIS 평가표 / 진단 리포트 만들기 — 두 탭을 함께 만들어요. */
function setupNeis() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var a = setupNeisSheet();
  var b = setupStudentDashboard();
  var c = null;
  try { c = buildUnitStatus_(ss); } catch (eu) {}
  return '📝 학생별 NEIS 평가표(' + a.rows + '명) · 학생별 진단 리포트' + (c ? ' · 단원별 현황(' + c.rows + '단원)' : '') + ' 를 만들었어요 — 시트 메뉴 [👑 우리말 맞춤법]에서 다시 갱신할 수 있어요.';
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
