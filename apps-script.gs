/**
 * 성의주 수제 버선 주문 — 올인원 Apps Script (주문 접수 + 자동 입금매칭 + 제작 대시보드 + 시트 감시 알림)
 *
 * 설치
 *  1. 구글 시트 > 확장 프로그램 > Apps Script 에 이 파일 내용 전체를 붙여넣기
 *  2. 저장 후 시트를 새로고침하면 상단에 메뉴 [🧦 버선 주문 관리] 가 생깁니다.
 *  3. 메뉴 > 대시보드 새로고침  → `주문내역`(14열)·`제작현황_요약`·`단체주문_집계`·`입금알림_로그` 시트 자동 생성
 *  4. 배포 > 새 배포 > 유형: 웹 앱 / 실행 계정: 본인 / 액세스: 모든 사용자 → 나온 /exec URL을
 *     index.html 의 CONFIG.appsScriptUrl 에 넣습니다.
 *
 * 시트 구성
 *  - 주문내역        : 접수시각 ~ 입금확인(13열) + 입금확인시각(14열)
 *  - 제작현황_요약   : 사이즈별 총/입금완료/미입금 수량, 수령방식별 건수, 입금현황 (수식 자동 집계)
 *  - 단체주문_집계   : 단체주문 문자열(`[단체] 240×5, 260×8`)을 사이즈별로 풀어 쌓는 보조 시트 (자동 관리·직접 수정 금지)
 *  - 입금알림_로그   : 수신한 입금 알림과 매칭 결과 기록
 *
 * 입금 알림 연동 (아무거나)
 *  A. 웹훅 : 아래 JSON 을 웹 앱 URL 로 POST (아이폰 단축어 / 문자 자동화도 같은 방식)
 *     { "type": "deposit", "sender": "홍길동", "amount": 15000, "rawText": "홍길동님이 15,000원을 입금했어요" }
 *     { "type": "deposit", "text": "홍길동님이 15,000원을 입금했어요" }
 *  B. 메일 : 토스뱅크 입금 알림 메일을 Gmail 로 받는 경우
 *     메뉴 > 이메일 입금확인 지금 실행  /  메뉴 > 5분 자동확인 켜기 (5분마다 자동 실행)
 *
 * 매칭 규칙 (입금확인 = '대기' 행만 대상, 입금자명 공백 제거 비교 + 총액 일치)
 *  - 1건 일치  → 입금확인 '완료' + 입금확인시각 기록
 *  - 2건 이상  → '확인필요' 로 표시 (동명이인·동일금액 오처리 방지)
 *  - 0건       → 입금알림_로그에 '미매칭' 기록
 *
 * 동시 접수·입금 알림
 *  - doPost / 시트 감시 / 메일 입금확인은 모두 `LockService.getScriptLock()` 으로 직렬화됩니다.
 *    (주문 2건이 같은 순간에 들어와도 행이 겹치거나 입금 매칭이 엇갈리지 않음)
 *
 * 시트 감시 자동 알림
 *  - checkSheetWatchAndNotify() : ① 확인필요 ② 접수 후 24시간 이상 대기(미입금) ③ 신규 완료(제작 필요)를 집계해
 *    하나라도 있으면 시트 소유자(Session.getEffectiveUser)에게 요약 메일을 보냅니다.
 *  - 같은 상태가 이어지면 다시 보내지 않고, 새 건이 생기거나 24시간이 지났을 때만 다시 보냅니다.
 *  - 메뉴 > 시트 감시 메일 지금 실행 / 매일 오전 9시 시트 감시 켜기
 */

var SHEET_ORDER = '주문내역';
var SHEET_DASH = '제작현황_요약';
var SHEET_GROUP = '단체주문_집계';
var SHEET_LOG = '입금알림_로그';

var ORDER_HEADERS = ['접수시각', '이름', '연락처', '입금자명', '사이즈', '수량', '수령방식',
  '픽업장소', '픽업시간', '주소', '총액(원)', '기타옵션/메모', '입금확인', '입금확인시각'];
var LOG_HEADERS = ['수신시각', '경로', '입금자명', '금액(원)', '결과', '매칭행', '원문', '비고'];
var GROUP_HEADERS = ['주문행', '접수시각', '이름', '단체명', '입금확인',
  '220', '230', '240', '250', '260', '270', '280'];

var SIZES = ['220mm', '230mm', '240mm', '250mm', '260mm', '270mm', '280mm'];
var STATUS_WAIT = '대기';
var STATUS_DONE = '완료';
var STATUS_CHECK = '확인필요';

var COL_TOTAL = 11;   // 총액(원)
var COL_STATUS = 13;  // 입금확인
var COL_STAMP = 14;   // 입금확인시각

var LOCK_TIMEOUT_MS = 10000;
var DASH_VERSION = 'v2';   // 대시보드 레이아웃 버전 (낮은 버전이면 자동 재생성)
var WATCH_STATE_KEY = 'SHEET_WATCH_STATE';       // { sig, at }
var WATCH_DONE_KEY = 'SHEET_WATCH_DONE_STAMP';   // 마지막으로 알린 완료 건의 입금확인시각
var WATCH_REPEAT_MS = 24 * 3600 * 1000;          // 같은 상태라도 하루에 한 번은 다시 알림
var WAIT_LIMIT_MS = 24 * 3600 * 1000;            // '대기' 24시간 초과 기준


/* ───────────────────────── 웹 앱 진입점 ───────────────────────── */

function doPost(e) {
  var lock = null;
  try {
    // 주문 접수와 입금 웹훅이 동시에 들어와도 행/매칭이 엇갈리지 않도록 직렬화
    lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT_MS);

    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
    var data = {};
    try { data = JSON.parse(raw); } catch (err) { data = {}; }
    if (!data || typeof data !== 'object') data = {};

    // 1) 입금 알림 웹훅
    if (String(data.type || '').toLowerCase() === 'deposit') {
      var r = applyDeposit_(data, 'webhook');
      return jsonOutput_({
        ok: true, type: 'deposit', result: r.status,
        sender: r.sender, amount: r.amount, matchedRows: r.rows
      });
    }

    // 2) 주문 접수 (기존 13열 주문 JSON 100% 호환)
    return jsonOutput_(appendOrder_(data));
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (ignore) { /* 이미 풀렸거나 획득 실패 */ }
    }
  }
}

function doGet() {
  // 배포 확인용 (데이터는 반환하지 않음)
  return jsonOutput_({ ok: true, service: 'beoseon-order', sheets: [SHEET_ORDER, SHEET_DASH, SHEET_GROUP, SHEET_LOG] });
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ───────────────────────── 잠금 도우미 ───────────────────────── */

/**
 * 스크립트 잠금을 잡고 fn 을 실행합니다. (중첩 호출 금지 — 잠금은 재진입되지 않습니다)
 * 잠금을 잡지 못하면 Error 를 던지므로 호출한 쪽에서 처리합니다.
 */
function withScriptLock_(fn, timeoutMs) {
  var lock = LockService.getScriptLock();
  var got = false;
  try {
    got = lock.tryLock(timeoutMs || LOCK_TIMEOUT_MS);
    if (!got) throw new Error('시트 잠금 대기 초과 — 다른 작업이 실행 중입니다');
    return fn();
  } finally {
    if (got) {
      try { lock.releaseLock(); } catch (ignore) { /* 무시 */ }
    }
  }
}


/* ───────────────────────── 시트 준비 ───────────────────────── */

function getOrderSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_ORDER);

  if (!sh) {
    // 기존 배포본(활성 시트에 13열로 쌓이던 시트)을 그대로 승계
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      var s = sheets[i];
      if (s.getLastRow() === 0) continue;
      var head = s.getRange(1, 1, 1, Math.min(Math.max(s.getLastColumn(), 1), 13)).getValues()[0];
      if (String(head[0]).trim() === '접수시각' && String(head[1]).trim() === '이름') {
        s.setName(SHEET_ORDER);
        sh = s;
        break;
      }
    }
  }
  if (!sh) sh = ss.insertSheet(SHEET_ORDER);

  ensureOrderLayout_(sh);
  return sh;
}

function ensureOrderLayout_(sh) {
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
    sh.setFrozenRows(1);
    styleHeader_(sh.getRange(1, 1, 1, ORDER_HEADERS.length));
    decorateOrderSheet_(sh);
    return;
  }

  // 헤더 보정 (13열 → 14열 승계, 빈 헤더 채움)
  var width = Math.max(sh.getLastColumn(), ORDER_HEADERS.length);
  var cur = sh.getRange(1, 1, 1, width).getValues()[0];
  var dirty = false;
  for (var i = 0; i < ORDER_HEADERS.length; i++) {
    if (String(cur[i] || '').trim() === '') { cur[i] = ORDER_HEADERS[i]; dirty = true; }
  }
  if (dirty) {
    sh.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([cur.slice(0, ORDER_HEADERS.length)]);
    styleHeader_(sh.getRange(1, 1, 1, ORDER_HEADERS.length));
  }
  decorateOrderSheet_(sh);
}

function decorateOrderSheet_(sh) {
  // 검증·서식은 한 번만 (이미 걸려 있으면 건너뜀)
  if (sh.getRange(2, COL_STATUS).getDataValidation()) return;

  var statusRange = sh.getRange(2, COL_STATUS, Math.max(sh.getMaxRows() - 1, 1), 1);
  statusRange.setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([STATUS_WAIT, STATUS_DONE, STATUS_CHECK], true)
      .setAllowInvalid(true)
      .build()
  );

  sh.getRange(2, COL_TOTAL, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('#,##0');
  sh.getRange(2, COL_STAMP, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('yyyy-mm-dd hh:mm');

  var rules = [
    cellRule_(statusRange, STATUS_DONE, '#d1fae5', '#065f46'),
    cellRule_(statusRange, STATUS_CHECK, '#fef3c7', '#92400e'),
    cellRule_(statusRange, STATUS_WAIT, '#f3f4f6', '#374151')
  ];
  sh.setConditionalFormatRules(rules);
}

function cellRule_(range, text, bg, fg) {
  return SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(text)
    .setBackground(bg)
    .setFontColor(fg)
    .setRanges([range])
    .build();
}

function styleHeader_(range) {
  range.setBackground('#111827').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
}

function getLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_LOG);
  if (!sh) sh = ss.insertSheet(SHEET_LOG);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    sh.setFrozenRows(1);
    styleHeader_(sh.getRange(1, 1, 1, LOG_HEADERS.length));
  }
  return sh;
}


/* ───────────────────────── 주문 접수 ───────────────────────── */

function appendOrder_(data) {
  var sh = getOrderSheet_();
  sh.appendRow([
    new Date(),
    data.name || '',
    data.phone || '',
    data.depositor || data.name || '',
    data.size || '',
    data.qty || 1,
    data.delivery || '',
    data.pickupPlace || '',
    data.pickupTime || '',
    data.address || '',
    toNumber_(data.total != null ? data.total : data.totalAmount),
    data.memo || '',
    STATUS_WAIT,
    ''
  ]);

  // 대시보드·단체주문 집계는 실패해도 주문 저장은 유지
  try { refreshSummary_(); } catch (err) { /* 집계 실패는 메뉴 > 대시보드 새로고침 으로 복구 */ }

  return { ok: true, type: 'order', row: sh.getLastRow() };
}


/* ───────────────────────── 대시보드 ───────────────────────── */

function setupDashboard() {
  getOrderSheet_();          // 주문내역 확보
  var sh = ensureDashboard_(true);
  rebuildGroupSummary_();    // 단체주문 보조 표
  return sh.getName();
}

/**
 * 대시보드 요약 갱신 (수식 유지 + 단체주문 보조 표 재계산 + 갱신시각 기록)
 * 메뉴·주문 접수·수동 편집(onEdit)에서 호출됩니다.
 */
function refreshSummary_() {
  var dash = ensureDashboard_(false);
  var group = rebuildGroupSummary_();
  dash.getRange(2, 2).setValue(new Date()).setNumberFormat('yyyy-mm-dd hh:mm');
  return { dashboard: dash.getName(), groupRows: group.rows };
}

/** 호환용 이름 */
function refreshDashboard() {
  return refreshSummary_();
}

function ensureDashboard_(force) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_DASH);
  if (!sh) {
    sh = ss.insertSheet(SHEET_DASH);
    force = true;
  }
  // 예전 버전(단체주문 집계 없는) 대시보드는 한 번 새로 만든다
  if (!force && sh.getLastRow() > 0) {
    var tag = '';
    try { tag = String(sh.getRange(1, 8).getValue() || '').trim(); } catch (err) { tag = ''; }
    if (tag !== DASH_VERSION) force = true;
  }
  if (force || sh.getLastRow() === 0) buildDashboard_(sh);
  return sh;
}

function groupColLetter_(sizeIndex) {
  return String.fromCharCode('F'.charCodeAt(0) + sizeIndex); // F ~ L
}

function buildDashboard_(sh) {
  var order = "'" + SHEET_ORDER + "'";
  var group = "'" + SHEET_GROUP + "'";

  // 작업 영역 확보 (행/열이 모자라면 늘림)
  if (sh.getMaxRows() < 40) sh.insertRowsAfter(sh.getMaxRows(), 40 - sh.getMaxRows());
  if (sh.getMaxColumns() < 8) sh.insertColumnsAfter(sh.getMaxColumns(), 8 - sh.getMaxColumns());

  sh.getRange(1, 1, 40, 8).breakApart();
  sh.clear();
  sh.clearConditionalFormatRules();

  var r = 1;

  // 제목
  sh.getRange(r, 1, 1, 6).merge()
    .setValue('🧦 버선 주문 제작 현황')
    .setFontSize(15).setFontWeight('bold')
    .setBackground('#111827').setFontColor('#ffffff')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.setRowHeight(r, 36);
  r++;

  sh.getRange(r, 1).setValue('갱신시각').setFontWeight('bold');
  sh.getRange(r, 2).setValue(new Date()).setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange(r, 3, 1, 4).merge()
    .setValue('사이즈·수령방식·입금 현황은 아래 수식으로 자동 집계됩니다. 주문이 들어오면 바로 반영됩니다.')
    .setFontSize(10).setFontColor('#6b7280');
  r += 2;

  // ── 사이즈별 (개인 주문 = 수식, 단체 주문 = 단체주문_집계 보조 표 합산)
  var sizeHeadRow = r;
  sh.getRange(sizeHeadRow, 1, 1, 5)
    .setValues([['사이즈', '총 주문 수량', '입금완료 수량', '미입금 수량', '주문 건수']]);
  styleHeader_(sh.getRange(sizeHeadRow, 1, 1, 5));
  r++;

  var sizeStart = r;
  var sizeRows = SIZES.map(function (s, i) {
    var row = sizeStart + i;
    var crit = '"*"&$A' + row + '&"*"';
    var gcol = groupColLetter_(i);
    var g = group + '!' + gcol + ':' + gcol;
    var gs = group + '!$E:$E';
    return [
      s,
      '=SUMIFS(' + order + '!$F:$F,' + order + '!$E:$E,' + crit + ',' + order + '!$E:$E,"<>*단체*")' +
        '+SUM(' + g + ')',
      '=SUMIFS(' + order + '!$F:$F,' + order + '!$E:$E,' + crit + ',' + order + '!$E:$E,"<>*단체*",' +
        order + '!$M:$M,"' + STATUS_DONE + '")+SUMIFS(' + g + ',' + gs + ',"' + STATUS_DONE + '")',
      '=SUMIFS(' + order + '!$F:$F,' + order + '!$E:$E,' + crit + ',' + order + '!$E:$E,"<>*단체*",' +
        order + '!$M:$M,"<>' + STATUS_DONE + '")+SUMIFS(' + g + ',' + gs + ',"<>' + STATUS_DONE + '")',
      '=COUNTIFS(' + order + '!$E:$E,' + crit + ',' + order + '!$E:$E,"<>*단체*")' +
        '+COUNTIFS(' + g + ',">0")'
    ];
  });
  sh.getRange(sizeStart, 1, sizeRows.length, 5).setValues(sizeRows);
  r = sizeStart + sizeRows.length;

  var totalRowNo = r;
  sh.getRange(totalRowNo, 1, 1, 5).setValues([[
    '합계',
    '=SUM(B' + sizeStart + ':B' + (totalRowNo - 1) + ')',
    '=SUM(C' + sizeStart + ':C' + (totalRowNo - 1) + ')',
    '=SUM(D' + sizeStart + ':D' + (totalRowNo - 1) + ')',
    '=SUM(E' + sizeStart + ':E' + (totalRowNo - 1) + ')'
  ]]);
  sh.getRange(totalRowNo, 1, 1, 5).setFontWeight('bold').setBackground('#e5e7eb');
  r = totalRowNo + 2;

  // ── 수령 방식 (대회장·시합장 모두 '대회장'으로 합산)
  var delivStart = r;
  sh.getRange(delivStart, 1, 1, 2).setValues([['수령 방식', '건수']]);
  styleHeader_(sh.getRange(delivStart, 1, 1, 2));
  sh.getRange(delivStart + 1, 1, 4, 2).setValues([
    ['용인대학교 (직접픽업)', '=COUNTIFS(' + order + '!$G:$G,"직접픽업",' + order + '!$H:$H,"용인대*")'],
    ['대회장 (직접픽업)', '=COUNTIFS(' + order + '!$G:$G,"직접픽업",' + order + '!$H:$H,"대회장*")+COUNTIFS(' + order + '!$G:$G,"직접픽업",' + order + '!$H:$H,"시합장*")'],
    ['택배 배송', '=COUNTIF(' + order + '!$G:$G,"*택배*")'],
    ['합계', '=SUM(B' + (delivStart + 1) + ':B' + (delivStart + 3) + ')']
  ]);
  sh.getRange(delivStart + 4, 1, 1, 2).setFontWeight('bold').setBackground('#e5e7eb');
  r = delivStart + 6;

  // ── 입금 현황
  var payStart = r;
  sh.getRange(payStart, 1, 1, 2).setValues([['입금 현황', '값']]);
  styleHeader_(sh.getRange(payStart, 1, 1, 2));

  var payRows = [
    ['총 입금완료 금액(원)', '=SUMIF(' + order + '!$M:$M,"' + STATUS_DONE + '",' + order + '!$K:$K)'],
    ['입금완료 건수', '=COUNTIF(' + order + '!$M:$M,"' + STATUS_DONE + '")'],
    ['미입금(대기) 건수', '=COUNTIF(' + order + '!$M:$M,"' + STATUS_WAIT + '")'],
    ['24시간 초과 미입금 건수', '=COUNTIFS(' + order + '!$M:$M,"' + STATUS_WAIT + '",' + order + '!$A:$A,"<"&(NOW()-1))'],
    ['확인필요 건수', '=COUNTIF(' + order + '!$M:$M,"' + STATUS_CHECK + '")'],
    ['단체주문 건수', '=COUNTIF(' + order + '!$E:$E,"*단체*")'],
    ['단체주문 켤레수', '=SUMIF(' + order + '!$E:$E,"*단체*",' + order + '!$F:$F)'],
    ['총 주문 수량', '=SUM(' + order + '!$F:$F)'],
    ['총 주문 금액(원)', '=SUM(' + order + '!$K:$K)'],
    ['미수금(원)', '']
  ];
  var payAmountRow = payStart + 1;        // 총 입금완료 금액
  var payTotalAmountRow = payStart + 9;   // 총 주문 금액
  payRows[payRows.length - 1][1] = '=B' + payTotalAmountRow + '-B' + payAmountRow;

  sh.getRange(payStart + 1, 1, payRows.length, 2).setValues(payRows);
  r = payStart + 1 + payRows.length;

  // ── 안내
  var noteRow = r + 1;
  sh.getRange(noteRow, 1, 6, 1).setValues([
    ['· 입금확인 값 : 대기 / 완료 / 확인필요 (입금알림이 자동으로 바꿔 줍니다)'],
    ['· 단체주문(`[단체] 240×5, 260×8`) 사이즈별 수량은 `' + SHEET_GROUP + '` 보조 시트에서 자동 계산됩니다 (직접 수정 금지)'],
    ['· 입금 알림은 웹훅(JSON type:"deposit") 또는 메뉴 > 이메일 입금확인 으로 들어옵니다'],
    ['· 입금자명이 주문서와 다르면 자동매칭되지 않으니 주문내역에서 직접 "완료"로 바꿔 주세요'],
    ['· 시트 감시 알림 : 확인필요 / 24시간 미입금 / 신규 완료 건을 메일로 요약 (메뉴 > 시트 감시 메일 지금 실행)'],
    ['· 상세 내역 : ' + SHEET_ORDER + ' 시트 · 입금 알림 기록 : ' + SHEET_LOG + ' 시트']
  ]);
  sh.getRange(noteRow, 1, 6, 1).setFontSize(10).setFontColor('#6b7280');

  // 서식
  var maxRows = Math.max(noteRow + 6, 26);
  sh.getRange(sizeStart, 1, SIZES.length, 5).setNumberFormat('#,##0');
  sh.getRange(sizeStart, 1, SIZES.length + 1, 1).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(delivStart + 1, 2, 3, 1).setNumberFormat('#,##0');
  sh.getRange(payStart + 1, 2, payRows.length, 1).setNumberFormat('#,##0');
  sh.getRange(sizeStart, 2, SIZES.length + 1, 4).setHorizontalAlignment('center');
  sh.getRange(delivStart + 1, 2, 3, 1).setHorizontalAlignment('center');
  sh.getRange(payStart + 1, 2, payRows.length, 1).setHorizontalAlignment('right');

  sh.setColumnWidth(1, 220);
  sh.setColumnWidths(2, 4, 120);
  sh.setColumnWidth(6, 140);
  sh.setFrozenRows(1);

  // 레이아웃 버전 표식 (H1 — 화면에는 보이지 않게 흰 글씨)
  sh.getRange(1, 8).setValue(DASH_VERSION).setFontSize(8).setFontColor('#ffffff');

  if (sh.getMaxRows() > maxRows) {
    sh.deleteRows(maxRows + 1, sh.getMaxRows() - maxRows);
  }
}

/**
 * 단체주문_집계 보조 시트 재작성
 *  각 단체주문 행을 [주문행, 접수시각, 이름, 단체명, 입금확인, 220, 230, … 280] 로 풀어 쌓습니다.
 *  제작현황_요약의 사이즈별 합계가 이 표를 참조합니다.
 */
function rebuildGroupSummary_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var order = getOrderSheet_();

  var sh = ss.getSheetByName(SHEET_GROUP);
  if (!sh) sh = ss.insertSheet(SHEET_GROUP);

  var last = order.getLastRow();
  var rows = [];
  var groups = 0;

  if (last >= 2) {
    var vals = order.getRange(2, 1, last - 1, ORDER_HEADERS.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var sizeText = String(vals[i][4] || '');
      var parsed = parseSizeCell_(sizeText, vals[i][5]);
      if (!parsed.group || !parsed.count) continue;
      var row = [i + 2, vals[i][0], String(vals[i][1] || ''), groupNameFromMemo_(vals[i][11]),
        String(vals[i][COL_STATUS - 1] || '') || STATUS_WAIT];
      for (var s = 0; s < SIZES.length; s++) {
        var mm = SIZES[s].replace('mm', '');
        row.push(parsed.sizes[mm] || 0);
      }
      rows.push(row);
      groups++;
    }
  }

  var needRows = rows.length + 1;
  if (sh.getMaxRows() < needRows) sh.insertRowsAfter(sh.getMaxRows(), needRows - sh.getMaxRows());
  if (sh.getMaxColumns() < GROUP_HEADERS.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), GROUP_HEADERS.length - sh.getMaxColumns());
  }

  // 기존 내용 정리 후 다시 쓰기 (행이 줄어도 남지 않게)
  sh.clear();
  sh.getRange(1, 1, 1, GROUP_HEADERS.length).setValues([GROUP_HEADERS]);
  styleHeader_(sh.getRange(1, 1, 1, GROUP_HEADERS.length));
  if (rows.length) {
    sh.getRange(2, 1, rows.length, GROUP_HEADERS.length).setValues(rows);
    sh.getRange(2, 6, rows.length, SIZES.length).setNumberFormat('#,##0');
    sh.getRange(2, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  }
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 70);
  sh.setColumnWidth(2, 130);
  sh.setColumnWidth(3, 100);
  sh.setColumnWidth(4, 150);
  sh.setColumnWidths(5, SIZES.length + 1, 60);

  return { rows: groups, sheet: sh.getName() };
}

function groupNameFromMemo_(memo) {
  var m = String(memo == null ? '' : memo).match(/\[단체\s*:\s*([^\]]*)\]/);
  return m ? String(m[1]).trim() : '';
}

/**
 * '사이즈' 셀 문자열을 사이즈별 수량으로 풀어냅니다.
 *   '250mm' (+ 수량 3)          → { group:false, sizes:{'250':3}, count:1 }
 *   '[단체] 240×5, 260×8'       → { group:true,  sizes:{'240':5,'260':8}, count:2, qty:13 }
 */
function parseSizeCell_(sizeText, qty) {
  var s = String(sizeText == null ? '' : sizeText).replace(/\s+/g, ' ').trim();
  var out = { group: false, sizes: {}, count: 0, qty: 0 };

  if (!s) return out;
  out.group = /단체/.test(s);

  var re = /(\d{2,3})\s*(?:mm)?\s*[×xX*]\s*(\d+)/g;
  var m;
  while ((m = re.exec(s)) !== null) {
    var mm = normalizeSize_(m[1]);
    var q = parseInt(m[2], 10);
    if (!mm || !(q > 0)) continue;
    out.sizes[mm] = (out.sizes[mm] || 0) + q;
    out.qty += q;
    out.count++;
  }

  if (!out.count) {
    var one = s.match(/(\d{2,3})\s*(?:mm)?/);
    if (one) {
      var mm1 = normalizeSize_(one[1]);
      var q1 = toNumber_(qty);
      if (mm1) {
        out.sizes[mm1] = q1 > 0 ? q1 : 1;
        out.qty = out.sizes[mm1];
        out.count = 1;
      }
    }
  }
  return out;
}

function normalizeSize_(v) {
  var n = toNumber_(v);
  if (!n) return '';
  if (n >= 22 && n <= 28) n = n * 10;   // '25' → 250
  if (n < 150 || n > 320) return '';
  return String(Math.round(n));
}


/* ───────────────────────── 입금 매칭 ───────────────────────── */

function applyDeposit_(data, path) {
  var p = parseDeposit_(data);
  return recordDeposit_(p.sender, p.amount, p.raw, path);
}

/**
 * 입금 1건 기록·매칭. 호출한 쪽이 스크립트 잠금을 잡고 있어야 합니다.
 * (doPost 는 waitLock, 메일 확인은 withScriptLock_ 으로 감쌈)
 */
function recordDeposit_(sender, amount, raw, path, noRefresh) {
  var log = getLogSheet_();
  var now = new Date();
  var name = normName_(sender);
  var amt = toNumber_(amount);

  if (!name || !amt) {
    log.appendRow([now, path, name || '', amt || '', '파싱실패', '', truncate_(raw, 400),
      '입금자명 또는 금액을 읽지 못함']);
    return { status: '파싱실패', rows: [], sender: name, amount: amt };
  }

  var sh = getOrderSheet_();
  var hits = findRows_(sh, name, amt, STATUS_WAIT);

  if (hits.length === 1) {
    var row = hits[0];
    sh.getRange(row, COL_STATUS).setValue(STATUS_DONE);
    sh.getRange(row, COL_STAMP).setValue(now).setNumberFormat('yyyy-mm-dd hh:mm');
    log.appendRow([now, path, name, amt, '매칭완료', row, truncate_(raw, 400), '입금확인 자동 처리']);
    if (!noRefresh) { try { refreshSummary_(); } catch (err) { /* 대시보드 갱신 실패는 무시 (다음 접수/메뉴에서 복구) */ } }
    return { status: '매칭완료', rows: hits, sender: name, amount: amt };
  }

  if (hits.length > 1) {
    for (var i = 0; i < hits.length; i++) {
      sh.getRange(hits[i], COL_STATUS).setValue(STATUS_CHECK);
    }
    log.appendRow([now, path, name, amt, '확인필요', hits.join(','), truncate_(raw, 400),
      hits.length + '건 동일 이름·금액 — 수동 확인 필요']);
    if (!noRefresh) { try { refreshSummary_(); } catch (err) { /* 무시 */ } }
    return { status: '확인필요', rows: hits, sender: name, amount: amt };
  }

  // 0건 — 이미 완료된 주문과 같은 입금인지 구분해 기록
  var doneRow = findRows_(sh, name, amt, STATUS_DONE);
  log.appendRow([now, path, name, amt, '미매칭', doneRow.length ? doneRow[0] : '',
    truncate_(raw, 400),
    doneRow.length ? '이미 완료 처리된 주문과 일치' : '대기 중인 주문 없음']);
  return { status: '미매칭', rows: [], sender: name, amount: amt };
}

function findRows_(sh, name, amount, status) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, COL_STATUS).getValues();
  var target = normName_(name);
  var want = toNumber_(amount);
  var hits = [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][COL_STATUS - 1] || '').trim() !== status) continue;
    if (normName_(vals[i][3]) !== target) continue;
    if (toNumber_(vals[i][COL_TOTAL - 1]) !== want) continue;
    hits.push(i + 2);
  }
  return hits;
}

/**
 * 입금 알림 파싱
 *  - { sender, amount } 형태와 { text: '홍길동님이 15,000원을 입금했어요' } 형태를 모두 처리
 */
function parseDeposit_(data) {
  var sender = '', amount = 0, raw = '';

  if (typeof data === 'string') {
    raw = data;
  } else if (data && typeof data === 'object') {
    sender = firstText_(data.sender, data.depositor, data.name, data.from, data.payer);
    amount = toNumber_(data.amount != null ? data.amount
      : (data.money != null ? data.money : (data.price != null ? data.price : data.value)));
    raw = firstText_(data.rawText, data.text, data.message, data.body, data.content, data.msg);
  }

  if ((!normName_(sender) || !amount) && raw) {
    var p = parseDepositText_(raw);
    if (!normName_(sender)) sender = p.sender;
    if (!amount) amount = p.amount;
  }

  if (!raw) raw = [sender, amount].filter(function (v) { return v; }).join(' ') || '(본문 없음)';
  return { sender: sender, amount: amount, raw: raw };
}

function parseDepositText_(text) {
  var t = String(text || '').replace(/\s+/g, ' ').trim();
  var amount = 0;

  // '잔액 100,000원' 처럼 입금액이 아닌 숫자는 건너뜀
  var re = /([0-9][0-9,\.]*)\s*원/g;
  var m;
  while ((m = re.exec(t)) !== null) {
    var before = t.slice(Math.max(0, m.index - 8), m.index);
    if (/(잔액|잔고|한도|누적|balance)/i.test(before)) continue;
    amount = toNumber_(m[1]);
    if (amount > 0) break;
  }
  if (!amount) {
    var m2 = t.match(/(?:입금액|입금금액|금액|amount)[^0-9]{0,6}([0-9][0-9,]*)/i);
    if (m2) amount = toNumber_(m2[1]);
  }

  var sender = '';
  var n = t.match(/([가-힣A-Za-z0-9]{2,12})\s*(?:님|님께서|께서|씨)/);
  if (n) sender = n[1];
  if (!sender) {
    // '홍길동 15,000원' 처럼 이름이 금액 앞에 오는 문자 형식
    var pre = t.match(/([가-힣]{2,5})\s+([0-9][0-9,]{2,})\s*원/);
    if (pre) sender = pre[1];
  }
  if (!sender) {
    var after = t.match(/원\s*(?:을|를|이|가)?\s*([가-힣]{2,5})/);
    if (after) sender = after[1];
  }
  var cleaned = normName_(sender);
  if (['입금', '출금', '이체', '토스', '토스뱅크', '잔액', '계좌', '알림'].indexOf(cleaned) >= 0) cleaned = '';
  return { sender: cleaned, amount: amount };
}

function firstText_() {
  for (var i = 0; i < arguments.length; i++) {
    var v = arguments[i];
    if (v != null && String(v).trim() !== '') return String(v).trim();
  }
  return '';
}

function normName_(v) {
  return String(v == null ? '' : v).replace(/\s+/g, '').replace(/(님|씨|께서)$/g, '').trim();
}

function toNumber_(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var s = String(v).replace(/[^0-9.\-]/g, '');
  var n = parseFloat(s);
  return isFinite(n) ? n : 0;
}

function truncate_(v, len) {
  var s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  return s.length > len ? s.slice(0, len) + '…' : s;
}


/* ───────────────────────── Gmail 입금 알림 확인 ───────────────────────── */

/**
 * 토스뱅크·입금 알림 메일을 읽어 웹훅과 동일한 매칭 로직을 실행합니다.
 * 처리한 메일 ID는 ScriptProperties 에 남겨 중복 처리하지 않습니다.
 */
function checkDepositEmails() {
  var log = getLogSheet_();
  var props = PropertiesService.getScriptProperties();
  var doneIds = [];
  try { doneIds = JSON.parse(props.getProperty('PROCESSED_MAIL_IDS') || '[]'); } catch (err) { doneIds = []; }
  var done = {};
  for (var d = 0; d < doneIds.length; d++) done[doneIds[d]] = true;

  var query = '(subject:(입금) OR subject:(토스뱅크) OR subject:(입금알림) ' +
    'OR from:(tossbank.co.kr) OR from:(toss.im)) newer_than:2d';

  var threads;
  try {
    threads = GmailApp.search(query, 0, 30);
  } catch (err) {
    log.appendRow([new Date(), 'email', '', '', '메일조회실패', '', truncate_(String(err), 300),
      'Gmail 검색 권한 또는 오류']);
    return { ok: false, error: String(err) };
  }

  var processed = 0, matched = 0, checked = 0, failed = 0;
  // 오래된 메일부터 처리해 먼저 들어온 주문과 먼저 매칭되게 함
  threads.reverse();

  for (var t = 0; t < threads.length; t++) {
    var msgs = threads[t].getMessages();
    for (var m = 0; m < msgs.length; m++) {
      var msg = msgs[m];
      var id = msg.getId();
      if (done[id]) continue;
      done[id] = true;
      doneIds.push(id);
      processed++;

      var subject = msg.getSubject() || '';
      var body = (msg.getPlainBody() || '').replace(/\r/g, '');
      var hay = subject + ' ' + body;
      if (!/입금/.test(hay) || !/원/.test(hay)) continue;   // 입금 알림이 아니면 기록 없이 통과

      var p = parseDepositText_(hay);
      if (!p.sender || !p.amount) {
        log.appendRow([new Date(), 'email', p.sender || '', p.amount || '', '파싱실패', '',
          truncate_(subject + ' / ' + body, 400), '메일에서 입금자명·금액을 읽지 못함']);
        failed++;
        continue;
      }

      var r;
      try {
        r = withScriptLock_(function () {
          return recordDeposit_(p.sender, p.amount, subject + ' / ' + body, 'email', true);
        });
      } catch (err) {
        // 잠금을 잡지 못하면 처리하지 않고 다음 실행에서 다시 시도
        done[id] = false;
        doneIds = doneIds.filter(function (x) { return x !== id; });
        log.appendRow([new Date(), 'email', p.sender, p.amount, '잠금실패', '',
          truncate_(subject + ' / ' + body, 400), truncate_(String(err), 200)]);
        failed++;
        continue;
      }
      if (r.status === '매칭완료') matched++;
      else if (r.status === '확인필요') checked++;
      else failed++;
    }
  }

  props.setProperty('PROCESSED_MAIL_IDS', JSON.stringify(doneIds.slice(-300)));
  if (matched || checked) {
    try { refreshSummary_(); } catch (err) { /* 무시 */ }
  }
  return { ok: true, processed: processed, matched: matched, checked: checked, failed: failed };
}


/* ───────────────────────── 시트 감시 알림 ───────────────────────── */

/**
 * 주문내역을 훑어 요약 정보를 만듭니다.
 *  check : 입금확인 = 확인필요 (동명이인·동일금액)
 *  wait  : 접수 후 24시간 이상 '대기' (미입금)
 *  done  : 마지막 알림 이후 새로 '완료' (제작 필요)
 */
function scanOrderRows_(sh, doneFromMs) {
  var out = {
    at: new Date(), check: [], wait: [], done: [],
    counts: { check: 0, wait: 0, done: 0 },
    doneWatermarkMs: doneFromMs || 0
  };
  var last = sh.getLastRow();
  if (last < 2) return out;

  var vals = sh.getRange(2, 1, last - 1, ORDER_HEADERS.length).getValues();
  var now = out.at.getTime();

  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    var status = String(v[COL_STATUS - 1] || '').trim();
    if (!status) status = STATUS_WAIT;
    var at = toDate_(v[0]);
    var atMs = at ? at.getTime() : 0;

    var item = {
      row: i + 2,
      at: at,
      name: String(v[1] || ''),
      phone: String(v[2] || ''),
      depositor: String(v[3] || ''),
      size: String(v[4] || ''),
      qty: toNumber_(v[5]),
      delivery: String(v[6] || ''),
      place: String(v[7] || ''),
      total: toNumber_(v[COL_TOTAL - 1]),
      memo: String(v[11] || ''),
      status: status,
      stamp: toDate_(v[COL_STAMP - 1])
    };

    if (status === STATUS_CHECK) {
      out.check.push(item);
    } else if (status === STATUS_WAIT && atMs && now - atMs >= WAIT_LIMIT_MS) {
      item.hours = Math.floor((now - atMs) / 3600000);
      out.wait.push(item);
    } else if (status === STATUS_DONE) {
      var stampMs = item.stamp ? item.stamp.getTime() : atMs;
      if (stampMs > out.doneWatermarkMs) out.done.push(item);
      if (stampMs > out.doneWatermarkMs) out.doneWatermarkMs = stampMs;
    }
  }

  out.counts.check = out.check.length;
  out.counts.wait = out.wait.length;
  out.counts.done = out.done.length;
  return out;
}

/**
 * 시트 감시 메일 (① 확인필요 ② 24시간 미입금 ③ 신규 완료)
 *  - 집계 결과가 있으면 시트 소유자에게 요약 메일 발송
 *  - 같은 상태가 이어지면 다시 보내지 않음 (24시간마다 1회는 재알림)
 */
function checkSheetWatchAndNotify() {
  var lock = LockService.getScriptLock();
  var got = false;
  try {
    got = lock.tryLock(LOCK_TIMEOUT_MS);
    if (!got) return { ok: false, sent: false, reason: '다른 작업이 실행 중 (잠금 대기 초과)' };

    var props = PropertiesService.getScriptProperties();
    var state = readWatchState_(props);
    var sh = getOrderSheet_();
    // 첫 실행에는 최근 24시간 완료 건만 '신규'로 본다 (설치 직후 과거 완료 행 폭탄 방지)
    var doneFromMs = state.doneMs || (Date.now() - WAIT_LIMIT_MS);
    var info = scanOrderRows_(sh, doneFromMs);

    if (!info.counts.check && !info.counts.wait && !info.counts.done) {
      return { ok: true, sent: false, reason: '알림 대상 없음', counts: info.counts };
    }

    var sig = watchSignature_(info);
    var now = Date.now();
    var sameState = state.sig && state.sig === sig;
    var stale = !state.at || (now - state.at) >= WATCH_REPEAT_MS;
    if (sameState && !stale) {
      return { ok: true, sent: false, reason: '변동 없음 (이미 알림)', counts: info.counts };
    }

    var to = watchRecipient_();
    if (!to) return { ok: false, sent: false, reason: '수신 이메일을 확인할 수 없습니다 (시트 소유자 계정 확인 필요)' };

    var mail = buildWatchMail_(info);
    MailApp.sendEmail({
      to: to,
      subject: mail.subject,
      body: mail.text,
      htmlBody: mail.html
    });

    props.setProperty(WATCH_STATE_KEY, JSON.stringify({
      sig: sig, at: now, sentAt: formatDateTime_(new Date())
    }));
    props.setProperty(WATCH_DONE_KEY, String(info.doneWatermarkMs || ''));

    return { ok: true, sent: true, subject: mail.subject, counts: info.counts };
  } finally {
    if (got) {
      try { lock.releaseLock(); } catch (ignore) { /* 무시 */ }
    }
  }
}

function readWatchState_(props) {
  var st = { sig: '', at: 0, doneMs: 0 };
  try {
    var raw = props.getProperty(WATCH_STATE_KEY);
    if (raw) {
      var o = JSON.parse(raw);
      st.sig = String(o.sig || '');
      st.at = toNumber_(o.at);
    }
  } catch (err) { /* 깨진 값은 무시 */ }
  st.doneMs = toNumber_(props.getProperty(WATCH_DONE_KEY));
  return st;
}

function watchSignature_(info) {
  var part = function (arr) {
    return arr.map(function (x) { return x.row; }).join(',');
  };
  var s = 'C' + info.counts.check + ':' + part(info.check) +
    '|W' + info.counts.wait + ':' + part(info.wait) +
    '|D' + info.counts.done + ':' + part(info.done);
  return hash_(s) + '-' + s.length;
}

function hash_(s) {
  var h = 5381;
  for (var i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0;
  return h.toString(36);
}

function watchRecipient_() {
  var email = '';
  try { email = Session.getEffectiveUser().getEmail(); } catch (err) { email = ''; }
  if (!email) {
    try { email = Session.getActiveUser().getEmail(); } catch (err) { email = ''; }
  }
  return email;
}

function buildWatchMail_(info) {
  var c = info.counts;
  var bits = [];
  if (c.check) bits.push('확인필요 ' + c.check + '건');
  if (c.wait) bits.push('24시간 미입금 ' + c.wait + '건');
  if (c.done) bits.push('신규 완료 ' + c.done + '건');
  var subject = '[버선 주문] ' + bits.join(' · ');

  var when = formatDateTime_(info.at);
  var lines = [];
  var html = [];
  var limit = 15;

  lines.push('버선 주문 현황 — ' + when + ' 기준');
  lines.push('');
  lines.push('■ 확인필요 (동명이인·동일금액) ' + c.check + '건');
  if (c.check) info.check.slice(0, limit).forEach(function (x) { lines.push('  ' + orderLine_(x)); });
  else lines.push('  없음');
  if (c.check > limit) lines.push('  … 외 ' + (c.check - limit) + '건');
  lines.push('');
  lines.push('■ 24시간 이상 미입금 ' + c.wait + '건');
  if (c.wait) info.wait.slice(0, limit).forEach(function (x) { lines.push('  ' + orderLine_(x) + ' · ' + x.hours + '시간 경과'); });
  else lines.push('  없음');
  if (c.wait > limit) lines.push('  … 외 ' + (c.wait - limit) + '건');
  lines.push('');
  lines.push('■ 신규 완료 (제작 필요) ' + c.done + '건');
  if (c.done) info.done.slice(0, limit).forEach(function (x) { lines.push('  ' + orderLine_(x)); });
  else lines.push('  없음');
  if (c.done > limit) lines.push('  … 외 ' + (c.done - limit) + '건');
  lines.push('');
  lines.push('· 확인필요 : 주문내역에서 어느 행인지 보고 직접 "완료"로 바꿔 주세요');
  lines.push('· 24시간 미입금 : 입금 알림이 들어오면 자동으로 완료 처리됩니다');
  lines.push('· 신규 완료 : 버선 제작 목록에 넣으면 됩니다');
  lines.push('');
  lines.push('시트 : ' + sheetUrl_());
  lines.push('정리 : ' + SHEET_ORDER + ' 시트 · 자동 집계 : ' + SHEET_DASH + ' 시트');

  html.push('<div style="font-family:-apple-system,BlinkMacSystemFont,\'Apple SD Gothic Neo\',sans-serif;font-size:14px;color:#111827;line-height:1.6">');
  html.push('<p style="margin:0 0 4px;font-size:12px;color:#6b7280">버선 주문 현황 — ' + escapeHtml_(when) + ' 기준</p>');
  html.push('<h2 style="margin:8px 0 12px;font-size:17px">' + escapeHtml_(bits.join(' · ')) + '</h2>');
  html.push(mailSection_('확인필요 (동명이인·동일금액)', c.check, info.check, limit, '직접 "완료"로 바꿔 주세요'));
  html.push(mailSection_('24시간 이상 미입금', c.wait, info.wait, limit, '입금 알림이 오면 자동 처리됩니다', true));
  html.push(mailSection_('신규 완료 (제작 필요)', c.done, info.done, limit, '제작 목록에 넣어 주세요'));
  html.push('<p style="margin:16px 0 0;font-size:12px;color:#6b7280"><a href="' + escapeHtml_(sheetUrl_()) +
    '" style="color:#2563eb">시트 열기</a> · ' + escapeHtml_(SHEET_ORDER) + ' / ' + escapeHtml_(SHEET_DASH) + '</p>');
  html.push('</div>');

  return { subject: subject, text: lines.join('\n'), html: html.join('') };
}

function mailSection_(title, count, items, limit, hint, withHours) {
  var h = [];
  h.push('<h3 style="margin:18px 0 8px;font-size:14px">' + escapeHtml_(title) +
    ' <span style="color:#6b7280;font-weight:500">' + count + '건</span></h3>');
  if (!count) {
    h.push('<p style="margin:0;color:#6b7280;font-size:13px">없음</p>');
    return h.join('');
  }
  h.push('<table style="border-collapse:collapse;width:100%;font-size:13px">');
  items.slice(0, limit).forEach(function (x) {
    h.push('<tr>' +
      '<td style="padding:5px 8px 5px 0;color:#6b7280;white-space:nowrap">' + x.row + '행</td>' +
      '<td style="padding:5px 8px 5px 0">' + escapeHtml_(x.name || '-') + '</td>' +
      '<td style="padding:5px 8px 5px 0;white-space:nowrap">' + escapeHtml_(formatMoney_(x.total)) + '</td>' +
      '<td style="padding:5px 8px 5px 0">' + escapeHtml_(x.size || '-') + '</td>' +
      '<td style="padding:5px 0;color:#6b7280;white-space:nowrap">' +
        escapeHtml_(formatDateTimeShort_(x.at)) + (withHours && x.hours ? ' · ' + x.hours + '시간' : '') +
      '</td>' +
      '</tr>');
  });
  h.push('</table>');
  if (count > limit) h.push('<p style="margin:6px 0 0;font-size:12px;color:#6b7280">… 외 ' + (count - limit) + '건</p>');
  h.push('<p style="margin:6px 0 0;font-size:12px;color:#6b7280">' + escapeHtml_(hint) + '</p>');
  return h.join('');
}

function orderLine_(x) {
  return '[' + x.row + '행] ' + (x.name || '-') + ' · ' + formatMoney_(x.total) + ' · ' +
    (x.size || '-') + ' · ' + formatDateTimeShort_(x.at) +
    (x.depositor && x.depositor !== x.name ? ' · 입금자 ' + x.depositor : '');
}

function sheetUrl_() {
  try { return SpreadsheetApp.getActiveSpreadsheet().getUrl(); } catch (err) { return ''; }
}

function escapeHtml_(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function formatMoney_(v) {
  var n = toNumber_(v);
  return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '원';
}

function toDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return isFinite(v.getTime()) ? v : null;
  var d = new Date(v);
  return isFinite(d.getTime()) ? d : null;
}

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

function formatDateTime_(d) {
  if (!d) return '';
  return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate()) +
    ' ' + pad2_(d.getHours()) + ':' + pad2_(d.getMinutes());
}

function formatDateTimeShort_(d) {
  if (!d) return '';
  return pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate()) +
    ' ' + pad2_(d.getHours()) + ':' + pad2_(d.getMinutes());
}


/* ───────────────────────── 트리거·메뉴 ───────────────────────── */

function setupAutoTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'checkDepositEmails') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('checkDepositEmails').timeBased().everyMinutes(5).create();
  return true;
}

function removeAutoTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'checkDepositEmails') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  return removed;
}

/** 매일 오전 9시 시트 감시 메일 트리거 (기존 감시 트리거는 교체) */
function setupWatchTrigger() {
  removeWatchTrigger();
  ScriptApp.newTrigger('checkSheetWatchAndNotify')
    .timeBased().atHour(9).nearMinute(5).everyDays(1).create();
  return true;
}

function removeWatchTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'checkSheetWatchAndNotify') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  return removed;
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🧦 버선 주문 관리')
    .addItem('대시보드 새로고침', 'menuSetupDashboard')
    .addSeparator()
    .addItem('이메일 입금확인 지금 실행', 'menuCheckDepositEmails')
    .addItem('5분 자동확인 켜기', 'menuSetupAutoTrigger')
    .addItem('자동확인 끄기', 'menuRemoveAutoTrigger')
    .addSeparator()
    .addItem('시트 감시 메일 지금 실행', 'menuCheckSheetWatch')
    .addItem('매일 오전 9시 시트 감시 켜기', 'menuSetupWatchTrigger')
    .addItem('시트 감시 끄기', 'menuRemoveWatchTrigger')
    .addToUi();
}

/**
 * 주문내역을 직접 고쳤을 때(입금확인 변경·사이즈 수정) 요약을 다시 계산합니다.
 * 단체주문 수량이 바뀌면 단체주문_집계 보조 표도 함께 갱신됩니다.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (sh.getName() !== SHEET_ORDER) return;
    if (e.range.getRow() < 2) return;
    refreshSummary_();
  } catch (err) {
    // 편집 자체를 막지 않음
  }
}

function menuSetupDashboard() {
  var name = setupDashboard();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    '`' + name + '` 시트를 갱신했습니다. 사이즈·수령방식·입금 현황이 수식으로 집계됩니다.',
    '🧦 버선 주문 관리', 6);
}

function menuCheckDepositEmails() {
  var r = checkDepositEmails();
  var msg = r.ok === false
    ? '메일 확인 실패: ' + r.error
    : '메일 ' + r.processed + '건 확인 · 자동매칭 ' + r.matched + '건 · 확인필요 ' + r.checked +
      '건 · 미매칭/실패 ' + r.failed + '건\n자세한 내용은 `' + SHEET_LOG + '` 시트를 보세요.';
  SpreadsheetApp.getActiveSpreadsheet().toast(msg, '🧦 버선 주문 관리', 8);
}

function menuCheckSheetWatch() {
  var r = checkSheetWatchAndNotify();
  var msg;
  if (r.ok === false) msg = '시트 감시 실패: ' + (r.reason || '알 수 없는 오류');
  else if (!r.sent) msg = '메일을 보내지 않았습니다 — ' + (r.reason || '');
  else msg = '메일 발송 완료\n' + r.subject;
  SpreadsheetApp.getActiveSpreadsheet().toast(msg, '🧦 버선 주문 관리', 8);
}

function menuSetupAutoTrigger() {
  setupAutoTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    '이메일 입금확인이 5분마다 자동 실행됩니다.', '🧦 버선 주문 관리', 6);
}

function menuRemoveAutoTrigger() {
  var n = removeAutoTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    n > 0 ? '자동확인 트리거 ' + n + '개를 껐습니다.' : '켜져 있는 자동확인 트리거가 없습니다.',
    '🧦 버선 주문 관리', 6);
}

function menuSetupWatchTrigger() {
  setupWatchTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    '시트 감시 메일이 매일 오전 9시쯤 자동 실행됩니다.', '🧦 버선 주문 관리', 6);
}

function menuRemoveWatchTrigger() {
  var n = removeWatchTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    n > 0 ? '시트 감시 트리거 ' + n + '개를 껐습니다.' : '켜져 있는 시트 감시 트리거가 없습니다.',
    '🧦 버선 주문 관리', 6);
}
