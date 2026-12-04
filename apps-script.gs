/**
 * 성의주 수제 버선 주문 — 올인원 Apps Script (주문 접수 + 자동 입금매칭 + 제작 대시보드)
 *
 * 설치
 *  1. 구글 시트 > 확장 프로그램 > Apps Script 에 이 파일 내용 전체를 붙여넣기
 *  2. 저장 후 시트를 새로고침하면 상단에 메뉴 [🧦 버선 주문 관리] 가 생깁니다.
 *  3. 메뉴 > 대시보드 새로고침  → `주문내역`(14열)·`제작현황_요약`·`입금알림_로그` 시트 자동 생성
 *  4. 배포 > 새 배포 > 유형: 웹 앱 / 실행 계정: 본인 / 액세스: 모든 사용자 → 나온 /exec URL을
 *     index.html 의 CONFIG.appsScriptUrl 에 넣습니다.
 *
 * 시트 구성
 *  - 주문내역        : 접수시각 ~ 입금확인(13열) + 입금확인시각(14열)
 *  - 제작현황_요약   : 사이즈별 총/입금완료/미입금 수량, 수령방식별 건수, 입금완료 금액 (전부 수식 자동 집계)
 *  - 입금알림_로그   : 수신한 입금 알림과 매칭 결과 기록
 *
 * 입금 알림 연동 (둘 중 아무거나)
 *  A. 웹훅 : 아래 JSON 을 웹 앱 URL 로 POST
 *     { "type": "deposit", "sender": "홍길동", "amount": 15000, "rawText": "홍길동님이 15,000원을 입금했어요" }
 *     { "type": "deposit", "text": "홍길동님이 15,000원을 입금했어요" }
 *  B. 메일 : 토스뱅크 입금 알림 메일을 Gmail 로 받는 경우
 *     메뉴 > 이메일 입금확인 지금 실행  /  메뉴 > 5분 자동확인 켜기 (5분마다 자동 실행)
 *
 * 매칭 규칙 (입금확인 = '대기' 행만 대상, 입금자명 공백 제거 비교 + 총액 일치)
 *  - 1건 일치  → 입금확인 '완료' + 입금확인시각 기록
 *  - 2건 이상  → '확인필요' 로 표시 (동명이인·동일금액 오처리 방지)
 *  - 0건       → 입금알림_로그에 '미매칭' 기록
 */

var SHEET_ORDER = '주문내역';
var SHEET_DASH = '제작현황_요약';
var SHEET_LOG = '입금알림_로그';

var ORDER_HEADERS = ['접수시각', '이름', '연락처', '입금자명', '사이즈', '수량', '수령방식',
  '픽업장소', '픽업시간', '주소', '총액(원)', '기타옵션/메모', '입금확인', '입금확인시각'];
var LOG_HEADERS = ['수신시각', '경로', '입금자명', '금액(원)', '결과', '매칭행', '원문', '비고'];

var SIZES = ['220mm', '230mm', '240mm', '250mm', '260mm', '270mm', '280mm'];
var STATUS_WAIT = '대기';
var STATUS_DONE = '완료';
var STATUS_CHECK = '확인필요';

var COL_TOTAL = 11;   // 총액(원)
var COL_STATUS = 13;  // 입금확인
var COL_STAMP = 14;   // 입금확인시각


/* ───────────────────────── 웹 앱 진입점 ───────────────────────── */

function doPost(e) {
  try {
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
  }
}

function doGet() {
  // 배포 확인용 (데이터는 반환하지 않음)
  return jsonOutput_({ ok: true, service: 'beoseon-order', sheets: [SHEET_ORDER, SHEET_DASH, SHEET_LOG] });
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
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
    toNumber_(data.total),
    data.memo || '',
    STATUS_WAIT,
    ''
  ]);

  ensureDashboard_(false);

  return { ok: true, type: 'order', row: sh.getLastRow() };
}


/* ───────────────────────── 대시보드 ───────────────────────── */

function setupDashboard() {
  getOrderSheet_();          // 주문내역 확보
  var sh = ensureDashboard_(true);
  return sh.getName();
}

function ensureDashboard_(force) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_DASH);
  if (!sh) {
    sh = ss.insertSheet(SHEET_DASH);
    force = true;
  }
  if (force || sh.getLastRow() === 0) buildDashboard_(sh);
  return sh;
}

function buildDashboard_(sh) {
  var order = "'" + SHEET_ORDER + "'";

  // 작업 영역 확보 (행/열이 모자라면 늘림)
  if (sh.getMaxRows() < 40) sh.insertRowsAfter(sh.getMaxRows(), 40 - sh.getMaxRows());
  if (sh.getMaxColumns() < 8) sh.insertColumnsAfter(sh.getMaxColumns(), 8 - sh.getMaxColumns());

  sh.getRange(1, 1, 40, 8).breakApart();
  sh.clear();
  sh.clearConditionalFormatRules();

  // 제목
  sh.getRange(1, 1, 1, 6).merge()
    .setValue('🧦 버선 주문 제작 현황')
    .setFontSize(15).setFontWeight('bold')
    .setBackground('#111827').setFontColor('#ffffff')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36);

  sh.getRange(2, 1).setValue('갱신시각').setFontWeight('bold');
  sh.getRange(2, 2).setValue(new Date()).setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange(2, 3, 1, 4).merge()
    .setValue('사이즈·수령방식·입금 현황은 아래 수식으로 자동 집계됩니다. 주문이 들어오면 바로 반영됩니다.')
    .setFontSize(10).setFontColor('#6b7280');

  // ── 사이즈별
  sh.getRange(4, 1, 1, 5)
    .setValues([['사이즈', '총 주문 수량', '입금완료 수량', '미입금 수량', '주문 건수']]);
  styleHeader_(sh.getRange(4, 1, 1, 5));

  var sizeRows = SIZES.map(function (s, i) {
    var r = 5 + i;
    var crit = '"*"&$A' + r + '&"*"';
    return [
      s,
      '=SUMIFS(' + order + '!$F:$F,' + order + '!$E:$E,' + crit + ')',
      '=SUMIFS(' + order + '!$F:$F,' + order + '!$E:$E,' + crit + ',' + order + '!$M:$M,"' + STATUS_DONE + '")',
      '=SUMIFS(' + order + '!$F:$F,' + order + '!$E:$E,' + crit + ',' + order + '!$M:$M,"<>' + STATUS_DONE + '")',
      '=COUNTIF(' + order + '!$E:$E,' + crit + ')'
    ];
  });
  sh.getRange(5, 1, sizeRows.length, 5).setValues(sizeRows);

  var totalRowNo = 5 + sizeRows.length; // 12
  sh.getRange(totalRowNo, 1, 1, 5).setValues([[
    '합계',
    '=SUM(B5:B' + (totalRowNo - 1) + ')',
    '=SUM(C5:C' + (totalRowNo - 1) + ')',
    '=SUM(D5:D' + (totalRowNo - 1) + ')',
    '=SUM(E5:E' + (totalRowNo - 1) + ')'
  ]]);
  sh.getRange(totalRowNo, 1, 1, 5).setFontWeight('bold').setBackground('#e5e7eb');

  // ── 수령 방식
  var delivStart = totalRowNo + 2; // 14
  sh.getRange(delivStart, 1, 1, 2).setValues([['수령 방식', '건수']]);
  styleHeader_(sh.getRange(delivStart, 1, 1, 2));
  sh.getRange(delivStart + 1, 1, 4, 2).setValues([
    ['용인대학교 (직접픽업)', '=COUNTIFS(' + order + '!$G:$G,"직접픽업",' + order + '!$H:$H,"용인대*")'],
    ['대회장 (직접픽업)', '=COUNTIFS(' + order + '!$G:$G,"직접픽업",' + order + '!$H:$H,"대회장*")+COUNTIFS(' + order + '!$G:$G,"직접픽업",' + order + '!$H:$H,"시합장*")'],
    ['택배 배송', '=COUNTIF(' + order + '!$G:$G,"*택배*")'],
    ['합계', '=SUM(B' + (delivStart + 1) + ':B' + (delivStart + 3) + ')']
  ]);
  sh.getRange(delivStart + 4, 1, 1, 2).setFontWeight('bold').setBackground('#e5e7eb');

  // ── 입금 현황
  var payStart = delivStart + 6; // 20
  sh.getRange(payStart, 1, 1, 2).setValues([['입금 현황', '값']]);
  styleHeader_(sh.getRange(payStart, 1, 1, 2));
  var payRows = [
    ['총 입금완료 금액(원)', '=SUMIF(' + order + '!$M:$M,"' + STATUS_DONE + '",' + order + '!$K:$K)'],
    ['입금완료 건수', '=COUNTIF(' + order + '!$M:$M,"' + STATUS_DONE + '")'],
    ['미입금(대기) 건수', '=COUNTIF(' + order + '!$M:$M,"' + STATUS_WAIT + '")'],
    ['확인필요 건수', '=COUNTIF(' + order + '!$M:$M,"' + STATUS_CHECK + '")'],
    ['총 주문 수량', '=SUM(' + order + '!$F:$F)'],
    ['총 주문 금액(원)', '=SUM(' + order + '!$K:$K)'],
    ['미수금(원)', '=B' + (payStart + 6) + '-B' + (payStart + 1)]
  ];

  sh.getRange(payStart + 1, 1, payRows.length, 2).setValues(payRows);

  sh.getRange(payStart + 1, 2, 1, 1).setNumberFormat('#,##0');
  sh.getRange(payStart + 6, 2, 2, 1).setNumberFormat('#,##0'); // 총 주문 금액 / 미수금

  // ── 안내
  var noteRow = payStart + payRows.length + 2;
  sh.getRange(noteRow, 1, 4, 1).setValues([
    ['· 입금확인 값 : 대기 / 완료 / 확인필요 (입금알림이 자동으로 바꿔 줍니다)'],
    ['· 입금 알림은 웹훅(JSON type:"deposit") 또는 메뉴 > 이메일 입금확인 으로 들어옵니다'],
    ['· 입금자명이 주문서와 다르면 자동매칭되지 않으니 주문내역에서 직접 "완료"로 바꿔 주세요'],
    ['· 상세 내역 : ' + SHEET_ORDER + ' 시트 · 입금 알림 기록 : ' + SHEET_LOG + ' 시트']
  ]);
  sh.getRange(noteRow, 1, 4, 1).setFontSize(10).setFontColor('#6b7280');

  // 서식
  var maxRows = Math.max(noteRow + 4, 26);
  sh.getRange(5, 1, 7, 5).setNumberFormat('#,##0');
  sh.getRange(5, 1, 7, 1).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(delivStart + 1, 2, 3, 1).setNumberFormat('#,##0');
  sh.getRange(payStart + 1, 2, 5, 1).setNumberFormat('#,##0');
  sh.getRange(5, 2, 7, 4).setHorizontalAlignment('center');
  sh.getRange(delivStart + 1, 2, 3, 1).setHorizontalAlignment('center');
  sh.getRange(payStart + 1, 2, payRows.length, 1).setHorizontalAlignment('right');

  sh.setColumnWidth(1, 200);
  sh.setColumnWidths(2, 4, 120);
  sh.setColumnWidth(6, 140);
  sh.setFrozenRows(1);

  if (sh.getMaxRows() > maxRows) {
    sh.deleteRows(maxRows + 1, sh.getMaxRows() - maxRows);
  }
}


/* ───────────────────────── 입금 매칭 ───────────────────────── */

function applyDeposit_(data, path) {
  var p = parseDeposit_(data);
  return recordDeposit_(p.sender, p.amount, p.raw, path);
}

function recordDeposit_(sender, amount, raw, path) {
  var log = getLogSheet_();
  var now = new Date();
  var name = normName_(sender);
  var amt = toNumber_(amount);

  if (!name || !amt) {
    log.appendRow([now, path, name || '', amt || '', '파싱실패', '', truncate_(raw, 400),
      '입금자명 또는 금액을 읽지 못함']);
    return { status: '파싱실패', rows: [], sender: name, amount: amt };
  }

  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    locked = lock.tryLock(20000);
    var sh = getOrderSheet_();
    var hits = findRows_(sh, name, amt, STATUS_WAIT);

    if (hits.length === 1) {
      var row = hits[0];
      sh.getRange(row, COL_STATUS).setValue(STATUS_DONE);
      sh.getRange(row, COL_STAMP).setValue(now).setNumberFormat('yyyy-mm-dd hh:mm');
      log.appendRow([now, path, name, amt, '매칭완료', row, truncate_(raw, 400), '입금확인 자동 처리']);
      return { status: '매칭완료', rows: hits, sender: name, amount: amt };
    }

    if (hits.length > 1) {
      for (var i = 0; i < hits.length; i++) {
        sh.getRange(hits[i], COL_STATUS).setValue(STATUS_CHECK);
      }
      log.appendRow([now, path, name, amt, '확인필요', hits.join(','), truncate_(raw, 400),
        hits.length + '건 동일 이름·금액 — 수동 확인 필요']);
      return { status: '확인필요', rows: hits, sender: name, amount: amt };
    }

    // 0건 — 이미 완료된 주문과 같은 입금인지 구분해 기록
    var doneRow = findRows_(sh, name, amt, STATUS_DONE);
    log.appendRow([now, path, name, amt, '미매칭', doneRow.length ? doneRow[0] : '',
      truncate_(raw, 400),
      doneRow.length ? '이미 완료 처리된 주문과 일치' : '대기 중인 주문 없음']);
    return { status: '미매칭', rows: [], sender: name, amount: amt };
  } finally {
    if (locked) lock.releaseLock();
  }
}

function findRows_(sh, name, amount, status) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, COL_STAMP).getValues();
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
    var m2 = t.match(/(?:입금액|입금금액|입금|금액|amount)[^0-9]{0,8}([0-9][0-9,]*)/i);
    if (m2) amount = toNumber_(m2[1]);
  }

  var sender = '';
  var n = t.match(/([가-힣]{2,8}|[A-Za-z][A-Za-z.\-]{1,20})\s*(?:님|님께서|께서|씨)/);
  if (n) sender = n[1];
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

      var r = recordDeposit_(p.sender, p.amount, subject + ' / ' + body, 'email');
      if (r.status === '매칭완료') matched++;
      else if (r.status === '확인필요') checked++;
      else failed++;
    }
  }

  props.setProperty('PROCESSED_MAIL_IDS', JSON.stringify(doneIds.slice(-300)));
  return { ok: true, processed: processed, matched: matched, checked: checked, failed: failed };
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

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🧦 버선 주문 관리')
    .addItem('대시보드 새로고침', 'menuSetupDashboard')
    .addItem('이메일 입금확인 지금 실행', 'menuCheckDepositEmails')
    .addItem('5분 자동확인 켜기', 'menuSetupAutoTrigger')
    .addItem('자동확인 끄기', 'menuRemoveAutoTrigger')
    .addToUi();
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
