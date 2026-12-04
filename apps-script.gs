// 구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기 후
// [배포 > 새 배포 > 유형: 웹 앱 > 액세스 권한: 모든 사용자] 로 배포한 URL을 index.html의 CONFIG.appsScriptUrl에 넣으세요.

function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['접수시각', '이름', '연락처', '입금자명', '사이즈', '수량', '수령방식', '픽업장소', '픽업시간', '주소', '총액(원)', '기타옵션/메모', '입금확인']);
  }
  const data = JSON.parse(e.postData.contents);
  sheet.appendRow([
    new Date(),
    data.name || '',
    data.phone || '',
    data.depositor || '',
    data.size || '',
    data.qty || 1,
    data.delivery || '',
    data.pickupPlace || '',
    data.pickupTime || '',
    data.address || '',
    data.total || 0,
    data.memo || '',
    '대기'
  ]);
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}
