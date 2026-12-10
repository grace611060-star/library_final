// 도서관 연구 응답 → 구글 시트 자동 저장
// 시트 메뉴 [확장 프로그램] → [Apps Script]에 이 코드 전체를 붙여 넣고,
// [배포] → [새 배포] → 유형: 웹 앱, 실행: 나, 액세스: 모든 사용자 로 배포하세요.
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    var data = JSON.parse(e.postData.contents);
    data.receivedAt = new Date().toISOString();
    var header = sheet.getLastRow() > 0
      ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      : ['receivedAt'];
    Object.keys(data).forEach(function (k) {
      if (header.indexOf(k) === -1) header.push(k);
    });
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.appendRow(header.map(function (k) {
      return data[k] === undefined || data[k] === null ? '' : data[k];
    }));
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('ok');
}
