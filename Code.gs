// 구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기 → 배포 > 웹 앱(실행: 나, 액세스: 모든 사용자)
const SHEET = '주문', HEAD = ['시각', '브랜드', '이름', '메뉴', '수량', '요청사항'];

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (!sh.getLastRow()) sh.appendRow(HEAD);
  const row = [new Date(), d.brand, d.name, d.menu, d.qty, d.note || ''];
  // 같은 브랜드·같은 이름이 다시 제출하면 덮어쓰기(수정), 아니면 추가
  const v = sh.getDataRange().getValues();
  const i = v.findIndex((r, k) => k && r[1] === d.brand && r[2] === d.name);
  i > 0 ? sh.getRange(i + 1, 1, 1, row.length).setValues([row]) : sh.appendRow(row);
  lock.releaseLock();
  return ContentService.createTextOutput('ok');
}

// 집계 시트: 메뉴별 수량 합계 (조사자가 매장에 읽어주는 용도). 한 번만 실행.
function setup() {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName('집계') || ss.insertSheet('집계');
  s.getRange('A1').setFormula(
    '=QUERY(주문!A:F,"select B,D,sum(E),count(C) where C is not null group by B,D order by B,sum(E) desc label sum(E) \'수량\', count(C) \'인원\'",1)');
}
