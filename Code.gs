// 구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기 → 배포 > 웹 앱(실행: 나, 액세스: 모든 사용자)
const SHEET = '주문', HEAD = ['시각', '회차', '브랜드', '이름', '메뉴', '수량', '요청사항'];

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (!sh.getLastRow()) sh.appendRow(HEAD);
  // 수식 주입 방지: = + - @ 로 시작하면 앞에 ' 를 붙여 문자로 저장. 길이·수량 제한.
  const safe = x => { x = String(x == null ? '' : x).slice(0, 200); return /^[=+\-@\t\r]/.test(x) ? "'" + x : x; };
  const qty = Math.min(Math.max(parseInt(d.qty) || 1, 1), 9);
  const row = [new Date(), safe(d.round || '미지정'), safe(d.brand), safe(d.name), safe(d.menu), qty, safe(d.note)];
  // 같은 회차·같은 이름이 다시 제출하면 덮어쓰기(수정), 아니면 추가
  const v = sh.getDataRange().getValues();
  const i = v.findIndex((r, k) => k && r[1] === row[1] && r[3] === row[3]);
  i > 0 ? sh.getRange(i + 1, 1, 1, row.length).setValues([row]) : sh.appendRow(row);
  lock.releaseLock();
  return ContentService.createTextOutput('ok');
}

// 집계 시트: 회차·메뉴별 수량 합계 (최신 회차가 맨 위). 처음 한 번만 실행.
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SHEET)) ss.insertSheet(SHEET).appendRow(HEAD); // 주문 탭이 먼저 있어야 #REF! 가 안 남
  const s = ss.getSheetByName('집계') || ss.insertSheet('집계');
  s.getRange('A1').setFormula(
    `=QUERY(주문!A:G,"select B,C,E,sum(F),count(D) where D is not null group by B,C,E order by B desc,sum(F) desc label sum(F) '수량', count(D) '인원'",1)`);
}
