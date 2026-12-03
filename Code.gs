// 구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기 → 배포 > 웹 앱(실행: 나, 액세스: 모든 사용자)
const SHEET = '주문', HEAD = ['시각', '회차', '브랜드', '이름', '메뉴', '수량', '요청사항'];

// 키 → 방 코드. 수합자 키(40~69자)는 전체 이름, 공유 키(70자 이상)는 이름 가운데 가림. 모두 단방향 SHA-256이라 거꾸로 못 구함.
function sha(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
function resolve(v) {
  v = String(v || ''); const p = v.slice(0, 10);
  if (v.length >= 70) return { room: p + sha(v).slice(0, 32), masked: true };
  if (v.length >= 40) return { room: p + sha(p + sha(v)).slice(0, 32), masked: false };
  return null;
}
const mask = n => { const a = [...String(n)]; return a.length < 2 ? a.join('') : a.length == 2 ? a[0] + 'o' : a[0] + 'o'.repeat(a.length - 2) + a[a.length - 1]; };

// 결과 보기: ?view=키
function doGet(e) {
  const k = resolve(e && e.parameter && e.parameter.view);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  const rows = !k || !sh ? [] : sh.getDataRange().getValues().slice(1).filter(r => String(r[1]) === k.room)
    .map(r => ({ time: r[0], brand: r[2], name: k.masked ? mask(r[3]) : r[3], menu: r[4], qty: r[5], note: r[6] }));
  return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.action === 'delete') return deleteRoom(d.token); // 수합자 키로만 삭제 가능
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (!sh.getLastRow()) { sh.appendRow(HEAD); sh.getRange('B:B').setNumberFormat('@'); } // 회차를 날짜로 오인하지 않게 텍스트로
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
  ss.getSheetByName(SHEET).getRange('B:B').setNumberFormat('@');
  const s = ss.getSheetByName('집계') || ss.insertSheet('집계');
  s.getRange('A1').setFormula(
    `=QUERY(주문!A:G,"select B,C,E,sum(F),count(D) where D is not null group by B,C,E order by B desc,sum(F) desc label sum(F) '수량', count(D) '인원'",1)`);
}

// 주문방 삭제: 수합자 키(공유 키 불가)로 그 방의 행만 지움
function deleteRoom(tk) {
  const k = resolve(tk), sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  if (!k || k.masked || !sh) return ContentService.createTextOutput('no');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) if (String(v[i][1]) === k.room) sh.deleteRow(i + 1);
  lock.releaseLock();
  return ContentService.createTextOutput('ok');
}
