/**
 * 수내 점심 레거시 - 구글 시트 저장소
 * 1. 새 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 붙여 넣고 저장
 * 2. 함수 선택에서 setup 을 고르고 실행 (처음 한 번, 권한 허용)
 * 3. 배포 > 새 배포 > 웹 앱 (실행 사용자: 나, 액세스 권한: 모든 사용자)
 * 4. 나온 주소를 lunch-legacy.html 의 API_URL 에 넣기
 */
const COLS = ['id', 'place', 'menu', 'tip', 'author', 'team', 'date', 'likes'];
const sheet = () => SpreadsheetApp.getActive().getSheetByName('legacy');

function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('legacy') || ss.insertSheet('legacy');
  sh.getRange('A:H').setNumberFormat('@');
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function doGet() {
  const [head, ...rows] = sheet().getDataRange().getDisplayValues();
  const out = rows.filter(r => r[0]).map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])));
  return json(out);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = sheet();
    if (body.action === 'add') {
      const x = body.item;
      sh.appendRow(COLS.map(k => String(x[k] ?? '').slice(0, 200)));
    } else if (body.action === 'like') {
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
      const i = ids.findIndex(r => r[0] === String(body.id));
      if (i > 0) {
        const cell = sh.getRange(i + 1, COLS.indexOf('likes') + 1);
        cell.setValue(String((Number(cell.getDisplayValue()) || 0) + 1));
      }
    }
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
