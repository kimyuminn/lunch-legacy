/**
 * 수내 점심 레거시 - 구글 시트 저장소
 * 1. 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 붙여 넣고 저장
 * 2. 함수 선택에서 setup 을 고르고 실행 (처음 한 번, 권한 허용)
 * 3. 배포 > 새 배포 > 웹 앱 (실행 사용자: 나, 액세스 권한: 모든 사용자)
 * 4. 나온 주소를 index.html 의 API_URL 에 넣기
 *
 * 수정과 지우기는 글쓴이만 할 수 있어요. 댓글도 단 사람만 지울 수 있어요.
 * key 칸은 글쓴이 확인용 열쇠예요. 화면에는 내보내지 않아요.
 */
const COLS = ['id', 'place', 'menu', 'tip', 'author', 'team', 'date', 'likes', 'key', 'con'];
const EDITABLE = ['place', 'menu', 'tip', 'con', 'author', 'team'];
const CCOLS = ['id', 'legacyId', 'text', 'author', 'date', 'key'];
const sheet = () => SpreadsheetApp.getActive().getSheetByName('legacy');

// 댓글 탭: 없으면 처음 쓸 때 만들어요
function csheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('comments');
  if (!sh) {
    sh = ss.insertSheet('comments');
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, CCOLS.length).setValues([CCOLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('legacy') || ss.insertSheet('legacy');
  sh.getRange('A:J').setNumberFormat('@');
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function doGet() {
  const [head, ...rows] = sheet().getDataRange().getDisplayValues();
  const [, ...crows] = csheet().getDataRange().getDisplayValues();
  const byLegacy = {};
  crows.filter(r => r[0]).forEach(r => {
    (byLegacy[r[1]] = byLegacy[r[1]] || []).push({ id: r[0], text: r[2], author: r[3], date: r[4] });
  });
  const out = rows.filter(r => r[0]).map(r => {
    const o = {};
    head.forEach((k, i) => { if (k !== 'key') o[k] = r[i]; });
    o.comments = byLegacy[o.id] || [];
    return o;
  });
  return json(out);
}

function findRow(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
  const i = ids.findIndex(r => r[0] === String(id));
  return i > 0 ? i + 1 : -1;
}

function keyOk(sh, row, key) {
  const saved = sh.getRange(row, COLS.indexOf('key') + 1).getDisplayValue();
  return saved && key && saved === String(key);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = sheet();
    // 새 칸(아쉬운 점 등)이 생기면 머리줄에 자동으로 붙여요
    if (sh.getLastColumn() < COLS.length) {
      sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
      sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@');
    }
    const clip = v => String(v ?? '').slice(0, 200);

    if (body.action === 'add') {
      const x = Object.assign({}, body.item, { likes: 0, key: body.key });
      sh.appendRow(COLS.map(k => clip(x[k])));

    } else if (body.action === 'like' || body.action === 'unlike') {
      const r = findRow(sh, body.id);
      if (r > 0) {
        const cell = sh.getRange(r, COLS.indexOf('likes') + 1);
        const n = (Number(cell.getDisplayValue()) || 0) + (body.action === 'like' ? 1 : -1);
        cell.setValue(String(Math.max(0, n)));
      }

    } else if (body.action === 'update') {
      const r = findRow(sh, body.id);
      if (r < 0 || !keyOk(sh, r, body.key)) return json({ ok: false, error: 'not allowed' });
      EDITABLE.forEach(k => {
        if (k in body.item) sh.getRange(r, COLS.indexOf(k) + 1).setValue(clip(body.item[k]));
      });

    } else if (body.action === 'comment') {
      const c = Object.assign({}, body.item, { key: body.key });
      csheet().appendRow(CCOLS.map(k => clip(c[k])));

    } else if (body.action === 'uncomment') {
      const cs = csheet();
      const r = findRow(cs, body.id);
      if (r < 0 || cs.getRange(r, CCOLS.indexOf('key') + 1).getDisplayValue() !== String(body.key || '-'))
        return json({ ok: false, error: 'not allowed' });
      cs.deleteRow(r);

    } else if (body.action === 'delete') {
      const r = findRow(sh, body.id);
      if (r < 0 || !keyOk(sh, r, body.key)) return json({ ok: false, error: 'not allowed' });
      sh.deleteRow(r);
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
