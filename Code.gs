/**
 * 디지털 전시관 방명록 저장용 코드 (구글 Apps Script)
 * 지금 배포된 Apps Script 프로젝트 '전시관 방명록'과 같은 코드예요.
 *
 * 모든 전시회의 방명록이 '방명록' 시트 한 곳에 쌓이고, B열(전시회)로 구분됩니다.
 * 글 숨기기: G열(숨김)에 아무 글자나 적으면 전시관에서 사라집니다.
 */
const SHEET_NAME = '방명록';
// 방명록이 저장될 스프레드시트 ('전시관 방명록')
const SPREADSHEET_ID = '1nPauRnmLqqp8k9Cec_do1zjBnglOzjqi5J0nh3aWiLA';

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['시간', '전시회', '이름', '작품ID', '메시지', '색', '숨김']);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 수식으로 해석되지 않도록 = + - @ 로 시작하면 앞에 ' 를 붙입니다.
function safe_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

// 방명록 읽기: ?ex=전시회번호 (없으면 전체)
// ?count=1 을 붙이면 전시회별 글 수만 돌려줍니다 (대시보드용)
function doGet(e) {
  const ex = e && e.parameter && e.parameter.ex ? String(e.parameter.ex) : '';
  const values = getSheet_().getDataRange().getValues().slice(1).filter(r => r[2] && !r[6]);
  if (e && e.parameter && e.parameter.count) {
    const counts = {};
    values.forEach(r => { const k = String(r[1]); counts[k] = (counts[k] || 0) + 1; });
    return json_(counts);
  }
  const list = values
    .filter(r => !ex || String(r[1]) === ex)
    .map(r => ({
      time: new Date(r[0]).getTime(),
      ex: String(r[1]),
      name: String(r[2]),
      work: String(r[3]),
      msg: String(r[4]),
      color: String(r[5])
    }))
    .reverse()
    .slice(0, 300);
  return json_(list);
}

// 방명록 쓰기
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  const name = safe_(d.name, 20);
  const msg = safe_(d.msg, 300);
  const ex = safe_(d.ex, 60);
  if (!name || !msg || !ex) return json_({ ok: false });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet_().appendRow([new Date(), ex, name, safe_(d.work, 40), msg, safe_(d.color, 10), '']);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
