// 다우오피스HR 글 관리 - 저장 서버 (GitHub Pages 화면이 fetch로 호출)
// 내용은 처음 실행 때 만드는 구글 시트 「다우오피스HR글관리_저장소」에 JSON으로 저장된다.
// 비밀번호는 코드에 두지 않는다: 프로젝트 설정 → 스크립트 속성에 PW 로 넣는다.

const CHUNK = 40000;

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('다우오피스HR글관리_저장소');
    props.setProperty('SHEET_ID', ss.getId());
  }
  return ss.getSheets()[0];
}

// 저장된 내용 읽기: { html, version, savedAt } (저장된 적 없으면 html 빈 문자열)
function loadSheet() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return { html: '', version: 0, savedAt: '' };
  const meta = sh.getRange(1, 1, 1, 2).getValues()[0];
  const parts = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const at = meta[1] instanceof Date ? Utilities.formatDate(meta[1], 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss') : String(meta[1] || '');
  return { html: parts.join(''), version: Number(meta[0]) || 0, savedAt: at };
}

// 저장: baseVersion이 현재 버전과 다르면(다른 곳에서 먼저 저장) 덮어쓰지 않고 알린다
function saveSheet(html, baseVersion, force) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const cur = Number(sh.getRange(1, 1).getValue()) || 0;
    if (!force && cur !== Number(baseVersion)) {
      return { ok: false, conflict: true, version: cur };
    }
    const parts = [];
    for (let i = 0; i < html.length; i += CHUNK) parts.push([html.slice(i, i + CHUNK)]);
    sh.clearContents();
    const next = cur + 1;
    const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    sh.getRange(1, 2).setNumberFormat('@');
    sh.getRange(1, 1, 1, 2).setValues([[next, now]]);
    if (parts.length) sh.getRange(2, 1, parts.length, 1).setValues(parts);
    return { ok: true, version: next, savedAt: now };
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const PW = PropertiesService.getScriptProperties().getProperty('PW');
    if (!PW || String(req.pw || '') !== PW) out = { ok: false, error: 'auth' };
    else if (req.action === 'load') out = loadSheet();
    else if (req.action === 'save') out = saveSheet(String(req.html || ''), req.baseVersion, !!req.force);
    else out = { ok: false, error: 'unknown action' };
  } catch (err) { out = { ok: false, error: String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
