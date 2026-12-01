/**
 * 나만의 비바리움 — 우리 반 순위 저장용 스크립트
 * 구글 시트에 붙여넣고 "웹 앱"으로 배포해서 씁니다.
 * 시트 '점수'에 한 줄씩 쌓입니다: 시각, 학반, 이름, 최종 점수, 설계, 관찰, 비바리움 이름, 생태계
 */
const SHEET_NAME = '점수';

function sheet_() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const p = PropertiesService.getScriptProperties();
    const id = p.getProperty('SS_ID');
    if (id) ss = SpreadsheetApp.openById(id);
    else { ss = SpreadsheetApp.create('나만의 비바리움 점수'); p.setProperty('SS_ID', ss.getId()); }
  }
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['시각', '학반', '이름', '최종 점수', '설계', '관찰', '비바리움 이름', '생태계']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 글자를 다듬습니다: 길이 제한, 수식으로 읽히는 첫 글자 제거
function clean_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').trim().slice(0, max);
  while (/^[=+\-@]/.test(s)) s = s.slice(1);
  return s;
}

function num_(v) {
  const n = Math.round(Number(v));
  return isFinite(n) ? Math.max(0, Math.min(100, n)) : 0;
}

function top_(cls) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 8).getValues();
  const best = {};
  rows.forEach(function (r) {
    if (String(r[1]) !== cls) return;
    const name = String(r[2]);
    const score = Number(r[3]) || 0;
    if (!best[name] || score > best[name].score) best[name] = { name: name, score: score, vname: String(r[6] || '') };
  });
  return Object.keys(best).map(function (k) { return best[k]; }).sort(function (a, b) { return b.score - a.score; }).slice(0, 60);
}

// 순위 읽기:  .../exec?cls=4-2
function doGet(e) {
  const cls = clean_(e && e.parameter && e.parameter.cls, 5);
  if (!/^\d-\d{1,2}$/.test(cls)) return json_({ ok: false, error: 'cls' });
  return json_({ ok: true, cls: cls, top: top_(cls) });
}

// 점수 올리기: 본문은 JSON 글자
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'json' }); }
  const cls = clean_(d.cls, 5), name = clean_(d.name, 12);
  if (!/^\d-\d{1,2}$/.test(cls) || !name) return json_({ ok: false, error: 'who' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    // 앞에 작은따옴표를 붙여 글자로 저장합니다(4-2가 날짜로 바뀌는 것을 막음).
    sheet_().appendRow([new Date(), "'" + cls, "'" + name, num_(d.score), num_(d.design), num_(d.obs), "'" + clean_(d.vname, 20), "'" + clean_(d.eco, 10)]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, cls: cls, top: top_(cls) });
}

// 처음 한 번 실행해서 권한을 승인하고 시트를 만듭니다.
function setup() { return sheet_().getParent().getUrl(); }
