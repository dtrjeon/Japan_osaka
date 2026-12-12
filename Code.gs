/**
 * 오사카 여행 링크 공유용 Apps Script
 * 1) 새 구글 시트를 만들고 확장 프로그램 > Apps Script에 이 코드를 붙여 넣어요
 * 2) 아래 PASS를 가족만 아는 암호로 바꿔요
 * 3) 배포 > 새 배포 > 유형 "웹 앱", 실행 계정 "나", 액세스 "모든 사용자"
 * 4) 나온 웹 앱 주소(/exec)를 index.html의 SYNC_URL에 넣어요
 */
var PASS = '여기에암호';
var SHEET = '여행링크';

function sh_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(['id', 'key', 'url', 'added']); }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function list_() {
  var v = sh_().getDataRange().getValues(), r = [];
  for (var i = 1; i < v.length; i++) r.push({ id: String(v[i][0]), key: String(v[i][1]), url: String(v[i][2]) });
  return r;
}
function doGet(e) {
  if (!e || !e.parameter || e.parameter.pass !== PASS) return out_({ error: 'pass' });
  return out_({ ok: true, links: list_() });
}
function doPost(e) {
  var b = {};
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ error: 'bad' }); }
  if (b.pass !== PASS) return out_({ error: 'pass' });
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var s = sh_();
    if (b.action === 'add') {
      if (!/^https?:\/\//i.test(String(b.url || '')) || !b.key) return out_({ error: 'bad' });
      var id = Utilities.getUuid().slice(0, 8);
      s.appendRow([id, String(b.key).slice(0, 80), String(b.url).slice(0, 500), new Date()]);
      return out_({ ok: true, id: id });
    }
    if (b.action === 'del') {
      var v = s.getDataRange().getValues();
      for (var i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(b.id)) s.deleteRow(i + 1);
      return out_({ ok: true });
    }
    return out_({ error: 'bad' });
  } finally { lock.releaseLock(); }
}
