/**
 * 오사카 여행 링크 공유용 Apps Script
 * 1) 새 구글 시트를 만들고 확장 프로그램 > Apps Script에 이 코드를 붙여 넣어요
 * 2) 아래 PASS를 가족만 아는 암호로 바꿔요
 * 3) 배포 > 새 배포 > 유형 "웹 앱", 실행 계정 "나", 액세스 "모든 사용자"
 * 4) 나온 웹 앱 주소(/exec)를 index.html의 SYNC_URL에 넣어요
 * 5) 영수증 자동 읽기: 프로젝트 설정(톱니바퀴) > 스크립트 속성에 ANTHROPIC_KEY 이름으로 API 키를 넣어요 (코드에 직접 쓰지 마세요)
 */
var PASS = '여기에암호';
var SHEET = '여행링크';
var MODEL = 'claude-sonnet-5-5';

function sh_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(['id', 'key', 'url', 'added']); }
  return s;
}
// 메모 전용 긴 암호(스크립트 속성 MEMO_PASS). 10번 틀리면 15분 잠금
function mp_(b) {
  var mp = PropertiesService.getScriptProperties().getProperty('MEMO_PASS');
  if (!mp) return 'nomp';
  var c = CacheService.getScriptCache(), f = parseInt(c.get('mfail') || '0', 10);
  if (f >= 10) return 'locked';
  if (String(b.mpass || '') !== mp) { c.put('mfail', String(f + 1), 900); return 'mpass'; }
  return '';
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
    if (b.action === 'ocr') {
      try { return out_(ocr_(String(b.image || ''))); }
      catch (x) { return out_({ error: 'exc', detail: String(x && x.message || x).slice(0, 200) }); }
    }
    if (b.action === 'memo' || b.action === 'memolist') {
      var mpe = mp_(b); if (mpe) return out_({ error: mpe });
    }
    if (b.action === 'memolist') {
      var lsh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('메모'), lrows = [];
      if (lsh) { var lv = lsh.getDataRange().getValues(); for (var li = lv.length - 1; li >= 1 && lrows.length < 100; li--) lrows.push({ id: String(lv[li][0]), name: String(lv[li][1]), text: String(lv[li][2]), t: lv[li][3] ? new Date(lv[li][3]).getTime() : 0 }); }
      return out_({ ok: true, memos: lrows });
    }
    if (b.action === 'memo') {
      var mname = String(b.name || '').slice(0, 60), mtext = String(b.text || '').slice(0, 20000), mid = String(b.id || '').slice(0, 30);
      if (!mid || !mname) return out_({ error: 'bad' });
      var mss = SpreadsheetApp.getActiveSpreadsheet(), msh = mss.getSheetByName('메모');
      if (!msh) { msh = mss.insertSheet('메모'); msh.appendRow(['id', '이름', '내용', '저장시각']); }
      var mv = msh.getDataRange().getValues(), mrow = 0;
      for (var z = 1; z < mv.length; z++) if (String(mv[z][0]) === mid) { mrow = z + 1; break; }
      var mdata = [mid, mname, mtext, new Date()];
      if (mrow) { msh.getRange(mrow, 1, 1, 4).setValues([mdata]); return out_({ ok: true, updated: true }); }
      msh.appendRow(mdata); return out_({ ok: true, updated: false });
    }
    if (b.action === 'budgetsave') {
      var br = b.rows;
      if (!br || !br.length || br.length > 200) return out_({ error: 'bad' });
      var bss = SpreadsheetApp.getActiveSpreadsheet(), bsh = bss.getSheetByName('예산');
      if (!bsh) bsh = bss.insertSheet('예산');
      bsh.clear();
      var bd = [['id', '분류', '항목', '금액', '인원', '통화', '한화', '저장시각']], bnow = new Date();
      for (var bi = 0; bi < br.length; bi++) {
        var x = br[bi];
        bd.push([String(x.id || '').slice(0, 20), String(x.cat || '').slice(0, 20), String(x.name || '').slice(0, 80),
          typeof x.amt === 'number' ? x.amt : 0, Number(x.qty) > 0 ? Number(x.qty) : 1, x.cur === 'KRW' ? 'KRW' : 'JPY', typeof x.won === 'number' ? x.won : '', bnow]);
      }
      bsh.getRange(1, 1, bd.length, 8).setValues(bd);
      return out_({ ok: true, saved: br.length });
    }
    if (b.action === 'budgetget') {
      var gsh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('예산'), grows = [];
      if (gsh) { var gv = gsh.getDataRange().getValues(); var nw = gv.length > 0 && String(gv[0][4]) === '인원'; for (var gi = 1; gi < gv.length; gi++) { grows.push({ id: String(gv[gi][0]), cat: String(gv[gi][1]), name: String(gv[gi][2]), amt: Number(gv[gi][3]) || 0, qty: nw ? (Number(gv[gi][4]) || 1) : 1, cur: String(gv[gi][nw ? 5 : 4]) === 'KRW' ? 'KRW' : 'JPY' }); } }
      return out_({ ok: true, rows: grows });
    }
    if (b.action === 'rdel') {
      var dsh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('영수증');
      if (!dsh || !b.ids || !b.ids.length) return out_({ ok: true, removed: 0 });
      var dv = dsh.getDataRange().getValues(), ids = {}, rm = 0;
      for (var q = 0; q < b.ids.length; q++) ids[String(b.ids[q])] = 1;
      for (var m = dv.length - 1; m >= 1; m--) if (ids[String(dv[m][0])]) { dsh.deleteRow(m + 1); rm++; }
      return out_({ ok: true, removed: rm });
    }
    if (b.action === 'receipts') {
      var rs = b.rows;
      if (!rs || !rs.length || rs.length > 300) return out_({ error: 'bad' });
      var ss = SpreadsheetApp.getActiveSpreadsheet(), rsh = ss.getSheetByName('영수증');
      if (!rsh) { rsh = ss.insertSheet('영수증'); rsh.appendRow(['id', '날짜', '가게', '구입항목', '수량', '금액', '통화', '한화', '저장시각']); }
      else if (String(rsh.getRange(1, 6).getValue()) === '엔화') { rsh.clear(); rsh.appendRow(['id', '날짜', '가게', '구입항목', '수량', '금액', '통화', '한화', '저장시각']); }
      var rv = rsh.getDataRange().getValues(), pos = {};
      for (var k = 1; k < rv.length; k++) pos[String(rv[k][0])] = k + 1;
      var add = 0, upd = 0, now = new Date();
      for (var n = 0; n < rs.length; n++) {
        var r = rs[n], row = [String(r.id).slice(0, 20), String(r.date || '').slice(0, 10), String(r.store || '').slice(0, 60),
          String(r.items || '').slice(0, 120), r.qty == null || r.qty === '' ? '' : r.qty, typeof r.amount === 'number' ? r.amount : '', /^(KRW|JPY|USD)$/.test(String(r.cur)) ? r.cur : '', typeof r.won === 'number' ? r.won : '', now];
        if (pos[row[0]]) { rsh.getRange(pos[row[0]], 1, 1, 9).setValues([row]); upd++; }
        else { rsh.appendRow(row); add++; }
      }
      return out_({ ok: true, added: add, updated: upd });
    }
    return out_({ error: 'bad' });
  } finally { lock.releaseLock(); }
}

// 영수증 사진을 Claude에게 보내 가게·날짜·금액을 읽어 와요 (키는 스크립트 속성에만 보관)
function ocr_(b64) {
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_KEY');
  if (!key) return { error: 'nokey' };
  if (!b64 || b64.length > 6000000) return { error: 'bad' };
  var prompt = '이 일본 영수증 사진에서 가게 이름, 날짜, 구입 항목, 총 수량, 세금 포함 총 지불 금액을 읽어 주세요. ' +
    '가게 이름과 구입 항목은 한국어로 읽기 쉽게(모르면 원문 그대로) 적고, 구입 항목은 품목 이름만 쉼표로 이어 60자 이내로 줄여요. ' +
    '총 수량은 영수증에 적힌 품목 수량(개)의 합이에요. 통화는 영수증에 쓰인 글자로 정해요: 한국어면 KRW, 일본어면 JPY, 영어면 USD(달러는 소수점 포함). 금액은 그 통화 기준 숫자예요. 읽을 수 없는 값은 null로 해요. ' +
    '다른 말 없이 JSON 한 줄만 답해요: {"store":"가게","date":"YYYY-MM-DD","items":"품목, 품목","qty":숫자,"currency":"KRW|JPY|USD","total":숫자}';
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: MODEL, max_tokens: 2000, messages: [{ role: 'user', content: [
      { type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: b64 } },
      { type: 'text', text: prompt }] }] })
  });
  if (res.getResponseCode() !== 200) return { error: 'api', detail: res.getResponseCode() + ' ' + res.getContentText().slice(0, 150) };
  try {
    var blocks = JSON.parse(res.getContentText()).content || [], t = '';
    for (var i = 0; i < blocks.length; i++) { if (blocks[i].type === 'text') t += blocks[i].text; }
    var m = t.match(/\{[\s\S]*\}/);
    var j = JSON.parse(m[0]);
    return { ok: true, store: j.store ? String(j.store).slice(0, 30) : '', items: j.items ? String(j.items).slice(0, 60) : '', qty: typeof j.qty === 'number' ? j.qty : null, currency: /^(KRW|JPY|USD)$/.test(String(j.currency)) ? String(j.currency) : 'JPY', date: j.date ? String(j.date).slice(0, 10) : '', total: typeof j.total === 'number' ? j.total : null };
  } catch (e) { return { error: 'parse', detail: res.getContentText().slice(-150) }; }
}
