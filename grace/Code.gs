// 은총잔치 참석 수요 조사 — 구글 시트 Apps Script
// 응답 시트: '은총잔치 참석 수요 조사 응답'
// 코드를 고친 뒤에는 [배포 → 배포 관리 → 편집 → 새 버전]으로 다시 배포해야 반영돼요.

var SHEET_ID = '1PxCZ02NRKJ0oRk_KYLjbEEJ9lIEFFu9ajD5YskwE3Bc';
var SHEET = '응답';
var HEAD = ['제출시각', '학년', '이름', '참석', '친구 수', '메모'];
var GRADES = ['7세','초1','초2','초3','초4','초5','초6','중1','중2','중3','고1','고2','고3'];

function sheet_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET, 0);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#fbecec');
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 제출: 같은 학년·이름으로 다시 내면 그 줄을 덮어써요.
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sh = sheet_();
    var rows = sh.getDataRange().getDisplayValues();
    (d.kids || []).forEach(function (k) {
      var line = [new Date(), k.grade || '', k.name || '', k.attend || '',
                  k.attend === '참석' ? Number(k.friends) || 0 : 0, d.memo || ''];
      var found = -1;
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][1] === line[1] && rows[i][2] === line[2]) { found = i; break; }
      }
      if (found > 0) sh.getRange(found + 1, 1, 1, line.length).setValues([line]);
      else { sh.appendRow(line); rows.push(line.map(String)); }
    });
    sortRows_(sh);
    summary_();
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true });
}

// 처음 한 번 실행해서 시트 탭을 만들고 권한을 승인해요.
function setup() {
  sheet_();
  summary_();
}

// 학년 순 → 이름 순 정렬
function sortRows_(sh) {
  var n = sh.getLastRow() - 1;
  if (n < 2) return;
  var r = sh.getRange(2, 1, n, HEAD.length);
  var v = r.getValues();
  v.sort(function (a, b) {
    return GRADES.indexOf(a[1]) - GRADES.indexOf(b[1]) || String(a[2]).localeCompare(String(b[2]));
  });
  r.setValues(v);
}

// '집계' 탭: 학년별 참석 인원과 친구 수 (은총머니 준비용)
function summary_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('집계') || ss.insertSheet('집계');
  var rows = sheet_().getDataRange().getValues().slice(1);
  var out = [['학년', '참석', '불참', '데려올 친구', '친구 데려오는 아이']];
  var tot = ['합계', 0, 0, 0, 0];
  GRADES.forEach(function (g) {
    var rs = rows.filter(function (r) { return r[1] === g; });
    if (!rs.length) return;
    var a = rs.filter(function (r) { return r[3] === '참석'; });
    var line = [g, a.length, rs.length - a.length,
      a.reduce(function (s, r) { return s + (Number(r[4]) || 0); }, 0),
      a.filter(function (r) { return Number(r[4]) > 0; }).length];
    for (var i = 1; i < 5; i++) tot[i] += line[i];
    out.push(line);
  });
  out.push(tot);
  sh.clear();
  sh.getRange(1, 1, out.length, 5).setValues(out);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#fbecec');
  sh.getRange(out.length, 1, 1, 5).setFontWeight('bold');
  sh.getRange(out.length + 2, 1).setValue('친구 수 5는 "5명 이상"이에요.').setFontColor('#6f6660');
}
