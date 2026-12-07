// 은총잔치 참석 수요 조사 — 구글 시트 Apps Script
// 응답 시트: '은총잔치 참석 수요 조사 응답'
// 코드를 고친 뒤에는 [배포 → 배포 관리 → 편집 → 새 버전]으로 다시 배포해야 반영돼요.

var SHEET_ID = '1PxCZ02NRKJ0oRk_KYLjbEEJ9lIEFFu9ajD5YskwE3Bc';
var SHEET = '응답';
var HEAD = ['제출시각', '학년', '이름', '성별', '참석', '친구 수', '메모'];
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
    if (d.type === 'friends') return friends_(d);
    var sh = sheet_();
    var rows = sh.getDataRange().getDisplayValues();
    (d.kids || []).forEach(function (k) {
      var line = [new Date(), k.grade || '', k.name || '', '', k.attend || '',
                  k.attend === '참석' ? Number(k.friends) || 0 : 0, d.memo || ''];
      var found = -1;
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][1] === line[1] && rows[i][2] === line[2]) { found = i; break; }
      }
      if (found > 0) line[3] = rows[found][3]; // 직접 넣은 성별은 그대로 둬요
      if (found > 0) sh.getRange(found + 1, 1, 1, line.length).setValues([line]);
      else { sh.appendRow(line); rows.push(line.map(String)); }
    });
    sortRows_(sh);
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
  addGender();
}

// '성별' 칸(D열, 남/여 드롭다운)을 넣고 '집계' 탭을 수식으로 다시 만들어요.
// 집계는 수식이라 성별을 입력하는 대로 바로 바뀌어요.
function addGender() {
  var sh = sheet_();
  if (sh.getRange(1, 4).getValue() !== '성별') {
    sh.insertColumnAfter(3);
    sh.getRange(1, 4).setValue('성별').setFontWeight('bold').setBackground('#fbecec');
  }
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['남', '여'], true)
    .setAllowInvalid(false).build();
  sh.getRange(2, 4, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(rule)
    .setHorizontalAlignment('center');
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

// '집계' 탭: 학년별 참석 인원(남/여), 친구 수 — 수식으로 만들어서 자동으로 바뀌어요.
function summary_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('집계') || ss.insertSheet('집계');
  var R = "'" + SHEET + "'!";
  var B = R + '$B:$B', D = R + '$D:$D', E = R + '$E:$E', F = R + '$F:$F', G = R + '$G:$G';
  var out = [['학년', '참석', '참석 남', '참석 여', '성별 미입력', '불참', '데려올 친구', '친구 데려오는 아이', '친구 고민중']];
  GRADES.forEach(function (g, i) {
    var r = i + 2, a = '$A' + r;
    out.push([g,
      '=COUNTIFS(' + B + ',' + a + ',' + E + ',"참석")',
      '=COUNTIFS(' + B + ',' + a + ',' + E + ',"참석",' + D + ',"남")',
      '=COUNTIFS(' + B + ',' + a + ',' + E + ',"참석",' + D + ',"여")',
      '=B' + r + '-C' + r + '-D' + r,
      '=COUNTIFS(' + B + ',' + a + ',' + E + ',"불참")',
      '=SUMIFS(' + F + ',' + B + ',' + a + ',' + E + ',"참석")',
      '=COUNTIFS(' + B + ',' + a + ',' + E + ',"참석",' + F + ',">0")',
      '=COUNTIFS(' + B + ',' + a + ',' + E + ',"참석",' + F + ',0,' + G + ',"*친구*")']);
  });
  var n = out.length;
  var tot = ['합계'];
  for (var c = 0; c < 8; c++) {
    var col = String.fromCharCode(66 + c);
    tot.push('=SUM(' + col + '2:' + col + n + ')');
  }
  out.push(tot);
  sh.clear();
  sh.getRange(1, 1, out.length, 9).setValues(out);
  sh.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#fbecec');
  sh.getRange(out.length, 1, 1, 9).setFontWeight('bold');
  var m = out.length + 2;
  sh.getRange(m, 1).setValue('친구 수 5는 "5명 이상"이에요. 성별은 응답 탭 D열에 넣으면 바로 반영돼요. 친구 고민중 = 참석·친구 0명인데 메모에 "친구"가 있는 아이').setFontColor('#6f6660');
  sh.getRange(m + 2, 1).setValue('친구 고민중 명단').setFontWeight('bold');
  sh.getRange(m + 3, 1, 1, 3).setValues([['학년', '이름', '메모']]).setFontWeight('bold').setBackground('#fbecec');
  sh.getRange(m + 4, 1).setFormula('=IFERROR(FILTER({' + B + ',' + R + '$C:$C,' + G + '},' + E + '="참석",' + F + '=0,ISNUMBER(SEARCH("친구",' + G + '))),"없음")');
  sh.setColumnWidths(1, 9, 110);
}

// 친구 이름 조사: '친구명단' 탭에 저장해요. 같은 아이가 다시 내면 그 아이 줄을 바꿔요.
// 응답 탭에서 그 아이를 찾으면 친구 수도 맞춰서 바꿔요.
function friends_(d) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('친구명단');
  var head = ['제출시각', '데려오는 아이 학년', '데려오는 아이', '친구 이름', '친구 학년', '친구 성별', '메모'];
  if (!sh) {
    sh = ss.insertSheet('친구명단');
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#fbecec');
  }
  var g = String(d.grade || ''), n = String(d.name || '');
  var rows = sh.getDataRange().getDisplayValues();
  for (var i = rows.length - 1; i > 0; i--) {
    if (rows[i][1] === g && rows[i][2] === n) sh.deleteRow(i + 1);
  }
  var now = new Date();
  var add = (d.friends || []).map(function (f) {
    return [now, g, n, f.name || '', f.grade || '', f.gender || '', d.memo || ''];
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, head.length).setValues(add);
  var res = sheet_();
  var rr = res.getDataRange().getDisplayValues();
  for (var j = 1; j < rr.length; j++) {
    if (rr[j][1] === g && rr[j][2] === n) {
      if (rr[j][4] !== '참석') res.getRange(j + 1, 5).setValue('참석');
      res.getRange(j + 1, 6).setValue(add.length);
      break;
    }
  }
  return json_({ ok: true });
}
