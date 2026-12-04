/* =====================================================================
   메일 받는 사람 (한 탭에서 관리)
   - '메일수신' 탭 하나에 열별로 받는 사람을 둔다: A 일일보고 / B 검사신청 / C 외주정산
   - 각 열 2행부터 한 칸에 주소 하나. 추가·삭제는 해당 열에서 바로 하면 된다
   - 예전 '보고수신', '검사메일', '정산수신' 탭이 있으면 처음 한 번 주소를 옮기고 그 탭들은 지운다
     (Report.gs, Insp.gs, Settle.gs 가 이 파일의 mailRecipients_ 를 쓴다)
   ===================================================================== */
var MAIL_TAB = "메일수신";
var MAIL_SEED = "erai77@techflower.co.kr";
var MAIL_COLS = [
  { key: "report", head: "일일보고", old: "보고수신" },
  { key: "insp",   head: "검사신청", old: "검사메일" },
  { key: "settle", head: "외주정산", old: "정산수신" }
];

// key: "report" | "insp" | "settle" → 주소 배열 (중복 제거)
function mailRecipients_(key) {
  var sh = mailSheet_();
  var col = 0;
  MAIL_COLS.forEach(function (c, i) { if (c.key === key) col = i + 1; });
  if (!col) throw new Error("알 수 없는 메일 구분: " + key);
  var last = sh.getLastRow(), out = [];
  if (last < 2) return out;
  sh.getRange(2, col, last - 1, 1).getValues().forEach(function (r) {
    var m = String(r[0]).trim();
    if (m.indexOf("@") > 0 && out.indexOf(m) < 0) out.push(m);
  });
  return out;
}

// '메일수신' 탭을 돌려준다. 없으면 만들고, 예전 탭 주소를 옮긴 뒤 예전 탭을 지운다
function mailSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(MAIL_TAB);
  if (sh) return sh;

  var lists = MAIL_COLS.map(function (c) {
    var old = ss.getSheetByName(c.old), out = [];
    if (old && old.getLastRow() >= 2) {
      old.getRange(2, 1, old.getLastRow() - 1, 1).getValues().forEach(function (r) {
        var m = String(r[0]).trim();
        if (m.indexOf("@") > 0 && out.indexOf(m) < 0) out.push(m);
      });
    }
    if (!old) out = [MAIL_SEED];   // 예전 탭이 아예 없던 경우만 기본 주소를 넣는다
    return out;
  });

  sh = ss.insertSheet(MAIL_TAB);
  var n = MAIL_COLS.length;
  sh.getRange(1, 1, 1, n).setValues([MAIL_COLS.map(function (c) { return c.head; })])
    .setFontWeight("bold").setBackground("#f3f4f6");
  var rows = Math.max.apply(null, lists.map(function (l) { return l.length; }));
  if (rows > 0) {
    var grid = [];
    for (var i = 0; i < rows; i++) grid.push(lists.map(function (l) { return l[i] || ""; }));
    sh.getRange(2, 1, rows, n).setValues(grid);
  }
  sh.getRange(1, n + 1).setValue("← 열마다 받는 사람. 한 칸에 주소 하나, 추가·삭제는 해당 열에서 하세요.");
  sh.setFrozenRows(1);
  for (var c = 1; c <= n; c++) sh.setColumnWidth(c, 240);
  SpreadsheetApp.flush();

  // 옮긴 뒤 예전 탭 정리 (내용은 위에서 모두 옮겼다)
  MAIL_COLS.forEach(function (c) {
    var old = ss.getSheetByName(c.old);
    if (old) ss.deleteSheet(old);
  });
  return sh;
}

// 수동 실행용: 메일수신 탭을 만들고(예전 탭이 있으면 옮기고) 현재 받는 사람을 로그로 보여준다
function setupMailTab() {
  mailSheet_();
  MAIL_COLS.forEach(function (c) { Logger.log(c.head + ": " + mailRecipients_(c.key).join(", ")); });
}
