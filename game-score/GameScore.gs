/**
 * 크레인 게임 순위표 백엔드 (Google Apps Script 웹앱)
 *
 * ※ 작업일지 스크립트에 붙여넣지 마세요. 반드시 새 구글 시트의 새 스크립트에 넣습니다.
 *    (작업일지 쪽에 넣으면 doGet/doPost 가 겹쳐 일지 제출이 멈춥니다)
 *
 *  1) 새 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 전부 붙여넣고 저장
 *  2) 프로젝트 설정 > 스크립트 속성: PIN = 작업일지와 같은 접근코드
 *  3) setupGameScore 를 한 번 실행 (권한 승인, '점수' 탭 생성)
 *  4) 배포 > 새 배포 > 웹 앱: 실행 계정 = 나, 액세스 = 모든 사용자
 *  5) 나온 주소(…/exec)를 game.html 의 SCORE_URL 에 넣는다
 *
 * 게임한 날짜와 시각은 기록하지 않는다. 월(YYYY-MM)만 남긴다.
 */
var TAB = "점수";
var STAGE_N = 5, STAGE_MAX = 1000;
// 한 줄 = 한 달의 한 사람. 이름+소속+외주업체로 같은 사람인지 구분한다
var HEAD = ["월", "이름", "소속", "외주업체", "별명", "1단계", "2단계", "3단계", "4단계", "5단계", "합계", "사고횟수", "전송ID"];

function setupGameScore() { sheet_(); }

function doGet() { return json_({ ok: true, name: "crane-game-score" }); }

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ error: "bad request" }); }
  if (!d || !checkPin_(d.pin)) return json_({ error: "unauthorized" });
  try {
    if (d.action === "board") return json_(board_(d));
    if (d.action === "score") {
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { save_(d); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
      return json_(board_(d));
    }
    return json_({ error: "unknown action" });
  } catch (err) {
    return json_({ error: String(err) });
  }
}

function checkPin_(pin) {
  var real = PropertiesService.getScriptProperties().getProperty("PIN");
  return !!real && String(pin) === String(real);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.getRange("A:E").setNumberFormat("@");    // 월이 날짜로 바뀌지 않게 글자로 저장
    sh.getRange("M:M").setNumberFormat("@");
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_() {
  var sh = sheet_(), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, HEAD.length).getDisplayValues() : [];
}

// 수식으로 읽힐 수 있는 첫 글자와 줄바꿈을 없앤다
function num_(v) { return Number(String(v).replace(/,/g, "")) || 0; }   // 시트에서 천 단위 쉼표 서식을 써도 읽히게
function text_(v, max) {
  return String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, " ").replace(/^[\s=+\-@']+/, "").trim().slice(0, max);
}
function person_(d) {
  var affil = d.affil === "외주" ? "외주" : d.affil === "직영" ? "직영" : "";
  return { name: text_(d.name, 20), affil: affil, vendor: affil === "외주" ? text_(d.vendor, 30) : "" };
}
function same_(r, p) { return r[1] === p.name && r[2] === p.affil && r[3] === p.vendor; }

function month_(back) {
  var m = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM").split("-");
  var n = Number(m[0]) * 12 + Number(m[1]) - 1 - (back || 0);
  return Math.floor(n / 12) + "-" + ("0" + (n % 12 + 1)).slice(-2);
}

function save_(d) {
  var p = person_(d);
  if (!p.name) throw new Error("no name");
  var month = d.month === month_(1) ? d.month : month_(0);   // 신호가 없어 늦게 온 지난달 점수까지만 받는다
  var id = text_(d.id, 40), rows = rows_(), at = -1;
  for (var i = 0; i < rows.length; i++) if (rows[i][0] === month && same_(rows[i], p)) { at = i; break; }
  var r = at >= 0 ? rows[at] : [month, p.name, p.affil, p.vendor, "", 0, 0, 0, 0, 0, 0, 0, ""];
  if (at >= 0 && id && r[12] === id) return;                 // 같은 전송이 두 번 온 경우
  var sum = 0, best = d.best || {};
  for (var s = 0; s < STAGE_N; s++) {
    var v = Math.round(Number(best[s]) || 0), old = num_(r[5 + s]);
    if (v < 0 || v > STAGE_MAX) v = 0;
    r[5 + s] = Math.max(old, v);
    sum += r[5 + s];
  }
  r[4] = text_(d.nick, 12) || p.name;
  r[10] = sum;
  r[11] = num_(r[11]) + Math.max(0, Math.min(200, Math.round(Number(d.acc) || 0)));
  r[12] = id;
  var sh = sheet_(), row = at >= 0 ? at + 2 : rows.length + 2;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);   // 기본 1,000줄이 차면 늘린다
  sh.getRange(row, 1, 1, HEAD.length).setValues([r]);
}

// 별명을 보내지 않으면 이름이 그대로 순위표에 나온다
function board_(d) {
  var p = person_(d), m = month_(0);
  return {
    ok: true, month: m,
    rows: rows_().filter(function (r) { return r[0] === m; }).map(function (r) {
      return { nick: r[4], affil: r[2], total: num_(r[10]), acc: num_(r[11]), me: same_(r, p) };
    })
  };
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
