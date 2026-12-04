/* =====================================================================
   시수 예측 1단계: 프로젝트 탭 정보 정비
   - '프로젝트' 탭에 상태·장비종류·규격 수치·학습제외 열을 붙이고 자동으로 채운다
   - 상태가 '완료'인 프로젝트는 앱 목록에서 빠진다 (행을 지우지 않는다)
   - 일지의 프로젝트 코드가 프로젝트 탭에 없는 건은 '프로젝트점검' 탭에 모은다
   - 처음 한 번 setupForecast 를 실행한다(웹앱 재배포는 Code.gs 변경 때문에 필요)
   - 이후 매일 07시에 refreshProjectInfo 가 자동으로 돈다. 시트 메뉴 '작업일지 > 프로젝트 정보 채우기'로 바로 실행할 수도 있다

   자동 입력 규칙
   - 빈 칸만 채운다. 사람이 고친 값은 덮어쓰지 않는다
   - 규격을 바꿨으면 그 행의 SWL~길이 칸을 지우고 다시 실행하면 새로 읽는다
   - 규모지수는 매번 다시 계산한다(크레인류: 하중×반경 t·m, 하중만 있으면 t, 도어·그리드 등: 면적 ㎡)
   - 학습제외: 첫 일지가 FC_LEARN_CUTOFF 이전이면 '제외'(앱 도입 전 착수), 이후면 '포함'. 일지가 없으면 비워 둔다
     FC_LEARN_INCLUDE 에 적힌 프로젝트는 기준일과 관계없이 '포함'
   ===================================================================== */
var FC_PROJECT_TAB = "프로젝트";
var FC_CHECK_TAB = "프로젝트점검";
var FC_LEARN_CUTOFF = "2026-11-15";   // 이 날짜까지 첫 일지가 있는 프로젝트는 앱 도입(11/9) 전 착수로 보고 학습에서 뺀다
// 첫 일지가 기준일 이전이어도 학습에 넣는 프로젝트 (사용자 지정, 2026-12-04). 일지 코드를 고칠 경우를 위해 바뀔 코드도 함께 적는다
var FC_LEARN_INCLUDE = ["HOC-7065-25T", "HOC-7065-25T-DC", "HOC-7065-HOC", "SHI-SN2729-HH", "HHI-P180-KT", "HOC-7065-HT", "HOC-7065-MW", "HHI-P180-LRD"];
var FC_STATES = ["진행", "완료"];
var FC_COLS = ["상태", "장비종류", "장비군", "SWL(T)", "작업반경(M)", "속도(M/MIN)", "폭(M)", "높이(M)", "길이(M)",
  "규모지수", "규모지수단위", "학습제외", "확인필요"];
var FC_SPEC_COLS = ["SWL(T)", "작업반경(M)", "속도(M/MIN)", "폭(M)", "높이(M)", "길이(M)"];

/* ---------- 설치 / 실행 진입점 ---------- */
// 1) 편집기에서 ▶ 한 번: 열 추가, 상태 드롭다운, 자동 입력, 점검 탭, 매일 07시 트리거
function setupForecast() {
  var sh = fcProjectSheet_();
  fcEnsureHeaders_(sh);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "refreshProjectInfo") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("refreshProjectInfo").timeBased().everyDays(1).atHour(7).nearMinute(0).inTimezone("Asia/Seoul").create();
  refreshProjectInfo();
}

// 2) 매일 07시(트리거) 또는 메뉴: 빈 칸 채우기 + 장비코드 점검 + 시수 예측 갱신
function refreshProjectInfo() {
  var sh = fcProjectSheet_();
  var head = fcEnsureHeaders_(sh);
  var last = sh.getLastRow();
  var logs = readLogs_();
  if (last >= 2) {
    var col = function (name) { return head.indexOf(name); };
    var width = head.length;
    var vals = sh.getRange(2, 1, last - 1, width).getDisplayValues();
    var first = fcFirstLogDates_(logs);
    var cLabel = col("프로젝트") >= 0 ? col("프로젝트") : 0, cName = col("품명") >= 0 ? col("품명") : 1, cSpec = col("규격");
    var out = vals.map(function (r) {
      var row = FC_COLS.map(function (c) { return r[col(c)]; });
      var get = function (c) { return row[FC_COLS.indexOf(c)]; };
      var set = function (c, v) { row[FC_COLS.indexOf(c)] = v == null ? "" : v; };
      var label = String(r[cLabel] || "").trim();
      if (!label) return row;
      var code = (fcSplitLabel_(label) || {}).equip || "";
      var notes = [];
      if (!get("상태")) set("상태", "진행");
      if (!get("장비종류")) {
        var c = fcClassify_(r[cName], code);
        set("장비종류", c.type); set("장비군", c.group); notes = notes.concat(c.note);
      } else if (!get("장비군")) {
        set("장비군", fcGroupOf_(get("장비종류")));
      }
      var specBlank = FC_SPEC_COLS.every(function (c) { return get(c) === ""; });
      if (specBlank && cSpec >= 0) {
        var p = fcParseSpec_(r[cSpec]);
        set("SWL(T)", p.swl); set("작업반경(M)", p.rad); set("속도(M/MIN)", p.spd);
        set("폭(M)", p.w); set("높이(M)", p.h); set("길이(M)", p.l);
        notes = notes.concat(p.note);
      }
      var si = fcSizeIndex_(fcNum_(get("SWL(T)")), fcNum_(get("작업반경(M)")), fcNum_(get("폭(M)")), fcNum_(get("높이(M)")), fcNum_(get("길이(M)")));
      set("규모지수", si.value); set("규모지수단위", si.unit);
      if (!get("학습제외") && first[label]) set("학습제외", first[label] <= FC_LEARN_CUTOFF && FC_LEARN_INCLUDE.indexOf(label) < 0 ? "제외" : "포함");
      if (notes.length && !get("확인필요")) set("확인필요", notes.join(" / "));
      return row;
    });
    // 열이 떨어져 있을 수 있으므로 열마다 따로 쓴다
    FC_COLS.forEach(function (c, i) {
      sh.getRange(2, col(c) + 1, out.length, 1).setValues(out.map(function (r) { return [r[i]]; }));
    });
  }
  fcWriteCheck_(sh, logs);
  if (typeof refreshForecast === "function") refreshForecast();   // 2단계 예측(Predict.gs)이 있으면 이어서 갱신
}

/* ---------- 시트 ---------- */
function fcProjectSheet_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FC_PROJECT_TAB);
  if (!sh) throw new Error("'" + FC_PROJECT_TAB + "' 탭이 없습니다");
  return sh;
}

// 없는 열은 오른쪽 끝에 붙이고, 상태 열에 드롭다운을 건다. 1행 헤더 배열을 돌려준다
function fcEnsureHeaders_(sh) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var head = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
  while (head.length && !head[head.length - 1]) head.pop();
  var add = FC_COLS.filter(function (c) { return head.indexOf(c) < 0; });
  if (add.length) {
    if (sh.getMaxColumns() < head.length + add.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length + add.length - sh.getMaxColumns());
    sh.getRange(1, head.length + 1, 1, add.length).setValues([add]).setFontWeight("bold").setBackground("#e0f2fe");
    head = head.concat(add);
  }
  var cState = head.indexOf("상태") + 1;
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(FC_STATES, true).setAllowInvalid(false).build();
  sh.getRange(2, cState, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(rule);
  return head;
}

// 일지에는 있는데 프로젝트 탭에 없는 코드 목록
function fcWriteCheck_(projSh, logs) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var labels = projSh.getLastRow() < 2 ? [] : projSh.getRange(2, 1, projSh.getLastRow() - 1, 1).getDisplayValues()
    .map(function (r) { return String(r[0]).trim(); }).filter(String);
  var rows = fcMismatch_(logs, labels);
  var sh = ss.getSheetByName(FC_CHECK_TAB) || ss.insertSheet(FC_CHECK_TAB);
  sh.clear();
  var head = ["일지의 프로젝트", "일지 건수", "누적 MH", "첫 일지", "마지막 일지", "프로젝트 탭 후보", "판단"];
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#f3f4f6");
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  else sh.getRange(2, 1).setValue("불일치 없음");
  sh.getRange(rows.length + 3, 1).setValue("갱신 " + Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm") +
    " · 맞추는 방법: 작업일지 탭의 조선소/호선/장비명을 프로젝트 탭 코드로 고치거나, 프로젝트 탭에 행을 추가한다");
  sh.setColumnWidth(1, 200); sh.setColumnWidth(6, 260); sh.setColumnWidth(7, 260);
}

/* ---------- 계산 (순수 함수: 시트 없이 시험 가능) ---------- */
function fcNum_(v) { var n = parseFloat(String(v).replace(/,/g, "")); return isNaN(n) ? null : n; }

function fcSplitLabel_(label) {
  var m = String(label || "").match(/^\s*([^-]+?)\s*-\s*([^-]+?)\s*-\s*(.+?)\s*$/);
  return m ? { yard: m[1], hull: m[2], equip: m[3] } : null;
}

function fcFirstLogDates_(logs) {
  var first = {};
  logs.forEach(function (l) {
    if (!l.date || !l.yard) return;
    var k = l.yard + "-" + l.hull + "-" + l.equip;
    if (!first[k] || l.date < first[k]) first[k] = l.date;
  });
  return first;
}

// 품명 → [장비종류, 장비군]. 위에서부터 먼저 맞는 규칙을 쓴다
var FC_TYPES = [
  [/HOSE HANDLING/, "HOSE HANDLING CRANE", "크레인"],
  [/PROVISION/, "PROVISION CRANE", "크레인"],
  [/CARGO M\/C ROOM/, "CARGO M/C ROOM CRANE", "크레인"],
  [/ENGINE ROOM/, "ENGINE ROOM CRANE", "크레인"],
  [/KNUCKLE & TELESCOPIC/, "KNUCKLE & TELESCOPIC CRANE", "크레인"],
  [/KNUCKLE/, "KNUCKLE CRANE", "크레인"],
  [/TELESCOPIC/, "TELESCOPIC CRANE", "크레인"],
  [/DECK CRANE/, "DECK CRANE", "크레인"],
  [/LOADING ARM/, "LOADING ARM CRANE", "크레인"],
  [/OVERHEAD CRANE/, "OVERHEAD CRANE", "호이스트·천장크레인"],
  [/HOIST/, "HOIST", "호이스트·천장크레인"],
  [/HELE-TRAVERSING|HELI-TRAVERSING/, "HELI-TRAVERSING SYSTEM", "헬기갑판"],
  [/LANDING GRID/, "HELI LANDING GRID", "헬기갑판"],
  [/SAFETY NET/, "HELI SAFETY NET", "헬기갑판"],
  [/HANGAR DOOR/, "HELI-HANGAR DOOR", "도어·램프"],
  [/RCS SCREEN/, "RCS SCREEN", "도어·램프"],
  [/RCS DOOR/, "RCS DOOR", "도어·램프"],
  [/SIDE RAMP|STERN DOOR|STERN RAMP|BOW & STERN/, "RAMP·STERN DOOR", "도어·램프"],
  [/SLIDING DOOR/, "WATER TIGHT SLIDING DOOR", "도어·램프"],
  [/VEHICLE LIFT/, "VEHICLE LIFT", "도어·램프"],
  [/MINI LIFT/, "MINI LIFT", "리프트"],
  [/RIBD/, "RIBD", "데빗"],
  [/DAVI/, "DAVIT", "데빗"],
  [/WINDLASS/, "WINDLASS", "윈치류"],
  [/CAPSTAN/, "CAPSTAN", "윈치류"],
  [/WINCH/, "WINCH", "윈치류"],
  [/HYDRAULIC POWER/, "HYDRAULIC POWER UNIT", "유압"],
  [/TURN TABLE/, "TURN TABLE", "기타"],
  [/PAD ?EYE/, "PAD EYE", "기타"],
  [/PATCH/, "PATCH", "기타"],
  [/탄약/, "탄약저장설비", "기타"]
];
// 품명이 비었거나 '가공'일 때 장비 약어로 추정
var FC_TYPE_BY_CODE = { HLG: ["HELI LANDING GRID", "헬기갑판"], HH: ["HOSE HANDLING CRANE", "크레인"] };

function fcGroupOf_(type) {
  for (var i = 0; i < FC_TYPES.length; i++) if (FC_TYPES[i][1] === type) return FC_TYPES[i][2];
  return "";
}

function fcClassify_(name, code) {
  var n = String(name || "").toUpperCase().trim();
  if (!n || n === "가공") {
    var base = String(code || "").split("-")[0];
    var t = FC_TYPE_BY_CODE[base];
    if (t) {
      var note = ["품명 '" + (n || "빈칸") + "' → 장비코드 " + base + "로 추정"];
      if (n === "가공") note.push("가공만 하는 범위일 수 있음");
      return { type: t[0], group: t[1], note: note };
    }
    return { type: "", group: "", note: ["품명 없음 → 장비종류 직접 입력"] };
  }
  for (var i = 0; i < FC_TYPES.length; i++) {
    if (FC_TYPES[i][0].test(n)) return { type: FC_TYPES[i][1], group: FC_TYPES[i][2], note: /잔금/.test(n) ? ["품명에 '잔금' 포함"] : [] };
  }
  return { type: "", group: "", note: ["분류 규칙 없음 → 장비종류 직접 입력"] };
}

// 규격 문자열 → 하중(T)·작업반경(M)·속도(M/MIN)·폭/높이/길이(M)
function fcParseSpec_(spec) {
  var s = String(spec || "").toUpperCase();
  var r = { swl: null, rad: null, spd: null, w: null, h: null, l: null, note: [] };
  var NUM = "(\\d+(?:[.,]\\d+)*)";
  var num = function (x) { return parseFloat(String(x).replace(/,/g, "")); };
  var m;
  if (!s.trim()) { r.note.push("규격 없음"); return r; }
  if (/L\/MIN|KW/.test(s)) { r.note.push("유압 유닛(동력·유량) → 규모지수 없음"); return r; }

  // 하중 (+작업반경). 조건이 여러 개면 하중×반경이 가장 큰 조건을 쓴다
  var loads = [];
  var reLoad = new RegExp(NUM + "\\s*(KG|TON|T)(?![A-WYZ])(?:\\s*[X*]\\s*(?:ABT\\.)?" + NUM + "\\s*M(?!M|\\s*\\/MIN|\\())?", "g");
  while ((m = reLoad.exec(s))) loads.push([m[2] === "KG" ? num(m[1]) / 1000 : num(m[1]), m[3] ? num(m[3]) : null]);
  if (!loads.length && (m = s.match(new RegExp("SWL\\s*" + NUM + "\\s*X")))) {
    loads.push([num(m[1]), null]); r.note.push("하중 단위 없음 → T로 간주");
  }
  if ((m = s.match(new RegExp("^\\s*" + NUM + "T\\/" + NUM + "T\\s*X\\s*" + NUM + "M\\/" + NUM + "M")))) {   // 25T/3TX23M/28.5M
    loads = [[num(m[1]), num(m[3])], [num(m[2]), num(m[4])]];
  }
  if (loads.length) {
    var best = loads.reduce(function (a, b) { return a[0] * (a[1] || 1) >= b[0] * (b[1] || 1) ? a : b; });
    r.swl = best[0]; r.rad = best[1];
    if (loads.length > 1) r.note.push("다중 조건 → 하중×반경 최대 조건 " + r.swl + "T × " + r.rad + "M 사용");
  }
  if ((m = s.match(new RegExp(NUM + "(?:\\(\\d+(?:\\.\\d+)?\\))?\\s*M\\/MIN")))) r.spd = num(m[1]);

  // 치수 (W)(H)(L) 표시가 있는 것
  var reDim = new RegExp(NUM + "\\s*(MM|M)\\s*\\((W|H|L)\\)", "g");
  while ((m = reDim.exec(s))) {
    var raw = m[1], v = num(raw), key = { W: "w", H: "h", L: "l" }[m[3]];
    if (m[2] === "MM") {
      if (raw.indexOf(".") >= 0 && raw.indexOf(",") < 0 && v < 100) r.note.push(raw + "MM → M로 간주(소수점 표기)");
      else if (v > 30000) { v = v / 10000; r.note.push(raw + "MM 자릿수 오류 의심 → " + v + "M"); }
      else v = v / 1000;
    }
    if (r[key] == null) r[key] = Math.round(v * 1000) / 1000;
  }
  // 표시 없는 치수 "2750X2500X200", "1.9M X 1.5M" → 길이×폭(×두께)
  if (r.w == null && r.l == null && r.swl == null &&
      (m = s.match(new RegExp("^\\s*" + NUM + "\\s*(MM|M)?\\s*X\\s*" + NUM + "\\s*(MM|M)?(?:\\s*X\\s*" + NUM + "\\s*(MM|M)?)?")))) {
    var mv = function (x, u) { var n = num(x); return Math.round((u === "MM" || (!u && n > 100) ? n / 1000 : n) * 1000) / 1000; };
    r.l = mv(m[1], m[2] || m[4]); r.w = mv(m[3], m[4]);
    if (m[5]) r.h = mv(m[5], m[6] || m[4]);
    r.note.push("치수 표시 없음 → 길이×폭(×두께) 순서로 간주");
  }
  if ((m = s.match(new RegExp("DIA\\.?\\s*" + NUM + "\\s*M")))) { r.w = r.l = num(m[1]); r.note.push("직경"); }
  if ([r.swl, r.rad, r.w, r.h, r.l].every(function (x) { return x == null; })) r.note.push("수치 인식 불가 → 규모지수 없음");
  return r;
}

function fcSizeIndex_(swl, rad, w, h, l) {
  var d = [w, h, l].filter(function (x) { return x; }).sort(function (a, b) { return b - a; });
  var r2 = function (x) { return Math.round(x * 100) / 100; };
  if (swl && rad) return { value: r2(swl * rad), unit: "t·m" };
  if (swl) return { value: swl, unit: "t" };
  if (d.length >= 2) return { value: r2(d[0] * d[1]), unit: "㎡" };
  return { value: "", unit: "" };
}

// 일지 코드 중 프로젝트 탭에 없는 것: [코드, 건수, MH, 첫 일지, 마지막 일지, 후보, 판단]
function fcMismatch_(logs, labels) {
  var agg = {}, order = [];
  logs.forEach(function (l) {
    if (!l.date || !l.yard) return;
    var k = l.yard + "-" + l.hull + "-" + l.equip;
    if (labels.indexOf(k) >= 0) return;
    if (!agg[k]) { agg[k] = { n: 0, m: 0, first: l.date, last: l.date }; order.push(k); }
    var a = agg[k];
    a.n++; a.m += netMins_(l.start, l.end);
    if (l.date < a.first) a.first = l.date;
    if (l.date > a.last) a.last = l.date;
  });
  return order.map(function (k) {
    var p = fcSplitLabel_(k) || { yard: "", hull: "", equip: "" };
    var same = labels.filter(function (x) { return x.indexOf(p.yard + "-" + p.hull + "-") === 0; });
    var near = same.filter(function (x) { var e = x.split("-").slice(2).join("-"); return e.indexOf(p.equip) === 0 || p.equip.indexOf(e) === 0; });
    var cand = near.length ? near : same.slice(0, 4);
    var why = near.length ? "같은 호선에 비슷한 코드 → 일지 코드를 이걸로 고치면 됨" : same.length ? "같은 호선의 다른 장비" : "프로젝트 탭에 호선이 없음 → 행 추가 필요";
    var a = agg[k];
    return [k, a.n, Math.round(a.m / 60 * 10) / 10, a.first, a.last, cand.join(", "), why];
  }).sort(function (x, y) { return y[2] - x[2]; });
}
