/**
 * 작업일지 백엔드 (Google Apps Script 웹앱)
 *
 * 사전 준비
 *  1) 작업일지용 Google Sheets에서 [확장 프로그램 > Apps Script]로 열어 이 코드를 붙여넣는다.
 *  2) [프로젝트 설정 > 스크립트 속성]에 PIN 이름으로 접근코드를 추가한다. (예: 4829)
 *  3) 웹앱으로 배포: 실행 계정 = 나, 액세스 = 모든 사용자
 */

/* ===== 설정 ===== */
var SHEET_LOG = "작업일지";
var PHOTO_FOLDER_NAME = "작업일지_사진";
var MY_LOG_LIMIT = 100;

// 마스터 탭: 시트 이름 -> { 응답 키: 헤더(1행) 이름 }
var MASTER_TABS = {
  // 진행 중인 [조선소-호선-장비] 한 줄이 프로젝트 하나
  // 진행 중인 프로젝트 한 줄 = "조선소-호선-장비" (예: HHI-8123-크레인). 앱이 앞에서 두 번째 '-'까지만 나눠 인식한다
  projects:{ tab: "프로젝트", cols: { label: "프로젝트", part: "품명", state: "상태" } },   // B열 '품명'은 검색용(없어도 됨). '상태'가 '완료'면 앱 목록에서 빠진다(Forecast.gs)
  staff:   { tab: "작업자",   cols: { name: "이름" } },                          // 직영 작업자
  vendorRows: { tab: "외주업체", cols: { vendor: "업체명", name: "작업자명" } },  // 업체명 - 작업자명 (한 줄에 한 명)
  items:   { tab: "작업항목", cols: { type: "작업구분", name: "항목명" } },
  inspItems: { tab: "검사항목", cols: { type: "검사구분", name: "부품명" } },  // 검사신청의 부품 목록 (성능검사/출하검사)
  tips:    { tab: "팁",       cols: { cat: "분류", title: "제목", body: "내용" } }   // 홈 화면 말풍선 팁 (제목이 빈 줄은 안 보임). setupTips 로 탭 생성
};

// 작업일지 시트 헤더 ('클라이언트ID'는 중복 제출 방지용, S열 고정)
// 야간작업: 야간시간(20시 이후 h), 익일종료(자정 넘겨 끝나면 '익일', 이때 종료는 다음 날 시각), 야간휴게(분, 야식·휴게로 뺀 시간)
var LOG_HEADERS = ["일지ID","제출시각","작성일","작성자","소속","외주업체",
  "조선소","호선","장비명","작업구분","작업항목","시작","종료","작업시간",
  "진행상태","세부작업","특이사항","사진링크","클라이언트ID","야간시간","익일종료","야간휴게"];
var LOG_CID_COL = 19;

/* ===== 진입점 ===== */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!checkPin_(p.pin)) return json_({ error: "unauthorized" });
  try {
    if (p.action === "master") {
      var mst = getMaster_();
      mst.projects = mst.projects.filter(function (pr) { return !pr.done; });   // 완료 프로젝트는 앱 목록에서 숨김
      return json_(mst);
    }
    if (p.action === "mylogs") return json_({ logs: getMyLogs_(p.writer) });
    if (p.action === "myinsp") return json_({ items: getMyInsp_(p.writer) });
    if (p.action === "export") return json_({ logs: readLogs_().filter(function (l) { return (!p.from || l.date >= p.from) && (!p.to || l.date <= p.to); }) });
    if (p.action === "last") return json_({ log: getLastLog_(p.yard, p.hull, p.equip) });
    return json_({ error: "unknown action" });
  } catch (err) {
    return json_({ error: String(err) });
  }
}

function doPost(e) {
  var data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ error: "bad request" }); }
  if (!checkPin_(data.pin)) return json_({ error: "unauthorized" });

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (data.action === "insp") return json_(saveInsp_(data));
    if (data.action === "itemops") { applyItemOps_(data.ops || []); return json_({ ok: true }); }
    return json_(saveLog_(data));
  } catch (err) {
    return json_({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ===== 인증 ===== */
function checkPin_(pin) {
  var real = PropertiesService.getScriptProperties().getProperty("PIN");
  return !!real && String(pin) === String(real);
}

/* ===== 마스터 ===== */
function getMaster_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var out = {};
  Object.keys(MASTER_TABS).forEach(function (key) {
    var def = MASTER_TABS[key];
    var sh = ss.getSheetByName(def.tab);
    out[key] = [];
    if (!sh || sh.getLastRow() < 2) return;
    var values = sh.getDataRange().getDisplayValues();
    var head = values[0];
    var idx = {};
    Object.keys(def.cols).forEach(function (k) { idx[k] = head.indexOf(def.cols[k]); });
    if (key === "projects" && idx.label < 0) idx.label = 0;   // 헤더 이름이 달라도 A열을 사용
    if (key === "projects" && idx.part < 0 && head.length > 1) idx.part = 1;   // 헤더 이름이 달라도 B열을 품명으로 사용
    for (var r = 1; r < values.length; r++) {
      var row = {}, empty = true;
      Object.keys(idx).forEach(function (k) {
        var v = idx[k] >= 0 ? String(values[r][idx[k]]).trim() : "";
        if (v) empty = false;
        row[k] = v;
      });
      if (!empty) out[key].push(row);
    }
  });
  // 프로젝트: "조선소-호선-장비" 문자열을 조선소/호선/장비로 분리 (장비명 안의 '-'는 그대로 유지)
  // 같은 프로젝트가 품명별로 여러 줄이면 한 프로젝트로 합치고 품명은 parts 목록에 모은다
  var seen = {};
  var projs = [];
  out.projects.forEach(function (r) {
    var m = String(r.label || "").match(/^\s*([^-]+?)\s*-\s*([^-]+?)\s*-\s*(.+?)\s*$/);
    if (!m) return;
    var k = m[1] + "|" + m[2] + "|" + m[3];
    if (!seen[k]) {
      seen[k] = { yard: m[1], yardName: m[1], hull: m[2], owner: "", name: m[3], code: "", serial: "", parts: [], done: true };
      projs.push(seen[k]);
    }
    if (r.state !== "완료") seen[k].done = false;   // 같은 프로젝트의 모든 줄이 '완료'일 때만 완료
    if (r.part && seen[k].parts.indexOf(r.part) < 0) seen[k].parts.push(r.part);
  });
  out.projects = projs;
  // 앱이 쓰는 형태로 변환: workers(직영+외주 전원), vendors(업체 목록)
  var vendorNames = [];
  out.vendorRows.forEach(function (r) { if (r.vendor && vendorNames.indexOf(r.vendor) < 0) vendorNames.push(r.vendor); });
  out.workers = out.staff.filter(function (s) { return s.name; })
    .map(function (s) { return { name: s.name, affil: "직영", vendor: "" }; })
    .concat(out.vendorRows.filter(function (r) { return r.name; })
      .map(function (r) { return { name: r.name, affil: "외주", vendor: r.vendor }; }));
  out.vendors = vendorNames.map(function (n) { return { name: n }; });
  out.tips = out.tips.filter(function (t) { return t.title; });
  out.ver = "2026-12-04-forecast1";   // 배포된 코드 버전 확인용(주소로 master를 열어 ver가 보이면 최신)
  delete out.staff;
  delete out.vendorRows;
  return out;
}

/* ===== 팁 탭 만들기 (편집기에서 한 번 ▶ 실행. 이미 있으면 건드리지 않음) ===== */
function setupTips() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(MASTER_TABS.tips.tab)) { Logger.log("'팁' 탭이 이미 있습니다."); return; }
  var sh = ss.insertSheet(MASTER_TABS.tips.tab);
  var rows = [
    ["분류", "제목", "내용"],
    ["작성 지침", "일지는 호선(프로젝트)마다 하나씩", "두 호선을 작업했다면 일지도 두 개 쓰세요.\n예) 오전 8123호 조립, 오후 8124호 도장 → 일지 2개\n한 일지에 섞어 쓰면 시수가 엉뚱한 호선에 잡혀요."],
    ["작성 지침", "메모에 다른 호선을 적지 마세요", "메모나 작업항목에 '8124호도 같이 함'처럼 다른 호선을 적어도, 기록은 처음 고른 호선으로만 남아요.\n다른 호선 작업은 그 호선을 골라 새 일지로 쓰세요."],
    ["작성 지침", "여러 호선을 오갔다면 시간을 나눠서", "같은 날 여러 호선을 오가며 일했다면 실제 한 시간대별로 나눠 각 호선 일지에 적어 주세요.\n예) 10:00~12:00 8123호, 13:00~15:00 8124호"],
    ["작업항목", "새 항목을 만들기 전에 목록부터", "비슷한 항목이 이미 있으면 그것을 고르세요.\n예) '수정 작업'이 있으면 '수정작업'을 새로 만들지 않기\n항목이 늘어나면 모두가 찾기 어려워져요."],
    ["작업항목", "항목 이름은 '무슨 일'만 짧게", "예) 브레이크 조립, 누유 점검, 와이어 리깅\n호선, 사람 이름, 수량, 결과는 항목이 아니라 메모에 적어요.\n예) '한대완료(최반장 절단/용접)' → 항목: 절단/용접, 메모: 1대 완료"],
    ["작업항목", "띄어쓰기·오타도 다른 항목이 돼요", "'용접 수정'과 '용졉 수정'은 서로 다른 항목으로 저장돼요.\n추가하기 전에 한 번 더 읽어 보고, 잘못 만들었으면 '항목 수정 · 삭제'에서 바로 고쳐 주세요."],
    ["작업항목", "작업 구분을 먼저 맞게", "작업항목은 작업 구분(기계조립, 시운전, 포장 등)별로 따로 있어요.\n구분을 맞게 고르면 원하는 항목을 금방 찾을 수 있어요."],
    ["사용 요령", "시간대는 이어서 고를 수 있어요", "10:00~12:00과 13:00~15:00처럼 붙어 있는 시간대는 함께 누르면 한 일지로 묶여요.\n점심·저녁 식사시간은 자동으로 빠져요."],
    ["사용 요령", "작업이 끝나면 바로 쓰기", "기억이 생생할 때 쓰면 시간과 내용이 정확해요.\n하루를 몰아서 쓰면 시간이 겹치거나 빠지기 쉬워요."],
    ["사용 요령", "사진은 작업 전·후로 한 장씩", "같은 위치에서 작업 전과 후를 찍어 두면 보고서와 고객 확인에 그대로 쓸 수 있어요."],
    ["작성 지침", "메모는 '무엇을, 얼마나, 결과'", "예) 붐 실린더 씰 교체 2EA, 누유 없음 확인.\n수량과 결과를 함께 적어 주세요."],
    ["작성 지침", "끝나지 않은 작업은 '진행 중'", "다음 날 이어서 할 작업은 진행 상태를 '진행 중'으로 두세요. 남은 일을 한눈에 볼 수 있어요."],
    ["사용 요령", "검사 신청은 내일부터", "검사 신청 날짜는 내일 이후로만 고를 수 있어요. 급한 검사는 담당자에게 직접 연락하세요."],
    ["안전", "작업 전 안전 확인", "고소 작업은 안전벨트, 용접 작업은 소화기 위치를 먼저 확인하세요."]
  ];
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#FFF4E0");
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 100); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 520);
  sh.getRange(2, 3, rows.length, 1).setWrap(true);
}

/* ===== 작업항목 추가/수정/삭제 (A열=작업구분, B열=항목명) ===== */
function opSheet_(scope) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var insp = scope === "insp";
  var tab = insp ? MASTER_TABS.inspItems.tab : MASTER_TABS.items.tab;
  var sh = ss.getSheetByName(tab);
  if (!sh) {
    sh = ss.insertSheet(tab);
    sh.getRange(1, 1, 1, 2).setValues([insp ? ["검사구분", "부품명"] : ["작업구분", "항목명"]]).setFontWeight("bold");
  }
  return sh;
}

function applyItemOps_(ops) {
  ops.forEach(function (o) {
    var sh = opSheet_(o.scope);   // scope "insp" 이면 '검사항목' 탭, 아니면 '작업항목' 탭
    var last = sh.getLastRow();
    var vals = last > 1 ? sh.getRange(2, 1, last - 1, 2).getDisplayValues() : [];
    var hits = [], blank = -1, same = 0;
    for (var i = 0; i < vals.length; i++) {
      if (vals[i][0] !== o.type) continue;
      same++;
      if (!vals[i][1]) blank = i + 2;
      if (vals[i][1] === o.name) hits.push(i + 2);
    }
    if (o.op === "add" && !hits.length) {
      if (blank > 0) sh.getRange(blank, 2).setValue(o.name); else sh.appendRow([o.type, o.name]);
    } else if (o.op === "del") {
      // 한 구분의 마지막 항목이면 행을 지우지 않고 항목명만 비워 작업구분이 목록에서 사라지지 않게 한다
      for (var k = hits.length - 1; k >= 0; k--) {
        if (same <= 1) sh.getRange(hits[k], 2).setValue(""); else { sh.deleteRow(hits[k]); same--; }
      }
    } else if (o.op === "rename" && hits.length) sh.getRange(hits[0], 2).setValue(o.newName);
  });
}

/* ===== 일지 저장 ===== */
function getLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_LOG);
  if (!sh) {
    sh = ss.insertSheet(SHEET_LOG);
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight("bold");
    sh.setFrozenRows(1);
  } else {
    // 예전 시트(7열이 함께작업자/외주작업자)는 해당 열을 지워 새 구조에 맞춘다
    var h7 = String(sh.getRange(1, 7).getValue());
    if (h7 === "함께작업자" || h7 === "외주작업자") sh.deleteColumn(7);
    // 야간작업 열(T~V)이 없던 시트는 머리글을 채운다
    var n = LOG_HEADERS.length - LOG_CID_COL;
    if (sh.getMaxColumns() < LOG_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), LOG_HEADERS.length - sh.getMaxColumns());
    if (!String(sh.getRange(1, LOG_CID_COL + 1).getValue())) sh.getRange(1, LOG_CID_COL + 1, 1, n).setValues([LOG_HEADERS.slice(LOG_CID_COL)]).setFontWeight("bold");
  }
  return sh;
}

function saveLog_(d) {
  var req = ["date", "writer", "affil", "yard", "hull", "equip", "type", "start", "end", "status"];
  for (var i = 0; i < req.length; i++) if (!d[req[i]]) return { error: "missing " + req[i] };

  var sh = getLogSheet_();
  var last = sh.getLastRow();
  var ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  var cids = last > 1 ? sh.getRange(2, LOG_CID_COL, last - 1, 1).getValues() : [];

  // 중복 제출 방지 (오프라인 재전송 등)
  if (d.clientId) {
    for (var c = 0; c < cids.length; c++) {
      if (cids[c][0] === d.clientId) return { ok: true, id: ids[c][0], duplicate: true };
    }
  }

  // 시간 겹침 방지: 같은 작성자의 앞뒤 하루 일지까지 분으로 펼쳐 비교 (자정 넘긴 야간작업의 익일 새벽 포함)
  var all = last > 1 ? sh.getRange(2, 1, last - 1, LOG_HEADERS.length).getDisplayValues() : [];
  var toMin = function (t) { var p = String(t).split(":"); return Number(p[0]) * 60 + Number(p[1]); };
  var dayN = function (s) { var p = String(s).split("-"); return Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])) / 86400000; };
  var iv = function (date, st, en) { var s = toMin(st), e = toMin(en); if (e < s) e += 1440; var o = dayN(date) * 1440; return [o + s, o + e]; };
  var me = iv(d.date, d.start, d.end);
  for (var k = 0; k < all.length; k++) {
    var r = all[k];
    if (r[3] !== d.writer || !/^\d\d:\d\d$/.test(r[11]) || !/^\d\d:\d\d$/.test(r[12]) || !(Math.abs(dayN(r[2]) - dayN(d.date)) <= 1)) continue;
    var o = iv(r[2], r[11], r[12]);
    if (me[0] < o[1] && o[0] < me[1]) return { error: "overlap", with: r[0] };
  }

  // 일지ID: {조선소}-{호선}-{장비명}-{YYYYMMDD}-{작성자}-{순번}
  var prefix = [d.yard, d.hull, d.equip, String(d.date).replace(/-/g, ""), d.writer].join("-");
  var count = 0;
  for (var j = 0; j < ids.length; j++) if (String(ids[j][0]).indexOf(prefix + "-") === 0) count++;
  var id = prefix + "-" + ("0" + (count + 1)).slice(-2);

  var links = savePhotos_(id, d.photos || []);
  var brk = Math.max(0, Math.min(120, Number(d.brk) || 0));
  var nextDay = toMin(d.end) < toMin(d.start);
  var nightH = Math.round(nightMins_(d.start, d.end, brk) / 60 * 100) / 100;

  var row = [id, Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss"), d.date, d.writer, d.affil,
    d.vendor || "", d.yard, d.hull, d.equip, d.type, (d.items || []).join(", "),
    d.start, d.end, d.hours, d.status, d.detail || "", d.notes || "", links.join("\n"), d.clientId || "",
    nightH || "", nextDay ? "익일" : "", brk || ""];

  var rng = sh.getRange(last + 1, 1, 1, LOG_HEADERS.length);
  rng.setNumberFormat("@");              // 날짜/숫자 자동 변환 방지
  rng.setValues([row.map(String)]);
  if (links.length > 1) setPhotoRichText_(sh.getRange(last + 1, 18), links);
  return { ok: true, id: id, photos: links };
}

/* 사진이 여러 장이면 시트가 자동으로 링크를 걸지 않으므로, 줄마다 링크를 직접 건다(보이는 글자는 주소 그대로) */
function setPhotoRichText_(cell, links) {
  var text = links.join("\n");
  var b = SpreadsheetApp.newRichTextValue().setText(text);
  var pos = 0;
  links.forEach(function (u) { b.setLinkUrl(pos, pos + u.length, u); pos += u.length + 1; });
  cell.setRichTextValue(b.build());
}

/* 이미 쌓인 여러 장 사진 행의 링크를 한 번에 걸어 준다: Apps Script 편집기에서 이 함수를 선택해 ▶ 실행 */
function fixPhotoLinks() {
  var sh = getLogSheet_();
  var last = sh.getLastRow();
  for (var r = 2; r <= last; r++) {
    var cell = sh.getRange(r, 18);
    var urls = String(cell.getValue()).split("\n").map(function (s) { return s.trim(); }).filter(function (s) { return /^https?:\/\//.test(s); });
    if (urls.length > 1) setPhotoRichText_(cell, urls);
  }
}

function savePhotos_(id, photos) {
  if (!photos.length) return [];
  var folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
  var links = [];
  photos.slice(0, 5).forEach(function (dataUrl, i) {
    var b64 = String(dataUrl).split(",")[1];
    if (!b64) return;
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), "image/jpeg", id + "_" + (i + 1) + ".jpg");
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    links.push(file.getUrl());
  });
  return links;
}

/* ===== 조회 ===== */
function rowToLog_(r) {
  var split = function (s) { return s ? String(s).split(/\s*,\s*/) : []; };
  return {
    id: r[0], date: r[2], writer: r[3], affil: r[4], vendor: r[5],
    yard: r[6], hull: String(r[7]), equip: r[8], type: r[9], items: split(r[10]),
    start: r[11], end: r[12], hours: r[13], status: r[14], detail: r[15], notes: r[16],
    photos: r[17] ? String(r[17]).split("\n").filter(Boolean) : [],
    night: r[19] || "", nextDay: r[20] === "익일", brk: Number(r[21]) || 0
  };
}

function readLogs_() {
  var sh = getLogSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, LOG_HEADERS.length).getDisplayValues().map(rowToLog_);
}

function getMyLogs_(writer) {
  if (!writer) return [];
  return readLogs_().filter(function (l) { return l.writer === writer; }).reverse().slice(0, MY_LOG_LIMIT);
}

function getLastLog_(yard, hull, equip) {
  var logs = readLogs_();
  for (var i = logs.length - 1; i >= 0; i--) {
    var l = logs[i];
    if (l.yard === yard && l.hull === String(hull) && l.equip === equip) return l;
  }
  return null;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
