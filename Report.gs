/* =====================================================================
   매일 08시 전일 작업일지 보고 메일
   - 받는 사람: 시트의 '메일수신' 탭 '일일보고' 열(Mail.gs) (한 줄에 주소 하나, 추가/삭제는 거기서)
   - 전일에 일지가 한 건도 없으면(휴일 등) 보내지 않는다. 단 지연 제출 일지가 있으면 그것만이라도 보낸다
   - 지연 제출: 지난 보고 발송 이후 제출됐는데 작성일이 보고일보다 앞선 일지(전일 보고에 빠졌던 일지)를 별도 표로 보여준다
   - 상단 요약 칸에 마우스를 올리면 관련 내용이 나온다(브라우저 기본 말풍선, title 속성)
   - 상단에 '검사신청' 탭의 검사 일정(오늘 ~ 3일 뒤)을 함께 보여준다
   - 처음 한 번 setupDailyReport 를 실행해 매일 08시 트리거를 만든다
   - 이 파일은 Code.gs 와 같은 프로젝트에 '새 파일'로 추가한다(웹앱 재배포 불필요)
   ===================================================================== */
var REPORT_SENDER = "작업일지";
var REPORT_SITE = "김해공장";
var REPORT_TZ = "Asia/Seoul";

/* ---------- 설치 / 실행 진입점 ---------- */
// 1) Apps Script 편집기에서 이 함수를 선택해 ▶ 한 번만 실행: 메일수신 탭 확인 + 매일 08시 트리거
function setupDailyReport() {
  getReportSheet_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "sendDailyReport") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("sendDailyReport").timeBased().everyDays(1).atHour(8).nearMinute(0).inTimezone(REPORT_TZ).create();
}

// 2) 트리거가 매일 호출: 어제 일지를 보고서로 만들어 보낸다 (일지도 지연 제출도 없으면 보내지 않음)
//    지연 제출 범위 = 지난번 이 함수가 돈 시각 ~ 지금 (처음엔 어제 08:00부터)
var REPORT_LAST_RUN = "REPORT_LAST_RUN";
function sendDailyReport() {
  var now = new Date();
  var y = Utilities.formatDate(new Date(now.getTime() - 86400000), REPORT_TZ, "yyyy-MM-dd");
  var props = PropertiesService.getScriptProperties();
  var since = props.getProperty(REPORT_LAST_RUN) || (y + " 08:00:00");
  var until = Utilities.formatDate(now, REPORT_TZ, "yyyy-MM-dd HH:mm:ss");
  var res = sendReportForDate_(y, getRecipients_(), since, until);
  props.setProperty(REPORT_LAST_RUN, until);
  return res;
}

// 3) 시험 발송: 일지가 있는 가장 최근 날짜의 보고서를 '일일보고' 열 첫 번째 주소로만 보낸다
function testReport() {
  var logs = readLogs_(), last = "";
  logs.forEach(function (l) { if (l.date > last) last = l.date; });
  if (!last) { Logger.log("일지가 없습니다."); return; }
  var to = getRecipients_().slice(0, 1);
  Logger.log(sendReportForDate_(last, to, last + " 08:00:00", rpShift_(last, 1) + " 08:00:00") + " (" + last + " → " + to.join(",") + ")");
}

/* ---------- 받는 사람 ---------- */
// 받는 사람은 '메일수신' 탭 '일일보고' 열 (Mail.gs)
function getReportSheet_() { return mailSheet_(); }

function getRecipients_() { return mailRecipients_("report"); }

/* ---------- 발송 ---------- */
var REPORT_MAX_BYTES = 180000;   // MailApp 본문 한도 200KB보다 여유 있게
function rpBytes_(s) { return Utilities.newBlob(s).getBytes().length; }
// since~until(yyyy-MM-dd HH:mm:ss) 사이에 제출된, 작성일이 d 보다 앞선 일지 = 지연 제출
function sendReportForDate_(d, to, since, until) {
  var all = readLogs_();
  var day = all.filter(function (l) { return l.date === d; });
  var late = lateLogs_(all, d, since, until);
  if (!day.length && !late.length) return "skip: 일지 없음";
  if (!to.length) return "skip: 받는 사람 없음";
  var rep = buildReport_(d, day, all, late);
  // MailApp 본문 한도(200KB)를 넘으면 표를 줄여 다시 만든다 (넘은 채로 보내면 예외가 나고 메일이 안 나감)
  for (var lv = 1; lv <= 2 && rpBytes_(rep.html) > REPORT_MAX_BYTES; lv++) rep = buildReport_(d, day, all, late, lv);
  MailApp.sendEmail({ to: to.join(","), subject: rep.subject, htmlBody: rep.html, body: rep.subject, name: REPORT_SENDER, inlineImages: rep.images || {} });
  return "sent " + day.length + "건" + (late.length ? " + 지연 제출 " + late.length + "건" : "");
}

/* ---------- 지연 제출 ---------- */
// 제출시각 표시값을 "yyyy-MM-dd HH:mm:ss" 로 맞춘다 (시트가 날짜로 바꿔 '2026. 12. 14 오후 3:05:00' 처럼 보여도 처리)
function subTs_(s) {
  var m = String(s || "").match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})\D*?(오전|오후|AM|PM)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?/i);
  if (!m) return "";
  var hr = Number(m[5]), ap = (m[4] || "").toUpperCase();
  if ((ap === "오후" || ap === "PM") && hr < 12) hr += 12;
  if ((ap === "오전" || ap === "AM") && hr === 12) hr = 0;
  var z = function (n) { return ("0" + n).slice(-2); };
  return m[1] + "-" + z(m[2]) + "-" + z(m[3]) + " " + z(hr) + ":" + m[6] + ":" + (m[7] || "00");
}
function lateLogs_(all, d, since, until) {
  if (!since || !until) return [];
  return all.filter(function (l) {
    var t = subTs_(l.submitted);
    return l.date && l.date < d && t > since && t <= until;
  }).sort(function (a, b) { return String(a.date).localeCompare(String(b.date)) || subTs_(a.submitted).localeCompare(subTs_(b.submitted)); });
}
// 작성일과 제출일 사이 날수
function lateDays_(l) {
  var a = String(l.date).split("-"), b = subTs_(l.submitted).slice(0, 10).split("-");
  return Math.round((Date.UTC(+b[0], +b[1] - 1, +b[2]) - Date.UTC(+a[0], +a[1] - 1, +a[2])) / 86400000);
}
function lateChip_(t) { return '<span style="display:inline-block;font-size:11.5px;padding:1px 8px;border-radius:9px;white-space:nowrap;background:#ffedd5;color:#9a3412;font-weight:bold">' + t + '</span>'; }

/* ---------- 요약 칸 말풍선 (마우스를 올리면 나오는 내용) ---------- */
var TIP_MAX = 10;   // 말풍선에 보여줄 최대 줄 수
function tip_(title, lines) {
  var L = lines.slice(0, TIP_MAX);
  if (lines.length > TIP_MAX) L.push("… 외 " + (lines.length - TIP_MAX) + "개");
  return [title].concat(L.length ? L : ["(없음)"]).join("\n");
}
// 키별로 묶어 {k, n, m, w} 목록을 시수(또는 건수) 많은 순으로
function groupBy_(rows, keyFn) {
  var o = {}, ks = [];
  rows.forEach(function (l) {
    var k = keyFn(l);
    if (!o[k]) { o[k] = { k: k, n: 0, m: 0, w: {}, rows: [] }; ks.push(k); }
    o[k].n++; o[k].m += mins_(l); o[k].w[l.writer] = 1; o[k].rows.push(l);
  });
  return ks.map(function (k) { return o[k]; }).sort(function (a, b) { return b.m - a.m || b.n - a.n || a.k.localeCompare(b.k); });
}
function projState_(rows) {
  var anyHold = rows.some(function (l) { return /^보류/.test(l.status); });
  var allDone = rows.every(function (l) { return /^완료/.test(l.status); });
  return anyHold ? "보류 포함" : (allDone ? "완료" : "진행중");
}

/* ---------- 계산 도우미 ---------- */
// 시작~종료 시간에서 식사시간(점심 12:00~13:00, 저녁 17:30~18:00)과 겹치는 만큼을 뺀 분 (앱의 시수 계산과 같은 규칙)
var REPORT_BREAKS = [[720, 780], [1050, 1080]];
var NIGHT_FROM = 1200;   // 20:00 이후는 야간작업
// 종료가 시작보다 이르면 다음 날(익일) 종료로 본다
function spanMins_(start, end) {
  var a = String(start).split(":"), b = String(end).split(":");
  var s = Number(a[0]) * 60 + Number(a[1]), e = Number(b[0]) * 60 + Number(b[1]);
  if (e < s) e += 1440;
  return [s, e];
}
function netMins_(start, end) {
  var x = spanMins_(start, end), s = x[0], e = x[1];
  if (!(e > s)) return 0;
  var m = e - s;
  REPORT_BREAKS.forEach(function (x) { m -= Math.max(0, Math.min(e, x[1]) - Math.max(s, x[0])); });
  return m > 0 ? m : 0;
}
// 그중 야간(20시 이후) 분
function nightMins_(start, end) {
  var x = spanMins_(start, end), s = x[0], e = x[1];
  if (!(e > s)) return 0;
  return Math.max(0, e - Math.max(s, NIGHT_FROM));
}
function mins_(l) { return netMins_(l.start, l.end); }
function nmins_(l) { return nightMins_(l.start, l.end); }
function endTxt_(l) { return (l.nextDay || (l.start && l.end && spanMins_(l.start, l.end)[1] >= 1440) ? "익일 " : "") + l.end; }
function timeTxt_(l) { return esc_(l.start) + "~" + esc_(endTxt_(l)) + (nmins_(l) > 0 ? " 🌙" : ""); }

// 이미 쌓인 일지의 '작업시간' 열(N열)을 식사시간 제외 규칙으로 다시 계산한다: 편집기에서 ▶ 한 번 실행
function recalcHours() {
  var sh = getLogSheet_(), last = sh.getLastRow();
  if (last < 2) return;
  var vals = sh.getRange(2, 11, last - 1, 3).getDisplayValues();   // K 작업항목, L 시작, M 종료
  var out = vals.map(function (r) { return [String(Math.round(netMins_(r[1], r[2]) / 60 * 100) / 100)]; });
  sh.getRange(2, 14, last - 1, 1).setValues(out);
  Logger.log(out.length + "행 다시 계산");
}
function mh_(m) { return (Math.round(m / 60 * 10) / 10) + "h"; }
function hh_(m) { return (Math.round(m / 60 * 10) / 10) + "h"; }
function esc_(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }
function isExt_(l) { return l.affil === "외주" || !!l.vendor; }
function who_(l) { return esc_(l.writer) + ' <span style="color:#6b7280;font-size:12px">(' + esc_(isExt_(l) ? (l.vendor || "외주") : "직영") + ')</span>'; }
function chip_(status) {
  var s = String(status || "-");
  var c = /^보류/.test(s) ? ["#fef3c7", "#92400e"] : /^완료/.test(s) ? ["#dcfce7", "#166534"] : ["#dbeafe", "#1e40af"];
  return '<span style="display:inline-block;font-size:11.5px;padding:1px 8px;border-radius:9px;white-space:nowrap;background:' + c[0] + ';color:' + c[1] + '">' + esc_(s) + '</span>';
}
function projKey_(l) { return l.yard + "-" + l.hull + "-" + l.equip; }
function uniq_(arr) { var o = []; arr.forEach(function (x) { if (x && o.indexOf(x) < 0) o.push(x); }); return o; }

/* ---------- 예측 대비 실적 막대 (HTML 표, 이미지 없음: Gmail·Outlook에서 깨지지 않음) ---------- */
var BAR_W = 260;   // 막대 전체 폭(px)
var BAR_ACT = "#1e40af", BAR_PRED = "#bfdbfe", BAR_OVER = "#dc2626", BAR_EMPTY = "#f3f4f6";
// act·pred 는 시간(h). scale 은 같은 프로젝트 안에서 가장 긴 값(막대 길이 기준)
var BAR_NIGHT = "#5856D6";   // 실적 중 야간작업 부분
function bar_(act, pred, scale, night) {
  var px = function (v) { return scale > 0 ? Math.round(v / scale * BAR_W) : 0; };
  var hasP = pred != null;   // 예측 0h 인데 실적이 있으면 전부 초과(적색)
  var dark = hasP ? Math.min(act, pred) : act, light = hasP ? Math.max(0, pred - act) : 0, over = hasP ? Math.max(0, act - pred) : 0;
  var nt = Math.min(night || 0, dark);   // 야간 실적은 실적(진한색) 막대의 끝부분을 보라색으로
  var seg = [[px(dark - nt), BAR_ACT], [px(nt), BAR_NIGHT], [px(light), BAR_PRED], [px(over), BAR_OVER]].filter(function (x) { return x[0] >= 1; });
  var used = seg.reduce(function (t, x) { return t + x[0]; }, 0);
  if (used < BAR_W) seg.push([BAR_W - used, BAR_EMPTY]);
  return '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;width:' + BAR_W + 'px"><tr>' +
    seg.map(function (x) { return '<td width="' + x[0] + '" height="12" bgcolor="' + x[1] + '" style="font-size:1px;line-height:12px;padding:0">&nbsp;</td>'; }).join("") +
    '</tr></table>';
}
function barLegend_(night) {
  var dot = function (c, t) { return '<span style="display:inline-block;width:10px;height:10px;background:' + c + ';margin:0 4px 0 10px;vertical-align:-1px"></span>' + t; };
  return dot(BAR_ACT, "실적") + (night ? dot(BAR_NIGHT, "실적 중 야간") : "") + dot(BAR_PRED, "예측(남은 시수)") + dot(BAR_OVER, "예측 초과");
}
function h1_(v) { return Math.round(v * 10) / 10; }

/* ---------- 완료 처리 후보 ---------- */
var REPORT_DONE_IDLE_DAYS = 30;   // 마지막 일지 뒤 이만큼 일지가 없고
var REPORT_DONE_LAST = /^(포장|물류)$/;   // 마지막 작업구분이 포장·물류이거나
var REPORT_DONE_ITEMS = /상차|출고|출하/;   // 마지막 작업항목에 상차·출고·출하가 있으면 후보
function doneCandidates_(all, d) {
  var state = {};
  try { prReadProjects_().forEach(function (p) { state[p.label] = p.state; }); } catch (e) { return []; }   // Predict.gs 가 없으면 생략
  var last = {}, sum = {};
  all.forEach(function (l) {
    if (!l.date || l.date > d) return;
    var k = projKey_(l);
    sum[k] = (sum[k] || 0) + mins_(l);
    if (!last[k] || l.date > last[k].date || (l.date === last[k].date && String(l.end) > String(last[k].end))) last[k] = l;
  });
  var cut = rpShift_(d, -REPORT_DONE_IDLE_DAYS);
  return Object.keys(last).filter(function (k) {
    var l = last[k];
    return state[k] && state[k] !== "완료" && l.date <= cut && (REPORT_DONE_LAST.test(l.type) || REPORT_DONE_ITEMS.test((l.items || []).join(",") + l.detail));
  }).sort().map(function (k) { return { key: k, l: last[k], m: sum[k] }; });
}

/* ---------- HTML 조각 ---------- */
var TD = "padding:6px 9px;font-size:13px;white-space:nowrap;border-bottom:1px solid #eef0f3;color:#1f2937";   // td 기본값(왼쪽·가운데 정렬)은 생략: 메일 크기 절약
var TH = "padding:6px 9px;font-size:12.5px;background:#f3f4f6;color:#374151;font-weight:normal;text-align:left;white-space:nowrap;border-bottom:1px solid #d1d5db";
var TD_GAP = '<td style="border-bottom:1px solid #eef0f3"></td>';   // 표 오른쪽 빈 칸(밑줄만)
function td_(c, ex) { return '<td style="' + TD + (ex || "") + '">' + c + '</td>'; }
function th_(c, ex) { return '<th style="' + TH + (ex || "") + '">' + c + '</th>'; }
function sec_(t) { return '<div style="font-size:15px;font-weight:bold;border-bottom:2px solid #1f2937;padding-bottom:4px;margin:24px 0 8px">' + t + '</div>'; }
function kp_(label, val, bg, fg, tip) {
  if (tip) label += ' <span style="font-size:10px;opacity:.6">ⓘ</span>';
  var t = tip ? ' title="' + esc_(tip).replace(/\n/g, "&#10;") + '"' : "";
  return '<td' + t + ' style="cursor:default;background:' + (bg || "#f3f4f6") + ';text-align:center;padding:9px 4px;border-radius:8px;width:11%"><div style="font-size:11.5px;color:' + (fg || "#6b7280") + '">' + label + '</div><div style="font-size:20px;font-weight:bold;color:' + (fg || "#1f2937") + '">' + val + '</div></td><td style="width:8px"></td>';
}

/* ---------- 검사 일정 ---------- */
var REPORT_INSP_DAYS = 3;   // 오늘부터 며칠 뒤까지 보여줄지 (금요일 메일에 월요일 검사까지 보이도록 3일)
function rpShift_(d, n) {
  var p = d.split("-"), x = new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + n));
  return x.getUTCFullYear() + "-" + ("0" + (x.getUTCMonth() + 1)).slice(-2) + "-" + ("0" + x.getUTCDate()).slice(-2);
}
function rpDow_(d) { var p = d.split("-"); return "일월화수목금토".charAt(new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]))).getUTCDay()); }

// 시트를 읽어 검사 일정 HTML을 만든다. 실패하거나 일정이 없으면 빈 문자열(보고서는 그대로 나간다)
function inspSchedule_() {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("검사신청");
    if (!sh || sh.getLastRow() < 2) return "";
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getDisplayValues();
    return inspScheduleHtml_(rows, Utilities.formatDate(new Date(), REPORT_TZ, "yyyy-MM-dd"));
  } catch (e) { Logger.log("검사 일정 실패: " + e); return ""; }
}

// rows: '검사신청' 탭의 값 (0 관리번호, 3 작성자, 4 검사구분, 5 조선소, 6 호선, 7 장비명, 8 품명, 9 검사요구일시, 10 부품내역)
function inspScheduleHtml_(rows, today) {
  var last = rpShift_(today, REPORT_INSP_DAYS);
  var list = rows.filter(function (r) {
    var d = String(r[9]).slice(0, 10);
    return r[0] && d >= today && d <= last;
  }).sort(function (a, b) { return String(a[9]).localeCompare(String(b[9])); });
  if (!list.length) return "";
  var h = sec_("검사 일정 <span style=\"font-size:12px;font-weight:normal;color:#6b7280\">오늘 ~ " + REPORT_INSP_DAYS + "일 뒤 · " + list.length + "건</span>") +
    '<table style="width:100%;border-collapse:collapse"><tr>' + th_("일시", ";width:150px") + th_("구분", ";width:90px") + th_("관리번호", ";width:130px") +
    th_("프로젝트", ";width:200px") + th_("품명", ";width:200px") + th_("검사 부품") + th_("신청자", ";width:90px") + '</tr>';
  list.forEach(function (r) {
    var d = String(r[9]).slice(0, 10), tm = String(r[9]).slice(11);
    var day = d === today ? "오늘" : d === rpShift_(today, 1) ? "내일" : Number(d.slice(5, 7)) + "/" + Number(d.slice(8));
    var hot = d === today || d === rpShift_(today, 1);
    var perf = /성능/.test(r[4]);
    var chip = '<span style="display:inline-block;font-size:11.5px;padding:1px 8px;border-radius:9px;white-space:nowrap;background:' +
      (perf ? "#ede9fe;color:#5b21b6" : "#ffedd5;color:#9a3412") + '">' + esc_(r[4]) + '</span>';
    h += '<tr' + (hot ? ' style="background:#fffbeb"' : '') + '>' +
      td_((hot ? "<b>" : "") + day + "(" + rpDow_(d) + ") " + esc_(tm) + (hot ? "</b>" : "")) + td_(chip) + td_(esc_(r[0])) +
      td_("<b>" + esc_(r[5] + "-" + r[6] + "-" + r[7]) + "</b>") + td_(esc_(r[8] || "-"), ";white-space:normal;color:#6b7280") +
      td_(esc_(r[10]), ";white-space:normal") + td_(esc_(r[3])) + '</tr>';
  });
  return h + '</table>';
}

/* ---------- 보고서 본문 ---------- */
// compact: 메일 본문 크기 한도를 넘을 때 1 = 작업구분별 표는 합계만, 2 = 예측 대비 실적 표 생략
function buildReport_(d, day, all, late, compact) {
  late = late || [];
  var p = d.split("-");
  var dow = ["일", "월", "화", "수", "목", "금", "토"][new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])).getDay()];
  var dlabel = d + "(" + dow + ")";

  // 품명(검색용 정보) 가져오기: 실패해도 보고서는 보낸다
  var parts = {};
  try { getMaster_().projects.forEach(function (pr) { parts[pr.yard + "-" + pr.hull + "-" + pr.name] = pr.parts || []; }); } catch (e) {}

  // 요약
  var totMin = 0, totNight = 0, st = { ok: 0, pg: 0, hd: 0 };
  day.forEach(function (l) {
    totMin += mins_(l); totNight += nmins_(l);
    if (/^보류/.test(l.status)) st.hd++; else if (/^완료/.test(l.status)) st.ok++; else st.pg++;
  });
  var writers = uniq_(day.map(function (l) { return l.writer; }));
  var nExt = uniq_(day.filter(isExt_).map(function (l) { return l.writer; })).length;
  var nOwn = writers.length - nExt;
  var projKeys = uniq_(day.map(projKey_)).sort();

  var lateMin = 0; late.forEach(function (l) { lateMin += mins_(l); });
  var subject = "[생산부서 전일 작업보고] " + dlabel + " · 일지 " + day.length + "건 / 작업자 " + writers.length + "명 / " + hh_(totMin) + (st.hd ? " · 보류 " + st.hd + "건" : "") + (late.length ? " · 지연제출 " + late.length + "건" : "");

  var h = '<div style="max-width:1500px;font-family:-apple-system,\'Malgun Gothic\',sans-serif;color:#1f2937;border:1px solid #e5e7eb;border-radius:10px;padding:22px 24px">';
  h += '<table style="width:100%;border-collapse:collapse"><tr><td style="font-size:20px;font-weight:bold">' + dlabel + ' 작업일지 보고</td><td style="text-align:right;font-size:12.5px;color:#6b7280">' + REPORT_SITE + ' · 자동 발송 · 작성일 ' + d + ' 전체' + (late.length ? ' <span style="color:#9a3412">+ 지연 제출 ' + late.length + '건</span>' : '') + '</td></tr></table>';

  // 요약 칸 말풍선 내용
  var affil_ = function (l) { return isExt_(l) ? (l.vendor || "외주") : "직영"; };
  var gW = groupBy_(day, function (l) { return l.writer; });
  var gP = groupBy_(day, projKey_);
  var gT = groupBy_(day, function (l) { return l.type || "-"; });
  var gV = groupBy_(day.filter(isExt_), function (l) { return l.vendor || "외주"; });
  var own = day.filter(function (l) { return !isExt_(l); });
  var ownMin = 0; own.forEach(function (l) { ownMin += mins_(l); });
  var byStat = function (re) { return day.filter(function (l) { return re.test(l.status); }); };
  var pgRows = day.filter(function (l) { return !/^보류|^완료/.test(l.status); });
  var tips = {
    log: tip_("프로젝트별 일지 건수", gP.slice().sort(function (a, b) { return b.n - a.n || a.k.localeCompare(b.k); }).map(function (g) { return g.k + " · " + g.n + "건"; })),
    who: tip_("작업자 " + writers.length + "명 (시수 많은 순)", gW.map(function (g) { return g.k + " (" + affil_(g.rows[0]) + ") · " + hh_(g.m); })),
    own: tip_("직영 " + nOwn + "명 · " + hh_(ownMin), groupBy_(own, function (l) { return l.writer; }).map(function (g) { return g.k + " · " + hh_(g.m); })),
    ext: tip_("외주 " + nExt + "명 · " + hh_(totMin - ownMin), gV.map(function (g) { return g.k + " " + Object.keys(g.w).length + "명 · " + hh_(g.m) + " (" + Object.keys(g.w).join(", ") + ")"; })),
    time: tip_("작업구분별 시간", gT.map(function (g) { return g.k + " · " + hh_(g.m); }).concat(["합계 " + hh_(totMin) + (totNight ? " (주간 " + hh_(totMin - totNight) + " · 야간 " + hh_(totNight) + ")" : "")])),
    proj: tip_("프로젝트 " + projKeys.length + "개 (시수 많은 순)", gP.map(function (g) { return g.k + " · " + hh_(g.m) + " · " + projState_(g.rows); })),
    ok: tip_("완료 " + st.ok + "건", byStat(/^완료/).map(function (l) { return projKey_(l) + " · " + l.type + " · " + l.writer; })),
    pg: tip_("진행중 " + st.pg + "건 (프로젝트별)", groupBy_(pgRows, projKey_).sort(function (a, b) { return b.n - a.n || a.k.localeCompare(b.k); }).map(function (g) { return g.k + " · " + g.n + "건"; })),
    hd: tip_("보류 " + st.hd + "건", byStat(/^보류/).map(function (l) { return projKey_(l) + " · " + l.type + " · " + l.writer + (l.detail ? "\n   메모: " + l.detail : ""); })),
    late: tip_("지연 제출 " + late.length + "건 · " + hh_(lateMin), late.map(function (l) { return Number(l.date.slice(5, 7)) + "/" + Number(l.date.slice(8)) + "(" + rpDow_(l.date) + ") · " + projKey_(l) + " · " + l.writer + " · " + lateDays_(l) + "일 늦음"; }).concat(["자세한 내용은 아래 '지연 제출 일지' 표"]))
  };

  h += '<table style="width:100%;border-collapse:collapse;table-layout:fixed;margin-top:14px"><tr>' +
    kp_("일지", day.length + "건", null, null, tips.log) + kp_("작업자", writers.length + "명", null, null, tips.who) + kp_("직영", nOwn + "명", null, null, tips.own) + kp_("외주", nExt + "명", null, null, tips.ext) +
    kp_("총 작업시간", hh_(totMin) + (totNight ? '<div style="font-size:11.5px;font-weight:normal;color:#5856D6">🌙 야간 ' + hh_(totNight) + '</div>' : ""), null, null, tips.time) + kp_("프로젝트", projKeys.length + "개", null, null, tips.proj) +
    kp_("완료", st.ok, "#dcfce7", "#166534", tips.ok) + kp_("진행중", st.pg, "#dbeafe", "#1e40af", tips.pg) + kp_("보류", st.hd, "#fef3c7", "#92400e", tips.hd) +
    (late.length ? kp_("지연 제출", late.length + "건", "#ffedd5", "#9a3412", tips.late) : "") + '</tr></table>';

  // 검사 일정 (메일 받는 날부터 3일 뒤까지, '검사신청' 탭)
  h += inspSchedule_();

  // 지연 제출 일지 (지난 보고 이후 제출됐지만 작성일이 이전이라 전일 보고에 빠진 일지)
  if (late.length) {
    h += '<div style="border:2px solid #fb923c;border-radius:8px;padding:2px 14px 12px;margin-top:20px;background:#fffaf5">';
    h += sec_('지연 제출 일지 <span style="font-size:12px;font-weight:normal;color:#6b7280">지난 보고 이후 제출됐지만 작성일이 이전이라 전일 보고에 빠진 일지 · ' + late.length + '건 · ' + hh_(lateMin) + '</span>') +
      '<table style="width:100%;border-collapse:collapse"><tr>' + th_("작성일", ";width:105px") + th_("제출시각", ";width:110px") + th_("지연", ";width:70px") + th_("프로젝트", ";width:150px") +
      th_("작업자", ";width:150px") + th_("시간", ";width:105px") + th_("시수", ";text-align:right;width:50px") + th_("작업구분", ";width:80px") + th_("작업항목", ";width:20%") + th_("메모", ";width:24%") + th_("상태", ";width:80px") + '</tr>';
    late.forEach(function (l) {
      var ts = subTs_(l.submitted);
      h += '<tr>' + td_("<b>" + esc_(l.date) + "(" + rpDow_(l.date) + ")</b>") + td_(esc_(ts.slice(5, 16)), ";color:#6b7280") + td_(lateChip_(lateDays_(l) + "일 늦음")) +
        td_("<b>" + esc_(projKey_(l)) + "</b>") + td_(who_(l)) + td_(timeTxt_(l)) + td_(hh_(mins_(l)), ";text-align:right") + td_(esc_(l.type)) +
        td_(esc_((l.items || []).join(", ")), ";white-space:normal") + td_(esc_(l.detail || "-"), ";white-space:normal;color:#374151") + td_(chip_(l.status)) + '</tr>';
    });
    h += '</table><div style="font-size:12px;color:#6b7280;margin-top:6px">이 일지들은 시트에 작성일 기준으로 저장되어 있습니다. 시수 누적·예측 대비 실적에는 이미 반영되어 있고, 위 일지·작업자·작업시간 요약 숫자에는 포함하지 않았습니다.</div></div>';
  }

  // 확인 필요 사항 (보류)
  var holds = day.filter(function (l) { return /^보류/.test(l.status); });
  if (holds.length) {
    h += sec_("확인 필요 사항") + '<table style="width:100%;border-collapse:collapse">';
    holds.forEach(function (l) {
      h += '<tr>' + td_(chip_(l.status), ";width:110px") + td_("<b>" + esc_(projKey_(l)) + "</b>", ";width:210px") +
        td_(esc_(l.type) + " · " + who_(l), ";width:240px") + td_(esc_(l.detail || "-"), ";white-space:normal;color:#6b7280;font-size:12.5px") + '</tr>';
    });
    h += '</table>';
  }

  // 프로젝트별 작업 상세
  h += sec_("프로젝트별 작업 상세");
  if (compact) h += '<div style="font-size:12.5px;color:#9a3412;background:#fff7ed;border-radius:6px;padding:6px 10px;margin-bottom:10px">오늘은 프로젝트가 많아 메일 크기 한도(200KB)를 넘지 않도록 ' +
    (compact > 1 ? "작업구분별 예측 대비 실적 표를 뺐습니다." : "작업구분별 예측 대비 실적은 합계만 보여 줍니다.") + ' 자세한 내용은 시트에서 확인하세요.</div>';
  var fmap = {}, typeOrder = [];
  try { fmap = getForecastMap_(); typeOrder = prTypeOrder_(); } catch (e) {}   // Predict.gs 가 없으면 예측 없이 실적만
  if (!day.length) h += '<div style="color:#6b7280;font-size:13px;padding:6px 0">작성일 ' + d + ' 일지가 없습니다. 위 지연 제출 일지만 보고합니다.</div>';
  projKeys.forEach(function (k) {
    var rows = day.filter(function (l) { return projKey_(l) === k; });
    var lk = late.filter(function (l) { return projKey_(l) === k; }), lkMin = 0;
    lk.forEach(function (l) { lkMin += mins_(l); });
    var lkTag = lk.length ? ' &nbsp;' + lateChip_("지연 제출 " + lk.length + "건 포함 (" + uniq_(lk.map(function (l) { return Number(l.date.slice(5, 7)) + "/" + Number(l.date.slice(8)); })).join(", ") + " · " + hh_(lkMin) + ")") : "";
    rows.sort(function (a, b) {
      return (isExt_(a) - isExt_(b)) || String(a.vendor).localeCompare(String(b.vendor)) || String(a.writer).localeCompare(String(b.writer)) || String(a.start).localeCompare(String(b.start));
    });
    var rMin = 0, anyHold = false, allDone = true;
    var rNight = 0;
    rows.forEach(function (l) { rMin += mins_(l); rNight += nmins_(l); if (/^보류/.test(l.status)) anyHold = true; if (!/^완료/.test(l.status)) allDone = false; });
    var pst = anyHold ? "보류 포함" : (allDone ? "완료" : "진행중");
    var pcolor = anyHold ? "보류" : (allDone ? "완료" : "진행중");
    var pn = (parts[k] || []).slice(0, 3).join(", ");

    h += '<div style="border:1px solid #d1d5db;border-radius:6px;margin-bottom:14px;overflow:hidden">';
    h += '<table style="width:100%;border-collapse:collapse;background:#f9fafb"><tr><td style="padding:8px 12px;white-space:nowrap"><b style="font-size:14px">' + esc_(k) + '</b> &nbsp;<span style="color:#6b7280;font-size:12px">' + esc_(pn) + '</span>' + lkTag + '</td>' +
      '<td style="padding:8px 12px;text-align:right;white-space:nowrap;color:#6b7280;font-size:12px">전일 작업자 ' + uniq_(rows.map(function (l) { return l.writer; })).length + '명 · 일지 ' + rows.length + '건 · <b style="color:#1f2937">' + hh_(rMin) + '</b>' + (rNight ? ' <span style="color:#5856D6">(🌙 야간 ' + hh_(rNight) + ')</span>' : '') + ' &nbsp;' + chip_(pcolor).replace(esc_(pcolor), pst) + '</td></tr></table>';

    // 전일 상세 (카드 위쪽)
    h += '<table style="width:100%;border-collapse:collapse"><tr>' + th_("작업자", ";width:150px") + th_("시간", ";width:120px") + th_("시수", ";text-align:right;width:54px") +
      th_("작업구분", ";width:90px") + th_("작업항목", ";width:27%") + th_("메모", ";width:38%") + th_("상태", ";width:120px") + '</tr>';
    rows.forEach(function (l) {
      h += '<tr>' + td_(who_(l)) + td_(timeTxt_(l)) + td_(hh_(mins_(l)), ";text-align:right") + td_(esc_(l.type)) +
        td_(esc_((l.items || []).join(", ")), ";white-space:normal") + td_(esc_(l.detail || "-"), ";white-space:normal;color:#374151") + td_(chip_(l.status)) + '</tr>';
    });
    h += '</table>';

    // 작업구분별 예측 대비 실적 (착수일부터 보고일까지 누적) - 카드 아래쪽, 표 + 막대
    var cum = {}, first = "9999";
    all.forEach(function (l) {
      if (projKey_(l) !== k || l.date > d) return;
      var t = l.type || "미분류";
      if (!cum[t]) cum[t] = { m: 0, n: 0, day: 0, dates: {}, who: {} };
      var m = mins_(l);
      cum[t].m += m; cum[t].n += nmins_(l);
      cum[t].dates[l.date] = 1; cum[t].who[l.writer] = 1;
      if (l.date === d) cum[t].day += m;
      if (l.date < first) first = l.date;
    });
    var fc = fmap[k] || {};
    var order = typeOrder.filter(function (t) { return cum[t] || (fc[t] && fc[t].pred > 0); });
    Object.keys(cum).concat(Object.keys(fc)).forEach(function (t) { if (order.indexOf(t) < 0 && (cum[t] || fc[t].pred > 0)) order.push(t); });
    var rowsT = order.map(function (t) {
      var c = cum[t] || { m: 0, n: 0, day: 0, dates: {}, who: {} };
      return { t: t, c: c, act: c.m / 60, night: c.n / 60, pred: fc[t] && fc[t].pred != null ? fc[t].pred : null };
    });
    var scale = 0, totA = 0, totP = 0, anyP = false, dayTot = 0, allWho = {}, totN = 0;
    rowsT.forEach(function (r) {
      scale = Math.max(scale, r.act, r.pred || 0); totA += r.act; dayTot += r.c.day; totN += r.night;
      if (r.pred != null) { totP += r.pred; anyP = true; }
      Object.keys(r.c.who).forEach(function (w) { allWho[w] = 1; });
    });
    var basis = ""; Object.keys(fc).some(function (t) { if (fc[t].basis && fc[t].n) { basis = fc[t].basis; return true; } return false; });

    if (compact > 1) { h += '</div>'; return; }
    h += '<div style="padding:8px 12px;border-top:1px solid #d1d5db;background:#fcfcfd">' +
      '<table style="width:100%;border-collapse:collapse"><tr><td style="font-size:12px;color:#6b7280;padding:0 0 4px">작업구분별 예측 대비 실적 · ' + d + ' 기준 (최초 일지 ' + first + ' ~)</td>' +
      '<td style="font-size:11.5px;color:#6b7280;text-align:right;padding:0 0 4px;white-space:nowrap">' + barLegend_(totN > 0) + '</td></tr></table>' +
      '<table style="width:100%;border-collapse:collapse"><tr>' + th_("작업구분", ";width:120px") + th_("예측 대비 실적", ";width:" + (BAR_W + 18) + "px") +
      th_("실적 / 예측", ";text-align:right;width:130px") + th_("진척", ";text-align:right;width:60px") + th_("전일 MH", ";text-align:right;width:80px") +
      th_("작업일수", ";text-align:right;width:70px") + th_("참여인원", ";text-align:right;width:70px") + th_("") + '</tr>';
    if (!compact) rowsT.forEach(function (r) {
      var pct = r.pred ? Math.round(r.act / r.pred * 100) : null;
      h += '<tr>' + td_(esc_(r.t)) + td_(bar_(r.act, r.pred, scale, r.night)) +
        td_("<b>" + h1_(r.act) + "</b>" + (r.pred != null ? ' <span style="color:#6b7280">/ ' + h1_(r.pred) + 'h</span>' : ' <span style="color:#9ca3af">/ 예측 없음</span>'), ";text-align:right") +
        td_(pct == null ? "-" : pct + "%", ";text-align:right" + (pct > 100 ? ";color:#dc2626;font-weight:bold" : "")) +
        td_(r.c.day ? "+" + mh_(r.c.day) : "-", ";text-align:right;color:#1e40af") +
        td_(Object.keys(r.c.dates).length ? Object.keys(r.c.dates).length + "일" : "-", ";text-align:right") +
        td_(Object.keys(r.c.who).length ? Object.keys(r.c.who).length + "명" : "-", ";text-align:right") + TD_GAP + '</tr>';
    });
    var tpct = anyP && totP ? Math.round(totA / totP * 100) : null;
    h += '<tr>' + td_("<b>합계</b>", ";border-bottom:0") + td_(anyP ? bar_(totA, totP, Math.max(totA, totP), totN) : "", ";border-bottom:0") +
      td_("<b>" + h1_(totA) + "</b>" + (anyP ? ' <span style="color:#6b7280">/ ' + h1_(totP) + 'h</span>' : ""), ";text-align:right;border-bottom:0") +
      td_(tpct == null ? "-" : "<b>" + tpct + "%</b>", ";text-align:right;border-bottom:0" + (tpct > 100 ? ";color:#dc2626" : "")) +
      td_("<b>+" + mh_(dayTot) + "</b>", ";text-align:right;color:#1e40af;border-bottom:0") + td_("-", ";text-align:right;border-bottom:0") +
      td_(Object.keys(allWho).length + "명", ";text-align:right;border-bottom:0") + '<td></td></tr></table>' +
      (basis ? '<div style="font-size:11.5px;color:#9ca3af;margin-top:4px">예측 근거: ' + esc_(basis) + '</div>' : "") + '</div>';
    h += '</div>';
  });

  // 소속별 작업시간 (맨 아래) - 작성일 일지가 없으면 생략
  var g = {}, gk = [];
  if (day.length) {
  day.forEach(function (l) {
    var key = isExt_(l) ? "외주|" + (l.vendor || "-") : "직영|-";
    if (!g[key]) { g[key] = { w: {}, n: 0, m: 0 }; gk.push(key); }
    g[key].w[l.writer] = 1; g[key].n++; g[key].m += mins_(l);
  });
  gk.sort(function (a, b) { return (a.charAt(0) === "직" ? 0 : 1) - (b.charAt(0) === "직" ? 0 : 1) || a.localeCompare(b); });
  h += sec_("소속별 작업시간") + '<table style="width:100%;border-collapse:collapse"><tr>' + th_("구분", ";width:70px") + th_("업체", ";width:130px") + th_("인원", ";text-align:right;width:70px") +
    th_("일지", ";text-align:right;width:70px") + th_("작업시간", ";text-align:right;width:90px") + th_("작업자") + '</tr>';
  gk.forEach(function (k2) {
    var q = k2.split("|"), o = g[k2];
    h += '<tr>' + td_(q[0]) + td_(esc_(q[1])) + td_(Object.keys(o.w).length + "명", ";text-align:right") + td_(o.n + "건", ";text-align:right") +
      td_(hh_(o.m), ";text-align:right") + td_(esc_(Object.keys(o.w).join(", ")), ";white-space:normal") + '</tr>';
  });
  h += '<tr>' + td_("<b>합계</b>", ";border-bottom:0") + td_("", ";border-bottom:0") + td_("<b>" + writers.length + "명</b>", ";text-align:right;border-bottom:0") + td_("<b>" + day.length + "건</b>", ";text-align:right;border-bottom:0") +
    td_("<b>" + hh_(totMin) + "</b>", ";text-align:right;border-bottom:0") + td_("", ";border-bottom:0") + '</tr></table>';
  }

  // 완료 처리 후보 (프로젝트 탭 상태를 '완료'로 바꾸면 앱 목록에서 빠지고 예측 학습에 쓰인다)
  var cands = doneCandidates_(all, d);
  if (cands.length) {
    h += sec_("완료 처리 후보 <span style=\"font-size:12px;font-weight:normal;color:#6b7280\">" + REPORT_DONE_IDLE_DAYS + "일 이상 일지 없음 · 마지막 작업이 포장/물류/상차 · " + cands.length + "건</span>") +
      '<table style="width:100%;border-collapse:collapse"><tr>' + th_("프로젝트", ";width:200px") + th_("마지막 일지", ";width:110px") + th_("마지막 작업") + th_("누적 MH", ";text-align:right;width:90px") + '</tr>';
    cands.forEach(function (c) {
      h += '<tr>' + td_("<b>" + esc_(c.key) + "</b>") + td_(esc_(c.l.date)) + td_(esc_(c.l.type + " · " + (c.l.items || []).join(", ")), ";white-space:normal") +
        td_(mh_(c.m), ";text-align:right") + '</tr>';
    });
    h += '</table><div style="font-size:12px;color:#6b7280;margin-top:4px">끝난 프로젝트면 시트 \'프로젝트\' 탭에서 상태를 \'완료\'로 바꿔 주세요. 앱 목록에서 빠지고 시수 예측 학습에 쓰입니다.</div>';
  }

  var url = ""; try { url = SpreadsheetApp.getActiveSpreadsheet().getUrl(); } catch (e2) {}
  h += '<div style="font-size:12.5px;color:#6b7280;border-top:1px solid #e5e7eb;padding-top:10px;margin-top:18px">시수와 MH는 시작~종료 시간에서 식사시간(12:00~13:00, 17:30~18:00)을 뺀 값입니다. 받는 사람은 시트의 \'' + MAIL_TAB + '\' 탭 \'일일보고\' 열에서 바꿀 수 있습니다.' + (url ? ' · <a href="' + url + '" style="color:#1e40af">시트 열기</a>' : '') + '</div>';
  h += '</div>';
  return { subject: subject, html: h, images: {} };
}
