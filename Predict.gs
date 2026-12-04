/* =====================================================================
   시수 예측 2단계: 예측 엔진
   - 학습 근거: '프로젝트' 탭에서 상태=완료 이고 학습제외=포함 인 프로젝트의 작업구분별 실적 MH
   - 예측 대상: 상태=진행 인 프로젝트
   - 같은 장비종류의 완료 실적이 없으면 예측하지 않는다(빈 칸)
   - 결과: '시수예측' 탭(프로젝트×작업구분), '시수기준' 탭(장비종류×작업구분 근거 요약)
   - Forecast.gs 의 refreshProjectInfo(매일 07시) 끝에서 자동으로 돌고, 메뉴 '작업일지 > 시수 예측 갱신'으로도 돈다

   계산 (작업구분마다)
     근거 프로젝트 i 의 실적 MH_i 를 대수·규모로 환산해 대상 프로젝트 크기로 옮긴 뒤 가중평균한다
       환산 MH_i = MH_i / 수량계수(q_i) × (규모지수_대상 / 규모지수_i)^PR_SIZE_EXP × 수량계수(q_대상)
       - 규모 보정은 두 프로젝트 모두 규모지수가 있고 단위가 같을 때만 한다
       - 수량계수(n) = n대 총 시수 ÷ 1대 시수, 학습곡선 합 (PR_LEARN_RATE: 대수가 2배가 될 때 대당 시수 비율). 2대 1.85, 3대 2.62
     가중치 = PR_RECENT_DECAY^(최근 완료 순위) × (규모지수가 같으면 PR_SAME_SPEC_W)
       → 최근 완료 실적일수록, 같은 규격일수록 더 크게 반영(새 실적이 들어오면 자동 보정)
   ===================================================================== */
var PR_FORECAST_TAB = "시수예측";
var PR_BASE_TAB = "시수기준";
var PR_SIZE_EXP = 0.6;        // 규모가 2배면 시수 2^0.6 ≈ 1.5배
var PR_LEARN_RATE = 0.85;     // 같은 장비 여러 대: 대수가 2배가 될 때마다 대당 시수 85%
var PR_RECENT_DECAY = 0.7;    // 최근 완료 순위가 하나 내려갈 때마다 가중치 70%
var PR_SAME_SPEC_W = 3;       // 규모지수가 같은(동일 규격) 근거는 3배 가중

/* ---------- 실행 진입점 ---------- */
function refreshForecast() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var projs = prReadProjects_();
  var logs = readLogs_();
  var res = prBuild_(projs, logs, prTypeOrder_());
  prWriteForecast_(ss, res.forecast);
  prWriteBase_(ss, res.base);
  return res.forecast.length + "행 예측";
}

// 다른 파일(Report.gs 등)에서 쓰기: { "조선소-호선-장비": { 작업구분: { pred, actual, n, basis } } }
function getForecastMap_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PR_FORECAST_TAB);
  var map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 8).getDisplayValues().forEach(function (r) {
    if (!r[0] || !r[1]) return;
    (map[r[0]] = map[r[0]] || {})[r[1]] = { pred: fcNum_(r[2]), actual: fcNum_(r[3]), n: fcNum_(r[5]), basis: r[6] };
  });
  return map;
}

/* ---------- 시트 읽기/쓰기 ---------- */
function prReadProjects_() {
  var sh = fcProjectSheet_();
  if (sh.getLastRow() < 2) return [];
  var vals = sh.getDataRange().getDisplayValues();
  var head = vals[0].map(function (h) { return String(h).trim(); });
  var c = function (n) { return head.indexOf(n); };
  var seen = {}, out = [];
  vals.slice(1).forEach(function (r) {
    var label = String(r[c("프로젝트") >= 0 ? c("프로젝트") : 0] || "").trim();
    if (!label || seen[label]) return;   // 같은 프로젝트가 여러 줄이면 첫 줄 정보를 쓴다
    seen[label] = 1;
    out.push({
      label: label, state: r[c("상태")], type: r[c("장비종류")], qty: fcNum_(r[c("수량")]) || 1,
      idx: fcNum_(r[c("규모지수")]), unit: r[c("규모지수단위")], learn: r[c("학습제외")]
    });
  });
  return out;
}

// 작업구분 순서: '작업항목' 탭 A열에 처음 나오는 순서
function prTypeOrder_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("작업항목");
  if (!sh || sh.getLastRow() < 2) return [];
  return uniq_(sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(function (r) { return String(r[0]).trim(); }));
}

function prWriteForecast_(ss, rows) {
  var sh = ss.getSheetByName(PR_FORECAST_TAB) || ss.insertSheet(PR_FORECAST_TAB);
  // 최초 예측값은 보존한다(4단계 평가용): 이전 표에서 읽어 온다
  var firstPred = {};
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 9).getDisplayValues().forEach(function (r) {
      if (r[8]) firstPred[r[0] + "|" + r[1]] = r[8];
    });
  }
  var head = ["프로젝트", "작업구분", "예측 MH", "실적 MH", "진척률", "근거 수", "근거", "계산일", "최초 예측 MH"];
  var today = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd");
  var out = rows.map(function (r) {
    var k = r.label + "|" + r.type;
    var first = firstPred[k] || (r.pred != null ? r.pred : "");
    return [r.label, r.type, r.pred == null ? "" : r.pred, r.actual, r.pred ? Math.round(r.actual / r.pred * 100) + "%" : "",
      r.n || "", r.basis, today, first];
  });
  sh.clear();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#f3f4f6");
  if (out.length) sh.getRange(2, 1, out.length, head.length).setValues(out);
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 190); sh.setColumnWidth(7, 420);
}

function prWriteBase_(ss, rows) {
  var sh = ss.getSheetByName(PR_BASE_TAB) || ss.insertSheet(PR_BASE_TAB);
  var head = ["장비종류", "작업구분", "근거 프로젝트 수", "대당 평균 MH", "평균 규모지수", "규모지수단위", "근거 프로젝트(최근 순)"];
  sh.clear();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#f3f4f6");
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  else sh.getRange(2, 1).setValue("아직 완료된 학습 대상 프로젝트가 없습니다. 프로젝트 탭에서 상태를 '완료'로 바꾸면 여기에 근거가 쌓입니다.");
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 200); sh.setColumnWidth(7, 420);
}

/* ---------- 계산 (순수 함수: 시트 없이 시험 가능) ---------- */
// 수량계수: n대 총 시수 / 1대 시수 (학습곡선 합)
function prQtyFactor_(n) {
  n = Math.max(1, Math.round(n || 1));
  var b = Math.log(PR_LEARN_RATE) / Math.log(2), s = 0;
  for (var i = 1; i <= n; i++) s += Math.pow(i, b);
  return s;
}

function prBuild_(projs, logs, typeOrder) {
  var r1 = function (x) { return Math.round(x * 10) / 10; };
  // 프로젝트별 작업구분별 실적 MH, 마지막 일지 날짜
  var act = {}, lastDate = {};
  logs.forEach(function (l) {
    if (!l.date || !l.yard) return;
    var k = l.yard + "-" + l.hull + "-" + l.equip, t = l.type || "미분류";
    var m = netMins_(l.start, l.end) / 60;
    (act[k] = act[k] || {})[t] = (act[k][t] || 0) + m;
    if (!lastDate[k] || l.date > lastDate[k]) lastDate[k] = l.date;
  });
  var types = typeOrder.slice();
  Object.keys(act).forEach(function (k) { Object.keys(act[k]).forEach(function (t) { if (types.indexOf(t) < 0) types.push(t); }); });

  // 학습 근거: 완료 + 학습 포함 + 일지 있음, 최근 완료(마지막 일지) 순
  var samples = projs.filter(function (p) { return p.state === "완료" && p.learn === "포함" && p.type && act[p.label]; })
    .sort(function (a, b) { return String(lastDate[b.label]).localeCompare(String(lastDate[a.label])); });
  var byType = {};
  samples.forEach(function (p) { (byType[p.type] = byType[p.type] || []).push(p); });

  // 시수기준 요약
  var base = [];
  Object.keys(byType).sort().forEach(function (et) {
    var list = byType[et];
    var tset = types.filter(function (t) { return list.some(function (p) { return act[p.label][t]; }); });
    var idxs = list.map(function (p) { return p.idx; }).filter(function (x) { return x; });
    tset.forEach(function (t) {
      var per = list.map(function (p) { return (act[p.label][t] || 0) / prQtyFactor_(p.qty); });
      base.push([et, t, list.length, r1(per.reduce(function (a, b) { return a + b; }, 0) / list.length),
        idxs.length ? Math.round(idxs.reduce(function (a, b) { return a + b; }, 0) / idxs.length * 100) / 100 : "",
        list[0].unit || "", list.slice(0, 5).map(function (p) { return p.label; }).join(", ")]);
    });
  });

  // 진행 프로젝트 예측
  var forecast = [];
  projs.filter(function (p) { return p.state !== "완료"; }).forEach(function (p) {
    var list = (byType[p.type] || []).filter(function (s) { return s.label !== p.label; });
    var a = act[p.label] || {};
    var tset = types.filter(function (t) { return a[t] || list.some(function (s) { return act[s.label][t]; }); });
    if (!tset.length) return;   // 근거도 실적도 없는 프로젝트는 줄을 만들지 않는다
    tset.forEach(function (t) {
      var pred = null, basis = "", n = 0;
      if (list.length) {
        var sw = 0, sv = 0, scaled = 0, same = 0;
        list.forEach(function (s, rank) {
          var v = (act[s.label][t] || 0) / prQtyFactor_(s.qty);
          var canScale = p.idx && s.idx && p.unit && p.unit === s.unit;
          if (canScale) { v *= Math.pow(p.idx / s.idx, PR_SIZE_EXP); scaled++; }
          var w = Math.pow(PR_RECENT_DECAY, rank) * (canScale && p.idx === s.idx ? PR_SAME_SPEC_W : 1);
          if (canScale && p.idx === s.idx) same++;
          sw += w; sv += w * v;
        });
        n = list.length;
        pred = r1(sv / sw * prQtyFactor_(p.qty));
        basis = p.type + " 완료 " + n + "건" + (same ? " (동일 규격 " + same + ")" : "") + (scaled < n ? " · 규모 보정 " + scaled + "/" + n : "") +
          (p.qty > 1 ? " · " + p.qty + "대" : "") + " · " + list.slice(0, 3).map(function (s) { return s.label; }).join(", ");
      } else {
        basis = p.type ? "같은 장비종류(" + p.type + ") 완료 실적 없음" : "장비종류 없음";
      }
      forecast.push({ label: p.label, type: t, pred: pred, actual: r1(a[t] || 0), n: n, basis: basis });
    });
  });
  return { forecast: forecast, base: base };
}
