# -*- coding: utf-8 -*-
"""작업일지 PDF 출력 도구
구글시트(Apps Script export)에서 일지를 받아 양식(작업일지_양식.xlsx)에 채우고,
일자별/작업자별 1장씩 PDF로 만든 뒤 하나로 합칩니다.
일별 출력은 하루치 일지를 작업 구분별 또는 프로젝트별 표로 모아 A4 한 장에 그립니다.
실행:  python 작업일지_출력.py        (창 열림)
       python 작업일지_출력.py --demo (샘플 데이터로 시험)
"""
import os, sys, json, re, shutil, tempfile, urllib.request, urllib.parse, datetime
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog

HERE = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
CONF = os.path.join(HERE, "config.json")
TEMPLATE = os.path.join(HERE, "작업일지_양식.xlsx")
OUTDIR = os.path.join(HERE, "출력물")

# ---------- 설정 ----------
DEFAULT_API = "https://script.google.com/macros/s/AKfycbxxsimDu3Thz44EDoW8Md_9NXsJTf27x8JHMYNPve0xHAXqjDTyK_1n41udrD1_HWvq/exec"

def load_conf():
    try:
        with open(CONF, encoding="utf-8") as f:
            c = json.load(f)
    except Exception:
        c = {}
    c.setdefault("api", DEFAULT_API)
    return c

def save_conf(c):
    with open(CONF, "w", encoding="utf-8") as f:
        json.dump(c, f, ensure_ascii=False, indent=1)

# ---------- 데이터 ----------
def fetch_logs(conf, d1, d2):
    q = urllib.parse.urlencode({"action": "export", "pin": conf["pin"], "from": d1, "to": d2})
    with urllib.request.urlopen(conf["api"] + ("&" if "?" in conf["api"] else "?") + q, timeout=60) as r:
        data = json.loads(r.read().decode("utf-8"))
    if data.get("error"):
        raise RuntimeError("서버 응답: %s (PIN 또는 Apps Script 재배포를 확인하세요)" % data["error"])
    return data["logs"]

def fetch_names(conf):
    """프로젝트별 품명(시트 '프로젝트' 탭). 못 받아도 출력은 되므로 실패하면 빈 값"""
    try:
        q = urllib.parse.urlencode({"action": "master", "pin": conf["pin"]})
        with urllib.request.urlopen(conf["api"] + ("&" if "?" in conf["api"] else "?") + q, timeout=60) as r:
            data = json.loads(r.read().decode("utf-8"))
        return {"%s-%s-%s" % (p["yard"], p["hull"], p["name"]): p["parts"][0]
                for p in data.get("projects", []) if p.get("parts")}
    except Exception:
        return {}

def demo_logs():
    L = lambda d, w, a, v, s, e, y, h, q, t, it, m: dict(date=d, writer=w, affil=a, vendor=v, start=s, end=e,
        yard=y, hull=h, equip=q, type=t, items=it, detail=m)
    return [
        L("2026-11-03", "김직영", "직영", "", "08:30", "12:00", "HHI", "8123", "크레인", "시운전", ["부하시험", "리밋점검"], "정상"),
        L("2026-11-03", "김직영", "직영", "", "13:00", "17:30", "SHI", "2201", "윈치", "도장", ["터치업"], ""),
        L("2026-11-03", "이직영", "직영", "", "08:30", "12:00", "HHI", "8123", "크레인", "시운전", ["부하시험"], ""),
        L("2026-11-04", "김직영", "직영", "", "08:30", "12:00", "HHI", "8123", "크레인", "점검", ["유압점검"], "누유 확인"),
        L("2026-11-03", "박외주", "외주", "대한용접", "08:30", "12:00", "HHI", "8123", "크레인", "용접", ["브라켓"], ""),
        L("2026-11-03", "최외주", "외주", "대한용접", "08:30", "12:00", "HHI", "8123", "크레인", "용접", ["브라켓"], ""),
        L("2026-11-03", "정외주", "외주", "성진기계", "10:00", "12:00", "HHI", "8123", "크레인", "조립", ["감속기"], ""),
    ]

def is_ext(l):
    return l.get("affil") == "외주" or bool(l.get("vendor"))

# ---------- 페이지 구성 ----------
def build_pages(logs):
    g = {}
    for l in logs:
        g.setdefault((l["date"], l["writer"]), []).append(l)
    pages = []
    for (d, w), ls in g.items():
        ls.sort(key=lambda x: x.get("start") or "")
        pages.append(dict(date=d, writer=w, vendor=ls[0].get("vendor") or "", ext=is_ext(ls[0]), logs=ls))
    pages.sort(key=lambda p: (p["date"], p["ext"], p["vendor"], p["writer"]))
    return pages

def hm(t):
    h, m = (str(t).split(":") + ["00"])[:2]
    return "%02d시 %02d분" % (int(h), int(m))

def mins(l):
    try:
        a = str(l["start"]).split(":"); b = str(l["end"]).split(":")
        s = int(a[0]) * 60 + int(a[1]); e = int(b[0]) * 60 + int(b[1])
        if e == s:
            return 0
        if e < s:          # 자정을 넘긴 야간작업
            e += 1440
        m = e - s
        for b0, b1 in ((720, 780), (1050, 1080)):   # 점심 12:00~13:00, 저녁 17:30~18:00 제외
            m -= max(0, min(e, b1) - max(s, b0))
        return max(0, m)
    except Exception:
        return 0

def next_day(l):
    return str(l.get("end") or "") < str(l.get("start") or "")

def end_txt(l):
    return ("익일 " if next_day(l) else "") + str(l["end"])

def dur(m):
    h, r = divmod(m, 60)
    return "%d시간 %02d분" % (h, r) if r else "%d시간" % h

def uniq(seq):
    out = []
    for s in seq:
        if s and s not in out:
            out.append(s)
    return out

def page_values(p):
    y, m, d = p["date"].split("-")
    ls = p["logs"]
    content = []
    for l in ls:
        head = "■ [%s-%s-%s] %s  (%s~%s, %s)" % (l["yard"], l["hull"], l["equip"], l["type"], l["start"], end_txt(l), dur(mins(l)))
        content.append(head)
        its = l.get("items") or []
        if its:
            content.append("   - " + ", ".join(its))
        memo = (l.get("detail") or "").strip()
        if memo:
            content.append("   * " + memo.replace("\n", " "))
        content.append("")
    last = max(ls, key=lambda l: (next_day(l), l["end"]))
    name = p["writer"] + (" (%s)" % p["vendor"] if p["vendor"] else "")
    return {
        "F4": "%s 년   %d 월   %d 일" % (y, int(m), int(d)),
        "F5": "%s ~ %s" % (hm(min(l["start"] for l in ls)), ("익일 " if next_day(last) else "") + hm(last["end"])),
        "F6": "김해공장",
        "F7": " / ".join(uniq("%s %s" % (l["hull"], l["equip"]) for l in ls)),
        "F8": name,
        "A10": "\n\n" + "\n".join(content).rstrip(),
        "F13": "  성명 :" + " " * 48 + "(인)",
    }

# ---------- 파일명 ----------
def out_name(d1, d2, group, who_label):
    a, b = d1[:7], d2[:7]
    ym = a if a == b else "%s~%s" % (a, b[5:])
    return "%s_%s_%s.pdf" % (ym, group, who_label)

def who_label(selected, total=0, prefix=""):
    names = "-".join(selected)
    if len(names) > 80:
        names = "-".join(selected[:3]) + " 외%d명" % (len(selected) - 3)
    return (prefix + "_" if prefix else "") + names

# ---------- PDF 생성 ----------
USED = {"engine": ""}

def make_pdf(pages, outpath, progress=lambda i, n: None):
    """Excel로 양식 그대로 변환하고, Excel을 쓸 수 없으면(미설치·미인증 등) 내장 방식으로 그린다."""
    if "--noexcel" not in sys.argv:
        try:
            make_pdf_excel(pages, outpath, progress)
            USED["engine"] = "excel"
            return
        except Exception as ex:
            USED["excel_error"] = str(ex)
    make_pdf_draw(pages, outpath, progress)
    USED["engine"] = "draw"

def load_fonts():
    """맑은 고딕을 K(보통)/KB(굵게)로 등록"""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    fd = os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts")
    reg = next((f for f in ("malgun.ttf", "HANDotum.ttf", "NGULIM.TTF") if os.path.exists(os.path.join(fd, f))), None)
    if not reg:
        raise RuntimeError("한글 글꼴을 찾을 수 없습니다.")
    pdfmetrics.registerFont(TTFont("K", os.path.join(fd, reg)))
    bold = "malgunbd.ttf" if os.path.exists(os.path.join(fd, "malgunbd.ttf")) else reg
    pdfmetrics.registerFont(TTFont("KB", os.path.join(fd, bold)))

def make_pdf_draw(pages, outpath, progress=lambda i, n: None):
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    load_fonts()
    H = 842.0
    X0, X1, XL = 36.0, 558.5, 125.5
    Y = [119.3, 147.1, 174.9, 202.6, 230.4, 259.2, 289.0, 712.7, 740.6, 769.2]  # 위에서부터의 y(pt)
    FILL = (0.86, 0.90, 0.95)
    os.makedirs(os.path.dirname(outpath), exist_ok=True)
    c = canvas.Canvas(outpath, pagesize=(595, H))

    def rect(x0, t, x1, b, fill=None):
        if fill:
            c.setFillColorRGB(*fill)
        c.rect(x0, H - b, x1 - x0, b - t, stroke=1, fill=1 if fill else 0)
        c.setFillColorRGB(0, 0, 0)

    def text(s, x, ybase, size=10, font="K", center=False):
        c.setFont(font, size)
        (c.drawCentredString if center else c.drawString)(x, H - ybase, s)

    def wrap(s, width, size):
        out = []
        for line in s.split(chr(10)):
            cur = ""
            for ch in line:
                if pdfmetrics.stringWidth(cur + ch, "K", size) > width:
                    out.append(cur); cur = ch
                else:
                    cur += ch
            out.append(cur)
        return out

    c.setLineWidth(0.8)
    for n, p in enumerate(pages, 1):
        v = page_values(p)
        # 결재란
        rect(406.3, 60, X1, 118.8)
        rect(406.3, 60, 427.5, 118.8)
        rect(427.5, 60, 470.5, 78); rect(470.5, 60, 513.5, 78); rect(513.5, 60, X1, 78)
        rect(427.5, 78, 470.5, 118.8); rect(470.5, 78, 513.5, 118.8); rect(513.5, 78, X1, 118.8)
        for s, x in (("담당", 449), ("검토", 492), ("승인", 536)):
            text(s, x, 72, 8, "KB", True)
        text("결", 416.9, 92, 8, "KB", True); text("재", 416.9, 106, 8, "KB", True)
        text("작 업 일 지", 298, 90, 20, "KB", True)
        # 항목표
        labels = ["작 업  일 자", "작 업  시 간", "작 업  장 소", "호선 및 장비명", "작  업  자"]
        keys = ["F4", "F5", "F6", "F7", "F8"]
        for i in range(5):
            t, b = Y[i], Y[i + 1]
            rect(X0, t, XL, b, FILL); rect(XL, t, X1, b)
            text(labels[i].replace("  ", " "), (X0 + XL) / 2, (t + b) / 2 + 3.5, 9, "KB", True)
            text(v[keys[i]], XL + 10, (t + b) / 2 + 4, 10.5)
        rect(X0, Y[5], X1, Y[6], FILL)
        text("작 업 내 용", (X0 + X1) / 2, (Y[5] + Y[6]) / 2 + 3.5, 9, "KB", True)
        rect(X0, Y[6], X1, Y[7])
        ty = Y[6] + 19
        for ln in wrap(v["A10"], X1 - X0 - 28, 14):
            if ty > Y[7] - 6:
                break
            text(ln, X0 + 14, ty + 14, 14)
            ty += 18
        rect(X0, Y[7], XL, Y[9], FILL); rect(XL, Y[7], X1, Y[8]); rect(XL, Y[8], X1, Y[9])
        text("작 업 확 인", (X0 + XL) / 2, (Y[7] + Y[9]) / 2 + 3.5, 9, "KB", True)
        text("* 위 작업이 수행되었음을 확인합니다.", XL + 5, (Y[7] + Y[8]) / 2 + 3, 8)
        text(v["F13"].strip(), XL + 8, (Y[8] + Y[9]) / 2 + 3.5, 9, "KB")
        c.showPage()
        progress(n, len(pages))
    c.save()

def make_pdf_excel(pages, outpath, progress=lambda i, n: None):
    import win32com.client
    from pypdf import PdfWriter, PdfReader
    tmp = tempfile.mkdtemp(prefix="wl_")
    work = os.path.join(tmp, "t.xlsx")
    try:
        shutil.copy(TEMPLATE, work)
    except PermissionError:
        raise RuntimeError("양식 파일(작업일지_양식.xlsx)이 Excel에서 열려 있습니다. 닫고 다시 시도하세요.")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    parts = []
    try:
        wb = xl.Workbooks.Open(work)
        ws = wb.Worksheets(1)
        for a in ("F4", "F5", "F6", "F7", "F8"):
            r = ws.Range(a)
            r.HorizontalAlignment = -4131  # 왼쪽
            r.VerticalAlignment = -4108    # 가운데
            r.IndentLevel = 1
            r.Font.Name = "돋움"; r.Font.Size = 11; r.Font.Bold = False
        c = ws.Range("A10")
        c.HorizontalAlignment = -4131; c.VerticalAlignment = -4160; c.IndentLevel = 1
        c.Font.Name = "돋움"; c.Font.Size = 14; c.Font.Bold = False
        ws.Range("F13").Font.Name = "돋움"
        for i, p in enumerate(pages, 1):
            for addr, val in page_values(p).items():
                ws.Range(addr).Value = val
            f = os.path.join(tmp, "p%04d.pdf" % i)
            ws.ExportAsFixedFormat(0, f)
            parts.append(f)
            progress(i, len(pages))
        wb.Close(False)
    finally:
        xl.Quit()
    w = PdfWriter()
    for f in parts:
        for pg in PdfReader(f).pages[:1]:
            w.add_page(pg)
    os.makedirs(os.path.dirname(outpath), exist_ok=True)
    with open(outpath, "wb") as fh:
        w.write(fh)
    shutil.rmtree(tmp, ignore_errors=True)

# ---------- 일별 출력 (하루치를 표 한 장에) ----------
DAILY_BY = ("작업 구분별", "프로젝트별")
TYPE_ORDER = ["기계조립", "윈치조립", "대조립", "설치/해체", "시운전", "포장", "물류", "사외작업지원"]
MM = 72 / 25.4
DAILY_ROWS = 24           # 한 장 기본 줄 수. 일지가 적으면 나머지는 빈칸
DAILY_MIN_ROW = 8 * MM    # 줄 높이 하한. 이보다 줄여야 들어가면 다음 장으로 넘긴다

def dow(d):
    return "월화수목금토일"[datetime.date(*map(int, d.split("-"))).weekday()]

def proj(l):
    return "%s-%s-%s" % (l["yard"], l["hull"], l["equip"])

def hours(l):
    try:
        return float(l["hours"])
    except (KeyError, TypeError, ValueError):
        return mins(l) / 60.0

def num(x):
    return "%g" % round(x, 2)

def natural(s):
    return [(0, int(t), "") if t.isdigit() else (1, 0, t) for t in re.split(r"(\d+)", s) if t]

def daily_groups(logs, by):
    """[(묶음 이름, [일지...])] : 작업 구분별은 직영→외주·이름·시간순, 프로젝트별은 시간순"""
    g = {}
    if by == "작업 구분별":
        for l in logs:
            g.setdefault(l["type"], []).append(l)
        keys = sorted(g, key=lambda t: (TYPE_ORDER.index(t) if t in TYPE_ORDER else 99, t))
        order = lambda l: (is_ext(l), l["writer"], l["start"])
    else:
        for l in logs:
            g.setdefault(proj(l), []).append(l)
        keys = sorted(g, key=natural)
        order = lambda l: (l["start"], is_ext(l), l["writer"])
    return [(k, sorted(g[k], key=order)) for k in keys]

def make_daily_pdf(logs, days, by, names, outpath, progress=lambda i, n: None):
    """days 의 날짜마다 표를 그려 PDF 하나로 만든다. 만든 장수를 돌려준다."""
    from reportlab.pdfgen import canvas
    load_fonts()
    os.makedirs(os.path.dirname(outpath), exist_ok=True)
    tmp = outpath + ".tmp"
    c = canvas.Canvas(tmp, pagesize=(210 * MM, 297 * MM))
    n = 0
    for i, d in enumerate(days, 1):
        n += draw_day(c, d, [l for l in logs if l["date"] == d], by, names)
        progress(i, len(days))
    c.save()
    os.replace(tmp, outpath)
    return n

def draw_day(c, day, logs, by, names):
    from reportlab.pdfbase.pdfmetrics import stringWidth
    PH = 297 * MM
    X0, X1 = 11 * MM, 199 * MM
    TOP, BOTTOM = 10 * MM, 286 * MM
    HEAD_H, BAR = 21 * MM, 7.5 * MM
    BLUE, GRAY = (0.863, 0.902, 0.945), (0.27, 0.27, 0.27)
    typed = by == "작업 구분별"
    W = {"작업 구분": 24 if typed else 20, "호선 및 장비명": 42, "작업자": 19, "작업 시간": 21, "시간": 11, "상태": 15}
    W["작업 내용"] = 188 - sum(W.values())
    cols = (["작업 구분", "작업자", "작업 시간", "시간", "호선 및 장비명", "작업 내용", "상태"] if typed else
            ["호선 및 장비명", "작업 구분", "작업 내용", "작업자", "작업 시간", "시간", "상태"])
    xs = [X0]
    for k in cols:
        xs.append(xs[-1] + W[k] * MM)

    def wrap(s, width, size, font):
        """띄어쓰기에서 줄을 바꾸고, 한 낱말이 칸보다 길 때만 글자 단위로 자른다"""
        out, cur = [], ""
        for word in str(s).split():
            if cur and stringWidth(cur + " " + word, font, size) <= width:
                cur += " " + word
                continue
            if cur:
                out.append(cur)
            cur = ""
            for ch in word:
                if cur and stringWidth(cur + ch, font, size) > width:
                    out.append(cur)
                    cur = ""
                cur += ch
        return out + ([cur] if cur else [])

    # 칸 내용 = [(글자, 글꼴, 크기, 색)] 한 줄씩
    def cell(k, *parts):
        w = W[k] * MM - (3.2 if k == "작업 내용" else 1.4) * MM
        return [(ln, font, size, color) for s, font, size, color in parts if s for ln in wrap(s, w, size, font)]

    def height(lines):
        return sum(sz * 1.25 for _, _, sz, _ in lines) + 1.0 * MM

    BLACK = (0, 0, 0)

    def proj_cell(l):
        return cell("호선 및 장비명", (proj(l), "KB", 9, BLACK), (names.get(proj(l), ""), "K", 7, GRAY))

    def cells(l):
        memo = " / ".join(x.strip() for x in (l.get("detail") or "").splitlines() if x.strip())
        st = [(ln, "K", 8.5, BLACK) for ln in str(l.get("status") or "").replace("-", "-\n").split("\n") if ln]
        tm = "%s~%s" % (l["start"], l["end"])
        tms = [(tm, "K", 8.5, BLACK)] if not next_day(l) else [(l["start"] + "~", "K", 8.5, BLACK), (end_txt(l), "K", 8.5, BLACK)]
        return {
            "작업 구분": cell("작업 구분", (l["type"], "K", 8.5, BLACK)),
            "호선 및 장비명": proj_cell(l),
            "작업 내용": cell("작업 내용", (", ".join(l.get("items") or []), "K", 8.5, BLACK), ("· " + memo if memo else "", "K", 7.5, GRAY)),
            "작업자": cell("작업자", (l["writer"], "KB", 8.5, BLACK), (l.get("vendor") or "", "K", 7, GRAY)),
            "작업 시간": tms,
            "시간": [(num(hours(l)), "K", 8.5, BLACK)],
            "상태": st,
        }

    rows = []
    for name, ls in daily_groups(logs, by):
        total = "%d명 · %s시간" % (len({l["writer"] for l in ls}), num(sum(map(hours, ls))))
        if typed:
            first = cell(cols[0], (name, "KB", 9, BLACK), (total, "KB", 7, GRAY))
        else:
            first = proj_cell(ls[0]) + (cell(cols[0], (total, "KB", 7, GRAY)) if len(ls) > 1 else [])
        for l in ls:
            cs = cells(l)
            rows.append(dict(group=name, first=first, cells=cs, need=max(height(cs[k]) for k in cols[1:])))

    def spans(part):
        out = []
        for i, r in enumerate(part):
            if i and part[i - 1]["group"] == r["group"]:
                out[-1][1] += 1
            else:
                out.append([i, 1])
        return out

    avail = BOTTOM - TOP - HEAD_H - BAR * 3      # 요약 줄, 표 머리, 합계 줄을 뺀 높이

    def layout(part, blank):
        """줄 높이 목록. 한 장에 들어가지 않으면 None"""
        need = [r["need"] for r in part] + [0] * blank
        for i, n in spans(part):                 # 묶음 칸(왼쪽)의 글자가 줄보다 크면 마지막 줄을 늘린다
            lack = height(part[i]["first"]) - sum(max(DAILY_MIN_ROW, x) for x in need[i:i + n])
            if lack > 0:
                need[i + n - 1] = max(DAILY_MIN_ROW, need[i + n - 1]) + lack
        total = lambda h: sum(max(h, x) for x in need)
        if total(DAILY_MIN_ROW) > avail + 0.01:
            return None
        lo, hi = DAILY_MIN_ROW, avail
        for _ in range(40):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if total(mid) <= avail else (lo, mid)
        return [max(lo, x) for x in need]

    def fit(part):
        for blank in range(max(0, DAILY_ROWS - len(part)), -1, -1):
            hs = layout(part, blank)
            if hs:
                return hs
        return None

    pages, rest = [], rows
    while rest:
        n = len(rest)
        while n > 1 and not fit(rest[:n]):
            n -= 1
        hs = fit(rest[:n]) or [avail]            # 일지 하나가 한 장을 넘는 경우는 한 장에 맞춘다
        pages.append((rest[:n], hs))
        rest = rest[n:]

    def rect(x0, t, x1, b, fill=None, lw=0.7):
        c.setLineWidth(lw)
        if fill:
            c.setFillColorRGB(*fill)
        c.rect(x0, PH - b, x1 - x0, b - t, stroke=1, fill=1 if fill else 0)

    def put(lines, x0, t, x1, b, left=False):
        y = (t + b) / 2 - sum(sz * 1.25 for _, _, sz, _ in lines) / 2
        for s, font, size, color in lines:
            c.setFont(font, size)
            c.setFillColorRGB(*color)
            base = PH - (y + size * 0.98)
            if left:
                c.drawString(x0 + 1.6 * MM, base, s)
            else:
                c.drawCentredString((x0 + x1) / 2, base, s)
            y += size * 1.25

    def label(s, x0, t, x1, b, size=9):
        rect(x0, t, x1, b, BLUE)
        put([(s, "KB", size, BLACK)], x0, t, x1, b)

    who = {l["writer"]: is_ext(l) for l in logs}
    out = sum(who.values())
    y, m, d = map(int, day.split("-"))
    for pno, (part, hs) in enumerate(pages, 1):
        last = pno == len(pages)
        t = TOP
        # 제목과 결재란
        c.setFillColorRGB(*BLACK)
        c.setFont("KB", 20)
        c.drawCentredString(105 * MM, PH - (t + 13 * MM), "일 일 작 업 일 지")
        ax = X1 - 57.5 * MM
        rect(ax, t + 2 * MM, ax + 6.5 * MM, t + HEAD_H)
        put([("결", "K", 8.5, BLACK), ("", "K", 6, BLACK), ("재", "K", 8.5, BLACK)], ax, t + 2 * MM, ax + 6.5 * MM, t + HEAD_H)
        for i, s in enumerate(("담당", "검토", "승인")):
            bx = ax + (6.5 + 17 * i) * MM
            rect(bx, t + 2 * MM, bx + 17 * MM, t + 7 * MM)
            put([(s, "K", 8.5, BLACK)], bx, t + 2 * MM, bx + 17 * MM, t + 7 * MM)
            rect(bx, t + 7 * MM, bx + 17 * MM, t + HEAD_H)
        t += HEAD_H
        # 요약 줄
        info = [("작업 일자", 22, "%d년 %d월 %d일 (%s)" % (y, m, d, dow(day)), 46),
                ("작업 인원", 22, "%d명 (직영 %d · 외주 %d)" % (len(who), len(who) - out, out), 46),
                ("프로젝트", 22, "%d건" % len({proj(l) for l in logs}), 30)]
        x = X0
        for k, w1, v, w2 in info:
            label(k, x, t, x + w1 * MM, t + BAR, 9.5)
            x += w1 * MM
            rect(x, t, x + w2 * MM, t + BAR)
            put([(v, "K", 9.5, BLACK)], x, t, x + w2 * MM, t + BAR, True)
            x += w2 * MM
        t += BAR
        for i, k in enumerate(cols):
            label(k, xs[i], t, xs[i + 1], t + BAR)
        t += BAR
        # 본문
        ys = [t]
        for h in hs:
            ys.append(ys[-1] + h)
        for i, n in spans(part):
            rect(xs[0], ys[i], xs[1], ys[i + n])
            put(part[i]["first"], xs[0], ys[i], xs[1], ys[i + n])
        for i in range(len(hs)):
            for j, k in enumerate(cols):
                if i < len(part):
                    if not j:
                        continue
                    rect(xs[j], ys[i], xs[j + 1], ys[i + 1])
                    put(part[i]["cells"][k], xs[j], ys[i], xs[j + 1], ys[i + 1], k == "작업 내용")
                else:
                    rect(xs[j], ys[i], xs[j + 1], ys[i + 1])
        t = ys[-1]
        # 합계
        hi = cols.index("시간")
        label("합 계" if last else "다음 장에 계속", xs[0], t, xs[hi], t + BAR, 9.5)
        label(num(sum(map(hours, logs))) if last else "", xs[hi], t, xs[hi + 1], t + BAR, 9.5)
        rect(xs[hi + 1], t, X1, t + BAR, BLUE)
        rect(X0, TOP + HEAD_H, X1, t + BAR, None, 1.1)
        if len(pages) > 1:
            put([("%d / %d" % (pno, len(pages)), "K", 8, GRAY)], X0, t + BAR + 1 * MM, X1, t + BAR + 6 * MM)
        c.showPage()
    return len(pages)

# ---------- 화면 ----------
class App(tk.Tk):
    def __init__(self, demo=False):
        super().__init__()
        self.title("작업일지 PDF 출력 (rev.3)")
        self.geometry("600x700")
        self.demo = demo
        self.conf = load_conf()
        self.logs = []
        self.names = {}
        today = datetime.date.today()
        first = today.replace(day=1)
        pad = dict(padx=10, pady=4)

        f0 = ttk.LabelFrame(self, text="출력 종류")
        f0.pack(fill="x", **pad)
        self.kind = tk.StringVar(value="개인별")
        for t, d in (("개인별", "개인별 (1인 1일 1장)"), ("일별", "일별 (하루 전체를 표 한 장)")):
            ttk.Radiobutton(f0, text=d, value=t, variable=self.kind, command=self.switch).pack(side="left", padx=10, pady=6)

        f1 = ttk.LabelFrame(self, text="1. 기간 (YYYY-MM-DD)")
        f1.pack(fill="x", **pad)
        self.d1 = tk.StringVar(value=first.isoformat())
        self.d2 = tk.StringVar(value=today.isoformat())
        ttk.Button(f1, text="불러오기", command=self.load).pack(side="right", padx=6)
        ttk.Entry(f1, textvariable=self.d1, width=12).pack(side="left", padx=6, pady=6)
        ttk.Label(f1, text="~").pack(side="left")
        ttk.Entry(f1, textvariable=self.d2, width=12).pack(side="left", padx=6)
        ttk.Button(f1, text="이번 달", width=7, command=self.this_month).pack(side="left", padx=4)
        ttk.Button(f1, text="지난 달", width=7, command=self.last_month).pack(side="left")
        ttk.Button(f1, text="어제", width=5, command=lambda: self.one_day(1)).pack(side="left", padx=4)
        ttk.Button(f1, text="오늘", width=5, command=lambda: self.one_day(0)).pack(side="left")

        mid = ttk.Frame(self)
        mid.pack(fill="both", expand=True)
        self.pi = ttk.Frame(mid)      # 개인별 화면
        self.pd = ttk.Frame(mid)      # 일별 화면
        self.pi.pack(fill="both", expand=True)

        g1 = ttk.LabelFrame(self.pd, text="2. 묶는 기준")
        g1.pack(fill="x", **pad)
        self.by = tk.StringVar(value=self.conf.get("by") if self.conf.get("by") in DAILY_BY else DAILY_BY[0])
        for t in DAILY_BY:
            ttk.Radiobutton(g1, text=t, value=t, variable=self.by).pack(side="left", padx=10, pady=6)
        g2 = ttk.LabelFrame(self.pd, text="3. 날짜 (여러 날 선택 가능, 하루에 한 장)")
        g2.pack(fill="both", expand=True, **pad)
        self.dlist = tk.Listbox(g2, selectmode="extended", exportselection=False)
        self.dlist.pack(fill="both", expand=True, padx=6, pady=4)
        ttk.Button(g2, text="전체 선택", command=lambda: self.dlist.select_set(0, "end")).pack(side="left", padx=6, pady=4)
        ttk.Button(g2, text="선택 해제", command=lambda: self.dlist.select_clear(0, "end")).pack(side="left")

        f2 = ttk.LabelFrame(self.pi, text="2. 소속")
        f2.pack(fill="x", **pad)
        self.grp = tk.StringVar(value="직영")
        for t in ("직영", "외주"):
            ttk.Radiobutton(f2, text=t, value=t, variable=self.grp, command=self.refill).pack(side="left", padx=10, pady=6)

        self.f3 = ttk.LabelFrame(self.pi, text="3. 외주업체")
        self.vlist = tk.Listbox(self.f3, height=4, exportselection=False)
        self.vlist.pack(fill="x", padx=6, pady=4)
        self.vlist.bind("<<ListboxSelect>>", lambda e: self.fill_workers())

        f4 = ttk.LabelFrame(self.pi, text="작업자 (여러 명 선택 가능)")
        f4.pack(fill="both", expand=True, **pad)
        self.wlist = tk.Listbox(f4, selectmode="extended", exportselection=False)
        self.wlist.pack(fill="both", expand=True, padx=6, pady=4)
        ttk.Button(f4, text="전체 선택", command=lambda: self.wlist.select_set(0, "end")).pack(side="left", padx=6, pady=4)
        ttk.Button(f4, text="선택 해제", command=lambda: self.wlist.select_clear(0, "end")).pack(side="left")

        self.info = tk.StringVar(value="기간을 정하고 [불러오기]를 누르세요.")
        ttk.Label(self, textvariable=self.info).pack(**pad)
        self.bar = ttk.Progressbar(self)
        self.bar.pack(fill="x", **pad)
        ttk.Button(self, text="PDF 만들기", command=self.make).pack(pady=8, ipadx=20, ipady=6)

    def switch(self):
        daily = self.kind.get() == "일별"
        (self.pi if daily else self.pd).pack_forget()
        (self.pd if daily else self.pi).pack(fill="both", expand=True)

    # 기간
    def one_day(self, ago):
        d = (datetime.date.today() - datetime.timedelta(days=ago)).isoformat()
        self.d1.set(d); self.d2.set(d)

    def this_month(self):
        t = datetime.date.today()
        self.d1.set(t.replace(day=1).isoformat()); self.d2.set(t.isoformat())

    def last_month(self):
        e = datetime.date.today().replace(day=1) - datetime.timedelta(days=1)
        self.d1.set(e.replace(day=1).isoformat()); self.d2.set(e.isoformat())

    def check_dates(self):
        for v in (self.d1.get(), self.d2.get()):
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
                messagebox.showwarning("기간", "날짜는 2026-11-05 형식으로 입력하세요."); return False
        if self.d1.get() > self.d2.get():
            messagebox.showwarning("기간", "시작일이 종료일보다 늦습니다."); return False
        return True

    def load(self):
        if not self.check_dates():
            return
        try:
            if self.demo:
                self.logs = [l for l in demo_logs() if self.d1.get() <= l["date"] <= self.d2.get()]
            else:
                if not self.conf.get("api"):
                    self.conf["api"] = simpledialog.askstring("설정", "Apps Script 웹앱 주소(…/exec)를 붙여넣으세요.", parent=self)
                if not self.conf.get("pin"):
                    self.conf["pin"] = simpledialog.askstring("설정", "접근코드(PIN)", show="*", parent=self)
                if not self.conf.get("api") or not self.conf.get("pin"):
                    return
                self.logs = fetch_logs(self.conf, self.d1.get(), self.d2.get())
                got = fetch_names(self.conf)
                # 완료 처리된 프로젝트는 서버 목록에서 빠지므로, 전에 받아 둔 품명도 함께 쓴다
                self.names = dict(self.conf.get("names") or {}, **got)
                self.conf["names"] = self.names
                save_conf(self.conf)
        except Exception as ex:
            self.conf.pop("pin", None)
            self.conf["api"] = DEFAULT_API
            messagebox.showerror("불러오기 실패", str(ex)); return
        self.info.set("일지 %d건을 불러왔습니다." % len(self.logs))
        self.refill()
        self.dates = sorted({l["date"] for l in self.logs}, reverse=True)
        self.dlist.delete(0, "end")
        for d in self.dates:
            ls = [l for l in self.logs if l["date"] == d]
            self.dlist.insert("end", " %s (%s)   %d건 · %d명" % (d, dow(d), len(ls), len({l["writer"] for l in ls})))
        self.dlist.select_set(0)      # 가장 최근 날짜

    # 목록
    def refill(self):
        ext = self.grp.get() == "외주"
        self.sub = [l for l in self.logs if is_ext(l) == ext]
        if ext:
            self.f3.pack(fill="x", padx=10, pady=4, before=self.wlist.master)
            self.vlist.delete(0, "end")
            for v in sorted(uniq(l.get("vendor") for l in self.sub)):
                self.vlist.insert("end", v)
            self.vlist.select_set(0, "end")
        else:
            self.f3.pack_forget()
        self.fill_workers()

    def fill_workers(self):
        subs = self.sub if hasattr(self, "sub") else []
        if self.grp.get() == "외주":
            vs = [self.vlist.get(i) for i in self.vlist.curselection()]
            subs = [l for l in subs if l.get("vendor") in vs]
        self.cur = sorted(uniq(l["writer"] for l in subs))
        self.wlist.delete(0, "end")
        for w in self.cur:
            self.wlist.insert("end", w)
        self.wlist.select_set(0, "end")

    # 출력
    def make(self):
        if not self.logs or not hasattr(self, "sub"):
            messagebox.showinfo("안내", "먼저 [불러오기]를 누르세요."); return
        if self.kind.get() == "일별":
            return self.make_day()
        sel = [self.wlist.get(i) for i in self.wlist.curselection()]
        if not sel:
            messagebox.showinfo("안내", "작업자를 선택하세요."); return
        ext = self.grp.get() == "외주"
        rows = [l for l in self.sub if l["writer"] in sel]
        prefix = ""
        if ext:
            vs = [self.vlist.get(i) for i in self.vlist.curselection()]
            rows = [l for l in rows if l.get("vendor") in vs]
            allv = len(vs) == self.vlist.size()
            prefix = "-".join(vs)
        pages = build_pages(rows)
        if not pages:
            messagebox.showinfo("안내", "해당 조건의 일지가 없습니다."); return
        name = out_name(self.d1.get(), self.d2.get(), self.grp.get(),
                        who_label(sel, len(self.cur), prefix))
        out = os.path.join(OUTDIR, name)
        self.bar["maximum"] = len(pages)
        def prog(i, n):
            self.bar["value"] = i; self.info.set("%d / %d장 만드는 중..." % (i, n)); self.update()
        try:
            make_pdf(pages, out, prog)
        except Exception as ex:
            messagebox.showerror("PDF 실패", str(ex)); return
        self.info.set("완료: %s (%d장)%s" % (name, len(pages), " - Excel 없이 내장 방식으로 작성" if USED["engine"] == "draw" else ""))
        os.startfile(OUTDIR)

    def make_day(self):
        days = sorted(self.dates[i] for i in self.dlist.curselection())
        if not days:
            messagebox.showinfo("안내", "날짜를 선택하세요."); return
        by = self.by.get()
        name = "%s_일별_%s.pdf" % (days[0] if len(days) == 1 else "%s~%s" % (days[0], days[-1]), by.replace(" ", ""))
        self.bar["maximum"] = len(days)
        def prog(i, n):
            self.bar["value"] = i; self.info.set("%d / %d일 만드는 중..." % (i, n)); self.update()
        try:
            n = make_daily_pdf(self.logs, days, by, self.names, os.path.join(OUTDIR, name), prog)
        except PermissionError:
            messagebox.showerror("PDF 실패", "같은 이름의 PDF가 열려 있습니다. 닫고 다시 시도하세요.\n" + name); return
        except Exception as ex:
            messagebox.showerror("PDF 실패", str(ex)); return
        if not self.demo:
            self.conf["by"] = by
            save_conf(self.conf)
        self.info.set("완료: %s (%d장)" % (name, n))
        os.startfile(OUTDIR)

if __name__ == "__main__":
    if "--selftest" in sys.argv:  # 설치 확인용: 샘플 PDF 1건 생성
        make_pdf(build_pages(demo_logs()[:1]), os.path.join(OUTDIR, "selftest.pdf"))
        for by in DAILY_BY:
            make_daily_pdf(demo_logs(), ["2026-11-03"], by, {}, os.path.join(OUTDIR, "selftest_%s.pdf" % by.replace(" ", "")))
        sys.exit(0)
    App(demo="--demo" in sys.argv).mainloop()
