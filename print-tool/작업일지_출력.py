# -*- coding: utf-8 -*-
"""작업일지 PDF 출력 도구
구글시트(Apps Script export)에서 일지를 받아 양식(작업일지_양식.xlsx)에 채우고,
일자별/작업자별 1장씩 PDF로 만든 뒤 하나로 합칩니다.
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
        if e <= s:
            return 0
        m = e - s
        for b0, b1 in ((720, 780), (1050, 1080)):   # 점심 12:00~13:00, 저녁 17:30~18:00 제외
            m -= max(0, min(e, b1) - max(s, b0))
        return max(0, m)
    except Exception:
        return 0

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
        head = "■ [%s-%s-%s] %s  (%s~%s, %s)" % (l["yard"], l["hull"], l["equip"], l["type"], l["start"], l["end"], dur(mins(l)))
        content.append(head)
        its = l.get("items") or []
        if its:
            content.append("   - " + ", ".join(its))
        memo = (l.get("detail") or "").strip()
        if memo:
            content.append("   * " + memo.replace("\n", " "))
        content.append("")
    name = p["writer"] + (" (%s)" % p["vendor"] if p["vendor"] else "")
    return {
        "F4": "%s 년   %d 월   %d 일" % (y, int(m), int(d)),
        "F5": "%s ~ %s" % (hm(min(l["start"] for l in ls)), hm(max(l["end"] for l in ls))),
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

def make_pdf_draw(pages, outpath, progress=lambda i, n: None):
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    fd = os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts")
    reg = next((f for f in ("malgun.ttf", "HANDotum.ttf", "NGULIM.TTF") if os.path.exists(os.path.join(fd, f))), None)
    if not reg:
        raise RuntimeError("한글 글꼴을 찾을 수 없습니다.")
    pdfmetrics.registerFont(TTFont("K", os.path.join(fd, reg)))
    bold = "malgunbd.ttf" if os.path.exists(os.path.join(fd, "malgunbd.ttf")) else reg
    pdfmetrics.registerFont(TTFont("KB", os.path.join(fd, bold)))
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

# ---------- 화면 ----------
class App(tk.Tk):
    def __init__(self, demo=False):
        super().__init__()
        self.title("작업일지 PDF 출력")
        self.geometry("560x640")
        self.demo = demo
        self.conf = load_conf()
        self.logs = []
        today = datetime.date.today()
        first = today.replace(day=1)
        pad = dict(padx=10, pady=4)

        f1 = ttk.LabelFrame(self, text="1. 기간 (YYYY-MM-DD)")
        f1.pack(fill="x", **pad)
        self.d1 = tk.StringVar(value=first.isoformat())
        self.d2 = tk.StringVar(value=today.isoformat())
        ttk.Entry(f1, textvariable=self.d1, width=12).pack(side="left", padx=6, pady=6)
        ttk.Label(f1, text="~").pack(side="left")
        ttk.Entry(f1, textvariable=self.d2, width=12).pack(side="left", padx=6)
        ttk.Button(f1, text="이번 달", command=self.this_month).pack(side="left", padx=4)
        ttk.Button(f1, text="지난 달", command=self.last_month).pack(side="left")
        ttk.Button(f1, text="불러오기", command=self.load).pack(side="right", padx=6)

        f2 = ttk.LabelFrame(self, text="2. 소속")
        f2.pack(fill="x", **pad)
        self.grp = tk.StringVar(value="직영")
        for t in ("직영", "외주"):
            ttk.Radiobutton(f2, text=t, value=t, variable=self.grp, command=self.refill).pack(side="left", padx=10, pady=6)

        self.f3 = ttk.LabelFrame(self, text="3. 외주업체")
        self.vlist = tk.Listbox(self.f3, height=4, exportselection=False)
        self.vlist.pack(fill="x", padx=6, pady=4)
        self.vlist.bind("<<ListboxSelect>>", lambda e: self.fill_workers())

        f4 = ttk.LabelFrame(self, text="작업자 (여러 명 선택 가능)")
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

    # 기간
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
                save_conf(self.conf)
        except Exception as ex:
            self.conf.pop("pin", None)
            self.conf["api"] = DEFAULT_API
            messagebox.showerror("불러오기 실패", str(ex)); return
        self.info.set("일지 %d건을 불러왔습니다." % len(self.logs))
        self.refill()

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

if __name__ == "__main__":
    if "--selftest" in sys.argv:  # 설치 확인용: 샘플 PDF 1건 생성
        make_pdf(build_pages(demo_logs()[:1]), os.path.join(OUTDIR, "selftest.pdf"))
        sys.exit(0)
    App(demo="--demo" in sys.argv).mainloop()
