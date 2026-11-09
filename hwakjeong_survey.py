# -*- coding: utf-8 -*-
"""지적확정측량 내역 관리 (PC 프로그램)
- 데이터는 [문서]\\확정측량관리\\data.json 에 저장됩니다. 프로그램 파일을 새 버전으로 바꿔도 데이터는 그대로 유지됩니다.
- 저장할 때마다 backup 폴더에 자동 백업(최근 30개)이 쌓입니다.
"""
import csv, datetime as dt, json, os, shutil, sys, tkinter as tk, zipfile
from tkinter import ttk, messagebox, filedialog
from tkinter import font as tkfont

SEED = []  # 공개 저장소용: 실제 데이터는 포함하지 않습니다. CSV 불러오기 또는 직접 입력으로 채우세요.
FROZEN = getattr(sys, "frozen", False)  # .exe 로 실행 중인지
APP_DIR = os.path.dirname(sys.executable if FROZEN else os.path.abspath(__file__))
DATA_DIR = os.path.join(os.path.expanduser("~"), "Documents", "확정측량관리")
DATA, BAK = os.path.join(DATA_DIR, "data.json"), os.path.join(DATA_DIR, "backup")
FIELDS = [("y", "연도", "n"), ("src", "검사 주체", "도,시군"), ("no", "성과교부 번호", ""), ("name", "사업명", ""),
          ("plan", "수행계획서 제출일", ""), ("req", "성과검사 요청일", ""), ("gwan", "공사구분", "사급,관급"),
          ("date", "검사일", ""), ("dlv", "교부일", ""), ("co", "측량업체", ""), ("gu", "구분", "도내,도외"),
          ("bf", "종전", "n"), ("af", "확정", "n"), ("area", "면적(㎡)", "n"), ("fee", "수수료(원)", "n")]
ALIAS = {"연도": "y", "검사주체": "src", "성과교부번호": "no", "사업명": "name", "수행계획서제출일": "plan",
         "성과검사요청일": "req", "관급": "gwan", "공사구분": "gwan", "검사일": "date", "교부일": "dlv",
         "측량업체": "co", "구분": "gu", "종전": "bf", "확정": "af", "면적(제곱미터)": "area", "면적(㎡)": "area",
         "수수료(원)": "fee"}
GROUPS = [("시장규모 · 계", "all"), ("공사구분 · 관급", "gw"), ("공사구분 · 사급", "sa"), ("업무수주 · 도내(소계)", "in"),
          ("  └ LX공사", "lx"), ("  └ 민간업체", "pv"), ("업무수주 · 도외", "out")]


def num(v):
    try:
        return float(str(v).replace(",", "")) if str(v).strip() != "" else None
    except ValueError:
        return None


def fmt(v, d=1):
    return "" if v is None else (f"{v:,.{d}f}".rstrip("0").rstrip(".") if isinstance(v, float) else f"{v:,}")


def load():
    os.makedirs(BAK, exist_ok=True)
    if os.path.exists(DATA):
        with open(DATA, encoding="utf-8") as f:
            return json.load(f)
    rows = json.loads(json.dumps(SEED))
    save(rows)
    return rows


def save(rows):
    os.makedirs(BAK, exist_ok=True)
    tmp = DATA + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False)
    os.replace(tmp, DATA)
    shutil.copy(DATA, os.path.join(BAK, "data_" + dt.datetime.now().strftime("%Y%m%d_%H%M%S") + ".json"))
    for old in sorted(os.listdir(BAK))[:-30]:
        os.remove(os.path.join(BAK, old))


def is_lx(r):
    c = (r.get("co") or "").lower()
    return "lx" in c or "한국국토정보공사" in c


def stats(rows, year):
    R = [r for r in rows if (year == "전체" or str(r["y"]) == str(year)) and (r.get("fee") or 0) > 0]
    inn = [r for r in R if r.get("gu") == "도내"]

    def agg(l):
        return (len(l), sum(r.get("area") or 0 for r in l) / 1e3, sum(r.get("fee") or 0 for r in l) / 1e6)

    return {"all": agg(R), "gw": agg([r for r in R if r.get("gwan") == "관급"]),
            "sa": agg([r for r in R if r.get("gwan") != "관급"]), "in": agg(inn),
            "lx": agg([r for r in inn if is_lx(r)]), "pv": agg([r for r in inn if not is_lx(r)]),
            "out": agg([r for r in R if r.get("gu") != "도내"])}


def compare(rows, ya, yb):
    A, B = stats(rows, ya), stats(rows, yb)
    head = ["구분", f"{ya}년 지구", "면적(천㎡)", "수수료(백만원)", f"{yb}년 지구", "면적(천㎡)", "수수료(백만원)", "수수료 증감"]
    body = [[lab, A[k][0], round(A[k][1], 1), round(A[k][2], 1), B[k][0], round(B[k][1], 1), round(B[k][2], 1),
             round(B[k][2] - A[k][2], 1)] for lab, k in GROUPS]
    return head, body


def export_xlsx(path, head, body):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
    wb = Workbook(); ws = wb.active; ws.title = "비교표"
    ws.append(head); [ws.append(r) for r in body]
    for c in ws[1]:
        c.font = Font(bold=True); c.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 24
    wb.save(path)


def export_docx(path, head, body):
    from docx import Document
    d = Document(); d.add_heading("지적확정측량 시장 비교표", 1)
    t = d.add_table(rows=1, cols=len(head)); t.style = "Table Grid"
    for i, h in enumerate(head):
        t.rows[0].cells[i].text = h
    for r in body:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = fmt(v) if i else str(v)
    d.save(path)


class Form(tk.Toplevel):
    def __init__(self, app, row):
        super().__init__(app.root); self.app, self.row = app, row
        self.title("내역 수정" if row.get("id") else "내역 추가"); self.grab_set(); self.vars = {}
        for i, (k, lab, t) in enumerate(FIELDS):
            ttk.Label(self, text=lab).grid(row=i, column=0, sticky="e", padx=6, pady=2)
            v = tk.StringVar(value="" if row.get(k) is None else str(row.get(k)))
            w = ttk.Combobox(self, textvariable=v, values=t.split(","), state="readonly", width=40) if t and t != "n" \
                else ttk.Entry(self, textvariable=v, width=44)
            w.grid(row=i, column=1, padx=6, pady=2); self.vars[k] = v
        ttk.Button(self, text="저장", command=self.ok).grid(row=len(FIELDS), column=0, columnspan=2, pady=8)

    def ok(self):
        r = self.row
        for k, _, t in FIELDS:
            v = self.vars[k].get().strip()
            r[k] = (int(num(v)) if k == "y" and num(v) is not None else num(v)) if t == "n" else v
        if not r.get("name"):
            return messagebox.showwarning("확인", "사업명을 입력하세요.", parent=self)
        r["y"] = r.get("y") or dt.date.today().year; r["area"] = r.get("area") or 0; r["fee"] = r.get("fee") or 0
        if not r.get("id"):
            r["id"] = max([x["id"] for x in self.app.rows] + [0]) + 1; self.app.rows.append(r)
        self.app.commit(); self.destroy()


class App:
    def __init__(self):
        self.rows = load(); self.fs = 11
        self.root = tk.Tk(); self.root.title("지적확정측량 내역 관리"); self.root.geometry("1280x720")
        self.year = tk.StringVar(master=self.root, value="전체"); self.q = tk.StringVar(master=self.root)
        self.font = tkfont.nametofont("TkDefaultFont"); self.style = ttk.Style()
        top = ttk.Frame(self.root); top.pack(fill="x", padx=8, pady=6)
        for t, c in [("+ 내역 추가", lambda: Form(self, {"y": self.cur_year(), "src": "도", "gwan": "사급", "gu": "도내"})),
                     ("통계", self.show_stats), ("CSV 불러오기", self.imp_csv), ("백업 저장", self.backup),
                     ("백업 복원", self.restore), ("인계용 묶음 저장", self.handover), ("글씨 −", lambda: self.zoom(-1)),
                     ("글씨 +", lambda: self.zoom(1))]:
            ttk.Button(top, text=t, command=c).pack(side="left", padx=2)
        self.sumlbl = ttk.Label(self.root, font=("Malgun Gothic", 12, "bold"), foreground="#1f5fa8")
        self.sumlbl.pack(fill="x", padx=10)
        bar = ttk.Frame(self.root); bar.pack(fill="x", padx=8, pady=4)
        ttk.Label(bar, text="연도").pack(side="left")
        self.cb = ttk.Combobox(bar, textvariable=self.year, width=8, state="readonly"); self.cb.pack(side="left", padx=4)
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        ttk.Label(bar, text="검색").pack(side="left", padx=(10, 0))
        ttk.Entry(bar, textvariable=self.q, width=30).pack(side="left", padx=4)
        self.q.trace_add("write", lambda *a: self.refresh())
        cols = [("no", "번호", 70), ("name", "사업명", 380), ("gwan", "공사", 50), ("date", "검사일", 100), ("co", "측량업체", 160),
                ("gu", "구분", 50), ("bf", "종전", 55), ("af", "확정", 55), ("area", "면적(㎡)", 100), ("fee", "수수료(원)", 110),
                ("src", "주체", 50)]
        self.tv = ttk.Treeview(self.root, columns=[c[0] for c in cols], show="headings")
        for k, lab, w in cols:
            self.tv.heading(k, text=lab); self.tv.column(k, width=w, anchor="e" if k in ("bf", "af", "area", "fee") else "w")
        sb = ttk.Scrollbar(self.root, command=self.tv.yview); self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y"); self.tv.pack(fill="both", expand=True, padx=(8, 0), pady=(0, 8))
        self.tv.tag_configure("odd", background="#eef3f9"); self.tv.tag_configure("x", foreground="#999")
        self.tv.bind("<Double-1>", lambda e: self.edit()); self.tv.bind("<Delete>", lambda e: self.delete())
        ttk.Label(self.root, text="더블클릭: 수정 / Delete 키: 삭제   ·   데이터 위치: " + DATA, foreground="#666").pack(anchor="w", padx=8)
        self.zoom(0); self.refresh(); self.root.mainloop()

    def cur_year(self):
        return int(self.year.get()) if self.year.get().isdigit() else dt.date.today().year

    def years(self):
        return sorted({int(r["y"]) for r in self.rows})

    def commit(self):
        save(self.rows); self.refresh()

    def zoom(self, d):
        self.fs = max(8, min(22, self.fs + d)); self.font.configure(size=self.fs)
        self.style.configure("Treeview", font=("Malgun Gothic", self.fs), rowheight=int(self.fs * 2.1))
        self.style.configure("Treeview.Heading", font=("Malgun Gothic", self.fs, "bold"))

    def refresh(self):
        self.cb["values"] = ["전체"] + [str(y) for y in self.years()]
        s = stats(self.rows, self.year.get()); q = self.q.get().strip().lower()
        self.sumlbl.config(text=f"지구 {s['all'][0]}개  |  면적 {fmt(s['all'][1])}천㎡  |  수수료 {fmt(s['all'][2])}백만원  |  "
                                f"관급 {s['gw'][0]}개  |  도내 {s['in'][0]}개 (LX공사 {s['lx'][0]})  |  도외 {s['out'][0]}개")
        self.tv.delete(*self.tv.get_children()); n = 0
        for r in self.rows:
            if (self.year.get() != "전체" and str(r["y"]) != self.year.get()) or (q and q not in ((r.get("name") or "") + (r.get("co") or "")).lower()):
                continue
            tags = ("odd",) if n % 2 else (); tags += ("x",) if not r.get("fee") else (); n += 1
            self.tv.insert("", "end", iid=str(r["id"]), tags=tags, values=(f"{str(r['y'])[-2:]}-{r.get('no', '')}", r.get("name", ""),
                           r.get("gwan", ""), r.get("date", ""), r.get("co", ""), r.get("gu", ""), fmt(r.get("bf"), 0), fmt(r.get("af"), 0),
                           fmt(r.get("area")), fmt(r.get("fee"), 0), r.get("src", "")))

    def sel(self):
        s = self.tv.selection()
        return next((r for r in self.rows if str(r["id"]) == s[0]), None) if s else None

    def edit(self):
        r = self.sel()
        if r: Form(self, r)

    def delete(self):
        r = self.sel()
        if r and messagebox.askyesno("삭제", "선택한 내역을 삭제할까요?\n" + r.get("name", "")):
            self.rows.remove(r); self.commit()

    def imp_csv(self):
        p = filedialog.askopenfilename(filetypes=[("CSV", "*.csv")])
        if not p: return
        try:
            try: txt = open(p, encoding="utf-8-sig").read()
            except UnicodeDecodeError: txt = open(p, encoding="cp949").read()
            R = list(csv.reader(txt.splitlines())); H = [ALIAS.get(h.replace(" ", "")) for h in R[0]]
            if "name" not in H: raise ValueError
        except Exception:
            return messagebox.showerror("오류", "CSV 첫 줄에 '사업명' 열이 있어야 합니다.")
        m, n = max([x["id"] for x in self.rows] + [0]), 0
        for c in R[1:]:
            if not any(v.strip() for v in c): continue
            m += 1; o = {"id": m, "y": self.cur_year(), "src": "도", "gwan": "사급", "gu": "도내", "area": 0, "fee": 0}
            for k, v in zip(H, c):
                if k: o[k] = (num(v) if k != "y" else int(num(v) or o["y"])) if k in ("y", "bf", "af", "area", "fee") else ("관급" if k == "gwan" and v.strip() == "관급" else ("사급" if k == "gwan" else v.strip()))
            self.rows.append(o); n += 1
        self.commit(); messagebox.showinfo("완료", f"{n}건을 불러왔습니다.")

    def backup(self):
        p = filedialog.asksaveasfilename(defaultextension=".json", initialfile="확정측량_백업_" + dt.date.today().strftime("%Y%m%d") + ".json")
        if p: shutil.copy(DATA, p); messagebox.showinfo("완료", "백업을 저장했습니다.\n" + p)

    def restore(self):
        p = filedialog.askopenfilename(filetypes=[("백업", "*.json")])
        if not p: return
        try: a = json.load(open(p, encoding="utf-8")); assert isinstance(a, list)
        except Exception: return messagebox.showerror("오류", "올바른 백업 파일이 아닙니다.")
        if messagebox.askyesno("복원", f"현재 데이터를 백업 파일({len(a)}건)로 바꿀까요?\n(바꾸기 전 상태도 backup 폴더에 자동 보관됩니다)"):
            self.rows = a; self.commit()

    def handover(self):
        p = filedialog.asksaveasfilename(defaultextension=".zip", initialfile="확정측량관리_인계용.zip")
        if not p: return
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.write(sys.executable, "확정측량관리.exe") if FROZEN else z.write(os.path.abspath(__file__), "확정측량관리.py"); z.write(DATA, "data.json")
            for f in ("설치_및_실행.bat", "사용설명서.txt"):
                if os.path.exists(os.path.join(APP_DIR, f)): z.write(os.path.join(APP_DIR, f), f)
            z.writestr("인계안내.txt", ("1) 압축을 풀고 확정측량관리.exe 실행\n2)" if FROZEN else "1) 압축을 풀고 설치_및_실행.bat 실행\n2)")+" 처음 실행 후 data.json 을 [문서]\\확정측량관리 폴더에 덮어쓰기\n")
        messagebox.showinfo("완료", "프로그램과 데이터를 함께 묶어 저장했습니다.\n" + p)

    def show_stats(self):
        w = tk.Toplevel(self.root); w.title("지적확정측량 시장 비교표"); w.geometry("1000x380"); ys = [str(y) for y in self.years()]
        a = tk.StringVar(master=w, value=ys[-2] if len(ys) > 1 else ys[0]); b = tk.StringVar(master=w, value=ys[-1]); bar = ttk.Frame(w); bar.pack(fill="x", padx=8, pady=6)
        ttk.Label(bar, text="비교연도").pack(side="left")
        for v in (a, b): ttk.Combobox(bar, textvariable=v, values=ys, width=7, state="readonly").pack(side="left", padx=4)
        tv = ttk.Treeview(w, show="headings", height=8); tv.pack(fill="both", expand=True, padx=8)

        def draw(*_):
            head, body = compare(self.rows, a.get(), b.get()); ids = [f"c{i}" for i in range(len(head))]; tv["columns"] = ids
            for i, h in zip(ids, head): tv.heading(i, text=h); tv.column(i, width=170 if i == "c0" else 110, anchor="w" if i == "c0" else "e")
            tv.delete(*tv.get_children()); [tv.insert("", "end", values=[r[0]] + [fmt(v) for v in r[1:]]) for r in body]
            return head, body

        def out(kind):
            head, body = draw()
            p = filedialog.asksaveasfilename(defaultextension="." + kind, initialfile=f"확정측량_비교표_{a.get()}_{b.get()}.{kind}")
            if not p: return
            try: (export_xlsx if kind == "xlsx" else export_docx)(p, head, body); messagebox.showinfo("완료", p, parent=w)
            except ImportError: messagebox.showerror("설치 필요", "설치_및_실행.bat 을 한 번 실행해 주세요. (openpyxl, python-docx 설치)", parent=w)

        for t, k in (("엑셀로 저장", "xlsx"), ("워드로 저장", "docx")): ttk.Button(bar, text=t, command=lambda k=k: out(k)).pack(side="left", padx=4)
        for v in (a, b): v.trace_add("write", draw)
        draw()


if __name__ == "__main__":
    App()
