# -*- coding: utf-8 -*-
"""초과근무 도우미 (국공립 아라캐슬 어린이집)
월별 출근부 PDF → 자동 입력 → 근무내용·근로명령사유 작성 → 서류(PDF·워드) 만들기
실행: pythonw app.py   (바탕화면 '초과근무 도우미' 아이콘)
"""
import os, sys, glob, shutil, subprocess, threading, datetime, re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from collections import OrderedDict
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import make_docs as md   # 시간·날짜 변환, 설정 읽기 재사용

PY = os.path.join(os.path.dirname(sys.executable), "python.exe")
if not os.path.exists(PY):
    PY = sys.executable
UI = ("맑은 고딕", 10)
UIB = ("맑은 고딕", 10, "bold")
TITLE = ("맑은 고딕", 15, "bold")
ACC = "#c9581a"


def run_script(args):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    p = subprocess.run([PY] + args, capture_output=True, cwd=ROOT, env=env,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    out = p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace")
    return p.returncode, out


def month_files():
    res = []
    for f in glob.glob(os.path.join(ROOT, "결과", "*", "*입력표.xlsx")):
        b = os.path.basename(f)
        if b.startswith("~$") or "_이전_" in b:
            continue
        m = re.match(r"(\d{4})년 (\d{1,2})월", os.path.basename(os.path.dirname(f)))
        if m:
            res.append(((int(m.group(1)), int(m.group(2))), os.path.basename(os.path.dirname(f)), f))
    return sorted(res, reverse=True)


def hours(m):
    h = m / 60
    return f"{int(h)}시간" if h == int(h) else f"{h:g}시간"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("초과근무 도우미 - 국공립 아라캐슬 어린이집")
        self.geometry("1180x760")
        self.minsize(980, 620)
        ico = os.path.join(HERE, "app.ico")
        if os.path.exists(ico):
            try:
                self.iconbitmap(ico)
            except Exception:
                pass
        st = ttk.Style(self)
        try:
            st.theme_use("vista")
        except Exception:
            pass
        st.configure(".", font=UI)
        st.configure("Treeview", rowheight=28, font=UI)
        st.configure("Treeview.Heading", font=UIB)
        st.configure("Big.TButton", font=("맑은 고딕", 11, "bold"), padding=8)
        st.configure("TNotebook.Tab", font=UIB, padding=(14, 6))
        self.path = None
        self.rows, self.reasons = [], {}
        self.staff, self.conf = md.load_settings()
        self.dirty = False
        self.build()
        self.refresh_months()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    # ------------------------------------------------------------ 화면
    def build(self):
        top = ttk.Frame(self, padding=(14, 12, 14, 6))
        top.pack(fill="x")
        ttk.Label(top, text="초과근무 도우미", font=TITLE).pack(side="left")
        ttk.Label(top, text="   월 선택").pack(side="left")
        self.month_cb = ttk.Combobox(top, state="readonly", width=14, font=UI)
        self.month_cb.pack(side="left", padx=6)
        self.month_cb.bind("<<ComboboxSelected>>", lambda e: self.pick_month())
        ttk.Button(top, text="＋ 새 달: 출근부 PDF 불러오기", command=self.new_month).pack(side="left", padx=10)
        ttk.Button(top, text="교직원 설정", command=lambda: self.open(md.SETTINGS)).pack(side="right")
        ttk.Button(top, text="입력표 엑셀로 열기", command=lambda: self.open(self.path)).pack(side="right", padx=6)

        self.info = ttk.Label(self, text="", padding=(16, 0), foreground="#555")
        self.info.pack(fill="x")

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=12, pady=8)
        self.tab_list = self.make_list_tab()
        self.tab_rsn = self.make_reason_tab()
        self.tab_lg = self.make_ledger_tab()
        self.tab_docs = self.make_docs_tab()

        bot = ttk.Frame(self, padding=(14, 4, 14, 12))
        bot.pack(fill="x")
        self.prog = ttk.Progressbar(bot, mode="indeterminate", length=160)
        self.prog.pack(side="left")
        self.status = ttk.Label(bot, text="", padding=(10, 0))
        self.status.pack(side="left", fill="x", expand=True)
        self.make_btn = ttk.Button(bot, text="저장하고 서류 만들기", style="Big.TButton", command=self.save_and_make)
        self.make_btn.pack(side="right")

    def tree(self, parent, cols, widths, anchors=None):
        fr = ttk.Frame(parent)
        fr.pack(fill="both", expand=True)
        tv = ttk.Treeview(fr, columns=cols, show="headings", selectmode="extended")
        for c, w in zip(cols, widths):
            tv.heading(c, text=c)
            tv.column(c, width=w, anchor=(anchors or {}).get(c, "center"), stretch=c in ("근무내용", "근로명령사유", "확인필요", "초과근로대상자"))
        sb = ttk.Scrollbar(fr, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        tv.tag_configure("warn", background="#FFF2CC")
        tv.tag_configure("err", background="#F8CBAD")
        tv.tag_configure("off", foreground="#9a9a9a")
        return tv

    def make_list_tab(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text="① 초과근무 목록 · 근무내용")
        ttk.Label(f, text="근무내용은 초과근무명령부·일지에 들어갑니다. 근무내용 칸을 더블클릭해 입력하고, 포함 칸을 더블클릭하면 O/X가 바뀝니다. "
                          "노란 줄은 출근부 비고와 근태형태가 달라 확인이 필요한 줄입니다.", wraplength=950, foreground="#444").pack(anchor="w", pady=(0, 6))
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="선택한 줄의 근무내용:").pack(side="left")
        self.bulk_job = ttk.Entry(bar, width=40, font=UI)
        self.bulk_job.pack(side="left", padx=6)
        ttk.Button(bar, text="한꺼번에 넣기", command=self.bulk_set_job).pack(side="left")
        ttk.Label(bar, text="  (Ctrl/Shift+클릭으로 여러 줄 선택)", foreground="#777").pack(side="left")
        tv = self.tree(f, ("날짜", "성명", "초과시간대", "시간", "출근부 비고", "근무내용", "포함", "확인필요"),
                       (100, 80, 120, 70, 100, 260, 50, 330), {"근무내용": "w", "확인필요": "w"})
        tv.bind("<Double-1>", self.on_list_dbl)
        self.lv = tv
        return f

    def make_reason_tab(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text="② 근로명령사유")
        ttk.Label(f, text="초과근로명령서는 같은 날짜·같은 시간대마다 1장씩 만들어집니다. 근로명령사유 칸을 더블클릭해 장마다 사유를 쓰세요.",
                  foreground="#444").pack(anchor="w", pady=(0, 6))
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="선택한 명령서의 사유:").pack(side="left")
        self.bulk_rsn = ttk.Entry(bar, width=60, font=UI)
        self.bulk_rsn.pack(side="left", padx=6)
        ttk.Button(bar, text="한꺼번에 넣기", command=self.bulk_set_reason).pack(side="left")
        tv = self.tree(f, ("날짜", "초과시간대", "초과근로대상자", "근로명령사유"), (100, 200, 280, 540),
                       {"초과근로대상자": "w", "근로명령사유": "w"})
        tv.bind("<Double-1>", self.on_reason_dbl)
        self.rv = tv
        return f

    def make_ledger_tab(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text="③ 초과근무대장")
        ttk.Label(f, text="교사별 총근무시간은 ① 목록(포함=O)을 바탕으로 자동 계산됩니다.", foreground="#444").pack(anchor="w", pady=(0, 6))
        self.gv = self.tree(f, ("순번", "직책", "성명", "횟수", "총근무시간"), (60, 140, 140, 80, 160))
        return f

    def make_docs_tab(self):
        f = ttk.Frame(self.nb, padding=16)
        self.nb.add(f, text="④ 서류 보기 · 인쇄")
        ttk.Label(f, text="[저장하고 서류 만들기]를 누르면 아래 서류가 새로 만들어집니다. (PDF는 인쇄용, 같은 이름의 워드 파일은 직접 수정용)",
                  foreground="#444").pack(anchor="w", pady=(0, 12))
        self.doc_btns = ttk.Frame(f)
        self.doc_btns.pack(anchor="w", fill="x")
        items = [("전체 인쇄용 PDF (원 보관)", "0_전체 인쇄용.pdf"), ("초과근로명령서 폴더", "1_초과근로명령서"),
                 ("초과근무명령부 폴더", "2_초과근무명령부"), ("초과근무일지 폴더", "3_초과근무일지"),
                 ("초과근무대장 폴더", "4_초과근무대장"), ("이 달 교사별 서명용 폴더", "5_교사별"), ("이 달 결과 폴더 전체", "")]
        for i, (label, rel) in enumerate(items):
            b = ttk.Button(self.doc_btns, text=label, width=30, command=lambda r=rel: self.open_out(r))
            b.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 12), pady=5)
        ttk.Separator(f).pack(fill="x", pady=14)
        ttk.Button(f, text="교사별 폴더 (선생님별·달별 모아 보기)", width=40,
                   command=lambda: self.open(os.path.join(ROOT, "결과", "교사별"))).pack(anchor="w")
        ttk.Label(f, text="\n출력 후: 초과근무명령부·일지의 근무자 칸에 선생님 서명 → 원장 결재", foreground="#444").pack(anchor="w")
        return f

    # ------------------------------------------------------------ 달 불러오기
    def refresh_months(self, select=None):
        self.months = month_files()
        self.month_cb["values"] = [m[1] for m in self.months]
        if not self.months:
            self.info.config(text="아직 만든 달이 없습니다. [＋ 새 달: 출근부 PDF 불러오기]로 시작하세요.")
            return
        idx = 0
        if select:
            for i, m in enumerate(self.months):
                if os.path.normcase(m[2]) == os.path.normcase(select):
                    idx = i
        self.month_cb.current(idx)
        self.pick_month(force=True)

    def pick_month(self, force=False):
        if not force and self.dirty and not messagebox.askyesno("저장 안 됨", "고친 내용을 저장하지 않았습니다. 버리고 다른 달을 열까요?"):
            self.month_cb.set(os.path.basename(os.path.dirname(self.path)))
            return
        self.load(self.months[self.month_cb.current()][2])

    def load(self, path):
        self.path = path
        try:
            wb = load_workbook(path)
        except PermissionError:
            messagebox.showwarning("열 수 없음", "입력표가 엑셀에서 열려 있습니다. 엑셀을 닫고 다시 선택하세요.")
            return
        ws = wb["초과근무목록"]
        head = [str(c.value or "").split("\n")[0].strip() for c in ws[1]]
        col = lambda n: next((i for i, h in enumerate(head) if h.startswith(n)), None)
        c = {k: col(k) for k in ("날짜", "성명", "초과시작", "초과종료", "출근부 비고", "근무내용", "포함", "확인필요")}
        self.cols = c
        self.rows = []
        for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not r or not r[c["날짜"]] or not r[c["성명"]]:
                continue
            g = lambda k: (r[c[k]] if c[k] is not None and c[k] < len(r) else None)
            self.rows.append({"row": i, "date": md.to_date(g("날짜")), "name": str(g("성명")).strip(),
                              "s": md.to_hm(g("초과시작")), "e": md.to_hm(g("초과종료")), "memo": g("출근부 비고") or "",
                              "job": g("근무내용") or "", "inc": str(g("포함") or "").strip().upper(), "note": g("확인필요") or ""})
        self.reasons = {}
        if "근로명령사유" in wb.sheetnames:
            for r in wb["근로명령사유"].iter_rows(min_row=2, values_only=True):
                if r and r[0] and r[1] and r[2] and len(r) > 4 and r[4]:
                    self.reasons[(md.to_date(r[0]), md.to_hm(r[1]), md.to_hm(r[2]))] = str(r[4])
        wb.close()
        self.dirty = False
        self.render_all()
        n = sum(1 for x in self.rows if x["inc"] == "O")
        chk = sum(1 for x in self.rows if x["note"])
        self.info.config(text=f"{os.path.basename(os.path.dirname(path))} · 초과근무 {n}건 · 총 {hours(self.total())}"
                              + (f" · 확인 필요 {chk}건 (노란 줄)" if chk else "") + f"   [{path}]")
        self.set_status("")

    def total(self):
        return sum(md.mins(x["e"]) - md.mins(x["s"]) for x in self.rows if x["inc"] == "O" and x["s"] and x["e"])

    # ------------------------------------------------------------ 표 그리기
    def groups(self):
        g = OrderedDict()
        for x in sorted(self.rows, key=lambda x: (x["date"], x["s"] == md.SPLIT_START, x["s"], x["name"])):
            if x["inc"] == "O" and x["s"] and x["e"]:
                g.setdefault((x["date"], x["s"], x["e"]), []).append(x["name"])
        return g

    def render_all(self):
        WD = "월화수목금토일"
        self.lv.delete(*self.lv.get_children())
        for k, x in enumerate(self.rows):
            m = md.mins(x["e"]) - md.mins(x["s"]) if x["s"] and x["e"] else 0
            tag = "off" if x["inc"] != "O" else ("err" if not m else ("warn" if x["note"] else ""))
            self.lv.insert("", "end", iid=str(k), tags=(tag,), values=(
                f"{x['date'].month}.{x['date'].day}({WD[x['date'].weekday()]})", x["name"],
                f"{x['s']}~{x['e']}" if m else "(시간 없음)", hours(m) if m else "", x["memo"], x["job"], x["inc"], x["note"]))
        self.rv.delete(*self.rv.get_children())
        self.rkeys = []
        for (d, s, e), names in self.groups().items():
            self.rkeys.append((d, s, e))
            self.rv.insert("", "end", iid=str(len(self.rkeys) - 1), values=(
                f"{d.month}.{d.day}({WD[d.weekday()]})", f"{s}~{e}" + ("  (16:30 별도)" if s == md.SPLIT_START else ""),
                ", ".join(names), self.reasons.get((d, s, e), self.conf["근로명령사유"])))
        self.gv.delete(*self.gv.get_children())
        tot = OrderedDict()
        for nm in self.staff:
            tot[nm] = [0, 0]
        for x in self.rows:
            if x["inc"] == "O" and x["s"] and x["e"]:
                tot.setdefault(x["name"], [0, 0])
                tot[x["name"]][0] += md.mins(x["e"]) - md.mins(x["s"])
                tot[x["name"]][1] += 1
        i = 0
        for nm, (m, n) in tot.items():
            if n:
                i += 1
                self.gv.insert("", "end", values=(i, self.staff.get(nm, {}).get("직책", ""), nm, f"{n}회", hours(m)))
        self.gv.insert("", "end", values=("", "", "합계", f"{sum(v[1] for v in tot.values())}회", hours(sum(v[0] for v in tot.values()))))

    # ------------------------------------------------------------ 편집
    def edit_cell(self, tv, iid, colname, value, on_done):
        x, y, w, h = tv.bbox(iid, colname)
        ent = ttk.Entry(tv, font=UI)
        ent.insert(0, value)
        ent.select_range(0, "end")
        ent.place(x=x, y=y, width=max(w, 200), height=h)
        ent.focus_set()

        def finish(save):
            if save:
                on_done(ent.get().strip())
            ent.destroy()
        ent.bind("<Return>", lambda e: finish(True))
        ent.bind("<Escape>", lambda e: finish(False))
        ent.bind("<FocusOut>", lambda e: finish(True))

    def on_list_dbl(self, ev):
        iid, col = self.lv.identify_row(ev.y), self.lv.identify_column(ev.x)
        if not iid:
            return
        name = self.lv["columns"][int(col[1:]) - 1]
        x = self.rows[int(iid)]
        if name == "포함":
            x["inc"] = "X" if x["inc"] == "O" else "O"
            self.changed()
        elif name == "근무내용":
            def done(v):
                x["job"] = v
                self.changed()
            self.edit_cell(self.lv, iid, "근무내용", x["job"], done)

    def on_reason_dbl(self, ev):
        iid, col = self.rv.identify_row(ev.y), self.rv.identify_column(ev.x)
        if not iid:
            return
        key = self.rkeys[int(iid)]

        def done(v):
            self.reasons[key] = v or self.conf["근로명령사유"]
            self.changed()
        self.edit_cell(self.rv, iid, "근로명령사유", self.reasons.get(key, self.conf["근로명령사유"]), done)

    def bulk_set_job(self):
        v, sel = self.bulk_job.get().strip(), self.lv.selection()
        if not sel or not v:
            messagebox.showinfo("근무내용", "표에서 줄을 고르고 근무내용을 적은 뒤 누르세요.")
            return
        for iid in sel:
            self.rows[int(iid)]["job"] = v
        self.changed()

    def bulk_set_reason(self):
        v, sel = self.bulk_rsn.get().strip(), self.rv.selection()
        if not sel or not v:
            messagebox.showinfo("근로명령사유", "표에서 명령서를 고르고 사유를 적은 뒤 누르세요.")
            return
        for iid in sel:
            self.reasons[self.rkeys[int(iid)]] = v
        self.changed()

    def changed(self):
        sel_l, sel_r = self.lv.selection(), self.rv.selection()
        self.dirty = True
        self.render_all()
        for s in sel_l:
            if self.lv.exists(s):
                self.lv.selection_add(s)
        for s in sel_r:
            if self.rv.exists(s):
                self.rv.selection_add(s)
        self.set_status("고친 내용이 있습니다. [저장하고 서류 만들기]를 누르세요.")

    # ------------------------------------------------------------ 저장 · 서류
    def save(self):
        wb = load_workbook(self.path)
        ws = wb["초과근무목록"]
        cj, ci = self.cols["근무내용"], self.cols["포함"]
        for x in self.rows:
            ws.cell(row=x["row"], column=cj + 1).value = x["job"]
            ws.cell(row=x["row"], column=ci + 1).value = x["inc"]
        if "근로명령사유" in wb.sheetnames:
            wr = wb["근로명령사유"]
            if wr.max_row > 1:
                wr.delete_rows(2, wr.max_row)
        else:
            wr = wb.create_sheet("근로명령사유")
            wr.append(["날짜", "초과시작", "초과종료", "초과근로대상자", "근로명령사유"])
        for (d, s, e), names in self.groups().items():
            wr.append([d.isoformat(), s, e, ", ".join(names), self.reasons.get((d, s, e), self.conf["근로명령사유"])])
        wb.save(self.path)
        self.dirty = False

    def busy(self, on, msg=""):
        self.make_btn.state(["disabled"] if on else ["!disabled"])
        if on:
            self.prog.start(12)
        else:
            self.prog.stop()
        self.set_status(msg)

    def set_status(self, t):
        self.status.config(text=t)

    def save_and_make(self):
        if not self.path:
            return
        try:
            self.save()
        except PermissionError:
            messagebox.showwarning("저장 안 됨", "입력표가 엑셀에서 열려 있습니다. 엑셀을 닫고 다시 누르세요.")
            return
        self.busy(True, "서류를 만드는 중입니다… (1~2분)")
        threading.Thread(target=self._make, daemon=True).start()

    def _make(self):
        code, out = run_script([os.path.join(HERE, "make_docs.py"), self.path, "--no-open"])
        self.after(0, lambda: self._made(code, out))

    def _made(self, code, out):
        self.busy(False)
        locked = "열려 있어서" in out
        if code != 0:
            messagebox.showerror("서류 만들기 실패", out[-1500:])
            self.set_status("서류를 만들지 못했습니다.")
            return
        done = [l for l in out.splitlines() if l.startswith("완료")]
        self.set_status((done[0] if done else "완료") + " · 서류를 새로 만들었습니다." + ("  (열려 있던 파일 일부는 못 바꿈)" if locked else ""))
        if locked:
            messagebox.showwarning("일부 파일", "PDF/워드 보기 창에 열려 있던 파일은 새로 저장하지 못했습니다.\n창을 닫고 다시 누르세요.\n\n" + out[-800:])
        self.nb.select(self.tab_docs)

    def new_month(self):
        pdf = filedialog.askopenfilename(title="월별 출근부 PDF 선택", filetypes=[("PDF", "*.pdf")],
                                         initialdir=os.path.join(ROOT, "출근부넣기"))
        if not pdf:
            return
        inbox = os.path.join(ROOT, "출근부넣기")
        os.makedirs(inbox, exist_ok=True)
        dst = os.path.join(inbox, os.path.basename(pdf))
        if os.path.normcase(os.path.abspath(pdf)) != os.path.normcase(os.path.abspath(dst)):
            shutil.copy2(pdf, dst)
        self.busy(True, "출근부를 읽는 중입니다… (약 1분)")
        threading.Thread(target=self._read, args=(dst,), daemon=True).start()

    def _read(self, pdf):
        code, out = run_script([os.path.join(HERE, "read_attendance.py"), pdf, "--no-open"])
        path = next((l.strip() for l in out.splitlines() if l.strip().endswith("입력표.xlsx")), None)
        if code == 0 and path:
            code2, out2 = run_script([os.path.join(HERE, "make_docs.py"), path, "--no-open"])
            out += "\n" + out2
        self.after(0, lambda: self._read_done(code, out, path))

    def _read_done(self, code, out, path):
        self.busy(False)
        if code != 0 or not path:
            messagebox.showerror("출근부 읽기 실패", out[-1500:])
            return
        self.refresh_months(select=path)
        summary = [l for l in out.splitlines() if l.startswith("완료") or "※" in l or "보관했습니다" in l]
        messagebox.showinfo("자동 입력 완료", "\n".join(summary) + "\n\n① 목록에서 근무내용, ② 에서 근로명령사유를 확인·작성한 뒤\n[저장하고 서류 만들기]를 누르세요.")
        self.nb.select(self.tab_list)

    # ------------------------------------------------------------ 열기
    def open(self, p):
        if p and os.path.exists(p):
            os.startfile(p)
        else:
            messagebox.showinfo("없음", "아직 만들어지지 않았습니다.")

    def open_out(self, rel):
        if not self.path:
            return
        self.open(os.path.join(os.path.dirname(self.path), rel) if rel else os.path.dirname(self.path))

    def on_close(self):
        if self.dirty and not messagebox.askyesno("저장 안 됨", "고친 내용을 저장하지 않았습니다. 그냥 닫을까요?"):
            return
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
