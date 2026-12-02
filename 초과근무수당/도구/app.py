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
EDGE = next((e for e in (os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
                         os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"))
             if os.path.exists(e)), None)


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


PREF = os.path.join(HERE, "app_settings.json")


def load_pref(k, default):
    import json
    try:
        return json.load(open(PREF, encoding="utf-8")).get(k, default)
    except Exception:
        return default


def save_pref(k, v):
    import json
    try:
        d = json.load(open(PREF, encoding="utf-8"))
    except Exception:
        d = {}
    d[k] = v
    json.dump(d, open(PREF, "w", encoding="utf-8"), ensure_ascii=False)


def onedrive_dir():
    for p in (os.environ.get("OneDrive"), os.environ.get("OneDriveConsumer"), os.path.expanduser("~/OneDrive")):
        if p and os.path.isdir(p):
            return p
    return None


def phone_root(od):
    return os.path.join(od, "초과근무 서류") if od else None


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
        self.stale = False          # 고친 뒤 아직 서류(PDF)를 다시 만들지 않음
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
        ttk.Button(top, text="초과근무일지 보기 (최근 달까지 누적 전체)", command=self.open_journal_all).pack(side="left")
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
        self.prog = ttk.Progressbar(bot, mode="indeterminate", length=160)   # 작업 중에만 보임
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
            tv.column(c, width=w, anchor=(anchors or {}).get(c, "center"), stretch=c in ("근무내용", "명령 사유", "확인필요", "초과근로대상자"))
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
        self.nb.add(f, text="① 초과근무명령부 · 근무내용")
        ttk.Label(f, text="근무내용은 ②에서 일자·시간대별로 적은 명령 사유가 자동으로 들어갑니다(↳ 표시). 특정 줄만 다르면 근무내용 칸을 더블클릭해 따로 적으세요. "
                          "포함 칸을 더블클릭하면 O/X가 바뀝니다. 노란 줄은 출근부 비고와 근태형태가 달라 확인이 필요한 줄입니다.", wraplength=950, foreground="#444").pack(anchor="w", pady=(0, 6))
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="선택한 줄의 근무내용:").pack(side="left")
        self.bulk_job = ttk.Entry(bar, width=40, font=UI)
        self.bulk_job.pack(side="left", padx=6)
        ttk.Button(bar, text="한꺼번에 넣기", command=self.bulk_set_job).pack(side="left")
        ttk.Button(bar, text="선택 줄 삭제", command=self.delete_rows).pack(side="right")
        ttk.Button(bar, text="＋ 줄 추가", command=self.add_row).pack(side="right", padx=6)
        ttk.Label(f, text="초과시간대 칸을 더블클릭하면 시간을 고칠 수 있습니다 (예: 18:00~19:30).  (Ctrl/Shift+클릭으로 여러 줄 선택)",
                  foreground="#777").pack(anchor="w", pady=(0, 4))
        tv = self.tree(f, ("날짜", "성명", "초과시간대", "시간", "출근부 비고", "근무내용", "포함", "확인필요"),
                       (100, 80, 120, 70, 100, 260, 50, 330), {"근무내용": "w", "확인필요": "w"})
        tv.bind("<Double-1>", self.on_list_dbl)
        self.lv = tv
        return f

    def make_reason_tab(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text="② 명령 사유 (일자·시간대별)")
        ttk.Label(f, text="①의 명령부를 보고 일자·시간대마다(초과근로명령서 1장마다) 명령 사유를 적습니다. 적은 내용이 그 명령서의 근로명령사유와, "
                          "그 시간대 선생님들의 명령부·일지 근무내용에 똑같이 자동으로 들어갑니다. 사유를 한 줄에 적으면 비어 있는 다른 모든 줄에도 같은 사유가 자동으로 들어갑니다(이미 적은 줄은 그대로).", wraplength=950,
                  foreground="#444").pack(anchor="w", pady=(0, 6))
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="선택한 줄의 사유:").pack(side="left")
        self.bulk_rsn = ttk.Entry(bar, width=60, font=UI)
        self.bulk_rsn.pack(side="left", padx=6)
        ttk.Button(bar, text="선택한 줄에 넣기", command=self.bulk_set_reason).pack(side="left")
        ttk.Button(bar, text="모든 줄에 같은 사유", command=self.set_all_reasons).pack(side="left", padx=6)
        tv = self.tree(f, ("날짜", "시간대", "초과근로대상자", "명령 사유", "구분"), (100, 130, 300, 520, 60),
                       {"초과근로대상자": "w", "명령 사유": "w"})
        tv.tag_configure("auto", foreground="#8a8a8a")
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
        ttk.Label(f, text="[저장하고 서류 만들기]를 누르면 아래 서류가 새로 만들어집니다. "
                          "(PDF는 인쇄용, 같은 이름의 워드 파일은 직접 수정용)", wraplength=950,
                  foreground="#444").pack(anchor="w", pady=(0, 4))
        self.jinfo = ttk.Label(f, text="", font=UIB, foreground=ACC, wraplength=950)
        self.jinfo.pack(anchor="w", pady=(0, 12))
        ttk.Button(f, text="초과근무일지 보기 — 9월부터 가장 최근 달까지 모든 선생님 누적 (누르기만 하면 됨)",
                   style="Big.TButton", command=self.open_journal_all).pack(anchor="w", pady=(0, 10))
        self.doc_btns = ttk.Frame(f)
        self.doc_btns.pack(anchor="w", fill="x")
        items = [("전체 인쇄용 PDF (원 보관)", "0_전체 인쇄용.pdf"), ("초과근로명령서 (전체)", "1_초과근로명령서.pdf"),
                 ("초과근무명령부 (전체)", "2_초과근무명령부.pdf"), ("초과근무일지 (교사별 파일 폴더)", "3_초과근무일지"),
                 ("초과근무대장 (전체)", "4_초과근무대장.pdf"), ("이 달 결과 폴더 전체", "")]
        for i, (label, rel) in enumerate(items):
            b = ttk.Button(self.doc_btns, text=label, width=30, command=lambda r=rel: self.open_out(r))
            b.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 12), pady=5)

        ttk.Separator(f).pack(fill="x", pady=14)
        ttk.Label(f, text="확인하고 인쇄하기", font=UIB).pack(anchor="w")
        pr = ttk.Frame(f)
        pr.pack(anchor="w", pady=6)
        ttk.Button(pr, text="미리보기 (전체 서류)", width=22, command=lambda: self.open_out("0_전체 인쇄용.pdf")).pack(side="left")
        ttk.Button(pr, text="전체 인쇄", width=16, command=lambda: self.print_out("0_전체 인쇄용.pdf")).pack(side="left", padx=8)
        ttk.Button(pr, text="명령부만 인쇄", width=16, command=lambda: self.print_out("2_초과근무명령부.pdf")).pack(side="left")
        ttk.Label(f, text="출력 후: 초과근무명령부·일지의 근무자 칸에 선생님 서명 → 원장 결재", foreground="#444").pack(anchor="w", pady=(4, 0))

        ttk.Separator(f).pack(fill="x", pady=14)
        ttk.Label(f, text="핸드폰과 연동 (OneDrive)", font=UIB).pack(anchor="w")
        self.od = onedrive_dir()
        ph = ttk.Frame(f)
        ph.pack(anchor="w", pady=6)
        self.auto_phone = tk.BooleanVar(value=load_pref("auto_phone", bool(self.od)))
        ttk.Checkbutton(ph, text="서류를 만들 때마다 OneDrive에도 자동 저장", variable=self.auto_phone,
                        command=lambda: save_pref("auto_phone", self.auto_phone.get())).pack(side="left")
        ttk.Button(ph, text="지금 핸드폰으로 보내기", command=self.phone_sync).pack(side="left", padx=10)
        ttk.Button(ph, text="OneDrive 폴더 열기", command=lambda: self.open(phone_root(self.od))).pack(side="left")
        ttk.Label(f, text=("핸드폰의 OneDrive 앱 → '초과근무 서류' 폴더에서 PDF를 보고, 인쇄하고, 카톡으로 보낼 수 있습니다."
                           if self.od else "이 컴퓨터에서 OneDrive를 찾지 못했습니다. OneDrive에 로그인하면 사용할 수 있습니다."),
                  foreground="#444").pack(anchor="w")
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
        if not force and self.dirty and not self.autosave(quiet=False):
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
        c = {k: col(k) for k in ("날짜", "성명", "초과시작", "초과종료", "출근부 비고", "근무내용", "포함", "초과시간", "확인필요")}
        self.cols, self.ncols = c, len(head)
        self.rows = []
        for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not r or not r[c["날짜"]] or not r[c["성명"]]:
                continue
            g = lambda k: (r[c[k]] if c[k] is not None and c[k] < len(r) else None)
            self.rows.append({"row": i, "raw": list(r) + [None] * (len(head) - len(r)),
                              "date": md.to_date(g("날짜")), "name": str(g("성명")).strip(),
                              "s": md.to_hm(g("초과시작")), "e": md.to_hm(g("초과종료")), "memo": g("출근부 비고") or "",
                              "job": "" if (g("근무내용") or "") == self.conf["근무내용"] else (g("근무내용") or ""), "inc": str(g("포함") or "").strip().upper(), "note": g("확인필요") or ""})
        self.reasons = md.read_slot_reasons(wb)     # {(날짜, 시작, 종료): 직접 작성한 사유}
        for (d, s_, e_), v in list(self.reasons.items()):
            if s_ is None:                              # 예전 일자별 사유 → 그날 시간대마다 옮겨 담기
                for key in self.slots():
                    if key[0] == d:
                        self.reasons.setdefault(key, v)
                del self.reasons[(d, s_, e_)]
        wb.close()
        self.dirty = False
        self.render_all()
        n = sum(1 for x in self.rows if x["inc"] == "O")
        chk = sum(1 for x in self.rows if x["note"])
        self.info.config(text=f"{os.path.basename(os.path.dirname(path))} · 초과근무 {n}건 · 총 {hours(self.total())}"
                              + (f" · 확인 필요 {chk}건 (노란 줄)" if chk else "") + f"   [{path}]")
        self.show_journal_range()
        self.set_status("")

    def show_journal_range(self):
        """④ 탭: 이 달 초과근무일지가 몇 월부터 이어지는지 (9월~다음 해 2월까지 한 일지로 누적)"""
        try:
            m = re.search(r"(\d{4})년 (\d{1,2})월", os.path.basename(os.path.dirname(self.path)))
            ym = (int(m.group(1)), int(m.group(2)))
            st = md.journal_from(self.conf, ym)
            have = [f"{k[1]}월" for k, _ in md.month_inputs() if st <= k <= ym]
            end = (st[0] + 1, 2) if st[1] >= 3 else (st[0], 2)
            self.jinfo.config(text=(f"초과근무일지(교사별): {st[0]}년 {st[1]}월 ~ {end[0]}년 2월까지 한 일지로 쭉 이어서 누적 · "
                                    f"이 달 일지에 들어가는 달: {', '.join(have)}"))
        except Exception:
            self.jinfo.config(text="")

    def total(self):
        return sum(md.mins(x["e"]) - md.mins(x["s"]) for x in self.rows if x["inc"] == "O" and x["s"] and x["e"])

    # ------------------------------------------------------------ 표 그리기
    def slots(self):
        """{(날짜, 시작, 종료): [이름…]} — 초과근로명령서 1장 = 1칸 (포함=O 인 줄 기준)"""
        g = OrderedDict()
        for x in sorted(self.rows, key=lambda x: (x["date"], x["s"] or "99", x["e"] or "", x["name"])):
            if x["inc"] == "O" and x["s"] and x["e"]:
                g.setdefault((x["date"], x["s"], x["e"]), []).append(x["name"])
        return g

    def slot_auto(self, key):
        """그 칸을 비워둘 때 명령서에 들어갈 문장 (줄마다 따로 적은 근무내용이 있으면 그것으로)"""
        return md.auto_reason([x["job"] for x in self.rows if (x["date"], x["s"], x["e"]) == key and x["inc"] == "O"], self.conf)

    def inherited(self, x):
        """따로 적지 않은 줄의 근무내용 = 그 일자·시간대의 명령 사유 (비어 있으면 기본 사유)"""
        key = (x["date"], x["s"], x["e"])
        return self.reasons.get(key) or self.slot_auto(key)

    def job_shown(self, x):
        """① 표의 근무내용: 따로 적었으면 그대로, 아니면 ↳ ②의 명령 사유(없으면 기본 사유)"""
        return x["job"] if x["job"] else "↳ " + self.inherited(x)

    def render_all(self):
        WD = "월화수목금토일"
        self.lv.delete(*self.lv.get_children())
        for k, x in enumerate(self.rows):
            m = md.mins(x["e"]) - md.mins(x["s"]) if x["s"] and x["e"] else 0
            tag = "off" if x["inc"] != "O" else ("err" if not m else ("warn" if x["note"] else ""))
            self.lv.insert("", "end", iid=str(k), tags=(tag,), values=(
                f"{x['date'].month}.{x['date'].day}({WD[x['date'].weekday()]})", x["name"],
                f"{x['s']}~{x['e']}" if m else "(시간 없음)", hours(m) if m else "", x["memo"], self.job_shown(x), x["inc"], x["note"]))
        self.rv.delete(*self.rv.get_children())
        sl = self.slots()
        self.rkeys = list(sl)
        for k, key in enumerate(self.rkeys):
            d, s_, e_ = key
            mine = self.reasons.get(key)
            self.rv.insert("", "end", iid=str(k), tags=(() if mine else ("auto",)), values=(
                f"{d.month}.{d.day}({WD[d.weekday()]})", f"{s_}~{e_}", ", ".join(sl[key]),
                mine or self.slot_auto(key), "직접" if mine else "자동"))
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
        elif name == "초과시간대":
            def done_t(v):
                m = re.match(r"\s*(\d{1,2})[:.]?(\d{2})\s*[~\-]\s*(\d{1,2})[:.]?(\d{2})\s*$", v)
                if not m:
                    messagebox.showwarning("시간 형식", "18:00~19:30 처럼 적어 주세요.")
                    return
                s, e = f"{int(m.group(1)):02d}:{m.group(2)}", f"{int(m.group(3)):02d}:{m.group(4)}"
                if md.mins(e) <= md.mins(s):
                    messagebox.showwarning("시간", "끝나는 시각이 시작보다 늦어야 합니다.")
                    return
                old = self.reasons.get((x["date"], x["s"], x["e"]))
                x["s"], x["e"], x["note"], x["time_changed"] = s, e, "", True
                if old and (x["date"], s, e) not in self.reasons:
                    self.reasons[(x["date"], s, e)] = old          # 새 시간대로 사유를 옮김
                if x["inc"] != "O":
                    x["inc"] = "O"
                self.changed()
            self.edit_cell(self.lv, iid, "초과시간대", f"{x['s']}~{x['e']}" if x["s"] else "", done_t)
        elif name == "근무내용":
            def done(v):
                v = v[2:].strip() if v.startswith("↳ ") else v
                x["job"] = "" if (not v or v == self.inherited(x)) else v     # 비우거나 같으면 ②의 사유를 따라감
                self.changed()
            self.edit_cell(self.lv, iid, "근무내용", x["job"] or self.inherited(x), done)

    def on_reason_dbl(self, ev):
        iid, col = self.rv.identify_row(ev.y), self.rv.identify_column(ev.x)
        if not iid:
            return
        key = self.rkeys[int(iid)]

        def done(v):
            if v and v != self.slot_auto(key):
                self.reasons[key] = v
                n = self.fill_empty(v)            # 아직 비어 있는 다른 모든 줄에도 같은 사유
            else:
                self.reasons.pop(key, None)       # 비우면 자동 문장
                n = 0
            self.changed()
            if n:
                self.set_status(f"비어 있던 다른 {n}줄에도 같은 사유를 넣었습니다. 다른 날은 해당 줄만 고치세요.")
        self.edit_cell(self.rv, iid, "명령 사유", self.reasons.get(key) or self.slot_auto(key), done)

    def fill_empty(self, v):
        """사유가 비어 있는(자동) 모든 일자·시간대 줄에 같은 사유를 넣음. 넣은 줄 수를 돌려줌"""
        n = 0
        for k in self.slots():
            if k not in self.reasons:
                self.reasons[k] = v
                n += 1
        return n

    def set_all_reasons(self):
        v = self.bulk_rsn.get().strip()
        if not v:
            messagebox.showinfo("명령 사유", "위 입력칸에 사유를 적은 뒤 누르세요.")
            return
        msg = f"모든 일자·시간대 줄({len(self.slots())}줄)의 사유를 '{v}'(으)로 바꿀까요?" + chr(10) + "이미 적은 사유도 바뀝니다."
        if not messagebox.askyesno("모든 줄에 같은 사유", msg):
            return
        for k in self.slots():
            self.reasons[k] = v
        self.changed()

    def add_row(self):
        if not self.path:
            return
        d0 = self.rows[0]["date"] if self.rows else datetime.date.today()
        win = tk.Toplevel(self)
        win.title("초과근무 줄 추가")
        win.transient(self)
        win.grab_set()
        frm = ttk.Frame(win, padding=16)
        frm.pack()
        fields = {}
        names = list(self.staff) or sorted({x["name"] for x in self.rows})
        spec = [("날짜 (YYYY-MM-DD)", "date", f"{d0.year}-{d0.month:02d}-"), ("성명", "name", ""),
                ("초과시작 (예 18:00)", "s", "18:00"), ("초과종료 (예 19:00)", "e", "19:00"),
                ("근무내용", "job", self.conf["근무내용"])]
        for i, (lab, key, val) in enumerate(spec):
            ttk.Label(frm, text=lab).grid(row=i, column=0, sticky="w", pady=4)
            w = ttk.Combobox(frm, values=names, width=24, font=UI) if key == "name" else ttk.Entry(frm, width=26, font=UI)
            w.insert(0, val)
            w.grid(row=i, column=1, pady=4, padx=(8, 0))
            fields[key] = w

        def ok():
            try:
                d = md.to_date(fields["date"].get())
            except Exception:
                messagebox.showwarning("날짜", "날짜를 2026-10-15 처럼 적어 주세요.", parent=win)
                return
            s, e = md.to_hm(fields["s"].get()), md.to_hm(fields["e"].get())
            nm = fields["name"].get().strip()
            if not nm or not s or not e or md.mins(e) <= md.mins(s):
                messagebox.showwarning("입력 확인", "성명과 시간을 확인해 주세요.", parent=win)
                return
            self.rows.append({"row": None, "date": d, "name": nm, "s": s, "e": e, "memo": "직접 추가",
                              "job": fields["job"].get().strip(), "inc": "O", "note": ""})
            self.rows.sort(key=lambda x: (x["date"], x["s"] or "99", x["name"]))
            win.destroy()
            self.changed()
        ttk.Button(frm, text="추가", command=ok).grid(row=len(spec), column=1, sticky="e", pady=(10, 0))
        fields["name"].focus_set()

    def delete_rows(self):
        sel = self.lv.selection()
        if not sel:
            messagebox.showinfo("줄 삭제", "지울 줄을 표에서 고르세요.")
            return
        if not messagebox.askyesno("줄 삭제", f"선택한 {len(sel)}줄을 목록에서 지울까요?\n(서류에서도 빠집니다. 잠시 빼기만 하려면 포함을 X로 바꾸세요)"):
            return
        for iid in sorted((int(i) for i in sel), reverse=True):
            self.rows[iid]["deleted"] = True
        self.deleted = getattr(self, "deleted", []) + [self.rows[i] for i in sorted((int(i) for i in sel))]
        self.rows = [x for x in self.rows if not x.get("deleted")]
        self.lv.selection_remove(*self.lv.selection())
        self.changed()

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
            messagebox.showinfo("명령 사유", "표에서 줄(일자·시간대)을 고르고 사유를 적은 뒤 누르세요.")
            return
        for iid in sel:
            self.reasons[self.rkeys[int(iid)]] = v
        n = self.fill_empty(v)
        self.changed()
        if n:
            self.set_status(f"비어 있던 다른 {n}줄에도 같은 사유를 넣었습니다.")

    def changed(self):
        sel_l, sel_r = self.lv.selection(), self.rv.selection()
        self.dirty = True
        self.stale = True
        self.render_all()
        if getattr(self, "_auto_id", None):
            self.after_cancel(self._auto_id)
        self._auto_id = self.after(1500, self.autosave)     # 고치고 1.5초 뒤 입력표에 자동 저장
        for s in sel_l:
            if self.lv.exists(s):
                self.lv.selection_add(s)
        for s in sel_r:
            if self.rv.exists(s):
                self.rv.selection_add(s)
        self.set_status("고친 내용은 자동으로 저장됩니다. 서류에 반영하려면 [저장하고 서류 만들기]를 누르세요.")

    def autosave(self, quiet=True):
        """고친 내용을 입력표에 바로 저장 (앱을 닫아도 사유가 남게). 실패하면 False"""
        self._auto_id = None
        if not (self.dirty and self.path):
            return True
        try:
            self.save()
        except PermissionError:
            if not quiet:
                messagebox.showwarning("저장 안 됨", "입력표가 엑셀에서 열려 있어 저장하지 못했습니다. 엑셀을 닫고 다시 해 주세요.")
            else:
                self.set_status("입력표가 엑셀에서 열려 있어 자동 저장을 못 했습니다. 엑셀을 닫아 주세요.")
            return False
        except Exception as ex:
            if not quiet:
                messagebox.showwarning("저장 안 됨", f"저장하지 못했습니다: {ex}")
            return False
        self.set_status(f"자동 저장됨 ({datetime.datetime.now():%H:%M}) · 서류에 반영하려면 [저장하고 서류 만들기]")
        return True

    # ------------------------------------------------------------ 저장 · 서류
    def save(self):
        wb = load_workbook(self.path)
        ws = wb["초과근무목록"]
        c = self.cols
        # 목록을 앱의 현재 상태로 다시 씀 (시간 수정·추가·삭제 반영)
        from openpyxl.styles import PatternFill, Border, Side, Font, Alignment
        thin = Side(style="thin", color="999999")
        box = Border(left=thin, right=thin, top=thin, bottom=thin)
        fills = {"warn": PatternFill("solid", fgColor="FFF2CC"), "err": PatternFill("solid", fgColor="F8CBAD"),
                 "input": PatternFill("solid", fgColor="E2EFDA"), "none": PatternFill(fill_type=None)}
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row)
        for n, x in enumerate(sorted(self.rows, key=lambda x: (x["date"], x["s"] or "99", x["name"])), start=2):
            vals = list(x.get("raw") or [None] * self.ncols)
            put = lambda k, v: vals.__setitem__(c[k], v) if c.get(k) is not None else None
            put("날짜", x["date"].isoformat())
            put("성명", x["name"])
            put("초과시작", x["s"])
            put("초과종료", x["e"])
            put("출근부 비고", x["memo"])
            put("근무내용", x["job"])
            put("포함", x["inc"])
            put("확인필요", x["note"])
            if c.get("초과시간") is not None:
                L = lambda k: chr(65 + c[k])
                vals[c["초과시간"]] = (f'=IF(OR({L("초과시작")}{n}="",{L("초과종료")}{n}="",{L("포함")}{n}<>"O"),"",'
                                     f'ROUND(({L("초과종료")}{n}-{L("초과시작")}{n})*24,2))')
            for j, v in enumerate(vals, start=1):
                cell = ws.cell(row=n, column=j, value=v)
                cell.border = box
                cell.font = Font(name="맑은 고딕")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                tag = "err" if not (x["s"] and x["e"]) else ("warn" if x["note"] else "none")
                cell.fill = fills["input"] if (j - 1 == c.get("근무내용") and tag == "none") else fills[tag]
            if c.get("초과시간") is not None:
                ws.cell(row=n, column=c["초과시간"] + 1).number_format = 'General"시간"'
        if "근로명령사유" in wb.sheetnames:
            wr = wb["근로명령사유"]
            if wr.max_row > 1:
                wr.delete_rows(2, wr.max_row)
        else:
            wr = wb.create_sheet("근로명령사유")
        for j in range(1, max(wr.max_column, 6) + 1):
            wr.cell(row=1, column=j, value=None)
        for j, h in enumerate(["날짜", "초과시작", "초과종료", "초과근로대상자",
                               "명령 사유 (직접 작성 → 명령서 사유 + 명령부·일지 근무내용)", "비워두면 들어갈 기본 사유"], start=1):
            wr.cell(row=1, column=j, value=h)
        for (d, s_, e_), names in self.slots().items():
            wr.append([d.isoformat(), s_, e_, ", ".join(names), self.reasons.get((d, s_, e_), ""), self.slot_auto((d, s_, e_))])
        wb.save(self.path)
        self.dirty = False

    def busy(self, on, msg=""):
        self.make_btn.state(["disabled"] if on else ["!disabled"])
        if on:
            self.prog.pack(side="left", before=self.status)
            self.prog.start(12)
        else:
            self.prog.stop()
            self.prog.pack_forget()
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
        if code == 0:
            self.stale = False
        locked = "열려 있어서" in out
        if code != 0:
            messagebox.showerror("서류 만들기 실패", out[-1500:])
            self.set_status("서류를 만들지 못했습니다.")
            return
        done = [l for l in out.splitlines() if l.startswith("완료")]
        self.set_status((done[0] if done else "완료") + " · 서류를 새로 만들었습니다." + ("  (열려 있던 파일 일부는 못 바꿈)" if locked else ""))
        if locked:
            messagebox.showwarning("일부 파일", "PDF/워드 보기 창에 열려 있던 파일은 새로 저장하지 못했습니다.\n창을 닫고 다시 누르세요.\n\n" + out[-800:])
        if self.auto_phone.get() and self.od:
            n = self.phone_sync(quiet=True)
            if n:
                self.set_status(self.status.cget("text") + f" · 핸드폰(OneDrive)에 {n}개 저장")
        self.nb.select(self.tab_docs)

    def print_out(self, rel):
        p = os.path.join(os.path.dirname(self.path), rel) if self.path else None
        if not p or not os.path.exists(p):
            messagebox.showinfo("없음", "먼저 [저장하고 서류 만들기]를 눌러 주세요.")
            return
        try:
            os.startfile(p, "print")
            self.set_status("프린터로 보냈습니다: " + os.path.basename(p))
        except OSError:
            self.open(p)
            messagebox.showinfo("인쇄", "PDF가 열렸습니다. 열린 화면에서 Ctrl+P 로 인쇄하세요.")

    def phone_sync(self, quiet=False):
        """그 달 서류(PDF)를 OneDrive\\초과근무 서류\\YYYY년 M월 로 복사 → 핸드폰 OneDrive 앱에서 보기"""
        if not self.od or not self.path:
            if not quiet:
                messagebox.showinfo("OneDrive", "이 컴퓨터에서 OneDrive 폴더를 찾지 못했습니다.")
            return 0
        src = os.path.dirname(self.path)
        n = 0
        # 모든 달을 맞춤 (앞 달을 고치면 뒤 달 일지도 다시 만들어지므로)
        for _, _, f in month_files():
            msrc = os.path.dirname(f)
            dst = os.path.join(phone_root(self.od), os.path.basename(msrc))
            shutil.rmtree(dst, ignore_errors=True)          # 컴퓨터의 최신 서류와 똑같이 맞춤
            for dp, _, fs in os.walk(msrc):
                for fn in fs:
                    if fn.lower().endswith(".pdf"):
                        rel = os.path.relpath(os.path.join(dp, fn), msrc)
                        os.makedirs(os.path.dirname(os.path.join(dst, rel)), exist_ok=True)
                        try:
                            shutil.copy2(os.path.join(dp, fn), os.path.join(dst, rel))
                            n += 1
                        except OSError:
                            pass
        if not quiet:
            messagebox.showinfo("핸드폰으로 보내기", f"{n}개 서류를 OneDrive에 저장했습니다.\n핸드폰 OneDrive 앱 → 초과근무 서류 → {os.path.basename(src)}")
        return n

    def new_month(self):
        if self.dirty and not self.autosave(quiet=False):
            return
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
            if p.lower().endswith(".pdf") and EDGE:
                # Acrobat 은 그림으로 된 PDF를 열 때 'Font Capture' 오류 창이 뜰 수 있어 Edge로 엶 (Ctrl+P 로 인쇄)
                subprocess.Popen([EDGE, os.path.abspath(p)])
            else:
                os.startfile(p)
        else:
            messagebox.showinfo("없음", "아직 만들어지지 않았습니다.")

    def open_journal_all(self):
        """어느 달을 보고 있든 가장 최근 달의 누적 일지(모든 선생님 한 파일)를 엶"""
        if self.dirty:
            self.autosave()
        for _, _, f in month_files():                        # 최근 달부터
            jd = os.path.join(os.path.dirname(f), md.JOURNAL_DIR)
            allf = os.path.join(jd, md.JOURNAL_ALL)
            if os.path.exists(allf):
                if self.stale:
                    self.set_status("고친 내용이 아직 서류에 반영되지 않았습니다. [저장하고 서류 만들기]를 누르면 일지도 새로 바뀝니다.")
                return self.open(allf)
            if os.path.isdir(jd):
                return self.open(jd)
        messagebox.showinfo("없음", "아직 만든 초과근무일지가 없습니다. [저장하고 서류 만들기]를 먼저 누르세요.")

    def open_out(self, rel):
        if not self.path:
            return
        self.open(os.path.join(os.path.dirname(self.path), rel) if rel else os.path.dirname(self.path))

    def on_close(self):
        if self.dirty and not self.autosave(quiet=False):      # 닫을 때 자동 저장
            if not messagebox.askyesno("저장 안 됨", "저장하지 못했습니다. 그래도 닫을까요? (고친 내용이 사라집니다)"):
                return
        if self.stale and self.path:
            # 고친 내용을 서류(PDF·워드·일지)에도 반영: 창은 바로 닫고 뒤에서 서류를 새로 만듦
            args = [PY, os.path.join(HERE, "make_docs.py"), self.path, "--no-open"]
            if self.auto_phone.get() and self.od:
                args.append("--onedrive")
            try:
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
                subprocess.Popen(args, cwd=ROOT, env=dict(os.environ, PYTHONIOENCODING="utf-8"),
                                 creationflags=flags, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            except Exception:
                pass
        self.destroy()


def single_instance():
    """앱 창은 하나만: 이미 떠 있으면 그 창을 앞으로 가져오고 새 창은 열지 않음
    (창이 여러 개면 한 창에 적은 사유를 다른 창이 덮어쓸 수 있음)"""
    try:
        import ctypes
        k, u = ctypes.windll.kernel32, ctypes.windll.user32
        single_instance.h = k.CreateMutexW(None, False, "Local/AraOvertimeHelperApp".replace("/", chr(92)))
        if k.GetLastError() != 183:          # ERROR_ALREADY_EXISTS 아님 → 첫 창
            return True
        found = []
        def cb(h, _):
            n = u.GetWindowTextLengthW(h)
            b = ctypes.create_unicode_buffer(n + 1)
            u.GetWindowTextW(h, b, n + 1)
            if b.value.startswith("초과근무 도우미 -") and u.IsWindowVisible(h):
                found.append(h)
            return True
        u.EnumWindows(ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(cb), 0)
        for h in found[:1]:
            u.ShowWindow(h, 9)
            u.SetForegroundWindow(h)
        return not found
    except Exception:
        return True


if __name__ == "__main__":
    if single_instance():
        App().mainloop()
