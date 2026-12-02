# -*- coding: utf-8 -*-
"""웹(claude.ai 초과근무 페이지) ↔ 입력표 맞추기  — Claude가 대신 실행하는 도구

  python web_sync.py export 출력폴더      입력표(모든 달) → 웹에 올릴 JSON (교직원·달별)
  python web_sync.py import 받은.json     웹에서 고친 명령 사유·근무내용 → 그 달 입력표에 저장

달 문서 모양 (웹 db 의 months/<YYYY-MM>):
  {ym, rows:[{d,name,s,e,kind,job}], reasons:{"YYYY-MM-DD|HH:MM|HH:MM": 사유}, defaultReason}
  job 은 그 줄만 따로 적은 근무내용(없으면 "") — 비어 있으면 그 시간대 사유를 따름
"""
import os, sys, json, datetime
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import make_docs as md


def key(d, s, e):
    return f"{d.isoformat()}|{s}|{e}"


def export(out_dir):
    staff, conf = md.load_settings()
    os.makedirs(out_dir, exist_ok=True)
    docs = {"staff/list": {"staff": [{"name": n, "role": v.get("직책", "") or "", "cls": v.get("반", "") or ""}
                                     for n, v in staff.items() if v.get("직책")],
                           "journalStart": str(conf.get("일지 시작월", "") or "")}}
    for (y, m), path in md.month_inputs():
        rows, _ = md.load_rows(path, conf)
        wb = load_workbook(path, data_only=True)
        explicit = md.read_slot_reasons(wb)
        wb.close()
        reasons = {}
        for x in rows:
            k = (x["d"], x["s"], x["e"])
            v = explicit.get(k) or explicit.get((x["d"], None, None))
            if v:
                reasons[key(*k)] = v
        out_rows = []
        for x in sorted(rows, key=lambda x: (x["d"], x["s"], x["name"])):
            own = x["job"] if x["job"] != x["reason"] else ""
            out_rows.append({"d": x["d"].isoformat(), "name": x["name"], "s": x["s"], "e": x["e"],
                             "kind": md.kind(x), "job": own})
        ym = f"{y}-{m:02d}"
        docs[f"months/{ym}"] = {"ym": ym, "rows": out_rows, "reasons": reasons,
                                "defaultReason": conf["근로명령사유"],
                                "pcSavedAt": datetime.datetime.now().isoformat(timespec="minutes")}
    p = os.path.join(out_dir, "web_docs.json")
    json.dump(docs, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(p, len(docs), "문서")


def do_import(json_path):
    """웹 months/<ym> 문서 하나(JSON) → 그 달 입력표의 근로명령사유 시트 + 줄별 근무내용"""
    doc = json.load(open(json_path, encoding="utf-8"))
    ym = doc["ym"]
    y, m = int(ym[:4]), int(ym[5:7])
    path = dict(md.month_inputs()).get((y, m))
    if not path:
        sys.exit(f"{ym} 입력표가 없습니다.")
    import app   # 앱과 똑같은 방식으로 저장 (창은 띄우지 않음)
    a = app.App()
    a.withdraw()
    try:
        a.load(path)
        web_r = doc.get("reasons", {}) or {}
        a.reasons = {}
        for (d, s, e) in a.slots():
            v = (web_r.get(key(d, s, e)) or "").strip()
            if v:
                a.reasons[(d, s, e)] = v
        jobs = {(r["d"], r["name"], r["s"]): (r.get("job") or "").strip() for r in doc.get("rows", [])}
        for x in a.rows:
            k = (x["date"].isoformat(), x["name"], x["s"])
            if k in jobs:
                x["job"] = jobs[k]
        a.dirty = True
        a.save()
        print(f"{ym}: 사유 {len(a.reasons)}개 저장 → {path}")
    finally:
        a.destroy()
    return path


TEACHER_CSS = """
:root{color-scheme:light dark;--bg:light-dark(#ffffff,#16130f);--ink:light-dark(#1d1a16,#f1ece4);--mute:light-dark(#6b645b,#a9a196);--line:light-dark(#d8d3cb,#3a342d);--head:light-dark(#eef0dc,#2b2d1f);--acc:light-dark(#c9581a,#f08a4b)}
:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
*{box-sizing:border-box;min-width:0}
body{background:var(--bg);color:var(--ink);font:16px/1.55 "Noto Sans KR",system-ui,sans-serif;margin:0;overflow-x:clip}
.band{max-width:980px;margin:0 auto;padding-block:clamp(18px,3vw,36px);padding-left:max(5vw,16px,env(safe-area-inset-left,0px));padding-right:max(5vw,16px,env(safe-area-inset-right,0px))}
header{border-bottom:3px solid var(--acc);padding-bottom:12px;margin-bottom:18px}
h1{font-size:clamp(28px,4vw,38px);line-height:1.1;letter-spacing:-.02em;margin:0}
.org{color:var(--mute);font-size:14px;margin-top:6px}
.meta{display:flex;flex-wrap:wrap;gap:4px 24px;font-size:16px;margin:0 0 10px}
.meta b{margin-right:6px}
h2{font-size:20px;margin:26px 0 8px}
.scroll{overflow-x:auto}
table{border-collapse:collapse;width:100%;font-size:15px}
th,td{border:1px solid var(--line);padding:8px 10px;text-align:center}
th{background:var(--head);font-weight:500;white-space:nowrap}
td.l{text-align:left}
td.n{white-space:nowrap;font-variant-numeric:tabular-nums}
tr.sep td{border-top:2px solid var(--acc)}
.note{color:var(--mute);font-size:14px}
@media(max-width:600px){table{font-size:13px}th,td{padding:6px 4px}}
"""


def teacher_pages(out_dir):
    """선생님별 웹 페이지(HTML) — 본인 기록만 들어감. 9월(일지 시작월)부터 가장 최근 달까지 누적"""
    import html
    esc = lambda v: html.escape(str(v or ""))
    staff, conf = md.load_settings()
    months = md.month_inputs()
    if not months:
        sys.exit("입력표가 없습니다.")
    last = months[-1][0]
    start = md.journal_from(conf, last)
    by = {}
    span = []
    for k, path in months:
        if not (start <= k <= last):
            continue
        span.append(k)
        rows, _ = md.load_rows(path, conf)
        for x in rows:
            by.setdefault(x["name"], []).append(x)
    os.makedirs(out_dir, exist_ok=True)
    made = []
    for name, its in by.items():
        info = staff.get(name, {})
        its.sort(key=lambda x: (x["d"], x["s"]))
        trs, prev = [], None
        for x in its:
            sep = ' class="sep"' if prev and (prev.year, prev.month) != (x["d"].year, x["d"].month) else ""
            prev = x["d"]
            trs.append(f'<tr{sep}><td>{esc(md.kind(x))}</td><td class="n">{x["d"].month}. {x["d"].day}.</td>'
                       f'<td class="n">{esc(x["s"])}</td><td class="n">{esc(x["e"])}</td>'
                       f'<td class="n">{esc(md.hm_txt(x["m"]))}</td><td class="l">{esc(x["job"])}</td></tr>')
        mon = []
        for (y, m) in span:
            tot = sum(x["m"] for x in its if (x["d"].year, x["d"].month) == (y, m))
            if tot:
                mon.append(f'<tr><td class="n">{y}년 {m}월</td><td class="n" style="text-align:right">{esc(md.hm_txt(tot))}</td></tr>')
        rng = f"{span[0][0]}년 {span[0][1]}월 ~ {span[-1][0]}년 {span[-1][1]}월"
        page = f"""<title>초과근무일지 {esc(name)}</title>
<meta name="claude:viewport-fit-sides" content="cover">
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700&display=swap" rel="stylesheet">
<style>{TEACHER_CSS}</style>
<div class="band">
<header><h1>{esc(name)} 선생님 초과근무일지</h1>
<div class="org">국공립 아라캐슬 어린이집 · {esc(rng)} 누적 · {datetime.date.today():%Y.%m.%d} 기준</div></header>
<div class="meta"><span><b>반명</b>{esc(info.get("반", ""))}</span><span><b>직위</b>{esc(info.get("직책", ""))}</span><span><b>이름</b>{esc(name)}</span></div>
<div class="scroll"><table><thead><tr><th>구분</th><th>일자</th><th>시작시간</th><th>종료시간</th><th>총근로시간</th><th>근무내용</th></tr></thead>
<tbody>{"".join(trs)}</tbody></table></div>
<h2>달별 초과근무 시간 (초과근무대장)</h2>
<div class="scroll"><table><thead><tr><th>달</th><th>총 근무시간</th></tr></thead><tbody>{"".join(mon)}</tbody></table></div>
<p class="note">본인 기록만 보이는 페이지입니다. 내용이 다르면 원감 선생님께 말씀해 주세요.</p>
</div>
"""
        p = os.path.join(out_dir, f"초과근무일지_{name}.html")
        open(p, "w", encoding="utf-8").write(page)
        made.append(p)
        print(p, len(its), "줄")
    return made


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "export":
        export(sys.argv[2])
    elif len(sys.argv) >= 3 and sys.argv[1] == "teachers":
        teacher_pages(sys.argv[2])
    elif len(sys.argv) >= 3 and sys.argv[1] == "import":
        do_import(sys.argv[2])
    else:
        print(__doc__)
