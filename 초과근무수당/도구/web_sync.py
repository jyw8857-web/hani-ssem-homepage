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


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "export":
        export(sys.argv[2])
    elif len(sys.argv) >= 3 and sys.argv[1] == "import":
        do_import(sys.argv[2])
    else:
        print(__doc__)
