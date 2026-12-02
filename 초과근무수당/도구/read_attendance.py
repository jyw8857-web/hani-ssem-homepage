# -*- coding: utf-8 -*-
"""1단계: 출근부 PDF → 초과근무 입력표(엑셀)
- 스캔 PDF: 윈도우 내장 한글 OCR(ocr.ps1)로 읽음 (거꾸로 스캔돼도 자동 회전)
- 초과근무 판단: 출근부 비고란 "N시간 초과"를 우선 사용 (없으면 근태형태가 9시간보다 긴 만큼)
    · 08:00 시작 → 08:00~09:00 (아침)
    · 그 외      → 끝나는 시각 기준 (09:00 출근 → 18:00 이후, 07:30 출근 → 16:30 이후)
  출근부 메모(○시간 초과)와 다르면 '확인필요'로 표시
- 메모·근태형태 없이 늦게 퇴근한 날은 '참고' 시트에만 표시 (포함 안 함)
사용: python read_attendance.py 출근부.pdf
"""
import sys, os, re, json, subprocess, tempfile, datetime
from collections import Counter, OrderedDict
import pypdf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SETTINGS = os.path.join(ROOT, "설정_교직원정보.xlsx")
STD_MIN = 9 * 60  # 기본 근무 9시간(휴게 포함)

SEP = r"[:.•·,;'`]?"
RANGE_RE = re.compile(r"([0-2]\d)\s*" + SEP + r"\s*([0-5]\d)\s*[~∼～\-]\s*([0-2]\d)\s*" + SEP + r"\s*([0-5]\d)")
TIME_RE = re.compile(r"(?<!\d)([0-2]\d)\s*" + SEP + r"\s*([0-5]\d)(?!\d)")
DATE_RE = re.compile(r"(20\d\d)\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})")
# 비고란 "1시간 초과", "1시간 30분 초과", "30분 초과" (OCR 변형: 人l간, 소과, 조과 …)
MEMO_RE = re.compile(r"(?:(\d+)(?:시간|[^\d분]{1,3}간))?(?:(\d+)분)?[초소조][과괴곽]")


def hm(h, m):
    return f"{int(h):02d}:{int(m):02d}"


def mins(t):
    return int(t[:2]) * 60 + int(t[3:])


def mstr(m):
    return f"{m // 60:02d}:{m % 60:02d}"


# ------------------------------------------------------------------ OCR
def ocr_image(img):
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "page.png")
        img.convert("RGB").save(p)
        out = os.path.join(td, "page.json")
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        os.path.join(HERE, "ocr.ps1"), p, out], check=True, capture_output=True)
        raw = open(out, encoding="utf-8-sig").read().strip()
        words = json.loads(raw) if raw else []
        if isinstance(words, dict):
            words = [words]
    # 같은 줄끼리 묶기
    if not words:
        return []
    th = max(12, int(img.size[1] * 0.007))
    words.sort(key=lambda w: (w["y"] + w["h"] / 2, w["x"]))
    lines, cur, cy = [], [], None
    for w in words:
        c = w["y"] + w["h"] / 2
        if cur and abs(c - cy) > th:
            lines.append(cur)
            cur = []
        cur.append(w)
        cy = sum(x["y"] + x["h"] / 2 for x in cur) / len(cur)
    lines.append(cur)
    return [" ".join(x["t"] for x in sorted(l, key=lambda w: w["x"])) for l in lines]


def page_lines(page):
    """한 페이지의 텍스트 줄 목록. 글자 PDF면 바로 추출, 스캔이면 OCR(필요시 180도 회전)."""
    txt = page.extract_text() or ""
    if len(DATE_RE.findall(txt)) >= 5:
        return txt.splitlines()
    if not page.images:
        return []
    img = page.images[0].image
    best = []
    for rot in (0, 180):
        lines = ocr_image(img.rotate(rot, expand=True) if rot else img)
        if sum(bool(DATE_RE.search(l)) for l in lines) > sum(bool(DATE_RE.search(l)) for l in best):
            best = lines
        if sum(bool(DATE_RE.search(l)) for l in best) >= 20:
            break
    return best


# ------------------------------------------------------------------ 줄 해석
def parse_page(lines):
    name = None
    rows = []
    for l in lines:
        m = re.search(r"확\s*인\s*[:：]?\s*([가-힣]{2,4})", l)
        if m and not name:
            name = m.group(1)
        d = DATE_RE.search(l)
        if not d:
            continue
        date = datetime.date(int(d.group(1)), int(d.group(2)), int(d.group(3)))
        first = l[:d.start()].strip().split()
        rest = l[d.end():]
        rng = RANGE_RE.search(rest)
        shift = None
        if rng:
            s, e = hm(rng.group(1), rng.group(2)), hm(rng.group(3), rng.group(4))
            if 5 <= int(s[:2]) <= 23 and 5 <= int(e[:2]) <= 23:
                shift = (s, e)
            before = rest[:rng.start()]
            after = rest[rng.end():]
        else:
            before, after = rest, rest
        times = [hm(h, m) for h, m in TIME_RE.findall(before) if 5 <= int(h) <= 23]
        memo_m = MEMO_RE.search(after.replace(" ", ""))
        memo, memo_min = "", 0
        if memo_m and (memo_m.group(1) or memo_m.group(2)):
            memo_min = int(memo_m.group(1) or 0) * 60 + int(memo_m.group(2) or 0)
            memo = (f"{memo_min // 60}시간" if memo_min >= 60 else "") + (f" {memo_min % 60}분" if memo_min % 60 else "") + " 초과"
            memo = memo.strip()
        elif re.search(r"연\s*[차자]", after):
            memo = "연차"
        elif "반차" in after:
            memo = "반차"
        rows.append({
            "date": date, "rowname": first[0] if first else "",
            "in": times[0] if len(times) > 0 else "", "out": times[1] if len(times) > 1 else "",
            "shift": shift, "memo": memo, "memo_min": memo_min,
        })
    # 날짜 오인식 보정: 출근부는 하루씩 차례대로이므로 앞뒤가 맞으면 가운데를 고침
    one = datetime.timedelta(days=1)
    for i in range(1, len(rows)):
        prev, cur = rows[i - 1]["date"], rows[i]["date"]
        nxt = rows[i + 1]["date"] if i + 1 < len(rows) else None
        if cur != prev + one and (nxt is None or nxt == prev + 2 * one):
            rows[i]["date"] = prev + one
    if not name:
        c = Counter(r["rowname"] for r in rows if r["rowname"])
        name = c.most_common(1)[0][0] if c else "이름확인"
    return name, rows


def overtime(row):
    """초과구간 (시작, 종료, 분, 근거) 또는 None
    시간(분)은 출근부 비고란 "N시간 초과"를 우선 사용, 비고란이 없으면 근태형태로 계산.
    시작 시각: 08:00 조기출근(08:00~ 근태가 9시간 초과) → 08:00부터
               그 외 → 기본 근무 끝(출근 + 9시간: 09:00 출근 18:00, 07:30 출근 16:30)부터"""
    memo_min = row.get("memo_min") or 0
    if not row["shift"]:
        return None
    s, e = mins(row["shift"][0]), mins(row["shift"][1])
    extra = e - s - STD_MIN
    dur = memo_min or (extra if extra > 0 else 0)
    if dur <= 0:
        return None
    src = "비고란" if memo_min else "근태형태"
    if s == 8 * 60 and extra > 0:        # 08:00 조기출근 → 아침 08:00~
        return mstr(s), mstr(s + dur), dur, src
    base_end = s + STD_MIN               # 기본 근무 끝
    return mstr(base_end), mstr(base_end + dur), dur, src


# ------------------------------------------------------------------ 설정(교직원)
def load_settings():
    staff, conf = {}, {"근무내용": "시간외보육",
                       "근로명령사유": "연장보육(시간외보육) 운영에 따른 보육교직원 초과근무"}
    if os.path.exists(SETTINGS):
        wb = load_workbook(SETTINGS, data_only=True)
        if "교직원" in wb.sheetnames:
            for r in wb["교직원"].iter_rows(min_row=2, values_only=True):
                if r and r[0]:
                    staff[str(r[0]).strip()] = {"직책": r[1] or "보육교사", "반": r[2] or "",
                                                "근무내용": r[3] or ""}
        if "기본값" in wb.sheetnames:
            for r in wb["기본값"].iter_rows(min_row=2, values_only=True):
                if r and r[0] and r[1]:
                    conf[str(r[0]).strip()] = str(r[1])
    return staff, conf


def fix_name(name, staff):
    """OCR로 한 글자 틀린 이름은 교직원 명단에서 가장 비슷한 이름으로 보정"""
    if name in staff or not staff:
        return name
    best = max(staff, key=lambda s: sum(a == b for a, b in zip(s, name)) - abs(len(s) - len(name)))
    if sum(a == b for a, b in zip(best, name)) >= len(name) - 1:
        return best
    return name


# ------------------------------------------------------------------ 입력표 작성
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR = PatternFill("solid", fgColor="DDEBF7")
YEL = PatternFill("solid", fgColor="FFF2CC")
RED = PatternFill("solid", fgColor="F8CBAD")
F = "맑은 고딕"


def write_sheet(ws, header, rows, widths, fills=None):
    ws.append(header)
    for c in ws[1]:
        c.font = Font(name=F, bold=True)
        c.fill = HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    for i, r in enumerate(rows):
        ws.append(r)
        for c in ws[ws.max_row]:
            c.font = Font(name=F)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = BOX
            if fills and fills[i]:
                c.fill = fills[i]
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = "A2"


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if args:
        pdf = args[0]
    else:
        inbox = os.path.join(ROOT, "출근부넣기")
        pdfs = [os.path.join(inbox, f) for f in os.listdir(inbox) if f.lower().endswith(".pdf")] if os.path.isdir(inbox) else []
        if not pdfs:
            print("[출근부넣기] 폴더에 출근부 PDF를 넣어주세요.")
            sys.exit(1)
        pdf = max(pdfs, key=os.path.getmtime)
    print(f"출근부: {pdf}")
    staff, conf = load_settings()
    reader = pypdf.PdfReader(pdf)
    people = []
    for i, page in enumerate(reader.pages):
        print(f"  {i + 1}/{len(reader.pages)}쪽 읽는 중...", flush=True)
        name, rows = parse_page(page_lines(page))
        if rows:
            people.append((fix_name(name, staff), rows))
    if not people:
        print("출근부에서 날짜를 찾지 못했습니다. PDF를 확인해주세요.")
        sys.exit(1)
    d0 = people[0][1][0]["date"]
    ym = (d0.year, d0.month)

    ot_rows, ot_fill, ref_rows, all_rows = [], [], [], []
    for name, rows in people:
        info = staff.get(name, {})
        job = info.get("근무내용") or ""      # 비워두면 ② 일자별 내용을 따라감
        for r in rows:
            sh = f"{r['shift'][0]}~{r['shift'][1]}" if r["shift"] else ""
            all_rows.append([r["date"].strftime("%Y-%m-%d"), name, r["in"], r["out"], sh, r["memo"]])
            ot = overtime(r)
            memo_min = r.get("memo_min") or 0
            if ot:
                s, e, dur, src = ot
                note = []
                ext = mins(r["shift"][1]) - mins(r["shift"][0]) - STD_MIN
                if not memo_min:
                    note.append("비고란에 초과 메모 없음 → 근태형태로 계산 (출근부 확인)")
                elif ext > 0 and ext != memo_min:
                    note.append(f"비고란({r['memo']}) 기준 / 근태형태({sh})는 {ext // 60}시간{f' {ext % 60}분' if ext % 60 else ''}")
                elif ext <= 0:
                    note.append(f"비고란({r['memo']}) 기준 / 근태형태({sh})는 연장 표시 없음")
                if r["out"] and ot[1] > "12:00" and mins(r["out"]) < mins(e) - 5:
                    note.append(f"퇴근({r['out']})이 초과종료보다 빠름")
                if r["in"] and s < "12:00" and mins(r["in"]) > mins(s) + 5:
                    note.append(f"출근({r['in']})이 초과시작보다 늦음")
                ot_rows.append([r["date"].strftime("%Y-%m-%d"), name, r["in"], r["out"], sh, r["memo"],
                                s, e, job, "O", None, " / ".join(note)])
                ot_fill.append(YEL if note else None)
            elif memo_min:
                ot_rows.append([r["date"].strftime("%Y-%m-%d"), name, r["in"], r["out"], sh, r["memo"],
                                "", "", job, "X", None, "비고란엔 초과인데 근태형태를 못 읽음 → 초과시작/종료 직접 입력 후 O로"])
                ot_fill.append(RED)
            elif r["shift"] and r["out"] and mins(r["out"]) - mins(r["shift"][1]) >= 60:
                ref_rows.append([r["date"].strftime("%Y-%m-%d"), name, r["in"], r["out"], sh,
                                 f"근무종료 {r['shift'][1]} 이후 {mins(r['out']) - mins(r['shift'][1])}분 더 있음"])
            if r["in"] and not r["shift"]:
                ref_rows.append([r["date"].strftime("%Y-%m-%d"), name, r["in"], r["out"], sh,
                                 "근태형태를 읽지 못함 — 출근부 원본 확인"])
    ot_rows.sort(key=lambda r: (r[0], r[6] or "99", r[1]))

    outdir = os.path.join(ROOT, "결과", f"{ym[0]}년 {ym[1]}월")
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, f"{ym[0]}년 {ym[1]}월 초과근무 입력표.xlsx")
    if os.path.exists(out):
        bak = out.replace(".xlsx", f"_이전_{datetime.datetime.now():%m%d_%H%M}.xlsx")
        os.replace(out, bak)
        print(f"  기존 입력표는 {os.path.basename(bak)} 로 보관했습니다.")

    wb = Workbook()
    INPUT = PatternFill("solid", fgColor="E2EFDA")     # 원감이 직접 쓰는 칸

    # ① 초과근무목록 (→ 명령부·일지) : 근무내용은 직접 기입
    ws = wb.active
    ws.title = "초과근무목록"
    fills = [RED if r[9] == "X" else (YEL if r[11] else None) for r in ot_rows]
    write_sheet(ws, ["날짜", "성명", "출근", "퇴근", "근태형태", "출근부 비고",
                     "초과시작", "초과종료", "근무내용\n(비우면 ② 일자별 내용)", "포함\n(O/X)", "초과시간\n(자동)", "확인필요"],
                ot_rows, [12, 9, 8, 8, 13, 12, 10, 10, 26, 8, 10, 48], fills)
    last = max(ws.max_row, 2) + 60
    for i in range(2, last + 1):
        ws[f"K{i}"] = f'=IF(OR(G{i}="",H{i}="",J{i}<>"O"),"",ROUND((H{i}-G{i})*24,2))'
        ws[f"K{i}"].number_format = 'General"시간"'
        ws[f"I{i}"].fill = INPUT
        for c in "IK":
            ws[f"{c}{i}"].border = BOX
            ws[f"{c}{i}"].font = Font(name=F)
            ws[f"{c}{i}"].alignment = Alignment(horizontal="center", vertical="center")
    ws["I1"].fill = PatternFill("solid", fgColor="A9D08E")
    dv = DataValidation(type="list", formula1='"O,X"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"J2:J{last}")
    ws.row_dimensions[1].height = 34

    # ② 근로명령사유 (→ 초과근로명령서) : 일자·시간대별(= 명령서 1장)마다 한 줄, 명령부를 보고 직접 작성
    wsr = wb.create_sheet("근로명령사유")
    slots = OrderedDict()
    for r in sorted(ot_rows, key=lambda r: (r[0], r[6] or "99", r[7] or "", r[1])):
        if r[9] == "O" and r[6]:
            slots.setdefault((r[0], r[6], r[7]), []).append(r[1])
    write_sheet(wsr, ["날짜", "초과시작", "초과종료", "초과근로대상자",
                      "명령 사유\n(직접 작성 → 명령서 사유 + 명령부·일지 근무내용)", "비워두면 들어갈 기본 사유"],
                [[d, s_, e_, ", ".join(ns), "", conf["근로명령사유"]] for (d, s_, e_), ns in slots.items()],
                [12, 10, 10, 34, 52, 44])
    for i in range(2, wsr.max_row + 1):
        wsr[f"E{i}"].fill = INPUT
        for c_ in "DEF":
            wsr[f"{c_}{i}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        wsr[f"F{i}"].font = Font(name=F, color="888888")
        wsr.row_dimensions[i].height = 30
    wsr["E1"].fill = PatternFill("solid", fgColor="A9D08E")
    wsr.row_dimensions[1].height = 34

    # ③ 초과근무대장 (→ 월별 대장) : 교사별 총근무시간 자동 합계
    wsl = wb.create_sheet("초과근무대장")
    names = list(OrderedDict((r[1], 1) for r in sorted(ot_rows, key=lambda r: list(staff).index(r[1]) if r[1] in staff else 999)))
    write_sheet(wsl, ["순번", "직책", "성명", "총근무시간 (자동)"],
                [[i + 1, staff.get(n, {}).get("직책", ""), n, None] for i, n in enumerate(names)], [8, 14, 14, 20])
    for i in range(2, len(names) + 2):
        wsl[f"D{i}"] = f'=SUMIFS(초과근무목록!K:K,초과근무목록!B:B,C{i},초과근무목록!J:J,"O")'
        wsl[f"D{i}"].number_format = 'General"시간"'
    t = len(names) + 2
    wsl[f"C{t}"] = "합계"
    wsl[f"D{t}"] = f"=SUM(D2:D{t - 1})"
    wsl[f"D{t}"].number_format = 'General"시간"'
    for c in "ABCD":
        wsl[f"{c}{t}"].font = Font(name=F, bold=True)
        wsl[f"{c}{t}"].border = BOX
        wsl[f"{c}{t}"].fill = HDR
        wsl[f"{c}{t}"].alignment = Alignment(horizontal="center", vertical="center")

    ws2 = wb.create_sheet("참고_미포함")
    write_sheet(ws2, ["날짜", "성명", "출근", "퇴근", "근태형태", "내용"], ref_rows, [12, 9, 8, 8, 13, 50])
    ws3 = wb.create_sheet("출근부인식결과")
    write_sheet(ws3, ["날짜", "성명", "출근", "퇴근", "근태형태", "출근부 비고"], all_rows, [12, 9, 8, 8, 13, 14])

    ws4 = wb.create_sheet("사용법")
    tips = [
        "■ 출근부를 읽어 자동으로 채운 입력표입니다. 연두색 칸만 직접 쓰고 저장한 뒤 [2_서류 만들기] 를 누르세요.",
        "",
        "① 초과근무목록 시트 → 초과근무명령부 · 초과근무일지",
        "   · 근무내용(연두색): 비워두면 ②에 적은 그날 내용이 자동으로 들어갑니다. 특정 줄만 다르면 여기에 적으세요.",
        "   · 포함(O/X): X로 바꾸면 서류에서 빠집니다. 줄을 새로 추가해도 됩니다 (날짜·성명·초과시작·초과종료·포함=O).",
        "   · 노란 줄 = 출근부 비고와 근태형태가 달라 확인 필요 (시간은 비고란 우선) / 빨간 줄 = 시간을 직접 입력",
        "",
        "② 근로명령사유 시트 → 초과근로명령서",
        "   · 일자·시간대별(명령서 1장)마다 한 줄. ①의 명령부를 보고 연두색 칸에 명령 사유를 적으세요.",
        "   · 적은 내용이 그 명령서의 사유와, 그 시간대 선생님들의 명령부·일지 근무내용에 똑같이 들어갑니다.",
        "   · ①에서 줄마다 근무내용을 따로 적으면 그 줄만 다르게 들어갑니다. 비워두면 그 일자·시간대의 명령 사유와 똑같이 들어갑니다.",
        "",
        "③ 초과근무대장 시트 → 월별 초과근무대장",
        "   · 교사별 총근무시간이 ①을 바탕으로 자동 합계됩니다. 확인만 하세요.",
        "",
        "■ 참고_미포함: 비고 없이 늦게 퇴근한 날 등 (인정할 건은 ①에 옮겨 적기)",
        "■ 출근부인식결과: 읽어 들인 출근부 전체 (글자 확인용)",
        "■ 직책·반·기본 근무내용·기본 사유는 [설정_교직원정보.xlsx] 에서 바꿉니다.",
    ]
    for t_ in tips:
        ws4.append([t_])
        ws4[ws4.max_row][0].font = Font(name=F, size=11, bold=t_.startswith(("①", "②", "③", "■")))
    ws4.column_dimensions["A"].width = 120
    wb.move_sheet("사용법", offset=-(len(wb.sheetnames) - 1))
    wb.active = 1
    wb.save(out)

    n_chk = sum(1 for f in fills if f)
    print(f"\n완료: {len(people)}명 인식, 초과근무 {sum(1 for r in ot_rows if r[9] == 'O')}건"
          + (f", 확인필요 {n_chk}건" if n_chk else "") + f", 참고 {len(ref_rows)}건")
    print(out)
    for nm, rows in people:
        if nm not in staff:
            print(f"  ※ '{nm}' 은(는) 설정_교직원정보.xlsx 명단에 없습니다 (이름 오인식인지 확인).")
    if "--no-open" not in sys.argv:
        os.startfile(out)


if __name__ == "__main__":
    main()
