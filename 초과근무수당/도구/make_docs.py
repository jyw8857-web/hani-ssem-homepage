# -*- coding: utf-8 -*-
"""2단계: 초과근무 입력표(엑셀) → 원장님 서식(아라 초과근무 서식.pdf) 그대로의 서류 PDF
서식(도구/양식/*.png, 원본 PDF를 300dpi로 그림화) 위에 글자만 써 넣습니다.

결과 폴더 (결과/YYYY년 M월/)
  0_전체 인쇄용.pdf
  1_초과근로명령서/        날짜·시간대별 1장  (+ 16시30분/ 하위폴더)
  2_초과근무명령부/        명령부.pdf, 명령부(16시30분).pdf
  3_초과근무일지/          교사별 1개
  4_초과근무대장/          월 합계
  5_교사별/<이름>/         서명용(명령부+일지), 본인 명령서
사용: python make_docs.py ["입력표.xlsx"] [--no-open]
"""
import sys, os, re, shutil, datetime
from collections import OrderedDict
from PIL import Image, ImageDraw, ImageFont
from openpyxl import load_workbook
import pypdf
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_out import save_docx
WITH_DOCX = True

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
FORMS = os.path.join(HERE, "양식")
SETTINGS = os.path.join(ROOT, "설정_교직원정보.xlsx")
FONT = r"C:\Windows\Fonts\malgun.ttf"
INK = (20, 20, 20)
SPLIT_START = "16:30"
_fonts = {}


def font(size):
    if size not in _fonts:
        _fonts[size] = ImageFont.truetype(FONT, size)
    return _fonts[size]


def form(name):
    im = Image.open(os.path.join(FORMS, name + ".png")).convert("RGB")
    im.form = name          # 워드 파일 바탕 서식
    im.items = []           # 이 쪽에 써 넣은 글자·서명 기록 (워드 파일용)
    return im


class Rec:
    """ImageDraw 대신 사용: 그림에 그리면서 무엇을 어디에 썼는지 기록 → 같은 내용으로 워드 파일도 만듦"""
    def __init__(self, im):
        self.im, self.d = im, ImageDraw.Draw(im)

    def textlength(self, s, font):
        return self.d.textlength(s, font=font)

    def text(self, xy, s, font, fill=INK, anchor="la"):
        s = str(s)
        self.d.text(xy, s, font=font, fill=fill, anchor=anchor)
        self.im.items.append({"t": "text", "x": xy[0], "y": xy[1], "anchor": anchor, "size": font.size,
                              "s": s, "w": self.d.textlength(s, font=font)})

    def rectangle(self, box, fill=None):
        self.d.rectangle(box, fill=fill)
        self.im.items.append({"t": "rect", "box": box})


def text_c(dr, s, cx, cy, size=42):
    dr.text((cx, cy), str(s), font=font(size), fill=INK, anchor="mm")


def text_box(dr, s, x0, x1, cy, size=42, align="c"):
    """칸(x0~x1) 안에 들어가게 글자 크기 자동 축소"""
    s = str(s)
    while size > 22 and dr.textlength(s, font=font(size)) > (x1 - x0) - 20:
        size -= 2
    f = font(size)
    if align == "c":
        dr.text(((x0 + x1) / 2, cy), s, font=f, fill=INK, anchor="mm")
    elif align == "l":
        dr.text((x0 + 18, cy), s, font=f, fill=INK, anchor="lm")
    else:
        dr.text((x1 - 18, cy), s, font=f, fill=INK, anchor="rm")


def text_fit(dr, s, x0, x1, y0, y1, size=40):
    """긴 문장(근무내용 등)은 칸 안에서 2~3줄로 나눠 적음 — 칸 밖으로 넘치지 않게"""
    s = str(s or "").strip()
    w = (x1 - x0) - 24
    if dr.textlength(s, font=font(size)) <= w or not s:
        text_box(dr, s, x0, x1, (y0 + y1) / 2, size)
        return
    for nl in (2, 3):
        for sz in range(size, 21, -2):
            lines = wrap_words(dr, s, w, sz)
            if len(lines) <= nl and sz * 1.2 * len(lines) <= (y1 - y0) - 8:
                lh = sz * 1.2
                top = (y0 + y1) / 2 - lh * (len(lines) - 1) / 2
                for i, ln in enumerate(lines):
                    dr.text(((x0 + x1) / 2, top + i * lh), ln, font=font(sz), fill=INK, anchor="mm")
                return
    text_box(dr, s, x0, x1, (y0 + y1) / 2, 22)


def wrap_words(dr, s, width, size):
    """띄어쓰기 단위로 줄바꿈 (한 단어가 너무 길면 글자 단위)"""
    f = font(size)
    lines, cur = [], ""
    for word in s.split(" "):
        cand = (cur + " " + word).strip()
        if dr.textlength(cand, font=f) <= width:
            cur = cand
            continue
        if cur:
            lines.append(cur)
        cur = ""
        for ch in word:
            if dr.textlength(cur + ch, font=f) > width:
                lines.append(cur)
                cur = ch
            else:
                cur += ch
    if cur:
        lines.append(cur)
    return lines


def wrap(dr, s, width, size):
    f = font(size)
    lines, cur = [], ""
    for ch in str(s):
        if dr.textlength(cur + ch, font=f) > width:
            lines.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        lines.append(cur)
    return lines


# ------------------------------------------------------------------ 데이터 읽기
def to_hm(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (datetime.time, datetime.datetime)):
        return f"{v.hour:02d}:{v.minute:02d}"
    if isinstance(v, (int, float)):
        m = round(float(v) * 24 * 60)
        return f"{m // 60:02d}:{m % 60:02d}"
    m = re.match(r"\s*(\d{1,2})\s*[:.]\s*(\d{2})", str(v))
    return f"{int(m.group(1)):02d}:{m.group(2)}" if m else ""


def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    m = re.match(r"\s*(\d{4})\D+(\d{1,2})\D+(\d{1,2})", str(v))
    return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))


def mins(t):
    return int(t[:2]) * 60 + int(t[3:])


def hours_txt(m):
    h = m / 60
    return str(int(h)) if h == int(h) else f"{h:.1f}".rstrip("0")


def hm_txt(m):
    h, r = divmod(m, 60)
    return f"{h}시간" + (f" {r}분" if r else "")


def load_settings():
    staff = OrderedDict()
    conf = {"어린이집명": "국공립 아라캐슬 어린이집", "근무내용": "시간외보육",
            "근로명령사유": "연장보육(시간외보육) 운영에 따른 보육교직원 초과근무"}
    if os.path.exists(SETTINGS):
        wb = load_workbook(SETTINGS, data_only=True)
        if "교직원" in wb.sheetnames:
            for r in wb["교직원"].iter_rows(min_row=2, values_only=True):
                if r and r[0]:
                    staff[str(r[0]).strip()] = {"직책": (r[1] or "보육교사"), "반": (r[2] or "")}
        if "기본값" in wb.sheetnames:
            for r in wb["기본값"].iter_rows(min_row=2, values_only=True):
                if r and r[0] and r[1]:
                    conf[str(r[0]).strip()] = str(r[1])
    return staff, conf


def load_rows(path, conf):
    """입력표 읽기 (열은 제목으로 찾음)
    - 초과근무목록: 날짜·성명·초과시작·초과종료·근무내용·포함
    - 근로명령사유: 날짜·초과시작·초과종료별 사유 (명령서용)"""
    wb = load_workbook(path, data_only=True)
    ws = wb["초과근무목록"]
    head = [str(c.value or "").split(chr(10))[0].strip() for c in ws[1]]

    def col(name):
        for i, h in enumerate(head):
            if h.startswith(name):
                return i
        return None
    c_d, c_n, c_s, c_e = col("날짜"), col("성명"), col("초과시작"), col("초과종료")
    c_job, c_inc, c_rsn = col("근무내용"), col("포함"), col("근로명령사유")

    slot_reason = read_slot_reasons(wb)    # {(날짜, 시작, 종료) 또는 (날짜, None, None): 직접 작성한 내용}

    rows, errs = [], []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not r or not r[c_d] or not r[c_n]:
            continue
        if str(r[c_inc] or "").strip().upper() not in ("O", "○", "0"):
            continue
        s, e = to_hm(r[c_s]), to_hm(r[c_e])
        if not s or not e or mins(e) <= mins(s):
            errs.append(f"{i}행 {r[c_n]}: 초과시작/초과종료 확인 필요 ({r[c_s]} ~ {r[c_e]})")
            continue
        d = to_date(r[c_d])
        job = str(r[c_job]).strip() if c_job is not None and r[c_job] else ""
        if job == conf["근무내용"]:
            job = ""                      # 기본값은 '따로 적지 않음'으로 봄 → 일별 내용을 따라감
        rows.append({"d": d, "name": str(r[c_n]).strip(), "s": s, "e": e, "m": mins(e) - mins(s),
                     "job": job, "reason": None, "split": s == SPLIT_START})
    # 일자·시간대별로 적은 내용 → 그 명령서 사유 + 해당 줄의 명령부·일지 근무내용에 똑같이
    for key in {(x["d"], x["s"], x["e"]) for x in rows}:
        grp = [x for x in rows if (x["d"], x["s"], x["e"]) == key]
        text = slot_reason.get(key) or slot_reason.get((key[0], None, None))
        reason = text or auto_reason([x["job"] for x in grp], conf)
        for x in grp:
            x["reason"] = reason
            if not x["job"]:
                x["job"] = reason             # 근무내용 = 명령 사유 (명령부·일지 모두 같은 문장)
    rows.sort(key=lambda x: (x["d"], x["split"], x["s"], x["name"]))
    return rows, errs


def auto_reason(jobs, conf):
    """그날 근무내용으로 근로명령사유 문장 만들기 (기본 근무내용뿐이면 기본 사유)"""
    uniq = [str(j).strip() for j in dict.fromkeys(jobs) if j and str(j).strip() and str(j).strip() != conf["근무내용"]]
    return (", ".join(uniq) + "에 따른 초과근무") if uniq else conf["근로명령사유"]


def read_slot_reasons(wb):
    """근로명령사유 시트 → {(날짜, 시작, 종료): 내용}
    시작·종료 열이 없는 예전 일자별 시트는 {(날짜, None, None): 내용} 으로 읽음 (그날 모든 시간대에 적용)"""
    out = {}
    if "근로명령사유" not in wb.sheetnames:
        return out
    ws = wb["근로명령사유"]
    head = [str(c.value or "").split(chr(10))[0].strip() for c in ws[1]]
    ci = next((i for i, h in enumerate(head) if h.startswith(("명령 사유", "일자별 내용", "근로명령사유"))), None)
    cs = next((i for i, h in enumerate(head) if h.startswith("초과시작")), None)
    ce = next((i for i, h in enumerate(head) if h.startswith("초과종료")), None)
    if ci is None:
        return out
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not (r and r[0] and ci < len(r) and r[ci] and str(r[ci]).strip()):
            continue
        try:
            d = to_date(r[0])
        except Exception:
            continue
        if cs is not None and ce is not None and r[cs] and r[ce]:
            out[(d, to_hm(r[cs]), to_hm(r[ce]))] = str(r[ci]).strip()
        else:
            out.setdefault((d, None, None), str(r[ci]).strip())
    return out


def read_day_reasons(wb):   # 예전 이름 호환
    return {k[0]: v for k, v in read_slot_reasons(wb).items() if k[1] is None}


def kind(x):
    if x["d"].weekday() >= 5:
        return "휴일"
    if mins(x["s"]) >= 22 * 60 or mins(x["e"]) > 22 * 60:
        return "야간"
    return "시간외"


# ------------------------------------------------------------------ 초과근로명령서
def page_order(d, s, e, ppl, reason):
    im = form("명령서")
    dr = Rec(im)
    X0, X1 = 857, 2230
    # 근로명령사유 (y 539~741)
    lines = wrap(dr, reason, X1 - X0 - 70, 42)[:3]
    y0 = 640 - (len(lines) - 1) * 28
    for i, l in enumerate(lines):
        dr.text((X0 + 36, y0 + i * 56), l, font=font(42), fill=INK, anchor="lm")
    # 초과근로대상자명 (y 741~978)
    lines = wrap(dr, ", ".join(ppl), X1 - X0 - 70, 44)[:3]
    y0 = 860 - (len(lines) - 1) * 28
    for i, l in enumerate(lines):
        dr.text((X0 + 36, y0 + i * 56), l, font=font(44), fill=INK, anchor="lm")
    # 근로일: 20[26]년 [ ]월 [ ]일 ~ 20[26]년 [ ]월 [ ]일
    cy = 1150
    yy = str(d.year)[2:]
    text_c(dr, yy, 1072, cy, 40)
    text_c(dr, yy, 1668, cy, 40)
    text_c(dr, d.month, 1212, cy, 42)
    text_c(dr, d.day, 1360, cy, 42)
    text_c(dr, d.month, 1808, cy, 42)
    text_c(dr, d.day, 1958, cy, 42)
    # 시간: [ ]시 [ ]분 ~ [ ]시 [ ]분
    cy = 1243
    text_c(dr, s[:2], 1150, cy, 42)
    text_c(dr, s[3:], 1312, cy, 42)
    text_c(dr, e[:2], 1652, cy, 42)
    text_c(dr, e[3:], 1842, cy, 42)
    # * 초과시간: [ ] 시간
    m = mins(e) - mins(s)
    text_c(dr, hours_txt(m), 1208, 1329, 42)
    # 명령일: 서식의 "202년" → "2026년" 으로 바꿔 쓰고 [ ]월 [ ]일
    dr.rectangle((980, 1864, 1106, 1916), fill=(255, 255, 255))
    dr.text((1100, 1890), f"{d.year}년", font=font(44), fill=INK, anchor="rm")
    text_c(dr, d.month, 1192, 1890, 44)
    text_c(dr, d.day, 1388, 1890, 44)
    # 승인인원 ( n명 ), 승인시간 [ ]시간 [ ]분 (1인당)
    text_c(dr, f"{len(ppl)}명", 1535, 2703, 40)
    h, r = divmod(m, 60)
    text_c(dr, h, 1562, 3062, 42)
    text_c(dr, r, 1795, 3062, 42)
    return im


# ------------------------------------------------------------------ 초과근무명령부 (15줄)
REG_ROWS = [1016, 1147, 1277, 1408, 1539, 1670, 1801, 1931, 2062, 2193, 2324, 2455, 2586, 2716, 2847, 2978]
REG_COL = [241, 374, 604, 870, 1209, 1892, 2065, 2237]


def paste_sign(im, sig, x0, x1, y0, y1):
    """서명 그림을 칸 안에 비율 유지로 넣기"""
    if sig is None:
        return
    bw, bh = (x1 - x0) - 20, (y1 - y0) - 16
    s = min(bw / sig.width, bh / sig.height)
    w, h = max(1, int(sig.width * s)), max(1, int(sig.height * s))
    sm = sig.resize((w, h), Image.LANCZOS)
    px, py = int((x0 + x1 - w) / 2), int((y0 + y1 - h) / 2)
    im.paste(sm, (px, py), sm)
    if hasattr(im, "items"):
        im.items.append({"t": "img", "x": px, "y": py, "w": w, "h": h, "img": sm})


def load_signs(outdir, month_key):
    """서명 페이지에서 받은 '서명(YYYY-MM).json' → {이름: 투명배경 서명 그림}"""
    import json, base64, io
    sigs = {}
    for f in sorted(os.listdir(outdir)):
        if not (f.startswith("서명") and f.endswith(".json")) or f.startswith("서명요청"):
            continue
        try:
            data = json.load(open(os.path.join(outdir, f), encoding="utf-8"))
        except Exception:
            continue
        if data.get("type") != "ara-overtime-signs" or data.get("month") != month_key:
            continue
        for nm, v in (data.get("signs") or {}).items():
            png = str(v.get("png", ""))
            if not png.startswith("data:image/png;base64,"):
                continue
            img = Image.open(io.BytesIO(base64.b64decode(png.split(",", 1)[1]))).convert("RGBA")
            box = img.getchannel("A").getbbox()
            if box:
                img = img.crop(box)
                # 잉크를 진한 남색으로 통일
                a = img.getchannel("A")
                img = Image.new("RGBA", img.size, (25, 35, 90, 255))
                img.putalpha(a)
                sigs[nm] = img
    return sigs


SIGS = {}


def pages_register(items, ym):
    pages = []
    for p in range(max(1, -(-len(items) // 15))):
        im = form("명령부")
        dr = Rec(im)
        text_c(dr, ym[1], 722, 709, 44)
        for i, x in enumerate(items[p * 15:(p + 1) * 15]):
            y = (REG_ROWS[i] + REG_ROWS[i + 1]) / 2
            c = REG_COL
            text_box(dr, p * 15 + i + 1, c[0], c[1], y, 38)
            text_box(dr, f"{x['d'].month}. {x['d'].day}.", c[1], c[2], y, 40)
            text_box(dr, f"{x['s']}~{x['e']}", c[2], c[3], y, 38)
            text_box(dr, x["name"], c[3], c[4], y, 42)
            text_fit(dr, x["job"], c[4], c[5], REG_ROWS[i], REG_ROWS[i + 1], 40)
            paste_sign(im, SIGS.get(x["name"]), c[5], c[6], REG_ROWS[i], REG_ROWS[i + 1])
        pages.append(im)
    return pages


# ------------------------------------------------------------------ 초과근무일지 (16줄)
JR_ROWS = [1092, 1215, 1338, 1461, 1583, 1706, 1829, 1951, 2074, 2197, 2320, 2443, 2565, 2688, 2811, 2934, 3056]
JR_COL = [241, 386, 583, 851, 1107, 1387, 1891, 2070, 2248]


def pages_journal(name, items, info, ym=None):
    """초과근무일지 (교사별). items 가 여러 달이면(누적 일지) 이어서 적고 맨 끝에 이번 달 합계 + 누계"""
    items = sorted(items, key=lambda x: (x["d"], x["s"]))
    # 달마다 끝에 'M월 계' 줄을 넣어 9월 → 10월 → 11월 … 순서로 쭉 이어 적음
    lines, run = [], 0
    for k in sorted({(x["d"].year, x["d"].month) for x in items}):
        mi = [x for x in items if (x["d"].year, x["d"].month) == k]
        lines += mi
        run += sum(x["m"] for x in mi)
        lines.append({"sub": k, "m": sum(x["m"] for x in mi), "n": len(mi), "run": run})
    pages = []
    n = max(1, -(-len(lines) // 16))
    for p in range(n):
        im = form("일지")
        dr = Rec(im)
        dr.text((400, 786), info.get("반", ""), font=font(42), fill=INK, anchor="lm")
        dr.text((742, 786), info.get("직책", ""), font=font(42), fill=INK, anchor="lm")
        dr.text((1105, 786), name, font=font(42), fill=INK, anchor="lm")
        for i, x in enumerate(lines[p * 16:(p + 1) * 16]):
            y = (JR_ROWS[i] + JR_ROWS[i + 1]) / 2
            c = JR_COL
            if "sub" in x:                     # 월 소계 줄
                text_box(dr, f"{x['sub'][1]}월 계", c[1], c[2], y, 38)
                text_box(dr, "월 합계", c[2], c[3], y, 38)
                text_box(dr, f"{x['n']}회", c[3], c[4], y, 38)
                text_box(dr, hm_txt(x["m"]), c[4], c[5], y, 42)
                text_fit(dr, f"누계 {hm_txt(x['run'])}", c[5], c[6], JR_ROWS[i], JR_ROWS[i + 1], 38)
                continue
            text_box(dr, kind(x), c[0] + 6, c[1], y, 34)
            text_box(dr, f"{x['d'].month}. {x['d'].day}.", c[1], c[2], y, 40)
            text_box(dr, x["s"], c[2], c[3], y, 42)
            text_box(dr, x["e"], c[3], c[4], y, 42)
            text_box(dr, hm_txt(x["m"]), c[4], c[5], y, 42)
            text_fit(dr, x["job"], c[5], c[6], JR_ROWS[i], JR_ROWS[i + 1], 40)
            paste_sign(im, SIGS.get(name), c[6], c[7], JR_ROWS[i], JR_ROWS[i + 1])
        if p == n - 1:
            tot = sum(x["m"] for x in items)
            months = sorted({(x["d"].year, x["d"].month) for x in items})
            if len(months) > 1 and ym:
                cur = [x for x in items if (x["d"].year, x["d"].month) == tuple(ym)]
                txt = (f"{ym[1]}월 : {hm_txt(sum(x['m'] for x in cur))} ({len(cur)}회)    "
                       f"누계({months[0][1]}월~{ym[1]}월) : {hm_txt(tot)} ({len(items)}회)")
            else:
                txt = f"월 합계 : {hm_txt(tot)} ({len(items)}회)"
            dr.text((2248, 3108), txt, font=font(38), fill=INK, anchor="rm")
        pages.append(im)
    return pages


# ------------------------------------------------------------------ 초과근무대장 (14줄)
LG_ROWS = [938, 1095, 1253, 1411, 1568, 1726, 1883, 2041, 2198, 2356, 2514, 2671, 2829, 2986, 3143]
LG_COL = [247, 468, 890, 1562, 2242]


def pages_ledger(totals, staff, ym):
    pages = []
    names = list(totals)
    last = max(0, (len(names) - 1) // 14)
    for p in range(last + 1):
        im = form("대장")
        dr = Rec(im)
        text_c(dr, ym[1], 1372, 337, 60)
        for i, nm in enumerate(names[p * 14:(p + 1) * 14]):
            y = (LG_ROWS[i] + LG_ROWS[i + 1]) / 2
            text_box(dr, staff.get(nm, {}).get("직책", ""), LG_COL[1], LG_COL[2], y, 44)
            text_box(dr, nm, LG_COL[2], LG_COL[3], y, 46)
            text_box(dr, hours_txt(totals[nm]), LG_COL[3], 2125, y, 48, align="r")
        if p == last:
            dr.text((2242, 3195), f"합계 : {hm_txt(sum(totals.values()))}", font=font(42), fill=INK, anchor="rm")
        pages.append(im)
    return pages


# ------------------------------------------------------------------ 저장
def save_pdf(pages, path):
    if not pages:
        return None
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if WITH_DOCX and path.lower().endswith(".pdf"):     # 같은 내용의 수정 가능한 워드 파일
        try:
            save_docx(pages, path[:-4] + ".docx", FORMS)
        except PermissionError:
            LOCKED.append(path[:-4] + ".docx")
    pages = [p.copy() for p in pages]   # 같은 그림을 여러 PDF에 쓸 때 이전 저장 정보가 섞이지 않게
    try:
        pages[0].save(path, "PDF", resolution=300, save_all=True, append_images=pages[1:], quality=85)
    except PermissionError:
        LOCKED.append(path)
        return path if os.path.exists(path) else None
    return path


LOCKED = []


def merge(paths, out):
    paths = [p for p in paths if p and os.path.exists(p)]
    if not paths:
        return None
    w = pypdf.PdfWriter()
    for p in paths:
        w.append(p)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    try:
        w.write(out)
    except PermissionError:
        LOCKED.append(out)
    return out


def newest_input():
    cands = []
    for dp, _, fs in os.walk(os.path.join(ROOT, "결과")):
        cands += [os.path.join(dp, f) for f in fs if f.endswith("입력표.xlsx") and not f.startswith("~$")]
    return max(cands, key=os.path.getmtime) if cands else None


# 예전 버전이 만들던 폴더 (다시 만들 때 정리)
OLD_OUT = ["1_초과근로명령서", "2_초과근무명령부", "4_초과근무대장", "5_교사별", "6_서명페이지 올리기",
           "서류(원 보관용)", "개인별 서명용"]
JOURNAL_DIR = "3_초과근무일지"


def month_inputs():
    """결과 폴더의 'YYYY년 M월' 폴더마다 있는 입력표 → [((년, 월), 경로)] 날짜순"""
    res = []
    base = os.path.join(ROOT, "결과")
    for dname in os.listdir(base) if os.path.isdir(base) else []:
        m = re.match(r"(\d{4})년 (\d{1,2})월$", dname)
        f = os.path.join(base, dname, f"{dname} 초과근무 입력표.xlsx")
        if m and os.path.exists(f):
            res.append(((int(m.group(1)), int(m.group(2))), f))
    return sorted(res)


def journal_start(conf):
    m = re.match(r"\s*(\d{4})\D+(\d{1,2})", str(conf.get("일지 시작월", "") or ""))
    return (int(m.group(1)), int(m.group(2))) if m else None


def journal_from(conf, ym):
    """ym 달 일지가 몇 월부터 이어지는지: 설정 '일지 시작월'(2026-09)부터, 학년도(3월~다음 해 2월) 안에서 누적.
    예) 2026-09 시작 → 9·10·11·12·1·2월까지 한 일지로 쭉 이어지고, 3월부터는 새 일지"""
    y, m = ym
    school = (y, 3) if m >= 3 else (y - 1, 3)
    start = journal_start(conf)
    if not start or start > tuple(ym):
        return tuple(ym)
    return max(start, school)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    src = args[0] if args else newest_input()
    if not src:
        print("입력표가 없습니다. 먼저 출근부를 불러오세요.")
        sys.exit(1)
    out = generate(src, cascade="--no-cascade" not in sys.argv)
    if out and "--no-open" not in sys.argv:
        os.startfile(out)


def generate(src, cascade=True):
    print(f"입력표: {src}")
    LOCKED.clear()
    staff, conf = load_settings()
    rows, errs = load_rows(src, conf)
    if errs:
        print("※ 아래 행은 건너뛰었습니다:")
        for e in errs:
            print("   ", e)
    if not rows:
        print("포함(O) 된 초과근무가 없습니다.")
        sys.exit(1)
    ym = (rows[0]["d"].year, rows[0]["d"].month)
    out = os.path.dirname(os.path.abspath(src))

    # 이전 결과 정리: 이 프로그램이 만든 일지 파일만 지움 (원감이 따로 저장한 파일은 그대로 둠)
    jdir = os.path.join(out, JOURNAL_DIR)
    if os.path.isdir(jdir):
        for f in os.listdir(jdir):
            if f.startswith("초과근무일지_") and f.lower().endswith((".pdf", ".docx")):
                try:
                    os.remove(os.path.join(jdir, f))
                except OSError:
                    pass
    cbase = os.path.join(ROOT, "결과", "교사별")
    if os.path.isdir(cbase):
        for t in os.listdir(cbase):
            shutil.rmtree(os.path.join(cbase, t, f"{ym[0]}년 {ym[1]}월"), ignore_errors=True)
            try:
                os.rmdir(os.path.join(cbase, t))
            except OSError:
                pass
        try:
            os.rmdir(cbase)
        except OSError:
            pass

    by = OrderedDict((nm, []) for nm in staff)          # 교사 순서: 설정 명단 순
    for x in rows:
        by.setdefault(x["name"], []).append(x)
    by = OrderedDict((k, v) for k, v in by.items() if v)

    mkey = f"{ym[0]}-{ym[1]:02d}"
    SIGS.clear()
    SIGS.update(load_signs(out, mkey))

    # 1. 초과근로명령서 (전체): 날짜·시간대별 1장씩, 날짜·시간순으로 한 파일
    groups = OrderedDict()
    for x in sorted(rows, key=lambda x: (x["d"], x["s"], x["e"], x["name"])):
        groups.setdefault((x["d"], x["s"], x["e"]), []).append(x)
    order_pages = [page_order(d, s, e, [x["name"] for x in v], v[0]["reason"]) for (d, s, e), v in groups.items()]
    f1 = save_pdf(order_pages, os.path.join(out, "1_초과근로명령서.pdf"))

    # 2. 초과근무명령부 (전체): 16:30 건 포함 교사 전체, 날짜·시간순
    f2 = save_pdf(pages_register(sorted(rows, key=lambda x: (x["d"], x["s"], x["name"])), ym),
                  os.path.join(out, "2_초과근무명령부.pdf"))

    # 3. 초과근무일지 (교사별, 일지 시작월부터 이번 달까지 이어서 누적)
    start = journal_from(conf, ym)
    jrows = list(rows)
    jmonths = [ym]
    if start < tuple(ym):
        for k, pth in month_inputs():
            if start <= k < tuple(ym):
                try:
                    prev, _ = load_rows(pth, conf)
                    jrows += prev
                    jmonths.append(k)
                except Exception as ex:
                    print(f"※ {k[0]}년 {k[1]}월 입력표를 읽지 못해 일지 누적에서 뺐습니다: {ex}")
    jby = OrderedDict((nm, []) for nm in staff)
    for x in jrows:
        jby.setdefault(x["name"], []).append(x)
    jr = [save_pdf(pages_journal(nm, it, staff.get(nm, {}), ym), os.path.join(jdir, f"초과근무일지_{nm}.pdf"))
          for nm, it in jby.items() if it]
    if len(jmonths) > 1:
        ms = sorted(jmonths)
        print(f"초과근무일지: {ms[0][1]}월~{ms[-1][1]}월 누적")

    # 4. 초과근무대장 (전체)
    f4 = save_pdf(pages_ledger(OrderedDict((nm, sum(x["m"] for x in it)) for nm, it in by.items()), staff, ym),
                  os.path.join(out, "4_초과근무대장.pdf"))

    # 0. 전체 인쇄용 (원 보관)
    all_pdf = os.path.join(out, "0_전체 인쇄용.pdf")
    merge([f1, f2] + jr + [f4], all_pdf)
    for f in os.listdir(out):
        if f.startswith("서명요청 자료") and f.endswith(".json"):
            os.remove(os.path.join(out, f))

    if LOCKED:
        print(f"※ 열려 있어서 새로 저장하지 못한 파일 {len(LOCKED)}개 (PDF 보기 창을 닫고 다시 실행하세요):")
        for p in LOCKED:
            print("   ", os.path.relpath(p, out))
    print(f"완료: {len(rows)}건 / 총 {hm_txt(sum(x['m'] for x in rows))}")
    for nm, it in by.items():
        print(f"   {nm}: {hm_txt(sum(x['m'] for x in it))} ({len(it)}회)")
    print(out)
    # 뒤 달이 이미 있으면 그 달 일지(누적)도 다시 만들어 항상 이어지게
    if cascade:
        for k, pth in month_inputs():
            if k > tuple(ym):
                print()
                print(f"→ {k[0]}년 {k[1]}월 서류도 다시 만듭니다 (일지 누적 반영)")
                try:
                    generate(pth, cascade=False)
                except SystemExit:
                    pass
    return out


if __name__ == "__main__":
    main()
