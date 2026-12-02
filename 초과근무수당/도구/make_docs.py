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
ONLINE = "--online" in sys.argv   # 온라인 서명 페이지용 폴더(기본 끔)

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

    day_reason = read_day_reasons(wb)      # 날짜별 직접 작성한 사유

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
        reason = day_reason.get(d) or (r[c_rsn] if c_rsn is not None else None)
        rows.append({"d": d, "name": str(r[c_n]).strip(), "s": s, "e": e,
                     "m": mins(e) - mins(s), "job": (r[c_job] if c_job is not None and r[c_job] else conf["근무내용"]),
                     "reason": reason, "split": s == SPLIT_START})
    # 사유를 직접 쓰지 않은 날 → 그날 명령부의 근무내용으로 자동 문장
    for d in {x["d"] for x in rows}:
        auto = auto_reason([x["job"] for x in rows if x["d"] == d], conf)
        for x in rows:
            if x["d"] == d and not x["reason"]:
                x["reason"] = auto
    rows.sort(key=lambda x: (x["d"], x["split"], x["s"], x["name"]))
    return rows, errs


def auto_reason(jobs, conf):
    """그날 근무내용으로 근로명령사유 문장 만들기 (기본 근무내용뿐이면 기본 사유)"""
    uniq = [str(j).strip() for j in dict.fromkeys(jobs) if j and str(j).strip() and str(j).strip() != conf["근무내용"]]
    return (", ".join(uniq) + "에 따른 초과근무") if uniq else conf["근로명령사유"]


def read_day_reasons(wb):
    """근로명령사유 시트 → {날짜: 직접 작성한 사유}  (예전 형식 날짜·시작·종료별 시트도 읽음)"""
    out = {}
    if "근로명령사유" not in wb.sheetnames:
        return out
    ws = wb["근로명령사유"]
    head = [str(c.value or "").split(chr(10))[0].strip() for c in ws[1]]
    ci = next((i for i, h in enumerate(head) if h.startswith("근로명령사유")), None)
    if ci is None:
        return out
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and r[0] and ci < len(r) and r[ci] and str(r[ci]).strip():
            try:
                out.setdefault(to_date(r[0]), str(r[ci]).strip())
            except Exception:
                pass
    return out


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
            text_box(dr, x["job"], c[4], c[5], y, 40)
            paste_sign(im, SIGS.get(x["name"]), c[5], c[6], REG_ROWS[i], REG_ROWS[i + 1])
        pages.append(im)
    return pages


# ------------------------------------------------------------------ 초과근무일지 (16줄)
JR_ROWS = [1092, 1215, 1338, 1461, 1583, 1706, 1829, 1951, 2074, 2197, 2320, 2443, 2565, 2688, 2811, 2934, 3056]
JR_COL = [241, 386, 583, 851, 1107, 1387, 1891, 2070, 2248]


def pages_journal(name, items, info):
    pages = []
    n = max(1, -(-len(items) // 16))
    for p in range(n):
        im = form("일지")
        dr = Rec(im)
        dr.text((400, 786), info.get("반", ""), font=font(42), fill=INK, anchor="lm")
        dr.text((742, 786), info.get("직책", ""), font=font(42), fill=INK, anchor="lm")
        dr.text((1105, 786), name, font=font(42), fill=INK, anchor="lm")
        for i, x in enumerate(items[p * 16:(p + 1) * 16]):
            y = (JR_ROWS[i] + JR_ROWS[i + 1]) / 2
            c = JR_COL
            text_box(dr, kind(x), c[0] + 6, c[1], y, 34)
            text_box(dr, f"{x['d'].month}. {x['d'].day}.", c[1], c[2], y, 40)
            text_box(dr, x["s"], c[2], c[3], y, 42)
            text_box(dr, x["e"], c[3], c[4], y, 42)
            text_box(dr, hm_txt(x["m"]), c[4], c[5], y, 42)
            text_box(dr, x["job"], c[5], c[6], y, 40)
            paste_sign(im, SIGS.get(name), c[6], c[7], JR_ROWS[i], JR_ROWS[i + 1])
        if p == n - 1:
            tot = sum(x["m"] for x in items)
            dr.text((2248, 3108), f"월 합계 : {hm_txt(tot)} ({len(items)}회)", font=font(40), fill=INK, anchor="rm")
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


UPLOAD_DIR = "6_서명페이지 올리기"
OUT_DIRS = ["1_초과근로명령서", "2_초과근무명령부", "3_초과근무일지", "4_초과근무대장", "5_교사별",
            UPLOAD_DIR, "서류(원 보관용)", "개인별 서명용"]   # 뒤의 두 개는 이전 버전 폴더(정리용)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    src = args[0] if args else newest_input()
    if not src:
        print("입력표가 없습니다. 먼저 [1_출근부 인식하기] 를 실행하세요.")
        sys.exit(1)
    print(f"입력표: {src}")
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
    # 이전 결과 정리 (다시 만들 때 남은 파일이 섞이지 않도록)
    for d_ in OUT_DIRS:
        shutil.rmtree(os.path.join(out, d_), ignore_errors=True)
    old_all = os.path.join(out, "0_전체 인쇄용.pdf")
    if os.path.exists(old_all):
        os.remove(old_all)
    D = {k: os.path.join(out, k) for k in OUT_DIRS[:5]}

    by = OrderedDict((nm, []) for nm in staff)          # 교사 순서: 설정 명단 순
    for x in rows:
        by.setdefault(x["name"], []).append(x)
    by = OrderedDict((k, v) for k, v in by.items() if v)

    # 이미 받은 서명 불러오기 (서명(YYYY-MM).json 이 이 폴더에 있으면 근무자 칸에 넣음)
    import json
    mkey = f"{ym[0]}-{ym[1]:02d}"
    WD = "월화수목금토일"
    SIGS.clear()
    SIGS.update(load_signs(out, mkey))
    if SIGS:
        print(f"서명 {len(SIGS)}명 반영: {', '.join(SIGS)}")

    # 서명 페이지(온라인) 업로드용: 서류 쪽 그림 + 자료.json
    up = os.path.join(out, UPLOAD_DIR)
    if ONLINE:
        os.makedirs(up, exist_ok=True)
    cnt = {"n": 0}

    def jpgs(pages, prefix):
        if not ONLINE:
            return []
        names = []
        for im in pages:
            cnt["n"] += 1
            fn = f"{prefix}{cnt['n']:03d}.jpg"
            im.resize((1240, int(im.height * 1240 / im.width)), Image.LANCZOS).save(os.path.join(up, fn), "JPEG", quality=72)
            names.append(fn)
        return names

    folders = OrderedDict((k, []) for k in ("1_초과근로명령서", "1_초과근로명령서/16시30분", "2_초과근무명령부", "3_초과근무일지", "4_초과근무대장"))
    tid_of = {nm: f"t{i}" for i, nm in enumerate(by, start=1)}
    tfiles = {nm: [] for nm in by}

    # 1. 명령서: 날짜·시간대별 1장
    groups = OrderedDict()
    for x in rows:
        groups.setdefault((x["d"], x["s"], x["e"]), []).append(x)
    order_files, order_files_split, order_of = [], [], {}
    order_pages = {}                       # PDF 경로 → 쪽 그림 (합친 워드 파일용)
    for (d, s, e), v in groups.items():
        sub = os.path.join(D["1_초과근로명령서"], "16시30분") if s == SPLIT_START else D["1_초과근로명령서"]
        label = f"{d.month:02d}월{d.day:02d}일 {s.replace(':', '시')}분~{e.replace(':', '시')}분"
        fn = os.path.join(sub, label + ".pdf")
        pg = [page_order(d, s, e, [x["name"] for x in v], v[0]["reason"])]
        save_pdf(pg, fn)
        order_pages[fn] = pg
        folders["1_초과근로명령서/16시30분" if s == SPLIT_START else "1_초과근로명령서"].append({"label": label, "files": jpgs(pg, "a")})
        (order_files_split if s == SPLIT_START else order_files).append(fn)
        for x in v:
            order_of.setdefault(x["name"], []).append(fn)
            tfiles[x["name"]].append({"label": "초과근로명령서 " + label, "files": jpgs(pg, tid_of[x["name"]] + "_")})
    merge(order_files, os.path.join(D["1_초과근로명령서"], "_명령서 전체.pdf"))
    merge_docx = lambda fns, out_path: save_docx([p for f in fns for p in order_pages[f]], out_path, FORMS) if fns else None
    merge_docx(order_files, os.path.join(D["1_초과근로명령서"], "_명령서 전체.docx"))
    merge(order_files_split, os.path.join(D["1_초과근로명령서"], "16시30분", "_명령서(16시30분) 전체.pdf"))

    # 2. 명령부: 16:30~17:30 건까지 모두 포함해 교사 전체를 날짜·시간순 한 명령부로
    reg_rows = sorted(rows, key=lambda x: (x["d"], x["s"], x["name"]))
    pn = pages_register(reg_rows, ym)
    reg = save_pdf(pn, os.path.join(D["2_초과근무명령부"], f"초과근무명령부({ym[1]}월).pdf"))
    reg_s = None
    folders["2_초과근무명령부"].append({"label": f"초과근무명령부({ym[1]}월)", "files": jpgs(pn, "a")})

    # 3. 일지 (교사별)
    jr = []
    for nm, it in by.items():
        pg = pages_journal(nm, it, staff.get(nm, {}))
        jr.append(save_pdf(pg, os.path.join(D["3_초과근무일지"], f"초과근무일지_{nm}.pdf")))
        folders["3_초과근무일지"].append({"label": f"초과근무일지_{nm}", "files": jpgs(pg, "a")})

    # 4. 대장
    pg = pages_ledger(OrderedDict((nm, sum(x["m"] for x in it)) for nm, it in by.items()), staff, ym)
    lg = save_pdf(pg, os.path.join(D["4_초과근무대장"], f"초과근무대장({ym[1]}월).pdf"))
    folders["4_초과근무대장"].append({"label": f"초과근무대장({ym[1]}월)", "files": jpgs(pg, "a")})

    # 5. 교사별 폴더: 서명용(본인 명령부 줄 + 본인 일지) + 본인 명령서
    per = []
    for nm, it in by.items():
        tdir = os.path.join(D["5_교사별"], nm)
        reg_pages = pages_register(sorted(it, key=lambda x: (x["d"], x["s"])), ym)   # 16:30 건 포함 한 명령부
        jr_pages = pages_journal(nm, it, staff.get(nm, {}))
        pages = reg_pages + jr_pages
        per.append(save_pdf(pages, os.path.join(tdir, f"{ym[1]}월 {nm} 서명용(명령부+일지).pdf")))
        merge(order_of.get(nm, []), os.path.join(tdir, f"{ym[1]}월 {nm} 초과근로명령서.pdf"))
        merge_docx(order_of.get(nm, []), os.path.join(tdir, f"{ym[1]}월 {nm} 초과근로명령서.docx"))
        # 결과\교사별\<이름>\<YYYY년 M월>\ : 여러 달을 교사별로 모아 보기
        cdir = os.path.join(ROOT, "결과", "교사별", nm, f"{ym[0]}년 {ym[1]}월")
        shutil.rmtree(cdir, ignore_errors=True)
        os.makedirs(cdir, exist_ok=True)
        merge(order_of.get(nm, []), os.path.join(cdir, "1_초과근로명령서.pdf"))
        merge_docx(order_of.get(nm, []), os.path.join(cdir, "1_초과근로명령서.docx"))
        save_pdf(reg_pages, os.path.join(cdir, "2_초과근무명령부.pdf"))
        save_pdf(jr_pages, os.path.join(cdir, "3_초과근무일지.pdf"))
        tfiles[nm].insert(0, {"label": "서명용(명령부+일지)", "files": jpgs(pages, tid_of[nm] + "_")})
    merge(per, os.path.join(D["5_교사별"], "_교사별 서명용 전체(인쇄용).pdf"))

    # 0. 전체 인쇄용 (원 보관)
    merge(order_files + order_files_split + [reg, reg_s] + jr + [lg], old_all)

    payload = {"type": "ara-overtime", "version": 2, "month": mkey, "label": f"{ym[0]}년 {ym[1]}월",
               "folders": [{"label": k, "items": v} for k, v in folders.items() if v], "teachers": []}
    for nm, it in by.items():
        info = staff.get(nm, {})
        payload["teachers"].append({
            "tid": tid_of[nm], "name": nm, "position": info.get("직책", ""), "cls": info.get("반", ""),
            "total": sum(x["m"] for x in it), "files": tfiles[nm],
            "rows": [{"date": x["d"].isoformat(), "d": f"{x['d'].month}. {x['d'].day}.({WD[x['d'].weekday()]})",
                      "s": x["s"], "e": x["e"], "min": x["m"], "job": str(x["job"]), "kind": kind(x),
                      "split": x["split"]} for x in it]})
    if ONLINE:
        with open(os.path.join(up, "자료.json"), "w", encoding="utf-8") as fp:
            json.dump(payload, fp, ensure_ascii=False, indent=1)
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
    if "--no-open" not in sys.argv:
        os.startfile(out)


if __name__ == "__main__":
    main()
