# -*- coding: utf-8 -*-
"""초과근무 도우미 사용 설명서(.docx) 만들기"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
IMG = os.path.join(HERE, "_설명서그림")
OUT = os.path.join(ROOT, "초과근무 도우미 사용설명서.docx")
FONT = "맑은 고딕"
ACC = RGBColor(0xC9, 0x58, 0x1A)
INK = RGBColor(0x1D, 0x20, 0x25)
MUTE = RGBColor(0x5D, 0x63, 0x6C)

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for m in ("left_margin", "right_margin"):
    setattr(sec, m, Cm(2.0))
sec.top_margin, sec.bottom_margin = Cm(1.8), Cm(1.8)


def set_font(style, size, bold=False, color=INK):
    style.font.name = FONT
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = color
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(k), FONT)


set_font(doc.styles["Normal"], 11)
doc.styles["Normal"].paragraph_format.space_after = Pt(4)
doc.styles["Normal"].paragraph_format.line_spacing = 1.25
for name, size in (("Title", 24), ("Heading 1", 16), ("Heading 2", 12.5)):
    st = doc.styles[name]
    set_font(st, size, True, ACC if name != "Heading 2" else INK)
    st.paragraph_format.space_before = Pt(14 if name == "Heading 1" else 8)
    st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.keep_with_next = True


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    tcPr.append(sh)


def para(text, bold=False, color=None, size=None, align=None, after=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    if color:
        r.font.color.rgb = color
    if size:
        r.font.size = Pt(size)
    if align:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def rich(parts, style=None):
    """parts: [(text, bold)]"""
    p = doc.add_paragraph(style=style)
    for t, b in parts:
        r = p.add_run(t)
        r.bold = b
    return p


def bullet(text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_lead:
        p.add_run(bold_lead).bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(2)
    return p


def table(rows, widths, head=True, fill="EEF1DC"):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = Cm(widths[j])
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.size = Pt(10)
            if head and i == 0:
                r.bold = True
                shade(c, fill)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def picture(name, caption, width=16.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(os.path.join(IMG, name), width=Cm(width))
    p.paragraph_format.space_after = Pt(2)
    para(caption, color=MUTE, size=9, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)


# ------------------------------------------------------------------ 표지
doc.add_paragraph(style="Title").add_run("초과근무 도우미 사용 설명서")
para("국공립 아라캐슬 어린이집 · 월별 초과근무 서류 자동 작성", color=MUTE, size=12, after=14)
para("월별 출근부 PDF 한 개만 불러오면 초과근로명령서 · 초과근무명령부 · 초과근무일지 · 초과근무대장이 "
     "원장님 서식 그대로 자동으로 채워집니다. 원감은 근무내용과 근로명령사유만 적고, 출력해서 서명·결재를 받으면 됩니다.")

doc.add_heading("한눈에 보기", level=1)
flow = [["1", "2", "3", "4", "5"],
        ["출근부 PDF\n불러오기", "명령부\n자동 작성", "명령 사유 작성\n(일자·시간대별)", "저장하고\n서류 만들기", "확인 · 인쇄\n→ 서명 · 결재"]]
t = doc.add_table(rows=2, cols=5)
t.style = "Table Grid"
t.alignment = WD_TABLE_ALIGNMENT.CENTER
for j in range(5):
    for i in range(2):
        c = t.cell(i, j)
        c.width = Cm(3.4)
        c.text = ""
        lines = flow[i][j].split("\n")
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        for k, ln in enumerate(lines):
            r = p.add_run(ln)
            r.font.size = Pt(14 if i == 0 else 10)
            r.bold = i == 0
            if i == 0:
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            if k < len(lines) - 1:
                r.add_break()
        shade(c, "C9581A" if i == 0 else "FAFAF7")
doc.add_paragraph()

# ------------------------------------------------------------------ 시작
doc.add_heading("1. 앱 열기", level=1)
rich([("바탕화면의 ", False), ("[초과근무 도우미]", True), (" 아이콘(성 모양)을 더블클릭합니다. "
     "같은 바로가기가 바탕화면\\클로드\\초과근무수당 폴더 안에도 있습니다.", False)])
bullet("인터넷이나 클로드 없이 이 컴퓨터에서만 동작합니다.")
bullet("처음에는 빈 화면입니다. 출근부를 불러오면 그 달 자료가 생기고, 위쪽 [월 선택]에서 지난달 자료도 언제든 다시 열 수 있습니다.")
picture("start.png", "처음 화면 (출근부를 불러오기 전)", width=15)

doc.add_heading("2. 매달 하는 순서", level=1)
doc.add_heading("① 새 달 시작 — 출근부 PDF 불러오기", level=2)
rich([("[＋ 새 달: 출근부 PDF 불러오기]", True), ("를 누르고 그 달 교직원 출근부 PDF(스캔본)를 고릅니다. "
     "1~2분 뒤 자동 입력이 끝났다는 안내가 나옵니다.", False)])
bullet("출근부가 거꾸로 스캔되어도 자동으로 바로 세워 읽습니다.")
bullet("이미 만든 달을 다시 불러오면 입력표를 새로 만들고, 기존 입력표는 '_이전_' 이름으로 보관합니다.")

doc.add_heading("② 초과근무명령부 확인", level=2)
para("출근부를 토대로 초과근무명령부(누가 · 언제 · 몇 시간)가 먼저 자동으로 만들어집니다. 시간 · 포함 여부 등 틀린 곳을 고칩니다. 근무내용은 다음 단계(일자별 작성)에서 한 번에 채워집니다.")
picture("tab0.png", "① 초과근무명령부 · 근무내용 탭 (예시 화면)")
bullet(" 칸을 더블클릭해 입력합니다. 초과근무명령부와 초과근무일지에 들어갑니다. (예: 서류준비, 추석행사준비)", "근무내용")
bullet(" 여러 줄을 Ctrl/Shift+클릭으로 고른 뒤, 위 입력칸에 적고 [한꺼번에 넣기]를 누릅니다.", "한꺼번에 넣기")
bullet(" 칸을 더블클릭하면 O/X가 바뀝니다. X는 서류에서 빠집니다.", "포함")
bullet(" 칸을 더블클릭해 시간을 고칩니다. (예: 18:00~19:30)", "초과시간대")
bullet(" 출근부에 없는 초과근무를 직접 넣을 때 [＋ 줄 추가] → 날짜·성명·시간·근무내용 입력.", "줄 추가 :")
bullet(" 잘못 들어간 줄을 골라 [선택 줄 삭제]. 잠시 빼기만 하려면 포함을 X로 바꿉니다.", "줄 삭제 :")
bullet(" 출근부 비고와 근태형태가 달라 확인이 필요한 줄입니다. 출근부 원본과 대조해 주세요.", "노란 줄 :")
bullet(" 시간을 읽지 못한 줄입니다. [입력표 엑셀로 열기]에서 초과시작·초과종료를 적고 포함을 O로 바꿉니다.", "빨간 줄 :")

doc.add_heading("③ 명령 사유 적기 — 일자 · 시간대별", level=2)
picture("tab1.png", "② 명령 사유 (일자·시간대별) 탭 (예시 화면)")
rich([("①에서 만든 명령부를 토대로 ", False), ("일자 · 시간대마다 한 줄", True),
      ("씩 나옵니다. 한 줄이 초과근로명령서 1장입니다. 날짜 · 시간대 · 대상자를 보고 '명령 사유' 칸을 더블클릭해 적습니다.", False)])
table([["한 줄에 적은 사유가 들어가는 곳", ""],
       ["초과근로명령서", "그 날짜 · 시간대 명령서의 근로명령사유"],
       ["초과근무명령부", "그 시간대 선생님들 줄의 근무내용"],
       ["초과근무일지", "그 시간대 선생님들 일지의 근무내용"]], [6.0, 11.0])
bullet(" 같은 날이라도 시간대가 다르면 따로 적을 수 있습니다. 예: 10/14 08:00~09:00 김희진 '서류점검', 16:30~17:30 장은진 '캐슬마당놀이 뒷정리'", "시간대별로 :")
bullet(" 사유를 한 줄에 적으면, 아직 비어 있는 다른 모든 일자·시간대 줄에도 같은 사유가 자동으로 들어갑니다. 이미 적은 줄은 그대로이니, 다른 날만 해당 줄을 고치면 됩니다.", "한 번에 채우기 :")
bullet(" 이미 적은 줄까지 모두 같은 사유로 바꾸려면 위 입력칸에 적고 [모든 줄에 같은 사유]를 누릅니다. 몇 줄만 바꾸려면 줄을 고른 뒤 [선택한 줄에 넣기].", "전체 바꾸기 :")
bullet(" 비워둔 줄은 기본 사유 문장(회색)이 들어가고, 명령부·일지 근무내용도 그 문장과 똑같이 들어갑니다.", "비워두면 :")
bullet(" 같은 시간대 중 한 선생님만 다르면 ①에서 그 줄의 근무내용만 따로 적습니다. ①의 ↳ 표시는 ② 사유를 따라가는 줄입니다.", "한 사람만 다를 때 :")
bullet(" ①에서 시간을 고치면 적어둔 사유도 새 시간대로 따라갑니다.", "시간을 고치면 :")

doc.add_heading("초과근무일지는 9월부터 이어서 (누적)", level=2)
para("초과근무일지는 선생님별로 따로 만들어지고, 달마다 새로 시작하지 않고 날짜순으로 시작월(9월)부터 이어서 적힙니다. 10월 서류를 만들면 일지에 9월 줄 다음에 10월 줄이 이어지고, "
     "합계·누계 줄 없이 날짜순으로 쭉 이어지고, 한 장(16줄)이 넘으면 다음 장으로 이어집니다. 9월~다음 해 2월까지 한 일지이고 3월부터 새로 시작합니다.")
bullet(" 9월을 고쳐서 다시 만들면 10월 이후 일지도 자동으로 다시 만들어집니다.", "앞 달을 고치면 :")
bullet(" 시작월은 [교직원 설정] → '기본값' 시트의 '일지 시작월'(예: 2026-09)에서 바꿉니다.", "시작월 :")

doc.add_heading("④ 초과근무대장 확인", level=2)
picture("tab2.png", "③ 초과근무대장 탭", width=15)
para("교사별 횟수와 총근무시간이 ① 목록(포함=O)을 바탕으로 자동 계산됩니다. 확인만 하면 됩니다.")

doc.add_heading("⑤ 저장하고 서류 만들기 → 출력", level=2)
picture("tab3.png", "④ 서류 보기 · 인쇄 탭")
rich([("오른쪽 아래 ", False), ("[저장하고 서류 만들기]", True), ("를 누르면 1분 정도 뒤 모든 서류가 새로 만들어지고 ④ 탭이 열립니다.", False)])
bullet(" 화면에서 서류를 먼저 확인합니다. 고칠 곳이 있으면 ①·② 탭에서 고치고 다시 [저장하고 서류 만들기].", "[미리보기] :")
bullet(" 명령서·명령부·일지·대장 전체를 프린터로 바로 보냅니다. [명령부만 인쇄]도 있습니다.", "[전체 인쇄] :")
bullet(" 출력 후 초과근무명령부와 초과근무일지의 '근무자' 칸에 선생님 서명을 받고, 원장 결재를 받습니다.", "서명·결재 :")

# ------------------------------------------------------------------ 핸드폰
doc.add_heading("⑥ 핸드폰과 연동 (OneDrive)", level=2)
rich([("④ 탭의 ", False), ("'서류를 만들 때마다 OneDrive에도 자동 저장'", True),
      ("이 켜져 있으면, 서류를 만들 때마다 그 달 PDF가 OneDrive의 '초과근무 서류' 폴더에 함께 저장됩니다.", False)])
bullet("핸드폰에 OneDrive 앱을 설치하고 컴퓨터와 같은 계정으로 로그인합니다.")
bullet("OneDrive 앱 → 초과근무 서류 → 2026년 10월 에서 서류를 보고, 인쇄하거나 카톡으로 보낼 수 있습니다.")
bullet("자동 저장을 끈 경우에는 [지금 핸드폰으로 보내기]를 누릅니다.")
bullet("핸드폰에서는 보기·인쇄·전달만 됩니다. 내용 수정은 컴퓨터의 앱에서 합니다.")

# ------------------------------------------------------------------ 기준
doc.add_heading("3. 초과근무 판단 기준", level=1)
table([["구분", "내용"],
       ["초과시간", "출근부 비고란의 'N시간 초과'를 그대로 사용 (비고가 없으면 근태형태가 9시간보다 긴 만큼, 노란 줄로 표시)"],
       ["08:00 조기출근", "08:00부터 (예: 08:00~09:00)"],
       ["09:00 출근", "18:00 이후 (예: 18:00~19:00)"],
       ["07:30 출근", "16:30 이후 (예: 16:30~17:30)"],
       ["16:30~17:30 건", "초과근로명령서만 따로(16시30분 폴더). 초과근무명령부는 교사 전체를 한 부로 날짜·시간순"],
       ["제외되는 것", "비고 없이 퇴근만 늦은 날 → 입력표의 '참고_미포함' 시트에만 표시 (인정하려면 목록에 추가)"]],
      [3.6, 13.4])

# ------------------------------------------------------------------ 결과물
doc.add_heading("4. 만들어지는 서류와 폴더", level=1)
para("바탕화면\\클로드\\초과근무수당\\결과 폴더에 달마다 정리됩니다.", color=MUTE)
table([["폴더 / 파일", "내용"],
       ["결과\\2026년 10월\\0_전체 인쇄용.pdf", "그 달 서류 전부 (원 보관용)"],
       ["1_초과근로명령서.pdf", "전체 한 파일 (날짜·시간대별 1장씩, 날짜순)"],
       ["2_초과근무명령부.pdf", "전체 한 파일 (교사 전체, 16:30 건 포함)"],
       ["3_초과근무일지 폴더", "선생님별 1개씩, 시작월(9월)부터 날짜순으로 쭉 이어서 누적"],
       ["4_초과근무대장.pdf", "전체 한 파일 (교사별 총근무시간)"],
       ["…입력표.xlsx", "앱이 쓰는 자료 파일 (엑셀로 직접 고쳐도 됨)"]],
      [7.0, 10.0])
rich([("모든 PDF 옆에는 같은 이름의 ", False), ("워드 파일(.docx)", True),
      ("이 있습니다. 워드로 열면 서식은 그대로이고 칸 안의 글자만 클릭해서 고칠 수 있습니다.", False)])

# ------------------------------------------------------------------ 문제 해결
doc.add_heading("5. 이럴 땐 이렇게", level=1)
table([["상황", "해결"],
       ["'입력표가 엑셀에서 열려 있습니다'", "엑셀 창을 닫고 다시 누릅니다."],
       ["'열려 있던 파일은 새로 저장하지 못했습니다'", "PDF·워드 보기 창을 닫고 [저장하고 서류 만들기]를 다시 누릅니다."],
       ["워드에서 고친 내용이 사라짐", "[저장하고 서류 만들기]는 워드 파일도 새로 만듭니다. 계속 남길 내용은 앱에서 고치거나, 고친 워드는 다른 이름으로 저장하세요."],
       ["선생님 직책·반이 바뀜, 새 선생님", "앱 오른쪽 위 [교직원 설정] → 엑셀에서 고치고 저장 → 그 달을 다시 열고 서류 만들기"],
       ["기본 근무내용·기본 사유를 바꾸고 싶음", "[교직원 설정]의 '기본값' 시트에서 바꿉니다."],
       ["이름이 이상하게 읽힘", "출근부 스캔이 흐린 경우입니다. 안내창의 '명단에 없습니다' 문구를 보고 입력표에서 고칩니다."],
       ["서식이 바뀜", "새 서식 PDF를 받으면 칸 위치를 다시 맞춰야 합니다 (클로드에게 요청)."]],
      [6.0, 11.0])

doc.add_heading("6. 주의", level=1)
bullet("결과 폴더와 출근부에는 선생님 개인정보가 들어 있으니 외부로 보내거나 인터넷에 올리지 마세요.")
bullet("서식 그림에는 어린이집 직인이 들어 있습니다. 도구\\양식 폴더는 외부에 공유하지 마세요.")
para("")
para("도움이 필요하면: 바탕화면\\클로드\\초과근무수당\\사용법.txt", color=MUTE, size=9)

# 쪽 번호
sec.footer.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
sec.footer.paragraphs[0]._p.append(fld)

doc.save(OUT)
print(OUT)
