# -*- coding: utf-8 -*-
"""회의록 .docx 생성기 — ddokham-meeting-minute 스킬 서식(단일 표 6행)을 python-docx로 구현.

사용법: python make_minutes.py <meeting_data.json> <output.docx>

meeting_data.json 형식:
{
  "일시": "...", "회의장소": "...", "주관": "...", "작성자": "...",
  "참석자": ["...", ...], "보고대상": "...",
  "내용": [ {"주항목": "회의명", "하위": ["..."]}, ... ]
}
하위 항목 문자열이 "  "(공백 2칸)로 시작하면 한 단계 더 들여쓴다.
"""
import json
import sys

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "맑은 고딕"
HEADER_BG = "D6EAF8"  # 하늘색 (스킬 규격)
COL_WIDTHS = [Cm(5.5), Cm(5.5), Cm(6.0)]


def set_run(run, text=None, size=11, bold=False):
    if text is not None:
        run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)


def shade_cell(cell, color):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), color)
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tc_mar.append(el)
    cell._tc.get_or_add_tcPr().append(tc_mar)


def fill_cell(cell, lines, size=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
              valign=WD_ALIGN_VERTICAL.CENTER, bg=None):
    """lines: [(text, bold)] 또는 문자열 리스트. 첫 문단 재사용, 이후 문단 추가."""
    cell.vertical_alignment = valign
    if bg:
        shade_cell(cell, bg)
    set_cell_margins(cell)
    if isinstance(lines, str):
        lines = [lines]
    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(0)
        run = p.add_run()
        set_run(run, line, size=size, bold=bold)
    return cell


def build(data, out_path):
    doc = Document()
    # A4 + 여백
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    sec.left_margin = sec.right_margin = Cm(2.0)

    table = doc.add_table(rows=6, cols=3)
    table.style = "Table Grid"
    table.autofit = False
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = COL_WIDTHS[i]

    # 1행: 제목 (3열 병합, 하늘색, 굵게, 가운데)
    r = table.rows[0]
    c = r.cells[0].merge(r.cells[1]).merge(r.cells[2])
    fill_cell(c, "회  의  록", size=16, bold=True,
              align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEADER_BG)
    r.height = Cm(1.2)

    # 2행: 일시(2열 병합) / 회의장소
    r = table.rows[1]
    left = r.cells[0].merge(r.cells[1])
    fill_cell(left, f"일  시 : {data['일시']}")
    fill_cell(r.cells[2], f"회의장소 : {data['회의장소']}")

    # 3행: 주관(2열 병합) / 작성자
    r = table.rows[2]
    left = r.cells[0].merge(r.cells[1])
    fill_cell(left, f"주  관 : {data['주관']}")
    fill_cell(r.cells[2], f"작 성 자 : {data['작성자']}")

    # 4행: 참석자(2열 병합) / 보고대상
    r = table.rows[3]
    left = r.cells[0].merge(r.cells[1])
    attendee_lines = ["참 석 자 : "] + [f"- {name}" for name in data["참석자"]]
    fill_cell(left, attendee_lines)
    fill_cell(r.cells[2], f"보고대상 : {data['보고대상']}")

    # 5행: 내용 헤더 (3열 병합, 하늘색, 굵게, 가운데)
    r = table.rows[4]
    c = r.cells[0].merge(r.cells[1]).merge(r.cells[2])
    fill_cell(c, "내  용", size=12, bold=True,
              align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEADER_BG)

    # 6행: 내용 본문 (3열 병합, 좌측 정렬, 상단 정렬)
    r = table.rows[5]
    c = r.cells[0].merge(r.cells[1]).merge(r.cells[2])
    c.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    set_cell_margins(c)
    first = True
    for section in data["내용"]:
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        set_run(p.add_run(), f"ㅇ {section['주항목']}", bold=True)
        for sub in section.get("하위", []):
            sp = c.add_paragraph()
            sp.paragraph_format.space_after = Pt(2)
            if sub.startswith("  "):
                sp.paragraph_format.left_indent = Cm(1.0)
                text = f"· {sub.strip()}"
            else:
                sp.paragraph_format.left_indent = Cm(0.5)
                text = f"- {sub.strip()}"
            set_run(sp.add_run(), text)

    doc.save(out_path)
    print(f"저장 완료: {out_path}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    with open(sys.argv[1], encoding="utf-8") as f:
        build(json.load(f), sys.argv[2])
