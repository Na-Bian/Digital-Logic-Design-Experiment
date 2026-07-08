from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


SRC = Path(__file__).with_name("2_实验总体设计.docx")
OUT = Path(__file__).with_name("2_实验总体设计_已排版.docx")


def set_cell_width(cell, width):
    cell.width = width
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width.twips)))
    tc_w.set(qn("w:type"), "dxa")


def set_table_width(table, widths):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    total = sum(w.twips for w in widths)
    tbl_w.set(qn("w:w"), str(int(total)))
    tbl_w.set(qn("w:type"), "dxa")
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            set_cell_width(cell, width)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                for r in p.runs:
                    r.font.name = "Times New Roman"
                    r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
                    r.font.size = Pt(9)
    for cell in table.rows[0].cells:
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(9)


def delete_paragraph(paragraph):
    p = paragraph._element
    p.getparent().remove(p)
    paragraph._p = paragraph._element = None


doc = Document(SRC)

section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.54)
section.bottom_margin = Cm(2.54)
section.left_margin = Cm(1.9)
section.right_margin = Cm(1.9)

for p in doc.paragraphs:
    text = p.text.strip()
    if text in {"图 2-1 初始方案状态转移图", "图 2-2 初始方案模块划分图"}:
        delete_paragraph(p)
        continue
    if text.startswith("图2-"):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(6)
        for r in p.runs:
            r.bold = True
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
            r.font.size = Pt(10.5)
    else:
        p.paragraph_format.line_spacing = 1.5
        for r in p.runs:
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            r.font.size = Pt(12)

if len(doc.tables) >= 4:
    set_table_width(doc.tables[0], [Inches(0.8), Inches(4.85), Inches(0.9)])
    set_table_width(doc.tables[1], [Inches(0.7), Inches(1.65), Inches(0.65), Inches(2.6), Inches(0.7)])
    set_table_width(doc.tables[2], [Inches(0.9), Inches(5.4)])
    set_table_width(doc.tables[3], [Inches(0.7), Inches(1.55), Inches(3.55), Inches(0.7)])

doc.save(OUT)
print(OUT)
