from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_3_2选1选择器.docx"

IMG_MUX1 = BASE / "3_3_选择器_截图1.png"
IMG_MUX8 = BASE / "3_3_选择器_截图2.png"
IMG_TEST_SEL0 = BASE / "3_3_选择器_截图3.png"
IMG_TEST_SEL1 = BASE / "3_3_选择器_截图4.png"


def set_run_font(run, size=12, bold=False, east="宋体", latin="Times New Roman"):
    run.font.name = latin
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.bold = bold


def add_heading(doc, text, level):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6 if level > 1 else 12)
    p.paragraph_format.space_after = Pt(6)
    if level == 1:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run_font(r, size=14 if level == 1 else 12, bold=True, east="黑体")


def add_para(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_caption(doc, text, kind="图"):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    set_run_font(r, size=10.5, bold=(kind == "图"), east="黑体" if kind == "图" else "宋体")


def set_cell_width(cell, width):
    cell.width = width
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width.twips)))
    tc_w.set(qn("w:type"), "dxa")


def add_table(doc, rows, widths, font_size=9):
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.style = "Table Grid"
    table.autofit = False
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            cell = table.cell(i, j)
            set_cell_width(cell, widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(text)
            set_run_font(r, size=font_size, bold=(i == 0), east="黑体" if i == 0 else "宋体")
    doc.add_paragraph()


def add_image(doc, path, width_cm):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Cm(width_cm))


truth_rows = [
    ["Sel", "Out"],
    ["0", "X0"],
    ["1", "X1"],
]

test_rows = [
    ["测试输入", "Sel", "期望输出", "实际输出", "测试结论"],
    ["X=9a，Y=6d", "0", "X=9a", "9a", "与预期一致"],
    ["X=1c，Y=e7", "1", "Y=e7", "e7", "与预期一致"],
]


doc = Document(TEMPLATE)
body = doc._body._element
for child in list(body):
    if child.tag != qn("w:sectPr"):
        body.remove(child)

section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.54)
section.bottom_margin = Cm(2.54)
section.left_margin = Cm(1.9)
section.right_margin = Cm(1.9)

add_heading(doc, "3.3 2选1选择器", 2)
add_heading(doc, "3.3.1 设计方案", 3)
add_para(doc, "2 选 1 选择器用于在两个输入信号中选择一路作为输出。本实验首先设计 1 位 2 选 1 选择器，其输入为 X0、X1 和选择信号 Sel，输出为 Out。当 Sel=0 时，输出选择 X0；当 Sel=1 时，输出选择 X1。因此，该电路的功能关系可以表示为 Out=(Sel==0)?X0:X1。")
add_caption(doc, "表 3-5 1位2选1选择器真值表", "表")
add_table(doc, truth_rows, [Inches(1.2), Inches(1.8)], 9.5)
add_para(doc, "根据表 3-5，可以写出 1 位 2 选 1 选择器的逻辑表达式为 Out=~Sel·X0+Sel·X1。由该表达式可知，电路只需要两个与门、一个或门以及一个非门即可实现：一路将 X0 与 ~Sel 相与，另一路将 X1 与 Sel 相与，最后将两路结果相或得到输出 Out。根据该思路搭建的 1 位 2 选 1 选择器电路如图 3-9 所示。")
add_image(doc, IMG_MUX1, 12.0)
add_caption(doc, "图3-9 1位2选1选择器电路", "图")
add_para(doc, "在完成 1 位 2 选 1 选择器后，可以将其封装为基础模块，并进一步扩展得到 8 位 2 选 1 选择器。8 位选择器的两个输入分别为 8 位总线 X 和 Y，输出为 8 位总线 Out。由于 8 位总线的每一位都遵循相同的选择逻辑，因此可以并联使用 8 个 1 位 2 选 1 选择器，并将同一个 Sel 信号同时连接到 8 个选择器的选择端。")
add_para(doc, "当 Sel=0 时，8 位输出 Out 的每一位均来自 X；当 Sel=1 时，Out 的每一位均来自 Y。由 8 个 1 位 2 选 1 选择器组成的 8 位选择器电路如图 3-10 所示。该结构具有较好的模块化特点，既便于从单比特电路扩展到多比特电路，也便于在后续系统中作为数据选择模块使用。")
add_image(doc, IMG_MUX8, 12.8)
add_caption(doc, "图3-10 8位2选1选择器电路", "图")

add_heading(doc, "3.3.2 测试结果与分析", 3)
add_para(doc, "为了验证 8 位 2 选 1 选择器的功能，本实验选取 Sel=0 和 Sel=1 两种情况进行测试，分别检查输出是否能够正确选择输入 X 或输入 Y。测试结果如表 3-6 所示。")
add_caption(doc, "表 3-6 8位2选1选择器测试结果", "表")
add_table(doc, test_rows, [Inches(1.5), Inches(0.8), Inches(1.3), Inches(1.2), Inches(1.2)], 9)
add_para(doc, "第一组测试中，输入 X=10011010，即十六进制数 9a；输入 Y=01101101，即十六进制数 6d；选择信号 Sel=0。此时选择器应输出 X。由图 3-11 可以看出，输出 Out 为 10011010，即 9a，与预期结果一致。")
add_image(doc, IMG_TEST_SEL0, 15.5)
add_caption(doc, "图3-11 Sel=0 时的测试结果", "图")
add_para(doc, "第二组测试中，输入 X=00011100，即十六进制数 1c；输入 Y=11100111，即十六进制数 e7；选择信号 Sel=1。此时选择器应输出 Y。由图 3-12 可以看出，输出 Out 为 11100111，即 e7，与预期结果一致。")
add_image(doc, IMG_TEST_SEL1, 15.5)
add_caption(doc, "图3-12 Sel=1 时的测试结果", "图")
add_para(doc, "综上，两组测试分别覆盖了 Sel=0 和 Sel=1 的两种选择情况，输出结果均与设计功能一致，说明 8 位 2 选 1 选择器能够根据选择信号正确完成两路 8 位输入数据的选择。")

doc.save(OUT)
print(OUT)
