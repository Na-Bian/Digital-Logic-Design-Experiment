from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_1_7段数码管驱动电路.docx"

IMG_TEST_0 = BASE / "3_1_数码管_截图1.png"
IMG_TEST_5 = BASE / "3_1_数码管_截图2.png"
IMG_CIRCUIT = BASE / "3_1_数码管_截图3.png"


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
    ["X3", "X2", "X1", "X0", "Seg_1", "Seg_2", "Seg_3", "Seg_4", "Seg_5", "Seg_6", "Seg_7"],
    ["0", "0", "0", "0", "0", "1", "1", "1", "1", "1", "1"],
    ["0", "0", "0", "1", "0", "0", "0", "1", "0", "0", "1"],
    ["0", "0", "1", "0", "1", "0", "1", "1", "1", "1", "0"],
    ["0", "0", "1", "1", "1", "0", "1", "1", "0", "1", "1"],
    ["0", "1", "0", "0", "1", "1", "0", "1", "0", "0", "1"],
    ["0", "1", "0", "1", "1", "1", "1", "0", "0", "1", "1"],
    ["0", "1", "1", "0", "1", "1", "1", "0", "1", "1", "1"],
    ["0", "1", "1", "1", "0", "0", "1", "1", "0", "0", "1"],
    ["1", "0", "0", "0", "1", "1", "1", "1", "1", "1", "1"],
    ["1", "0", "0", "1", "1", "1", "1", "1", "0", "1", "1"],
    ["1", "0", "1", "0", "1", "1", "1", "1", "1", "1", "0"],
    ["1", "0", "1", "1", "1", "1", "1", "1", "0", "1", "1"],
    ["1", "1", "0", "0", "1", "1", "1", "0", "1", "1", "0"],
    ["1", "1", "0", "1", "1", "1", "1", "0", "0", "1", "1"],
    ["1", "1", "1", "0", "1", "1", "1", "0", "1", "1", "1"],
    ["1", "1", "1", "1", "1", "1", "1", "1", "0", "1", "1"],
]

test_rows = [
    ["测试输入", "期望显示", "输出情况", "测试结论"],
    ["0000", "0", "除中间横段外，其余主要段点亮，显示为 0", "与预期一致"],
    ["0101", "5", "上段、左上段、中段、右下段和下段点亮，显示为 5", "与预期一致"],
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

add_heading(doc, "3.1 7段数码管驱动电路", 2)
add_heading(doc, "3.1.1 设计方案", 3)
add_para(doc, "7 段数码管驱动电路的功能是将 4 位二进制输入译码为对应的七段显示输出，使数码管能够显示 0 到 F 的十六进制字符。本实验中，该模块的输入为 X3、X2、X1、X0，输出为 Seg_1 至 Seg_7。由于 Logisim 中数码管各引脚与显示段之间存在固定对应关系，因此在设计时首先根据数码管的引脚顺序确定各输出端对应的显示段，再根据不同数字或字母所需点亮的段填写真值表。")
add_para(doc, "在真值表填写过程中，规定某一显示段需要点亮时，对应输出端取 1；不需要点亮时，对应输出端取 0。例如，当输入为 0000 时，数码管显示数字 0，因此除中间横段外，其余显示段均应点亮；当输入为 0001 时，数码管显示数字 1，仅右侧两段点亮。按照同样的方法，可以依次得到 0 到 F 的全部显示组合。7 段数码管驱动电路的输入输出关系如表 3-1 所示。")
add_caption(doc, "表 3-1 7段数码管译码真值表", "表")
add_table(doc, truth_rows, [Inches(0.45)] * 11, 7.5)
add_para(doc, "完成真值表后，利用 Logisim 的“分析组合逻辑电路”功能自动生成组合逻辑。具体操作时，先在输入端设置 X3、X2、X1、X0 四个变量，在输出端设置 Seg_1 至 Seg_7 七个变量，然后将表 3-1 中的输出关系填入真值表。随后由 Logisim 自动完成逻辑表达式化简，并生成对应的门级组合逻辑电路。生成的电路如图 3-1 所示。")
add_image(doc, IMG_CIRCUIT, 8.2)
add_caption(doc, "图3-1 7段数码管驱动电路", "图")
add_para(doc, "由图 3-1 可以看出，该电路由若干与门、或门和非门组成，其本质是一个组合逻辑译码器。任意时刻，Seg_1 至 Seg_7 的输出仅由当前输入 X3、X2、X1、X0 决定，不涉及触发器或状态存储。因此，该模块可以作为后续倒计时显示电路中的基础译码模块使用。")

add_heading(doc, "3.1.2 测试结果与分析", 3)
add_para(doc, "为了验证 7 段数码管驱动电路的正确性，本实验搭建了简单的测试电路，将 4 位输入端连接到 7 段显示译码器模块，并将译码器的输出端连接到数码管显示组件。测试时选取若干具有代表性的输入值，观察数码管显示结果是否与真值表一致。")
add_caption(doc, "表 3-2 7段数码管驱动电路测试结果", "表")
add_table(doc, test_rows, [Inches(1.0), Inches(1.0), Inches(3.7), Inches(1.0)], 9)
add_para(doc, "当输入为 0000 时，理论上数码管应显示数字 0。由图 3-2 可以看出，测试电路中输入端取值为 0，数码管显示结果为 0，与真值表中 0000 对应的输出情况一致。")
add_image(doc, IMG_TEST_0, 15.2)
add_caption(doc, "图3-2 输入为 0000 时的测试结果", "图")
add_para(doc, "当输入为 0101 时，理论上数码管应显示数字 5。由图 3-3 可以看出，测试电路中输入端取值为 5，数码管显示结果为 5，与真值表中 0101 对应的输出情况一致。")
add_image(doc, IMG_TEST_5, 15.2)
add_caption(doc, "图3-3 输入为 0101 时的测试结果", "图")
add_para(doc, "综上，测试结果表明，7 段数码管驱动电路能够根据 4 位二进制输入产生正确的七段显示输出，满足后续交通灯倒计时显示模块对数字译码显示的要求。")

doc.save(OUT)
print(OUT)
