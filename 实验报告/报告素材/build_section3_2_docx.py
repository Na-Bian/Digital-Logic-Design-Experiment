from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_2_无符号数比较器.docx"

IMG_4BIT = BASE / "3_2_比较器_截图1.png"
IMG_8BIT = BASE / "3_2_比较器_截图2.png"
IMG_TEST_GT = BASE / "3_2_比较器_截图3.png"
IMG_TEST_LT = BASE / "3_2_比较器_截图4.png"
IMG_TEST_EQ = BASE / "3_2_比较器_截图5.png"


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


expr_rows = [
    ["输出", "逻辑表达式"],
    ["Great", "x3·~y3 + e3·x2·~y2 + e3·e2·x1·~y1 + e3·e2·e1·x0·~y0"],
    ["Equal", "e3·e2·e1·e0"],
    ["Less", "~x3·y3 + e3·~x2·y2 + e3·e2·~x1·y1 + e3·e2·e1·~x0·y0"],
]

test_rows = [
    ["测试输入", "比较关系", "输出结果", "测试结论"],
    ["X=55，Y=4c", "X>Y", "Great=1，Equal=0，Less=0", "与预期一致"],
    ["X=56，Y=6d", "X<Y", "Great=0，Equal=0，Less=1", "与预期一致"],
    ["X=69，Y=69", "X=Y", "Great=0，Equal=1，Less=0", "与预期一致"],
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

add_heading(doc, "3.2 无符号数比较器", 2)
add_heading(doc, "3.2.1 设计方案", 3)
add_para(doc, "无符号数比较器用于判断两个无符号二进制数之间的大小关系，并输出 Great、Equal 和 Less 三个结果信号。其中 Great=1 表示 X>Y，Equal=1 表示 X=Y，Less=1 表示 X<Y。本实验首先设计 4 位无符号数比较器，然后利用两片 4 位比较器扩展得到 8 位无符号数比较器。")
add_para(doc, "对于 4 位无符号数比较器，输入为 X=x3x2x1x0 和 Y=y3y2y1y0。无符号数比较时应从高位到低位依次判断：若高位已经分出大小，则低位不再影响最终结果；只有在高位相等时，才继续比较下一位。为便于书写逻辑表达式，记 ei=xi·yi+~xi·~yi，表示第 i 位相等。由此可以得到 4 位比较器的输出逻辑表达式，如表 3-3 所示。")
add_caption(doc, "表 3-3 4位无符号数比较器逻辑表达式", "表")
add_table(doc, expr_rows, [Inches(1.1), Inches(5.5)], 8.5)
add_para(doc, "在 Logisim 中，可以直接通过“分析组合逻辑电路”输入上述逻辑表达式，并由软件自动生成对应的门级组合逻辑电路。生成后的 4 位无符号数比较器电路如图 3-4 所示。该电路的输出完全由当前输入 X 和 Y 决定，因此属于组合逻辑电路。")
add_image(doc, IMG_4BIT, 8.0)
add_caption(doc, "图3-4 4位无符号数比较器电路", "图")
add_para(doc, "在完成 4 位比较器后，可以进一步将其封装为子电路，并用两片 4 位比较器实现 8 位无符号数比较。将 8 位输入 X、Y 分别拆分为高 4 位和低 4 位，其中高 4 位比较器的输出记为 G1、E1、L1，低 4 位比较器的输出记为 G0、E0、L0。由于高 4 位具有更高权重，因此当 G1=1 时，无论低 4 位结果如何，最终均有 X>Y；当 L1=1 时，最终均有 X<Y；只有当 E1=1 时，才需要根据低 4 位的比较结果决定最终输出。")
add_para(doc, "根据上述分析，8 位无符号数比较器的输出表达式为：Great=E1·G0+G1，Equal=E1·E0，Less=E1·L0+L1。按照该逻辑关系，将两片 4 位比较器与若干与门、或门连接，即可得到 8 位无符号数比较器，如图 3-5 所示。")
add_image(doc, IMG_8BIT, 14.6)
add_caption(doc, "图3-5 8位无符号数比较器电路", "图")

add_heading(doc, "3.2.2 测试结果与分析", 3)
add_para(doc, "为了验证 8 位无符号数比较器的正确性，本实验选取三组输入进行测试，分别覆盖 X>Y、X<Y 和 X=Y 三种情况。测试结果如表 3-4 所示。")
add_caption(doc, "表 3-4 8位无符号数比较器测试结果", "表")
add_table(doc, test_rows, [Inches(1.3), Inches(1.1), Inches(3.0), Inches(1.1)], 9)
add_para(doc, "第一组测试中，输入 X=01010101，即十六进制数 55；输入 Y=01001100，即十六进制数 4c。由于 55 大于 4c，理论输出应为 Great=1、Equal=0、Less=0。由图 3-6 可以看出，实际输出与理论结果一致。")
add_image(doc, IMG_TEST_GT, 15.0)
add_caption(doc, "图3-6 X=55、Y=4c 时的测试结果", "图")
add_para(doc, "第二组测试中，输入 X=01010110，即十六进制数 56；输入 Y=01101101，即十六进制数 6d。由于 56 小于 6d，理论输出应为 Great=0、Equal=0、Less=1。由图 3-7 可以看出，Less 输出为 1，其余输出为 0，符合预期。")
add_image(doc, IMG_TEST_LT, 15.0)
add_caption(doc, "图3-7 X=56、Y=6d 时的测试结果", "图")
add_para(doc, "第三组测试中，输入 X=01101001，Y=01101001，二者均为十六进制数 69。由于两数相等，理论输出应为 Great=0、Equal=1、Less=0。由图 3-8 可以看出，Equal 输出为 1，说明电路能够正确识别相等情况。")
add_image(doc, IMG_TEST_EQ, 15.0)
add_caption(doc, "图3-8 X=69、Y=69 时的测试结果", "图")
add_para(doc, "综上，测试结果覆盖了大于、小于和等于三种基本比较关系，输出结果均与理论分析一致，说明 8 位无符号数比较器能够正确完成两个 8 位无符号数的大小比较。")

doc.save(OUT)
print(OUT)
