from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_5_两位十进制可逆计数器.docx"

IMG_CIRCUIT = BASE / "3_5_两位十进制计数器_截图1.png"
IMG_TEST_UP = BASE / "3_5_两位十进制计数器_截图2.png"
IMG_TEST_DOWN = BASE / "3_5_两位十进制计数器_截图3.png"
IMG_TEST_PRESET = BASE / "3_5_两位十进制计数器_截图4.png"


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


signal_rows = [
    ["信号", "连接方式或作用"],
    ["CLK", "连接低位十进制计数器的时钟端"],
    ["Mode", "同时连接低位和高位计数器，控制整体正/反向计数"],
    ["En", "同时连接低位和高位计数器，使能两级计数器"],
    ["PreSet", "同时连接低位和高位计数器，实现两位十进制数异步预置"],
    ["Din0", "连接低位计数器，用于预置个位数"],
    ["Din1", "连接高位计数器，用于预置十位数"],
    ["低位 Cout", "经非门后连接到高位计数器 CLK 端，作为高位计数触发脉冲"],
    ["总 Cout", "由低位 Cout 与高位 Cout 相与得到"],
]

test_rows = [
    ["测试项目", "输入设置", "观察结果", "测试结论"],
    ["正向计数进位", "Mode=0，En=1", "Q=10011001，即 99，Cout=1", "正向进位正确"],
    ["反向计数借位", "Mode=1，En=1", "Q=00000000，即 00，Cout=1", "反向借位正确"],
    ["异步预置", "Din=75，Preset=1", "Q=01110101，即 75", "异步预置正确"],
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

add_heading(doc, "3.5 两位十进制可逆计数器", 2)
add_heading(doc, "3.5.1 设计方案", 3)
add_para(doc, "两位十进制可逆计数器用于实现 00 到 99 范围内的正向或反向计数。本实验在前一节模 10 可逆计数器的基础上，通过级联两个十进制计数器实现两位十进制计数。其中低位计数器表示个位，高位计数器表示十位，两个计数器共用 Mode、En 和 PreSet 等控制信号。")
add_para(doc, "该设计思路类似课堂中学习的 74193 级联方法，即利用低位计数器的进位或借位信号作为高位计数器的时钟脉冲。当低位计数器正向计数从 9 回到 0，或反向计数从 0 回到 9 时，低位 Cout 产生有效信号，从而触发高位计数器变化。这样即可实现个位和十位之间的进位或借位传递。")
add_para(doc, "需要注意的是，本实验中设计的模 10 计数器 Cout 为高电平有效，而计数器内部 D 触发器均采用上升沿触发。如果直接将低位 Cout 接到高位计数器的时钟端，则高位计数器的触发时刻与期望不一致，容易导致级联计数错误。因此，在实际连接时，需要先将低位 Cout 经过非门，再接入高位计数器的 CLK 端。这样，当低位 Cout 由高电平恢复到低电平时，经反相后形成上升沿，从而正确触发高位计数器。")
add_para(doc, "整个两位十进制计数器的 Cout 输出应表示整体计数器达到边界状态，即正向计数到 99 或反向计数到 00。因此，总 Cout 由低位计数器 Cout 与高位计数器 Cout 相与得到。只有两级计数器同时处于各自的边界状态时，总 Cout 才输出 1。电路中主要信号的连接方式如表 3-10 所示。")
add_caption(doc, "表 3-10 两位十进制可逆计数器信号连接说明", "表")
add_table(doc, signal_rows, [Inches(1.3), Inches(5.4)], 9)
add_para(doc, "按照上述连接方式，将两个模 10 可逆计数器级联，并加入低位 Cout 反相、高低位 Cout 相与等逻辑后，即可得到完整的两位十进制可逆计数器电路，如图 3-22 所示。")
add_image(doc, IMG_CIRCUIT, 15.2)
add_caption(doc, "图3-22 两位十进制可逆计数器电路", "图")

add_heading(doc, "3.5.2 测试结果与分析", 3)
add_para(doc, "为了验证两位十进制可逆计数器的功能，本实验搭建了简易测试电路，并将时钟频率设置为 4 Hz。测试内容包括正向计数进位、反向计数借位和异步预置三部分，测试结果如表 3-11 所示。")
add_caption(doc, "表 3-11 两位十进制可逆计数器测试结果", "表")
add_table(doc, test_rows, [Inches(1.3), Inches(1.5), Inches(2.6), Inches(1.2)], 9)
add_para(doc, "第一组测试中，设置 Mode=0，使计数器工作在正向计数模式。当计数器状态 Q=10011001，即十进制数 99 时，总 Cout 输出为 1，如图 3-23 所示。该结果说明低位到高位的进位传递正确，整体正向计数边界判断正确。")
add_image(doc, IMG_TEST_UP, 12.2)
add_caption(doc, "图3-23 正向计数到 99 时的测试结果", "图")
add_para(doc, "第二组测试中，设置 Mode=1，使计数器工作在反向计数模式。当计数器状态 Q=00000000，即十进制数 00 时，总 Cout 输出为 1，如图 3-24 所示。该结果说明反向计数时借位信号能够正确传递，整体反向计数边界判断正确。")
add_image(doc, IMG_TEST_DOWN, 12.2)
add_caption(doc, "图3-24 反向计数到 00 时的测试结果", "图")
add_para(doc, "第三组测试中，将 Din 设置为 75，并使 PreSet 有效。由于预置为异步操作，计数器应立即被置为 75。由图 3-25 可以看出，输出 Q=01110101，对应十进制数 75，与 Din 的设置一致，说明两位十进制可逆计数器的异步预置功能正确。")
add_image(doc, IMG_TEST_PRESET, 12.2)
add_caption(doc, "图3-25 异步预置为 75 时的测试结果", "图")
add_para(doc, "综上，测试结果表明，两位十进制可逆计数器能够通过两个模 10 可逆计数器正确实现 00 到 99 的正向和反向计数，同时能够正确输出边界进位/借位信号，并支持两位十进制数的异步预置。")

doc.save(OUT)
print(OUT)
