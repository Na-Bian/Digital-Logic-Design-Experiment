from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_7_交通灯输出函数设计.docx"

IMG_LOGIC = BASE / "3_7_交通灯输出函数_截图1.png"
IMG_TEST_S0 = BASE / "3_7_交通灯输出函数_截图2.png"
IMG_TEST_S1 = BASE / "3_7_交通灯输出函数_截图3.png"
IMG_TEST_S3 = BASE / "3_7_交通灯输出函数_截图4.png"
IMG_TEST_INVALID = BASE / "3_7_交通灯输出函数_截图5.png"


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


def add_caption(doc, text, kind="表"):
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


pin_rows = [
    ["信号", "输入/输出", "位宽", "说明"],
    ["y2～y0", "输入", "3 位", "当前状态 y"],
    ["R1", "输出", "1 位", "主干道红灯控制信号"],
    ["Y1", "输出", "1 位", "主干道黄灯控制信号"],
    ["G1", "输出", "1 位", "主干道绿灯控制信号"],
    ["R2", "输出", "1 位", "次干道红灯控制信号"],
    ["Y2", "输出", "1 位", "次干道黄灯控制信号"],
    ["G2", "输出", "1 位", "次干道绿灯控制信号"],
    ["PASS0", "输出", "1 位", "初始状态通行信号"],
    ["PASS1", "输出", "1 位", "主干道通行信号"],
    ["PASS2", "输出", "1 位", "次干道通行信号"],
    ["PASS3", "输出", "1 位", "紧急状况通行信号"],
]

state_rows = [
    ["状态", "编码", "状态含义", "有效输出"],
    ["S0", "000", "初始状态", "Y1=1，Y2=1，PASS0=1"],
    ["S1", "010", "高峰期主干道绿灯", "G1=1，R2=1，PASS1=1"],
    ["S2", "001", "非高峰期主干道绿灯", "G1=1，R2=1，PASS1=1"],
    ["S3", "100", "次干道绿灯", "R1=1，G2=1，PASS2=1"],
    ["S4", "011", "主干道黄灯", "Y1=1，R2=1，PASS1=1"],
    ["S5", "101", "次干道黄灯", "R1=1，Y2=1，PASS2=1"],
    ["S6", "110", "紧急状态", "G1=1，R2=1，PASS3=1"],
    ["非法状态", "111", "保护状态", "R1=1，R2=1，PASS3=1"],
]

formula_rows = [
    ["输出信号", "逻辑表达式"],
    ["PASS0", "~y2·~y1·~y0"],
    ["R1", "y2·~y1·~y0 + y2·~y1·y0 + y2·y1·y0"],
    ["Y1", "~y2·y1·y0 + ~y2·~y1·~y0"],
    ["G1", "~y2·~y1·y0 + ~y2·y1·~y0 + y2·y1·~y0"],
    ["R2", "~y2·~y1·y0 + ~y2·y1·~y0 + ~y2·y1·y0 + y2·y1·~y0 + y2·y1·y0"],
    ["Y2", "y2·~y1·y0 + ~y2·~y1·~y0"],
    ["G2", "y2·~y1·~y0"],
    ["PASS1", "~y2·~y1·y0 + ~y2·y1·~y0 + ~y2·y1·y0"],
    ["PASS2", "y2·~y1·~y0 + y2·~y1·y0"],
    ["PASS3", "y2·y1·~y0 + y2·y1·y0"],
]

test_rows = [
    ["测试项目", "输入 y2y1y0", "对应状态", "灯光输出 R1Y1G1R2Y2G2", "PASS 输出", "测试结论"],
    ["初始状态", "000", "S0", "010010", "1000", "初始状态下两方向黄灯有效，PASS0 有效"],
    ["主干道通行", "010", "S1", "001100", "0100", "主干道绿灯、次干道红灯有效，PASS1 有效"],
    ["次干道通行", "100", "S3", "100001", "0010", "主干道红灯、次干道绿灯有效，PASS2 有效"],
    ["非法状态保护", "111", "保护状态", "100100", "0001", "两方向红灯有效，PASS3 有效"],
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

add_heading(doc, "3.7 交通灯输出函数设计", 2)
add_heading(doc, "3.7.1 设计方案", 3)
add_para(doc, "交通灯输出函数模块用于根据当前状态 y2y1y0 产生交通灯控制信号和通行状态信号。与上一节的状态机激励函数不同，本模块不负责计算下一状态，而是对当前状态进行译码，将 S0～S6 各状态映射为对应的红、黄、绿灯输出以及 PASS0～PASS3 通行状态输出。")
add_para(doc, "该模块的输入只包括当前状态 y2、y1、y0，输出包括主干道红灯、黄灯、绿灯控制信号 R1、Y1、G1，次干道红灯、黄灯、绿灯控制信号 R2、Y2、G2，以及四类通行状态信号 PASS0、PASS1、PASS2、PASS3。交通灯控制器输出函数的引脚说明如表 3-15 所示。")
add_caption(doc, "表 3-15 交通灯控制器输出函数引脚表", "表")
add_table(doc, pin_rows, [Inches(1.2), Inches(1.2), Inches(0.9), Inches(3.4)], 9)
add_para(doc, "设计输出函数时，首先根据状态编码确定每一个状态下应点亮的交通灯以及对应的通行状态。初始状态 S0 用 PASS0 表示，并使主干道和次干道黄灯有效；S1、S2 表示主干道绿灯状态，因此主干道绿灯 G1 和次干道红灯 R2 有效，同时 PASS1 有效；S3 表示次干道绿灯状态，因此主干道红灯 R1 和次干道绿灯 G2 有效，同时 PASS2 有效；S4、S5 分别为主干道黄灯和次干道黄灯状态；S6 表示紧急状态，设置 PASS3 有效。各状态对应的有效输出如表 3-16 所示。")
add_caption(doc, "表 3-16 各状态对应的输出信号", "表")
add_table(doc, state_rows, [Inches(0.9), Inches(0.9), Inches(2.0), Inches(3.1)], 8.5)
add_para(doc, "由于三位状态编码共有 8 种组合，而本实验只使用 S0～S6 共 7 个有效状态，因此 111 属于无效状态。为了避免电路在异常状态下产生不确定输出，本设计将 111 作为保护状态处理：主干道和次干道红灯均有效，PASS3 置为 1，其余灯光信号保持为 0。这样即使状态寄存器由于干扰或仿真初值进入非法编码，也能输出较安全、可识别的状态。")
add_para(doc, "在确定各状态输出后，可直接由状态译码关系写出各输出的逻辑表达式，再将表达式填入 Logisim 的“分析组合逻辑电路”窗口，由 Logisim 自动生成组合逻辑电路。根据表 3-16 得到的输出函数如表 3-17 所示，其中“~”表示取反，“·”表示逻辑与，“+”表示逻辑或。")
add_caption(doc, "表 3-17 交通灯控制器输出函数表达式", "表")
add_table(doc, formula_rows, [Inches(1.2), Inches(5.5)], 8.5)
add_para(doc, "可以看出，输出函数设计的核心是“当前状态到输出信号”的译码关系。该模块不涉及时钟信号，也不需要状态保持逻辑，因此属于纯组合逻辑电路。完成表达式输入后，Logisim 可自动化简并生成对应门级电路，从而减少手动连线和化简过程中的错误。由 Logisim 自动生成的输出函数组合逻辑电路如图 3-33 所示。")
add_image(doc, IMG_LOGIC, 6.3)
add_caption(doc, "图3-33 交通灯输出函数组合逻辑电路", "图")

add_heading(doc, "3.7.2 测试结果与分析", 3)
add_para(doc, "为了验证交通灯输出函数的正确性，本实验选取四组状态编码进行测试，分别对应初始状态、主干道通行状态、次干道通行状态和非法保护状态。输出端分为两组观察：第一组为 R1、Y1、G1、R2、Y2、G2 六个灯光控制信号，第二组为 PASS0、PASS1、PASS2、PASS3 四个通行状态信号。测试结果如表 3-18 所示。")
add_caption(doc, "表 3-18 交通灯输出函数测试结果", "表")
add_table(doc, test_rows, [Inches(1.0), Inches(1.0), Inches(1.0), Inches(1.4), Inches(0.9), Inches(2.1)], 7.5)
add_para(doc, "第一组测试中，输入 y2y1y0=000，对应初始状态 S0。由图 3-34 可以看出，灯光输出为 010010，即主干道黄灯 Y1 和次干道黄灯 Y2 有效；PASS 输出为 1000，即 PASS0 有效。该结果与初始状态的输出设计一致。")
add_image(doc, IMG_TEST_S0, 12.0)
add_caption(doc, "图3-34 S0 初始状态输出测试结果", "图")
add_para(doc, "第二组测试中，输入 y2y1y0=010，对应高峰期主干道绿灯状态 S1。由图 3-35 可以看出，灯光输出为 001100，即主干道绿灯 G1 和次干道红灯 R2 有效；PASS 输出为 0100，即 PASS1 有效。该结果说明主干道通行状态下的输出译码正确。")
add_image(doc, IMG_TEST_S1, 12.0)
add_caption(doc, "图3-35 S1 主干道通行状态输出测试结果", "图")
add_para(doc, "第三组测试中，输入 y2y1y0=100，对应次干道绿灯状态 S3。由图 3-36 可以看出，灯光输出为 100001，即主干道红灯 R1 和次干道绿灯 G2 有效；PASS 输出为 0010，即 PASS2 有效。该结果说明次干道通行状态下的输出译码正确。")
add_image(doc, IMG_TEST_S3, 12.0)
add_caption(doc, "图3-36 S3 次干道通行状态输出测试结果", "图")
add_para(doc, "第四组测试中，输入 y2y1y0=111，对应本设计中定义的非法保护状态。由图 3-37 可以看出，灯光输出为 100100，即主干道红灯 R1 和次干道红灯 R2 有效；PASS 输出为 0001，即 PASS3 有效。该结果说明非法状态保护逻辑能够按照预期工作。")
add_image(doc, IMG_TEST_INVALID, 12.0)
add_caption(doc, "图3-37 非法状态保护输出测试结果", "图")
add_para(doc, "从上述测试结果可以看出，每个交通灯信号均只由当前状态 y2y1y0 决定，符合 Moore 型状态机输出仅与当前状态有关的特点。测试覆盖了正常通行状态和非法状态保护输出，均与设计表达式一致，说明交通灯输出函数模块能够正确完成当前状态到灯光控制信号和通行状态信号的译码。")

doc.save(OUT)
print(OUT)
