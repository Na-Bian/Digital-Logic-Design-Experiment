from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_4_模10可逆计数器.docx"

IMG_DFF_CFG = BASE / "3_4_模10计数器_截图1.png"
IMG_PRESET = BASE / "3_4_模10计数器_截图2.png"
IMG_EXCITE = BASE / "3_4_模10计数器_截图3.png"
IMG_OUTPUT = BASE / "3_4_模10计数器_截图4.png"
IMG_COUNTER = BASE / "3_4_模10计数器_截图5.png"
IMG_TEST_UP = BASE / "3_4_模10计数器_截图6.png"
IMG_TEST_DOWN = BASE / "3_4_模10计数器_截图7.png"
IMG_TEST_EN = BASE / "3_4_模10计数器_截图8.png"
IMG_TEST_PRESET = BASE / "3_4_模10计数器_截图9.png"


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


transition_rows = [
    ["Mode", "计数方向", "当前状态范围", "下一状态", "Cout 置 1 条件"],
    ["0", "正向计数", "0000～1000", "当前状态加 1", "无"],
    ["0", "正向计数", "1001", "0000", "Q=1001"],
    ["1", "反向计数", "0001～1001", "当前状态减 1", "无"],
    ["1", "反向计数", "0000", "1001", "Q=0000"],
]

interface_rows = [
    ["信号", "含义"],
    ["CLK", "计数时钟，上升沿触发"],
    ["En", "使能信号，En=1 时允许计数，En=0 时保持当前状态"],
    ["Mode", "计数模式，Mode=0 表示正向计数，Mode=1 表示反向计数"],
    ["Din", "异步预置输入数据"],
    ["Preset", "异步预置信号，Preset=1 时将 Din 置入计数器"],
    ["Q", "当前计数状态"],
    ["Cout", "正向计数到 9 或反向计数到 0 时产生进位/借位输出"],
]

test_rows = [
    ["测试项目", "输入设置", "观察结果", "测试结论"],
    ["正向计数", "Mode=0，En=1", "Q=1001 时 Cout=1", "正向进位正确"],
    ["反向计数", "Mode=1，En=1", "Q=0000 时 Cout=1", "反向借位正确"],
    ["使能保持", "En=0", "Q 保持为 0101，Cout=0", "使能控制正确"],
    ["异步预置", "Din=6，Preset=1", "Q 立即变为 0110", "预置功能正确"],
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

add_heading(doc, "3.4 模10可逆计数器", 2)
add_heading(doc, "3.4.1 设计方案", 3)
add_para(doc, "模 10 可逆计数器用于实现 0 到 9 范围内的循环计数，并能够根据 Mode 信号选择正向计数或反向计数。本实验中，Mode=0 表示正向计数，计数序列为 0、1、2、…、9、0；Mode=1 表示反向计数，计数序列为 9、8、7、…、0、9。计数器状态采用 4 位二进制数 Q=y3y2y1y0 表示，输出 Cout 用于指示正向计数到 9 或反向计数到 0 时产生进位或借位。")
add_para(doc, "由于该计数器属于时序逻辑电路，因此首先根据当前状态和 Mode 填写状态转移真值表，并由下一状态确定 D 触发器的激励输入 D3、D2、D1、D0。D 触发器的特点是下一个时钟上升沿到来后，输出 Q 直接变为当前 D 输入，因此激励函数可以直接由下一状态得到。模 10 可逆计数器的主要状态转移关系如表 3-7 所示。")
add_caption(doc, "表 3-7 模10可逆计数器状态转移关系", "表")
add_table(doc, transition_rows, [Inches(0.8), Inches(1.1), Inches(1.6), Inches(1.8), Inches(1.5)], 9)
add_para(doc, "在 Logisim 中，根据状态转移真值表生成激励函数组合逻辑。该组合逻辑以当前状态 y3、y2、y1、y0 和 Mode 作为输入，输出 D3、D2、D1、D0，分别连接到四个 D 触发器的数据输入端。激励函数组合逻辑如图 3-13 所示。")
add_image(doc, IMG_EXCITE, 7.2)
add_caption(doc, "图3-13 模10可逆计数器激励函数组合逻辑", "图")
add_para(doc, "除激励函数外，计数器还需要输出函数组合逻辑产生 Cout。根据设计要求，当 Mode=0 且当前状态为 1001 时，正向计数即将从 9 回到 0，此时 Cout 置为 1；当 Mode=1 且当前状态为 0000 时，反向计数即将从 0 回到 9，此时 Cout 置为 1。因此，Cout 可由当前状态和 Mode 直接译码得到，其组合逻辑如图 3-14 所示。")
add_image(doc, IMG_OUTPUT, 11.5)
add_caption(doc, "图3-14 模10可逆计数器输出函数组合逻辑", "图")
add_para(doc, "在进行电路组装时，将激励函数电路的 D3～D0 输出分别连接到四个 D 触发器的数据输入端，将四个触发器的 Q 输出反馈到激励函数和输出函数电路的状态输入端。同时，将 Mode 连接到激励函数和输出函数模块，使计数方向能够随 Mode 改变而切换。各接口信号的功能如表 3-8 所示。")
add_caption(doc, "表 3-8 模10可逆计数器接口信号说明", "表")
add_table(doc, interface_rows, [Inches(1.1), Inches(5.5)], 9)
add_para(doc, "由于本实验还需要实现异步预置功能，因此在 Logisim 中需要对 D 触发器进行属性设置。D 触发器采用上升沿触发，启用使能端，并打开“非门置位/清零输入”选项，如图 3-15 所示。这样，触发器既可以在时钟上升沿根据 D 输入更新状态，也可以在异步预置信号有效时立即改变输出状态。")
add_image(doc, IMG_DFF_CFG, 8.2)
add_caption(doc, "图3-15 D触发器属性设置", "图")
add_para(doc, "异步预置部分的关键在于如何将预置数据 Din 接入 D 触发器的异步置位端和清零端。模板中已经使用三态门对 Din 进行控制，因此只需要关注 Din 中各位数据到触发器异步输入端的连接方式。D 触发器具有置位端和清零端，其中置位端输入为 0 时会将触发器异步置为 1，清零端输入为 1 时会将触发器异步清零为 0。因此，将 Din 的 D3～D0 分别连接到对应触发器的清零端，同时经过非门后连接到置位端，即可使触发器在 Preset 有效时被异步置为 Din 的对应数值。该连接方式如图 3-16 所示。")
add_image(doc, IMG_PRESET, 9.5)
add_caption(doc, "图3-16 异步预置数据接入方式", "图")
add_para(doc, "将上述激励函数组合逻辑、输出函数组合逻辑、D 触发器和异步预置电路组合后，即可得到完整的模 10 可逆计数器电路，如图 3-17 所示。")
add_image(doc, IMG_COUNTER, 15.2)
add_caption(doc, "图3-17 模10可逆计数器完整电路", "图")

add_heading(doc, "3.4.2 测试结果与分析", 3)
add_para(doc, "为了验证模 10 可逆计数器的功能，本实验搭建了简易测试电路，将时钟频率设置为 1 Hz，并启动 Logisim 的“时钟连续”功能，使计数器能够连续工作。测试内容包括正向计数、反向计数、使能保持和异步预置四个方面，测试结果如表 3-9 所示。")
add_caption(doc, "表 3-9 模10可逆计数器测试结果", "表")
add_table(doc, test_rows, [Inches(1.1), Inches(1.7), Inches(2.6), Inches(1.2)], 9)
add_para(doc, "第一组测试中，设置 Mode=0、En=1，使计数器工作在正向计数模式。当计数状态 Q=1001 时，计数器已经达到模 10 正向计数的最大值 9，此时 Cout 输出为 1，如图 3-18 所示。该结果说明正向计数的进位输出正确。")
add_image(doc, IMG_TEST_UP, 10.8)
add_caption(doc, "图3-18 正向计数到 9 时的测试结果", "图")
add_para(doc, "第二组测试中，将 Mode 切换为 1，使计数器进入反向计数模式。可以观察到计数器开始进行减法计数，并在 Q=0000 时 Cout 输出为 1，如图 3-19 所示。该结果说明反向计数的借位输出正确。")
add_image(doc, IMG_TEST_DOWN, 10.8)
add_caption(doc, "图3-19 反向计数到 0 时的测试结果", "图")
add_para(doc, "第三组测试中，将 En 置为 0，此时计数器应停止响应时钟输入并保持当前状态。由图 3-20 可以看出，计数器保持在 Q=0101，Cout=0，说明使能控制信号能够正确控制计数器是否工作。")
add_image(doc, IMG_TEST_EN, 10.8)
add_caption(doc, "图3-20 En=0 时的保持测试结果", "图")
add_para(doc, "第四组测试中，将 Din 设置为 6，并使 Preset=1。由于异步预置不依赖时钟上升沿，因此计数器应立即被置为 0110。由图 3-21 可以看出，Q 输出变为 0110，与 Din 的设置一致，说明异步预置功能正确。")
add_image(doc, IMG_TEST_PRESET, 10.8)
add_caption(doc, "图3-21 异步预置为 6 时的测试结果", "图")
add_para(doc, "综上，测试结果覆盖了正向计数、反向计数、使能保持和异步预置等主要功能，均与设计预期一致，说明模 10 可逆计数器能够按照 Mode、En 和 Preset 等控制信号正确工作。")

doc.save(OUT)
print(OUT)
