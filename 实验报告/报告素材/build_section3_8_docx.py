from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_8_交通灯整体控制电路.docx"

IMG_CORE = BASE / "3_8_交通灯整体控制_截图1.png"
IMG_MAIN_TIMER = BASE / "3_8_交通灯整体控制_截图2.png"
IMG_SELECT = BASE / "3_8_交通灯整体控制_截图3.png"
IMG_SIDE_TIMER = BASE / "3_8_交通灯整体控制_截图4.png"
IMG_TEST_PANEL = BASE / "3_8_交通灯整体控制_截图5.png"
IMG_TEST_INIT = BASE / "3_8_交通灯整体控制_截图6.png"
IMG_TEST_MAIN = BASE / "3_8_交通灯整体控制_截图7.png"
IMG_TEST_SIDE = BASE / "3_8_交通灯整体控制_截图8.png"
IMG_TEST_SIDE_EMG = BASE / "3_8_交通灯整体控制_截图9.png"
IMG_TEST_EMG_RELEASE = BASE / "3_8_交通灯整体控制_截图10.png"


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


module_rows = [
    ["模块", "主要输入", "主要输出", "作用"],
    ["核心状态控制模块", "CLK、H、MR、SR、Online、T1～T4", "状态、R1～G2、PASS0～PASS3", "完成状态更新和灯光译码"],
    ["主干道通行倒计时模块", "PASS1、PASS0、PASS3、T4、T5、H、CLK", "Timer1、T1、T2、T5", "生成主干道通行倒计时和计时结束信号"],
    ["次干道通行倒计时模块", "PASS2、PASS0、PASS3、T2、T6、CLK", "Timer2、T3、T4、T6", "生成次干道通行倒计时和计时结束信号"],
    ["倒计时选择模块", "Timer1、Timer2、PASS0、PASS2、PASS3", "数码管段选信号", "选择当前应显示的倒计时内容"],
]

timer_rows = [
    ["计时模块", "使能信号", "预置信号来源", "预置初值", "比较器输出"],
    ["主干道倒计时", "PASS1", "PASS3、PASS0、T4、T5 相或", "H=0 时为 15，H=1 时为 30", "Q=04 输出 T1，Q=01 输出 T2，Q=00 输出 T5"],
    ["次干道倒计时", "PASS2", "PASS0、PASS3、T2、T6 相或", "15", "Q=04 输出 T3，Q=01 输出 T4，Q=00 输出 T6"],
]

select_rows = [
    ["选择条件", "显示内容", "说明"],
    ["默认情况", "Timer1", "未处于初始、次干道通行或紧急状态时，显示主干道倒计时"],
    ["PASS0=1", "00", "初始状态下倒计时显示为 00"],
    ["PASS2=1", "Timer2", "次干道通行时显示次干道倒计时"],
    ["PASS3=1", "99", "紧急状态下优先显示 99"],
]

test_rows = [
    ["测试项目", "输入设置", "观察结果", "验证内容"],
    ["初始状态", "H=0，MR=0，SR=0，Online=0", "Status=000；主、次干道黄灯亮；Timer=00", "无通行请求时保持初始状态，倒计时显示 00"],
    ["高峰主干道通行", "H=1，MR=1，SR=0，Online=0", "Status=010；主干道绿灯、次干道红灯；Timer 从 30 递减", "高峰期主干道请求进入 S1，并装入 30 秒倒计时"],
    ["次干道通行", "H=0，MR=0，SR=1，Online=0", "Status=100；主干道红灯、次干道绿灯；Timer 显示次干道倒计时", "次干道请求进入 S3，倒计时选择模块切换到 Timer2"],
    ["次干道绿灯下进入紧急", "S3 状态下将 Online 置为 1", "Status=101；次干道黄灯亮", "紧急输入出现时，次干道绿灯先转入次干道黄灯"],
    ["紧急解除后恢复", "解除 Online，H=0，MR=0，SR=1", "Status=001；主干道绿灯、次干道红灯", "紧急解除后先恢复一次非高峰主干道通行"],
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

add_heading(doc, "3.8 交通灯整体控制电路", 2)
add_heading(doc, "3.8.1 设计方案", 3)
add_para(doc, "在前面各小节中，已经分别完成了状态机激励函数、状态输出函数、两位十进制可逆计数器、数码管译码器、选择器和比较器等基础模块。本节在这些模块的基础上进行整体连接，完成交通灯控制器的顶层电路设计。整体电路主要由核心状态控制模块、主干道通行倒计时模块、次干道通行倒计时模块和倒计时选择模块组成，各模块功能如表 3-19 所示。")
add_caption(doc, "表 3-19 交通灯整体控制电路模块说明", "表")
add_table(doc, module_rows, [Inches(1.6), Inches(1.9), Inches(1.7), Inches(2.4)], 8)

add_para(doc, "交通灯核心控制模块由 3 位 D 触发器、状态机激励函数和状态输出函数共同构成，如图 3-38 所示。3 位 D 触发器用于保存当前状态，其 Q 输出作为当前状态 y2y1y0，同时反馈到激励函数模块和输出函数模块。激励函数模块根据当前状态、外部请求信号 H、MR、SR、Online 以及计时结束信号 T1～T4 计算下一状态 D2D1D0，并在时钟上升沿到来时写入 D 触发器。输出函数模块则根据当前状态产生 R1、Y1、G1、R2、Y2、G2 以及 PASS0～PASS3 等信号。")
add_image(doc, IMG_CORE, 15.0)
add_caption(doc, "图3-38 交通灯核心控制模块", "图")

add_para(doc, "主干道通行倒计时模块如图 3-39 所示。该模块使用两位十进制可逆计数器进行倒计时，计数器工作在减法模式下，并以 PASS1 作为使能信号。也就是说，只有当状态机输出 PASS1 有效时，主干道倒计时才随时钟递减。计数器的异步预置端由 PASS3、PASS0、T4、T5 相或得到：进入紧急状态、初始状态、次干道黄灯结束或主干道倒计时归零时，主干道计数器都需要重新装入初值。")
add_para(doc, "主干道倒计时的初值由 H 信号控制的 2 路选择器产生。当 H=0 时，选择 15 作为非高峰期主干道通行时间；当 H=1 时，选择 30 作为高峰期主干道通行时间。计数器输出 Q 记为 Timer1，一方面送入倒计时选择模块用于显示，另一方面送入若干 8 位无符号数比较器，用于产生主干道相关的计时结束信号：当 Timer1=04 时输出 T1，当 Timer1=01 时输出 T2，当 Timer1=00 时输出 T5。")
add_image(doc, IMG_MAIN_TIMER, 15.0)
add_caption(doc, "图3-39 主干道通行倒计时模块", "图")

add_para(doc, "次干道通行倒计时模块与主干道倒计时模块类似，如图 3-40 所示。该模块同样使用两位十进制可逆计数器，并固定工作在减法模式下。计数器以 PASS2 作为使能信号，因此只有当状态机处于次干道通行状态时，次干道倒计时才开始递减。其异步预置端由 PASS0、PASS3、T2、T6 相或得到：当系统进入初始状态、紧急状态、主干道黄灯结束或次干道倒计时归零时，次干道计数器重新装入初值。")
add_para(doc, "由于次干道通行时间不随 H 信号变化，因此该模块的 Din 固定为 15。计数器输出 Q 记为 Timer2，并通过 8 位无符号比较器产生次干道相关的计时信号：当 Timer2=04 时输出 T3，当 Timer2=01 时输出 T4，当 Timer2=00 时输出 T6。这样，两个倒计时模块分别负责主干道和次干道的时间控制，并将计时结束信息反馈给核心状态机。")
add_image(doc, IMG_SIDE_TIMER, 15.0)
add_caption(doc, "图3-40 次干道通行倒计时模块", "图")

add_caption(doc, "表 3-20 主干道与次干道倒计时模块比较", "表")
add_table(doc, timer_rows, [Inches(1.1), Inches(1.0), Inches(1.9), Inches(1.7), Inches(2.0)], 7.8)

add_para(doc, "倒计时选择模块用于决定数码管当前应显示哪一路倒计时数据，如图 3-41 所示。该模块由三个 2 路选择器串联构成，形成从普通显示到特殊状态显示的优先级选择。最底层选择器以 PASS0 为选择信号，在普通情况下输出 Timer1，在初始状态 PASS0=1 时输出 00；中间选择器以 PASS2 为选择信号，当 PASS2=1 时改为输出 Timer2，从而在次干道通行时显示次干道倒计时；最上层选择器以 PASS3 为选择信号，当 PASS3=1 时输出 99，使紧急状态具有最高显示优先级。")
add_para(doc, "选择器输出的 8 位数据随后被分成高 4 位和低 4 位，分别送入两个七段显示译码器，最终得到两位数码管的显示信号。其中默认情况下显示主干道倒计时，初始状态显示 00，次干道通行状态显示 Timer2，紧急状态显示 99。该设计将倒计时数据选择和数码管译码分开处理，结构清晰，便于后续调试。")
add_caption(doc, "表 3-21 倒计时选择模块显示规则", "表")
add_table(doc, select_rows, [Inches(1.3), Inches(1.2), Inches(4.2)], 8.5)
add_image(doc, IMG_SELECT, 15.0)
add_caption(doc, "图3-41 倒计时选择模块", "图")

add_heading(doc, "3.8.2 测试结果与分析", 3)
add_para(doc, "为了验证最终交通灯控制电路的整体功能，本实验搭建了如图 3-42 所示的测试电路。测试时将时钟频率设置为 2 Hz，并启动“时钟连续”功能，使状态机和倒计时模块能够按照时钟节拍持续运行。测试界面左侧显示主干道、次干道的红黄绿灯和倒计时数码管，中间区域显示当前状态 Status 和当前倒计时 Timer，右侧通过 H、MR、SR、Online 控制高峰期、主干道请求、次干道请求和紧急状态输入。")
add_image(doc, IMG_TEST_PANEL, 15.0)
add_caption(doc, "图3-42 交通灯整体控制电路测试界面", "图")
add_para(doc, "测试过程选取了五组具有代表性的输入条件，分别覆盖初始状态、高峰期主干道通行、次干道通行、次干道绿灯下进入紧急状态，以及紧急状态解除后的恢复逻辑。各组测试结果如表 3-22 所示。")
add_caption(doc, "表 3-22 交通灯整体控制电路测试结果", "表")
add_table(doc, test_rows, [Inches(1.1), Inches(1.9), Inches(2.3), Inches(2.1)], 7.6)

add_para(doc, "第一组测试中，设置 H=0、MR=0、SR=0、Online=0。由图 3-43 可以看出，当前状态 Status=000，对应初始状态 S0；主干道和次干道均为黄灯，倒计时显示为 00。该结果说明在没有通行请求和紧急输入时，系统能够保持初始状态。")
add_image(doc, IMG_TEST_INIT, 15.0)
add_caption(doc, "图3-43 初始状态测试结果", "图")
add_para(doc, "第二组测试中，设置 H=1、MR=1、SR=0、Online=0。由图 3-44 可以看出，当前状态 Status=010，对应高峰期主干道绿灯状态 S1；主干道绿灯亮，次干道红灯亮，Timer 显示主干道倒计时并从 30 开始递减。该结果说明高峰期主干道通行请求能够正确进入 S1，并正确装入较长的主干道通行时间。")
add_image(doc, IMG_TEST_MAIN, 15.0)
add_caption(doc, "图3-44 高峰期主干道通行测试结果", "图")
add_para(doc, "第三组测试中，设置 H=0、MR=0、SR=1、Online=0。由图 3-45 可以看出，当前状态 Status=100，对应次干道绿灯状态 S3；主干道红灯亮，次干道绿灯亮，倒计时显示模块切换到次干道倒计时。该结果说明次干道请求能够正确进入 S3，且倒计时选择模块能够在 PASS2 有效时选择 Timer2 显示。")
add_image(doc, IMG_TEST_SIDE, 15.0)
add_caption(doc, "图3-45 次干道通行测试结果", "图")
add_para(doc, "第四组测试中，在次干道绿灯状态下将 Online 置为 1。由图 3-46 可以看出，状态由 S3 转为 Status=101，即次干道黄灯状态 S5，此时次干道黄灯亮。该结果说明平台标准方案中的紧急过渡逻辑能够正确工作：当次干道处于绿灯状态时出现紧急输入，系统不会直接跳入紧急状态，而是先进入次干道黄灯阶段，避免绿灯到紧急状态的切换缺少黄灯过渡。")
add_image(doc, IMG_TEST_SIDE_EMG, 15.0)
add_caption(doc, "图3-46 次干道绿灯下进入紧急状态的测试结果", "图")
add_para(doc, "第五组测试中，解除紧急输入，并保持 H=0、MR=0、SR=1。由图 3-47 可以看出，此时虽然只有次干道通行请求 SR=1，但系统进入 Status=001，即非高峰期主干道绿灯状态 S2，主干道绿灯亮、次干道红灯亮。该结果与平台标准状态机一致，说明紧急状态解除后系统会先恢复一次主干道通行，再根据后续请求和计时信号继续转移。")
add_image(doc, IMG_TEST_EMG_RELEASE, 15.0)
add_caption(doc, "图3-47 紧急状态解除后的恢复测试结果", "图")

add_para(doc, "从整体连接关系可以看出，交通灯控制器采用了较清晰的模块化结构：核心状态控制模块负责状态更新和灯光输出，两个倒计时模块负责生成各自方向的剩余通行时间和计时结束信号，倒计时选择模块负责将当前需要显示的时间送入数码管译码器。各模块之间通过 PASS 信号和 T 信号进行协调，形成完整的闭环控制。")
add_para(doc, "其中，PASS 信号既用于表示当前通行状态，也用于控制倒计时模块是否工作以及显示模块选择哪一路数据；T1～T6 信号则由计数器输出与固定阈值比较得到，并反馈给状态机和计数器预置端，用于控制状态转移和倒计时重装。通过这种设计，状态控制、时间控制和显示控制被相对独立地封装在不同模块中，降低了顶层电路的复杂度。")
add_para(doc, "综上，最终交通灯控制电路能够将前面设计的组合逻辑模块、时序计数模块和显示模块有机连接起来，实现交通灯状态切换、红黄绿灯输出、通行状态输出和两位数码管倒计时显示等主要功能。")

doc.save(OUT)
print(OUT)
