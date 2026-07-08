from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import shutil
import tempfile

from PIL import Image
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent.parent / "数字逻辑实验报告模板2026.docx"
OUT = BASE / "2_实验总体设计_插图排版版.docx"
TMP_OUT = BASE / "_section2_tmp.docx"
STATE_EMF = BASE / "状态图.emf"
MODULE_PNG = BASE / "图2-2_初始方案模块划分图_image2.png"
PLACEHOLDER = BASE / "_state_placeholder.png"


def make_placeholder():
    if not PLACEHOLDER.exists():
        Image.new("RGB", (1600, 950), "white").save(PLACEHOLDER)


def set_run_font(run, size=12, bold=False, east="宋体", latin="Times New Roman"):
    run.font.name = latin
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.bold = bold


def add_para(doc, text, first_indent=True):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(0)
    if first_indent:
        p.paragraph_format.first_line_indent = Pt(24)
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_heading(doc, text, level):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6 if level > 1 else 12)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    set_run_font(r, size=14 if level == 1 else 12, bold=True, east="黑体")
    if level == 1:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return p


def add_caption(doc, text, kind="表"):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    set_run_font(r, size=10.5, bold=(kind == "图"), east="黑体" if kind == "图" else "宋体")
    return p


def set_cell_width(cell, width):
    cell.width = width
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width.twips)))
    tc_w.set(qn("w:type"), "dxa")


def add_table(doc, rows, widths, font_size=9.5):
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
    return table


state_code_rows = [
    ["状态", "状态含义", "状态编码"],
    ["S0", "初始状态，主次干道黄灯闪烁，数码管显示 0", "000"],
    ["S1", "高峰期主干道绿灯状态", "010"],
    ["S2", "非高峰期主干道绿灯状态", "001"],
    ["S3", "次干道绿灯状态", "100"],
    ["S4", "主干道黄灯状态", "011"],
    ["S5", "次干道黄灯状态", "101"],
    ["S6", "紧急状态，主干道绿灯常亮，数码管显示 99", "110"],
]

initial_rows = [
    ["当前状态", "状态含义", "编码", "条件 MR SR H Online", "下一状态"],
    ["S0", "初始状态", "000", "00d0", "S0"],
    ["S0", "初始状态", "000", "1d10", "S1"],
    ["S0", "初始状态", "000", "1d00", "S2"],
    ["S0", "初始状态", "000", "01d0", "S3"],
    ["S0", "初始状态", "000", "ddd1", "S6"],
    ["S1", "高峰期主干道绿灯", "010", "ddd0", "S4"],
    ["S1", "高峰期主干道绿灯", "010", "ddd1", "S6"],
    ["S2", "非高峰期主干道绿灯", "001", "ddd0", "S4"],
    ["S2", "非高峰期主干道绿灯", "001", "ddd1", "S6"],
    ["S3", "次干道绿灯", "100", "dddd", "S5"],
    ["S4", "主干道黄灯", "011", "00d0", "S0"],
    ["S4", "主干道黄灯", "011", "1010", "S1"],
    ["S4", "主干道黄灯", "011", "1000", "S2"],
    ["S4", "主干道黄灯", "011", "d1d0", "S3"],
    ["S4", "主干道黄灯", "011", "ddd1", "S6"],
    ["S5", "次干道黄灯", "101", "00d0", "S0"],
    ["S5", "次干道黄灯", "101", "1d10", "S1"],
    ["S5", "次干道黄灯", "101", "1d00", "S2"],
    ["S5", "次干道黄灯", "101", "01d0", "S3"],
    ["S5", "次干道黄灯", "101", "ddd1", "S6"],
    ["S6", "紧急状态", "110", "ddd1", "S6"],
    ["S6", "紧急状态", "110", "dd10", "S1"],
    ["S6", "紧急状态", "110", "dd00", "S2"],
]

timer_rows = [
    ["信号", "含义"],
    ["T1", "主干道绿灯计时结束信号"],
    ["T2", "主干道黄灯计时结束信号"],
    ["T3", "次干道绿灯计时结束信号"],
    ["T4", "次干道黄灯计时结束信号"],
]

platform_rows = [
    ["当前状态", "状态含义", "主要条件", "下一状态"],
    ["S0", "初始状态", "MR=0，SR=0，Online=0", "S0"],
    ["S0", "初始状态", "Online=1", "S6"],
    ["S0", "初始状态", "MR=1，H=1，Online=0", "S1"],
    ["S0", "初始状态", "MR=1，H=0，Online=0", "S2"],
    ["S0", "初始状态", "MR=0，SR=1，Online=0", "S3"],
    ["S1", "高峰期主干道绿灯", "Online=1", "S6"],
    ["S1", "高峰期主干道绿灯", "Online=0，T1=0", "S1"],
    ["S1", "高峰期主干道绿灯", "Online=0，T1=1", "S4"],
    ["S2", "非高峰期主干道绿灯", "Online=1", "S6"],
    ["S2", "非高峰期主干道绿灯", "Online=0，T1=0", "S2"],
    ["S2", "非高峰期主干道绿灯", "Online=0，T1=1", "S4"],
    ["S3", "次干道绿灯", "Online=0，T3=0", "S3"],
    ["S3", "次干道绿灯", "Online=0，T3=1", "S5"],
    ["S3", "次干道绿灯", "Online=1", "S5"],
    ["S4", "主干道黄灯", "Online=1", "S6"],
    ["S4", "主干道黄灯", "Online=0，T2=0", "S4"],
    ["S4", "主干道黄灯", "Online=0，T2=1，MR=0，SR=0", "S0"],
    ["S4", "主干道黄灯", "Online=0，T2=1，MR=1，SR=0，H=1", "S1"],
    ["S4", "主干道黄灯", "Online=0，T2=1，MR=1，SR=0，H=0", "S2"],
    ["S4", "主干道黄灯", "Online=0，T2=1，SR=1", "S3"],
    ["S5", "次干道黄灯", "T4=0，其余输入无关", "S5"],
    ["S5", "次干道黄灯", "T4=1，Online=1", "S6"],
    ["S5", "次干道黄灯", "T4=1，Online=0，MR=0，SR=0", "S0"],
    ["S5", "次干道黄灯", "T4=1，Online=0，MR=1，H=1", "S1"],
    ["S5", "次干道黄灯", "T4=1，Online=0，MR=1，H=0", "S2"],
    ["S5", "次干道黄灯", "T4=1，Online=0，MR=0，SR=1", "S3"],
    ["S6", "紧急状态", "Online=1", "S6"],
    ["S6", "紧急状态", "Online=0，H=1", "S1"],
    ["S6", "紧急状态", "Online=0，H=0", "S2"],
]


make_placeholder()
doc = Document(TEMPLATE)

# Clear template body while preserving styles and page setup.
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

add_heading(doc, "2 实验总体设计", 1)
add_heading(doc, "2.1 实验初始设计思路及框架", 2)
add_para(doc, "在第一次实验课的方案设计阶段，本实验首先从交通灯控制系统的功能需求出发，对系统的状态类型、状态转移条件和功能模块划分进行了初步设计。该阶段的设计目标不是直接得到最终可提交的平台电路，而是先从较高层次明确交通灯系统在不同输入条件下应当处于何种工作状态，并据此形成后续电路设计的基本框架。")
add_para(doc, "本初始方案采用有限状态机描述交通灯控制系统的工作过程。系统输入信号包括主干道通行请求信号 MR、次干道通行请求信号 SR、高峰期信号 H 和紧急状态控制信号 Online。状态转移条件统一按照 MR、SR、H、Online 的顺序书写，其中 d 表示无关项。系统输出则主要包括主干道与次干道的红、黄、绿灯状态，以及两位数码管显示的倒计时信息。")

add_heading(doc, "2.1.1 状态编码设计", 3)
add_para(doc, "根据交通灯控制任务的要求，可以将系统抽象为初始状态、主干道通行状态、次干道通行状态和紧急状态几类。考虑到主干道在高峰期和非高峰期的绿灯持续时间不同，因此将主干道绿灯状态进一步拆分为高峰期主干道绿灯和非高峰期主干道绿灯。各状态的编码如表 2-1 所示。")
add_caption(doc, "表 2-1 初始方案状态编码表", "表")
add_table(doc, state_code_rows, [Inches(0.8), Inches(4.9), Inches(0.9)], 9.5)
add_para(doc, "从表 2-1 可以看出，S0 用于表示系统无通行请求时的初始闪烁状态；S1 和 S2 均表示主干道绿灯，只是二者对应的 H 取值不同；S3 表示次干道绿灯；S4 和 S5 分别表示主干道黄灯和次干道黄灯；S6 表示紧急状态。这样划分后，系统的状态含义与交通灯的实际显示状态具有较好的对应关系，便于后续进行状态转移分析和输出函数设计。")

add_heading(doc, "2.1.2 状态转移关系设计", 3)
add_para(doc, "在状态转移设计中，MR、SR 用于反映主干道和次干道是否存在通行请求，H 用于区分高峰期和非高峰期，Online 用于表示是否进入紧急状态。按照上述输入变量，可以得到初始方案的状态转移关系，如表 2-2 所示。")
add_caption(doc, "表 2-2 初始方案状态转移表", "表")
add_table(doc, initial_rows, [Inches(0.7), Inches(1.7), Inches(0.65), Inches(2.55), Inches(0.7)], 8.5)
add_para(doc, "根据表 2-2，可以进一步绘制初始方案的状态转移图，如图 2-1 所示。")
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run()
r.add_picture(str(PLACEHOLDER), width=Cm(15.5))
add_caption(doc, "图2-1 初始方案状态转移图", "图")

add_para(doc, "由图 2-1 可知，系统在 S0 初始状态下，若 MR=0、SR=0 且 Online=0，则保持初始状态；若 Online=1，则立即进入 S6 紧急状态；若主干道有通行请求，则根据 H 的取值进入 S1 或 S2；若仅次干道有通行请求，则进入 S3。这样可以保证系统在无请求时保持黄灯闪烁，在有请求时及时进入相应的通行状态。")
add_para(doc, "S1 和 S2 分别表示高峰期和非高峰期主干道绿灯状态。二者在状态含义上的主要区别是主干道绿灯持续时间不同，而在状态转移逻辑上均表现为：当 Online=0 时转入 S4 主干道黄灯状态；当 Online=1 时转入 S6 紧急状态。这样设计可以体现主干道通行状态下紧急状态具有较高优先级。")
add_para(doc, "S3 表示次干道绿灯状态。在初始方案中，S3 被设计为直接转入 S5 次干道黄灯状态。该设计意图是使次干道通行过程先经过绿灯阶段，再经过黄灯阶段，之后再根据请求情况决定下一步状态。由于任务书中要求次干道处于通行状态时不能立即切换到紧急状态，而需要经过次干道黄灯阶段，因此该设计在总体方向上能够体现次干道通行结束前应先进入黄灯过渡状态。")
add_para(doc, "S4 表示主干道黄灯状态。主干道黄灯结束后，若 MR=0、SR=0 且 Online=0，则系统回到 S0 初始状态；若仅主干道有请求，则根据 H 的取值进入 S1 或 S2；若次干道有请求，则进入 S3。特别地，当 MR 和 SR 均为 1 时，条件 d1d0 仍会使系统进入 S3，从而体现主干道通行后转向次干道通行的交替思想。若 Online=1，则系统进入 S6 紧急状态。")
add_para(doc, "S5 表示次干道黄灯状态。次干道黄灯状态下，若没有通行请求，则系统回到 S0；若主干道有请求，则根据 H 的取值进入 S1 或 S2；若仅次干道有请求，则进入 S3，继续维持次干道方向的通行需求。若 Online=1，则进入 S6 紧急状态。该状态的转移逻辑体现了次干道通行结束后重新根据请求信号分配通行权的设计思路。")
add_para(doc, "S6 表示紧急状态。在紧急状态下，主干道绿灯常亮，数码管显示 99。当 Online=1 时，系统保持在 S6；当 Online=0 时，说明紧急状态结束，此时再根据 H 判断进入 S1 或 S2。若 H=1，则进入高峰期主干道绿灯状态；若 H=0，则进入非高峰期主干道绿灯状态。这与任务书中“紧急状态结束后，高峰期进入高峰期主干道绿灯，非高峰期进入非高峰期主干道绿灯”的要求一致。")
add_para(doc, "需要说明的是，该状态转移图属于初始设计方案，主要从交通请求、道路优先级和紧急状态的角度描述系统的逻辑切换关系。该方案没有单独设置绿灯结束、黄灯结束等计时判定信号，因此对状态保持时间的表达还不够充分。例如 S1、S2 到 S4 的转移仅由 Online 是否有效进行区分，而没有显式体现绿灯倒计时结束这一条件。这一不足也为后续与平台标准方案进行对比和改进提供了依据。")

add_heading(doc, "2.1.3 模块划分设计", 3)
add_para(doc, "在完成状态转移关系的初步分析后，本实验进一步从功能分解的角度对交通灯控制系统进行模块划分。由于交通灯控制系统同时涉及输入请求判断、状态更新、倒计时控制、灯光输出和数码管显示等功能，若直接在一个整体电路中完成所有逻辑，电路结构会较为复杂，也不便于调试。因此，初始方案采用自顶向下的设计思路，将系统划分为控制模块、状态转移模块、计时模块、选择模块、LED 显示模块和倒计时显示模块。初始方案模块划分如图 2-2 所示。")
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run().add_picture(str(MODULE_PNG), width=Cm(15.2))
add_caption(doc, "图2-2 初始方案模块划分图", "图")
add_para(doc, "如图 2-2 所示，控制模块负责接收 MR、SR、H 和 Online 等输入信号，并根据这些外部输入产生状态转移所需的控制条件。状态转移模块是系统的核心模块，其功能是根据当前状态和控制条件确定下一状态，并输出当前状态编码。计时模块负责根据当前状态产生相应的倒计时信息，使主干道高峰期、主干道非高峰期、次干道通行以及黄灯闪烁等状态能够获得不同的时间控制基础。")
add_para(doc, "选择模块用于根据当前状态选择合适的显示内容。例如，在普通通行状态下，数码管需要显示剩余倒计时时间；在初始状态下，数码管显示 0；在紧急状态下，数码管显示 99。LED 显示模块则根据当前状态译码得到主干道和次干道红、黄、绿灯的亮灭关系，保证任一方向的红灯、黄灯和绿灯在同一时刻有且仅有一个有效输出。倒计时显示模块用于将计时模块或选择模块给出的显示数据转换为两位数码管可以显示的形式。")
add_para(doc, "采用上述模块划分方式的原因主要有三点。首先，状态转移、计时和显示分别承担不同功能，将其拆分后可以降低单个电路模块的复杂度。其次，模块化设计便于分别进行仿真测试，例如可以先验证状态转移是否正确，再单独验证计数器和显示译码是否正确。最后，模块化结构也便于后续封装和复用，使七段数码管驱动、计时器、LED 译码等基础模块能够在交通灯控制系统中组合使用。")
add_para(doc, "总体而言，该初始方案能够较直观地描述交通灯控制系统的工作状态和功能模块，为后续详细电路设计提供了基本思路。但该方案在计时结束条件的表达上仍不够严密，需要在后续设计中进一步引入更明确的计时控制信号，使状态转移条件与交通灯持续时间要求更加一致。")

add_heading(doc, "2.2 平台标准方案分析", 2)
add_para(doc, "在完成初始方案后，本实验进一步参考平台给出的标准设计思路，对状态转移关系进行修正和完善。与初始方案相比，平台标准方案并未改变交通灯控制系统的基本状态划分，仍然采用 S0 至 S6 七个状态表示初始状态、主干道绿灯、次干道绿灯、黄灯过渡和紧急状态。但是，平台方案在状态转移条件中显式引入了计时结束信号，使状态机不仅能够描述“在何种输入下转向哪个状态”，还能够描述“当前状态应当保持到何时再转移”。")
add_heading(doc, "2.2.1 计时结束信号设计", 3)
add_para(doc, "平台标准方案中引入 T1、T2、T3 和 T4 四个计时结束信号，分别对应不同通行阶段的倒计时结束条件。各信号含义如表 2-3 所示。")
add_caption(doc, "表 2-3 计时结束信号含义表", "表")
add_table(doc, timer_rows, [Inches(0.9), Inches(5.35)], 9.5)
add_para(doc, "其中，T1 用于控制 S1、S2 主干道绿灯状态是否结束；T2 用于控制 S4 主干道黄灯状态是否结束；T3 用于控制 S3 次干道绿灯状态是否结束；T4 用于控制 S5 次干道黄灯状态是否结束。计时信号的加入使状态机能够在倒计时未结束时保持原状态，在倒计时结束后再根据 MR、SR、H 和 Online 等输入决定下一状态，从而更符合交通灯持续时间的实际要求。")
add_heading(doc, "2.2.2 平台方案状态转移关系", 3)
add_para(doc, "在平台标准方案中，状态编码与初始方案保持一致。输入条件除 MR、SR、H 和 Online 外，还包括与当前状态对应的计时结束信号。根据平台 Excel 文件中的“状态转移”工作表，可以整理出平台方案的主要状态转移关系，如表 2-4 所示。")
add_caption(doc, "表 2-4 平台标准方案状态转移表", "表")
add_table(doc, platform_rows, [Inches(0.7), Inches(1.45), Inches(3.7), Inches(0.65)], 8.0)
add_para(doc, "由表 2-4 可知，平台方案对各通行阶段的持续时间进行了更明确的描述。对于 S1 和 S2，当 T1=0 时系统保持主干道绿灯，只有 T1=1 时才进入 S4 主干道黄灯状态；对于 S4，当 T2=0 时保持主干道黄灯，T2=1 后再根据道路请求决定返回初始状态、继续主干道通行或切换到次干道通行。类似地，S3 通过 T3 判断次干道绿灯是否结束，S5 通过 T4 判断次干道黄灯是否结束。")
add_para(doc, "平台方案还对紧急状态的切换进行了更加细致的处理。当系统处于 S1、S2 或 S4 时，若 Online=1，则可以直接进入 S6 紧急状态；而当系统处于 S3 次干道绿灯时，若 Online=1，则先进入 S5 次干道黄灯状态，使次干道方向先经过黄灯过渡后再切换到紧急状态。对于 S5，只要 T4=0，系统就保持在次干道黄灯状态，此时 Online、MR、SR 和 H 均作为无关项处理；只有当 T4=1 后，系统才根据 Online 和道路请求确定下一状态，因此可以保证次干道黄灯显示时间完整。")

add_heading(doc, "2.3 初始方案与平台方案对比", 2)
add_para(doc, "将初始方案与平台标准方案进行比较可以发现，二者在状态划分和模块划分方面基本一致，都将交通灯控制过程抽象为初始状态、主干道绿灯、次干道绿灯、黄灯过渡和紧急状态，并通过状态编码驱动 LED 显示和倒计时显示。因此，初始方案在总体设计方向上是可行的，能够反映交通灯控制系统的基本工作逻辑。")
add_para(doc, "但是，初始方案的主要不足在于没有将绿灯结束、黄灯结束等计时判定条件显式纳入状态转移条件。例如，在初始方案中，S1 和 S2 在 Online=0 时直接转入 S4，S4 和 S5 也直接根据道路请求决定下一状态。这种写法能够表达状态切换的方向，但无法准确表达各状态应保持的时间，也不便于后续将倒计时模块与状态转移模块进行联动。")
add_para(doc, "平台标准方案的改进点在于引入 T1 至 T4 四个计时结束信号，使状态机形成“计时未结束则保持当前状态，计时结束后再按请求转移”的结构。这样不仅能够满足主干道高峰期、主干道非高峰期、次干道通行和黄灯过渡等不同时间要求，也使计时模块与状态转移模块之间的接口更加清晰。特别是对于次干道通行状态下进入紧急状态的情况，平台方案通过 S3 到 S5、S5 到 S6 的过渡关系保证次干道黄灯阶段不被省略，逻辑上更加严密。")
add_para(doc, "基于上述比较，后续电路实现最终选择采用平台标准方案作为主要依据。其主要原因在于，平台方案将计时结束信号与状态转移条件明确结合，能够完整表达绿灯、黄灯等状态的保持时间；同时，平台方案对次干道绿灯状态下进入紧急状态的过程进行了过渡处理，避免直接跳转造成黄灯阶段缺失。除此之外，平台方案中的状态转移条件更加完备，便于进一步整理为状态转移表并生成触发器激励函数，也更适合在 Logisim 中进行模块化实现和仿真验证。")

doc.save(TMP_OUT)

# Replace the state placeholder PNG relationship target with the user's EMF.
with tempfile.TemporaryDirectory() as td:
    td = Path(td)
    with ZipFile(TMP_OUT, "r") as z:
        z.extractall(td)
    media = td / "word" / "media"
    placeholder_targets = [p for p in media.iterdir() if p.suffix.lower() == ".png" and p.stat().st_size < 10000]
    if not placeholder_targets:
        raise RuntimeError("state placeholder image not found")
    old_name = placeholder_targets[0].name
    new_name = "state_diagram.emf"
    shutil.copyfile(STATE_EMF, media / new_name)

    rel_path = td / "word" / "_rels" / "document.xml.rels"
    rel_text = rel_path.read_text(encoding="utf-8")
    rel_text = rel_text.replace(f'Target="media/{old_name}"', f'Target="media/{new_name}"', 1)
    rel_path.write_text(rel_text, encoding="utf-8")

    ct_path = td / "[Content_Types].xml"
    ct_text = ct_path.read_text(encoding="utf-8")
    override = f'<Override PartName="/word/media/{new_name}" ContentType="image/x-emf" />'
    if override not in ct_text:
        ct_text = ct_text.replace("</Types>", override + "</Types>")
    ct_path.write_text(ct_text, encoding="utf-8")

    with ZipFile(OUT, "w", ZIP_DEFLATED) as z:
        for file in td.rglob("*"):
            if file.is_file():
                z.write(file, file.relative_to(td).as_posix())

TMP_OUT.unlink(missing_ok=True)
print(OUT)
