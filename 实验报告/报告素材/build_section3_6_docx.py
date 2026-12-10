from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "3_6_交通灯状态机.docx"

IMG_EXCEL_TABLE = BASE / "3_6_交通灯状态机_截图1.png"
IMG_EXCEL_EXPR = BASE / "3_6_交通灯状态机_截图2.png"
IMG_D2_LOGIC = BASE / "3_6_交通灯状态机_截图3.png"
IMG_TEST_CIRCUIT = BASE / "3_6_交通灯状态机_截图4.png"
IMG_TEST_S0 = BASE / "3_6_交通灯状态机_截图5.png"
IMG_TEST_S1 = BASE / "3_6_交通灯状态机_截图6.png"
IMG_TEST_S3 = BASE / "3_6_交通灯状态机_截图7.png"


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


state_rows = [
    ["状态", "编码", "状态含义"],
    ["S0", "000", "初始状态"],
    ["S1", "010", "高峰期主干道绿灯"],
    ["S2", "001", "非高峰期主干道绿灯"],
    ["S3", "100", "次干道绿灯"],
    ["S4", "011", "主干道黄灯"],
    ["S5", "101", "次干道黄灯"],
    ["S6", "110", "紧急状态"],
]

input_rows = [
    ["输入信号", "含义"],
    ["y2、y1、y0", "当前状态编码"],
    ["H", "高峰期标志"],
    ["MR", "主干道通行请求"],
    ["SR", "次干道通行请求"],
    ["Online", "紧急状态输入信号"],
    ["T1", "主干道绿灯计时结束信号"],
    ["T2", "主干道黄灯计时结束信号"],
    ["T3", "次干道绿灯计时结束信号"],
    ["T4", "次干道黄灯计时结束信号"],
    ["D2、D1、D0", "下一状态编码，即 D 触发器激励输入"],
]

test_rows = [
    ["测试项目", "当前状态", "输入设置", "预期输出", "测试结论"],
    ["普通通行请求", "S0=000", "H=1，MR=1，SR=0，Online=0", "D2D1D0=010，即 S1", "初始状态能按高峰期主干道请求转入 S1"],
    ["计时结束转黄灯", "S1=010", "Online=0，T1=1", "D2D1D0=011，即 S4", "主干道绿灯计时结束后能转入主干道黄灯"],
    ["紧急状态过渡", "S3=100", "Online=1", "D2D1D0=101，即 S5", "次干道绿灯遇紧急输入时先转入次干道黄灯"],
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

add_heading(doc, "3.6 交通灯状态机", 2)
add_heading(doc, "3.6.1 设计方案", 3)
add_para(doc, "交通灯状态机模块用于根据当前交通灯状态、车辆请求、紧急输入以及各阶段计时结束信号，产生下一状态编码。该模块的输入包括当前状态 y2、y1、y0，控制输入 H、MR、SR、Online，以及计时结束信号 T1、T2、T3、T4；输出为下一状态 D2、D1、D0，作为后续 D 触发器的激励输入。")
add_para(doc, "本实验采用第 2 章中确定的平台标准状态机方案。各状态的编码方式如表 3-12 所示，其中 S0 表示初始状态，S1 和 S2 分别表示高峰期与非高峰期下的主干道绿灯，S3 表示次干道绿灯，S4 和 S5 分别表示主干道黄灯和次干道黄灯，S6 表示紧急状态。")
add_caption(doc, "表 3-12 交通灯状态机状态编码", "表")
add_table(doc, state_rows, [Inches(0.9), Inches(1.0), Inches(4.8)], 9)
add_para(doc, "为了便于由状态转移关系得到组合逻辑，本实验使用平台提供的 Excel 激励函数模板。首先根据顶层状态机填写第一张工作表中的状态转移真值表：对每一类输入条件，只填写会影响状态转移的信号，未参与判断的输入保留为空白，作为无关项处理。填写完成后的激励函数真值表如图 3-26 所示。")
add_image(doc, IMG_EXCEL_TABLE, 15.0)
add_caption(doc, "图3-26 交通灯状态机激励函数真值表", "图")
add_para(doc, "在该真值表中，T1～T4 分别用于表示主干道绿灯、主干道黄灯、次干道绿灯和次干道黄灯的计时结束。与初始方案相比，该设计将计时结束信号显式纳入状态转移条件，因此能够表示绿灯或黄灯状态在计时未结束时继续保持，在计时结束后再进入下一状态。状态机各输入、输出信号的含义如表 3-13 所示。")
add_caption(doc, "表 3-13 交通灯状态机输入输出信号说明", "表")
add_table(doc, input_rows, [Inches(1.3), Inches(5.4)], 9)
add_para(doc, "完成第一张工作表后，Excel 模板会在第二张工作表中自动整理最小项表达式，并分别生成 D2、D1、D0 的逻辑函数。随后，将这些表达式复制到 Logisim 的“分析组合逻辑电路”窗口，并在“表达式”页面中填写对应的输出函数，即可由 Logisim 自动生成交通灯状态机的激励函数组合逻辑。Excel 自动生成逻辑函数的过程如图 3-27 所示。")
add_image(doc, IMG_EXCEL_EXPR, 15.5)
add_caption(doc, "图3-27 Excel 自动生成状态机激励函数表达式", "图")
add_para(doc, "由于完整的 D2、D1、D0 组合逻辑规模较大，电路线条较多，报告中选取 D2 的组合逻辑作为代表进行展示，如图 3-28 所示。实际电路中，D1 和 D0 的生成方式与 D2 相同，均由当前状态、外部输入和计时信号共同决定。")
add_image(doc, IMG_D2_LOGIC, 7.0)
add_caption(doc, "图3-28 D2 激励函数组合逻辑电路", "图")
add_para(doc, "将 D2、D1、D0 三个组合逻辑输出封装后，即可得到交通灯控制器激励函数模块，如图 3-29 所示。该模块本质上是状态机中的组合逻辑部分，用于在每个时钟周期前计算下一状态，为后续触发器状态更新提供输入。")
add_image(doc, IMG_TEST_CIRCUIT, 11.2)
add_caption(doc, "图3-29 交通灯控制器激励函数测试电路", "图")

add_heading(doc, "3.6.2 测试结果与分析", 3)
add_para(doc, "为了验证交通灯状态机激励函数的正确性，本实验搭建了简单测试电路，并选取三组具有代表性的输入进行测试。测试数据分别覆盖初始状态下的普通通行请求、绿灯计时结束后的黄灯转换，以及次干道绿灯状态下遇到紧急输入时的过渡处理。测试结果如表 3-14 所示。")
add_caption(doc, "表 3-14 交通灯状态机激励函数测试结果", "表")
add_table(doc, test_rows, [Inches(1.1), Inches(1.1), Inches(2.1), Inches(1.5), Inches(2.1)], 8)
add_para(doc, "第一组测试中，当前状态为 S0，即 y2y1y0=000；输入设置为 H=1、MR=1、SR=0、Online=0，表示高峰期下主干道存在通行请求且无紧急状态。由图 3-30 可以看出，模块输出 D2D1D0=010，对应下一状态 S1，与状态转移表中的设计一致。")
add_image(doc, IMG_TEST_S0, 10.8)
add_caption(doc, "图3-30 S0 状态下主干道请求测试结果", "图")
add_para(doc, "第二组测试中，当前状态为 S1，即 y2y1y0=010；Online=0 且 T1=1，表示主干道绿灯阶段计时结束。由图 3-31 可以看出，输出 D2D1D0=011，对应下一状态 S4，说明主干道绿灯结束后能够正确转入主干道黄灯状态。")
add_image(doc, IMG_TEST_S1, 10.8)
add_caption(doc, "图3-31 S1 状态下 T1 有效时的测试结果", "图")
add_para(doc, "第三组测试中，当前状态为 S3，即 y2y1y0=100；Online=1，表示次干道绿灯期间出现紧急输入。由图 3-32 可以看出，输出 D2D1D0=101，对应下一状态 S5。该结果体现平台标准方案中的过渡设计：次干道绿灯状态下遇到紧急输入时，先进入次干道黄灯状态，再进入紧急状态，从而避免直接切换造成黄灯阶段缺失。")
add_image(doc, IMG_TEST_S3, 10.8)
add_caption(doc, "图3-32 S3 状态下 Online 有效时的测试结果", "图")
add_para(doc, "综上，三组测试均与平台标准状态转移关系一致，说明由 Excel 真值表自动生成的激励函数能够正确反映交通灯状态机的主要转移逻辑。该模块可以作为交通灯控制器时序部分的组合逻辑输入，与 D 触发器配合实现完整的状态更新。")

doc.save(OUT)
print(OUT)
