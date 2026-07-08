from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


BASE = Path(__file__).resolve().parent
TEMPLATE = BASE.parent / "数字逻辑实验报告.docx"
OUT = BASE / "4_实验总结.docx"

IMG_DFF = BASE / "4_实验总结_D触发器版本问题.png"


def set_run_font(run, size=12, bold=False, east="宋体", latin="Times New Roman"):
    run.font.name = latin
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.bold = bold


def add_heading(doc, text, level):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(8 if level == 1 else 6)
    if level == 1:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run_font(r, size=14 if level == 1 else 12, bold=True, east="黑体")


def add_para(doc, text, indent=True):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_label_para(doc, label, text=""):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(0)
    r1 = p.add_run(label)
    set_run_font(r1, bold=False)
    if text:
        r2 = p.add_run(text)
        set_run_font(r2)
    return p


def add_image(doc, path, width_cm):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Cm(width_cm))


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    set_run_font(r, size=10.5, bold=True, east="黑体")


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

add_heading(doc, "4 实验总结", 1)

add_heading(doc, "4.1 问题描述及解决方案", 2)
add_label_para(doc, "问题（1）：", "在实验初期，我对数字电路设计方法的理解存在偏差。第一节课的小组讨论阶段，我们阅读任务书后发现交通灯控制器需要实现的功能较多，包括主干道与次干道请求、不同通行状态、倒计时显示和紧急状态等内容。面对较复杂的需求时，我一开始没有从状态转移和硬件结构的角度入手，而是下意识地套用了程序设计中的思维方式，试图构造一个类似 while 循环加 switch-case 分支判断的“状态机”。这一思路后来被老师指出存在根本问题：不能把程序设计的流程控制思维直接带到数字电路设计中，而应当使用“电路的思维”分析问题。")
add_label_para(doc, "解决方案：", "在后续设计过程中，我重新从有限状态机的角度梳理任务要求，将交通灯控制过程抽象为若干状态，并通过输入条件描述状态之间的转移关系。进一步地，我将整体系统拆分为状态机激励函数、输出函数、倒计时模块和显示选择模块等部分。通过这种方式，原本复杂的任务被分解为若干可以单独设计和验证的电路模块，也使我逐步理解了所谓“电路的思维”：用触发器保存状态，用组合逻辑计算下一状态和输出，而不是用程序语句描述流程。")

add_label_para(doc, "问题（2）：", "在模 10 可逆计数器的设计过程中，我还遇到了一个比较隐蔽的软件版本问题。由于最初使用的 Logisim 版本较旧，D 触发器属性设置中没有使能控制选项，如图 4-1 所示。为了临时实现使能控制，我曾经将使能信号与时钟信号相与，再送入触发器时钟端。虽然这种连接方式在单独测试时没有立刻暴露明显错误，但在最终交通灯整体电路中造成了严重问题：系统从紧急状态恢复后，恢复通行阶段的倒计时会固定少 10 秒，例如高峰期本应从 30 秒开始，实际却只剩约 20 秒。")
add_image(doc, IMG_DFF, 8.2)
add_caption(doc, "图4-1 旧版本 Logisim 中 D 触发器缺少使能端")
add_label_para(doc, "解决方案：", "经过与同学交流后，我发现问题根源并不是状态机本身，而是软件版本与触发器使用方式不匹配。更换为支持 D 触发器使能端的 Logisim 版本后，我重新设计了模 10 可逆计数器，将使能信号直接连接到触发器的使能端，而不是参与时钟信号的组合逻辑。重新设计后，计数器的预置、使能和倒计时功能均恢复正常，最终整体电路也能够正确运行。这一问题让我认识到，时序电路中时钟信号应尽量保持稳定和纯净，不能随意与控制信号组合，否则容易引入难以定位的时序错误。")

add_heading(doc, "4.2 AI 在实验中的应用", 2)
add_label_para(doc, "（1）AI 在实验中的应用场景")
add_para(doc, "在本次实验中，我主要在两个阶段使用了 AI。首先是在最初阅读任务书和小组讨论阶段，由于任务书内容较长、功能要求较多，我借助 AI 对任务要求进行了拆解，让它帮助我梳理交通灯控制器需要实现哪些功能、可能包含哪些状态、可以划分成哪些模块。AI 在这一阶段提供了一些可行的状态定义和模块划分参考，使我更快地从复杂需求中提炼出系统结构。")
add_para(doc, "其次，在填写交通灯状态机激励函数真值表时，我也使用 AI 辅助分析状态转移关系。平台提供的 Excel 模板需要根据状态机方案填写各类输入组合下的下一状态，而这一过程很容易遗漏某些边界情况。AI 在这里帮助我检查了部分状态转移是否完整，尤其是紧急状态、次干道绿灯进入紧急状态、黄灯结束后的转移等情况，使我能够更系统地核对状态表。")

add_label_para(doc, "（2）AI 在实验中应用的帮助和局限")
add_para(doc, "相比于其他偏编程类实验，本次数电实验中 AI 的帮助相对有限。AI 能够提供设计思路、状态划分建议和调试方向，但很难直接替代人工完成电路设计和错误定位。其主要原因在于，Logisim 的 .circ 文件本质上是 XML 标记文件，其中包含大量元件位置、连线坐标等信息。如果不通过 Logisim 软件进行可视化渲染，仅凭文件内容很难准确理解电路结构，因此 AI 基本无法像阅读代码一样直接读懂并调试电路。")
add_para(doc, "另一方面，即使将复杂电路截图发送给支持多模态的 AI，AI 也未必能够完整、准确地识别电路中的所有连线和信号关系。尤其是在电路规模较大、连线密集、模块嵌套较多的情况下，AI 可能只能看出大致结构，而难以判断某一个具体信号是否连接正确。因此，在本次实验中，AI 更适合作为辅助思考工具，而不是直接完成实验的工具。")

add_label_para(doc, "（3）关于 AI 在实验中使用的思考")
add_para(doc, "通过这次实验，我对 AI 在课程学习中的使用有了更清晰的认识：AI 可以提供方案、启发思路，也可以在遇到问题时帮助分析可能的原因，但不能完全依赖 AI。更重要的是，使用 AI 给出的设计时必须做到“知其然，更知其所以然”，理解其背后的逻辑和原因，判断自己是否真正掌握了该设计。否则，即使短期内获得了一个看似可行的答案，也很容易在调试和综合应用阶段暴露出理解不足的问题。")
add_para(doc, "我认为，AI 更像是学习过程中的讨论对象和辅助工具，而不是替代学习本身的捷径。尤其在数字电路这类需要理解硬件结构和信号关系的课程中，如果只是接受 AI 给出的结果，而没有真正理解状态转移、触发器、组合逻辑和时序关系，那么最终在独立调试电路时仍然会遇到困难。")

add_heading(doc, "4.3 实验感想", 2)
add_para(doc, "通过本次实验，我对数字电路设计的理解有了明显加深。过去我更习惯从程序设计角度理解复杂系统，而这次实验让我真正意识到，数字电路设计需要从状态、触发器、组合逻辑和时序关系出发进行分析。交通灯控制器看似只是一个简单的红绿灯系统，但实际实现时需要考虑状态编码、状态转移、倒计时、紧急输入、显示选择以及非法状态保护等多个问题，这使我对时序逻辑系统的设计过程有了更完整的认识。")
add_para(doc, "同时，这次实验也让我体会到模块化设计的重要性。只有将复杂系统拆分为相对独立的子模块，分别完成设计、测试和封装，最后再进行顶层连接，才能有效降低整体设计难度。虽然实验过程中遇到了软件版本、触发器使能、计数器预置和平台检测等问题，但这些问题也促使我不断回到电路原理本身去分析错误原因。")
add_para(doc, "从更广的角度看，本次实验也让我感受到工程实践中严谨性的重要。一个看似能正常运行的局部设计，在系统级联后可能会暴露出完全不同的问题；一个软件版本或元件属性设置的差异，也可能影响最终电路的时序行为。因此，完成实验不仅需要得到正确结果，更需要理解结果背后的设计原理和边界条件。")

add_heading(doc, "4.4 意见和建议", 2)
add_para(doc, "对于本次实验的评测方式，我希望课程组后续能够对头歌平台的检测机制进行改进。目前平台检测方式较为标准化，甚至在某些情况下显得过于死板。我在本地调试和助教验收检查时没有发现明显问题，但提交到头歌平台后却无法通过；与此同时，也存在一些电路明显存在设计缺陷但仍能通过平台检测的情况。据我观察，不少同学也遇到了类似困扰。")
add_para(doc, "在 AI 技术快速发展的背景下，课程组或许可以考虑引入更加灵活的评测方式。例如，可以开发一个辅助评测 Agent，不仅检查输出是否满足固定测试点，还能结合电路结构、状态转移逻辑和边界情况进行综合判断。这样既能减少平台固定测试带来的误判，也能更好地评价学生是否真正完成了符合设计要求的电路。")
add_para(doc, "此外，也建议课程组在实验说明中进一步明确推荐使用的软件版本和关键元件属性设置，尤其是 D 触发器的使能端、异步置位/清零端等容易影响时序逻辑行为的设置。这样可以减少学生由于软件版本差异而产生的非原理性错误，使更多时间投入到状态机设计、模块划分和电路调试本身。")

doc.save(OUT)
print(OUT)
