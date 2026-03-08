#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fill the local lesson-plan DOCX template with the current lesson content."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt


ROOT = Path(__file__).resolve().parents[2]
TEMPLATE = ROOT / "教学设计-教案-模板.docx"
TOPIC_SLUG = "健康评估-痰液脑脊液浆膜腔积液与肾功能检查"
OUTPUT_DIR = ROOT / "教案" / TOPIC_SLUG
FLOWCHART = OUTPUT_DIR / "教学流程图.drawio"
OUTPUT = OUTPUT_DIR / "健康评估-痰液脑脊液浆膜腔积液与肾功能检查教案-模板版.docx"


HEADER_LINE = "第 1 讲                  教案完成时间： 2026. 03. 07"

BASE_INFO = {
    "course_name": "健康评估",
    "grade": "待填写",
    "major": "助产学",
    "level": "本科",
    "teacher": "待填写",
    "title": "待填写",
    "lesson_type": "理论课（结合案例分析）",
    "hours": "4",
    "topic": "痰液检查、脑脊液检查、浆膜腔积液检查与肾功能检查",
}

OBJECTIVES = "\n".join(
    [
        "1.知识目标：",
        "（1）能列出痰液检查、脑脊液检查、浆膜腔积液检查和肾功能检查的标本来源、适应证、采集与送检要点，课堂提问正确率达到80%以上。",
        "（2）能说出痰液性状与病原学检查、脑脊液压力与常规生化、浆膜腔积液常规与生化、肾功能主要指标的判读要点。",
        "（3）能区分漏出液与渗出液，能辨认脓性痰、血性痰、脑脊液混浊及肾功能异常等常见结果并说明其临床意义。",
        "",
        "2.能力目标：",
        "（1）能依据咳嗽咳痰、发热头痛、胸腹腔积液、少尿水肿等情境选择合适的检查项目并说明理由。",
        "（2）能运用“四步判读法”完成至少3份检验结果的初步解读：看标本来源、看主要指标、看异常方向、看临床联系。",
        "（3）能结合孕产妇感染、妊娠期高血压疾病相关肾损害及胸腹腔积液情境提出观察重点、报告要点和初步健康教育建议。",
        "",
        "3.素质目标：",
        "（1）能在讨论中体现无菌观念、隐私保护、知情沟通和及时报告异常的职业规范。",
        "（2）能坚持循证分析，避免仅凭单一指标下结论，形成整体评估和团队协作意识。",
        "（3）能认识助产岗位在孕产妇异常识别、母胎安全评估和健康宣教中的责任。",
    ]
)

LEARNER_ROWS = [
    (
        "学生已学习生命体征、体格检查和部分常规实验室指标，但对特殊体液检查的标本来源、适应证及送检要求掌握不牢。",
        "采用“标本来源+核心指标+临床意义”对比表进行归纳讲授，结合异常标本图片强化识别。",
        "帮助学生建立四类检查的整体框架，减少知识碎片化。",
    ),
    (
        "学生容易停留在“记名称、背指标”，对检验结果与病情评估、岗位处置之间的联系把握不足。",
        "将四类检查分别嵌入病例情境，要求学生先判断为什么做检查，再解释结果和观察重点。",
        "提升学生由结果到判断、由判断到处置建议的迁移能力。",
    ),
    (
        "助产学学生对脑脊液检查、浆膜腔积液检查接触较少，且容易忽视侵入性操作前后的沟通、隐私保护与异常上报流程。",
        "强化与助产岗位有关的风险识别，加入知情沟通、无菌操作、转诊报告和健康宣教情境。",
        "增强岗位关联感，强化职业伦理和安全意识。",
    ),
]

KEY_POINTS = "\n".join(
    [
        "1.教学重点：",
        "（1）四类检查的适应证、采集要点、常用项目和临床意义。",
        "（2）脑脊液检查、浆膜腔积液检查的核心判读思路。",
        "（3）肾功能指标在孕产妇评估中的联合应用。",
        "",
        "2.突破重点的方法：",
        "（1）采用“病例导入+表格对比+报告单判读”的方式组织教学内容。",
        "（2）使用标本图片、典型检验单和病例问答帮助学生抓住关键指标。",
        "（3）将检验结果与助产岗位观察、风险上报和健康教育相连接，提升学习的临床指向性。",
        "",
        "3.教学难点：",
        "（1）将检验结果与临床表现相整合，形成完整的健康评估判断。",
        "（2）正确区分脑脊液、浆膜腔积液等特殊体液检查的核心异常表现。",
        "（3）在孕产妇情境中理解肾功能异常的早期风险提示意义。",
        "",
        "4.突破难点的方法：",
        "（1）使用“四步判读法”训练结果解读路径，避免只看单一数值。",
        "（2）对易混淆内容进行并列比较，如“痰液vs脑脊液”“漏出液vs渗出液”“Scr vs BUN”。",
        "（3）通过小组病例讨论训练从数据到结论、从结论到护理观察与宣教的推理过程。",
    ]
)

TEACHING_ROWS = [
    {
        "time": "10 min",
        "goal": "激活旧知，建立与本次课的联系。",
        "content": "常见标本类型、实验室检查基本原则、异常结果判读的一般思路。",
        "activity": "师：用学习通或雨课堂发起抢答，复习常见标本及检验注意事项。\n生：回答问题，说出“看到异常检验结果后先做什么”。",
        "ideology": "强化严谨求证意识，树立“不能脱离临床情境看报告”的观念。",
        "tech": "PPT、在线抢答。",
        "principle": "通过旧知激活降低新知识学习难度。",
    },
    {
        "time": "10 min",
        "goal": "明确学习任务，形成问题驱动。",
        "content": "4个微案例：咳嗽咳痰、发热头痛、胸腹腔积液、少尿水肿。",
        "activity": "师：展示病例片段，提问“分别需要做什么检查、要解决什么问题”。\n生：根据症状体征提出初步判断。",
        "ideology": "引导学生关注母胎安全与重症风险的早期识别。",
        "tech": "病例图片、情境视频。",
        "principle": "以临床问题驱动学习，提高课堂投入度。",
    },
    {
        "time": "120 min",
        "goal": "掌握四类检查的适应证、采集要点、核心指标和临床意义。",
        "content": "\n".join(
            [
                "1. 痰液检查：清晨深部痰采集、颜色性状、病原学检查及临床意义。",
                "2. 脑脊液检查：适应证与禁忌证、压力、外观、细胞数、蛋白、葡萄糖、氯化物及异常提示。",
                "3. 浆膜腔积液检查：胸腔/腹腔/心包积液来源、常规与生化、漏出液与渗出液鉴别。",
                "4. 肾功能检查：Scr、BUN、UA、CysC、eGFR判读及妊娠相关意义。",
            ]
        ),
        "activity": "师：分模块讲授，结合标本图片、检验报告和岗位案例逐项解析，提示易混淆点。\n生：完成“四类检查对比表”，在教师引导下判断异常结果并回答病例问题。",
        "ideology": "强调规范采集、尊重患者、保护隐私、及时报告异常，培养职业伦理。",
        "tech": "PPT、报告单样例、图片标注、电子白板。",
        "principle": "按“知识点讲授+例题判读”组织，符合从记忆到应用的认知进阶。",
    },
    {
        "time": "15 min",
        "goal": "归纳四类检查的共性与差异。",
        "content": "标本来源、采集要点、核心指标、典型异常、临床提示。",
        "activity": "师：引导学生共同完成“四类检查比较图”。\n生：口头总结每类检查最关键的1个指标和1个风险提示。",
        "ideology": "培养整体评估和系统思维。",
        "tech": "思维导图、结构化板书。",
        "principle": "通过整合归纳促进知识系统化。",
    },
    {
        "time": "15 min",
        "goal": "检测学生对检验结果的迁移应用能力。",
        "content": "小组病例分析：根据检验结果判断可能问题，并提出下一步观察与处理建议。",
        "activity": "师：发放病例任务单，组织汇报并即时点评。\n生：小组讨论后展示判断依据与岗位建议。",
        "ideology": "培养责任意识、合作精神和有效沟通能力。",
        "tech": "分组展示、二维码提交。",
        "principle": "通过形成性评价检验“会不会用”。",
    },
    {
        "time": "10 min",
        "goal": "引导课后深化学习并联系临床实习。",
        "content": "产科延伸：感染、胸腹腔积液、少尿、妊娠期高血压疾病中的检验结果观察。",
        "activity": "师：布置课后作业，提示实习中观察相关指标的方法。\n生：记录作业要求，提出仍有疑问的知识点。",
        "ideology": "强化主动查证和终身学习意识。",
        "tech": "学习平台、参考资料链接。",
        "principle": "形成课堂闭环并延伸到临床实践。",
    },
]

BOARD_DESIGN = "\n".join(
    [
        "板书主线：四类检查比较 + 四步判读法",
        "1. 检查名称与标本来源",
        "2. 采集与送检要点",
        "3. 核心指标与典型异常",
        "4. 临床提示与助产岗位观察重点",
        "关键词：痰液性状、脑脊液压力、漏出液/渗出液、Scr、BUN、eGFR、风险上报、健康教育",
        "收束语：来源明确、指标抓准、联系临床、及时报告",
    ]
)

HOMEWORK = "\n".join(
    [
        "课堂作业：",
        "1. 完成“四类检查对比表”。",
        "2. 根据1份检验报告写出初步判断及2条观察重点。",
        "",
        "课后作业：",
        "1. 结合1个孕产妇病例，从四类检查中任选2类，说明其适应证、关键指标和临床意义。",
        "2. 绘制“肾功能异常评估思维导图”，要求包含Scr、BUN、UA、CysC、eGFR及其临床提示。",
        "",
        "提交方式与评价标准：",
        "下次课前通过学习平台提交；评分参考为内容完整40%、判断准确30%、联系岗位实际20%、表达规范10%。",
    ]
)

REFLECTION = "\n".join(
    [
        "1. 教学目标是否达成：是/否，课后结合学生课堂表现、回答情况和作业质量补充具体达成情况。",
        "2. 内容安排：四类检查的时间分配是否合理，是否存在重点不突出或信息过载的问题。",
        "3. 方法选择：病例导向、比较归纳和报告单判读是否真正帮助学生完成知识迁移。",
        "4. 活动设计：小组讨论与展示是否覆盖大多数学生，学生参与深度是否足够。",
        "5. 技术运用：在线抢答、思维导图和电子板书是否有效提升了课堂参与度。",
        "6. 评价设计：形成性评价是否能够识别学生的薄弱点，并为后续教学改进提供依据。",
    ]
)


def apply_run_style(paragraph, *, size: float = 10.5, bold: bool = False) -> None:
    for run in paragraph.runs:
        run.font.name = "宋体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        run.font.size = Pt(size)
        run.bold = bold


def set_paragraph_text(paragraph, text: str, *, align: WD_ALIGN_PARAGRAPH | None = None, size: float = 10.5) -> None:
    paragraph.text = text
    if align is not None:
        paragraph.alignment = align
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.15
    apply_run_style(paragraph, size=size)


def clear_extra_paragraphs(cell) -> None:
    while len(cell.paragraphs) > 1:
        p = cell.paragraphs[-1]._element
        p.getparent().remove(p)


def set_cell_text(cell, text: str, *, align: WD_ALIGN_PARAGRAPH | None = None, size: float = 10.5) -> None:
    clear_extra_paragraphs(cell)
    paragraph = cell.paragraphs[0]
    set_paragraph_text(paragraph, text, align=align, size=size)


def fill_base_info(table) -> None:
    table.cell(0, 2).text = BASE_INFO["course_name"]
    table.cell(0, 4).text = BASE_INFO["grade"]
    table.cell(0, 7).text = BASE_INFO["major"]
    table.cell(0, 10).text = BASE_INFO["level"]

    table.cell(1, 2).text = BASE_INFO["teacher"]
    table.cell(1, 4).text = BASE_INFO["title"]
    table.cell(1, 7).text = BASE_INFO["lesson_type"]
    table.cell(1, 10).text = BASE_INFO["hours"]

    table.cell(2, 2).text = BASE_INFO["topic"]

    for coords in [(0, 2), (0, 4), (0, 7), (0, 10), (1, 2), (1, 4), (1, 7), (1, 10), (2, 2)]:
        set_cell_text(table.cell(*coords), table.cell(*coords).text)


def fill_learners(table) -> None:
    for idx, row_data in enumerate(LEARNER_ROWS, start=7):
        set_cell_text(table.cell(idx, 0), str(idx - 6), align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text(table.cell(idx, 1), row_data[0])
        set_cell_text(table.cell(idx, 5), row_data[1])
        set_cell_text(table.cell(idx, 8), row_data[2])


def fill_teaching_design(table) -> None:
    for row_idx, row_data in zip(range(2, 8), TEACHING_ROWS):
        set_cell_text(table.cell(row_idx, 1), row_data["time"], align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text(table.cell(row_idx, 2), row_data["goal"])
        set_cell_text(table.cell(row_idx, 3), row_data["content"])
        set_cell_text(table.cell(row_idx, 4), row_data["activity"])
        set_cell_text(table.cell(row_idx, 5), row_data["ideology"])
        set_cell_text(table.cell(row_idx, 6), row_data["tech"])
        set_cell_text(table.cell(row_idx, 7), row_data["principle"])


def insert_flowchart(cell) -> None:
    clear_extra_paragraphs(cell)
    if FLOWCHART.exists():
        set_paragraph_text(
            cell.paragraphs[0],
            "流程图文件见同目录：教学流程图.drawio",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )
    else:
        set_paragraph_text(
            cell.paragraphs[0],
            "流程图文件缺失，请补充教学流程图.drawio",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )


def main() -> int:
    if not TEMPLATE.exists():
        raise FileNotFoundError(f"Template not found: {TEMPLATE}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    doc = Document(str(TEMPLATE))

    set_paragraph_text(doc.paragraphs[0], HEADER_LINE)
    if len(doc.paragraphs) > 5:
        doc.paragraphs[5].text = ""

    table0, table1, table2 = doc.tables

    fill_base_info(table0)
    set_cell_text(table0.cell(4, 0), OBJECTIVES)
    fill_learners(table0)
    set_cell_text(table0.cell(11, 0), KEY_POINTS)

    fill_teaching_design(table1)

    insert_flowchart(table2.cell(1, 0))
    set_cell_text(table2.cell(3, 0), BOARD_DESIGN)
    set_cell_text(table2.cell(5, 0), HOMEWORK)
    set_cell_text(table2.cell(7, 0), REFLECTION)

    doc.save(str(OUTPUT))
    print(f"[OK] Wrote {OUTPUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
