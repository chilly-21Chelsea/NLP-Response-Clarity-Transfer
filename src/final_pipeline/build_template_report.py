from __future__ import annotations

import os
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.table import _Cell
from docx.text.paragraph import Paragraph

from final_pipeline.common import PROJECT_ROOT, configure_logging


OUTPUTS = Path(os.environ.get("NLP_OUTPUTS", str(PROJECT_ROOT / "outputs")))
TEMPLATE = PROJECT_ROOT / "templates" / "实验报告模板.docx"
REPORT = OUTPUTS / "reports" / "实验报告_对话问答回避检测与跨场景迁移分析.docx"
ASSETS = PROJECT_ROOT / "document_work" / "template_assets"
RESULT_STEP1 = PROJECT_ROOT / "results" / "step1"
RESULT_STEP2 = PROJECT_ROOT / "results" / "step2"
RESULT_STEP3 = PROJECT_ROOT / "results" / "step3"
RESULT_STEP4 = PROJECT_ROOT / "results" / "step4"

BLACK = RGBColor(0, 0, 0)
DARK_BLUE = RGBColor(31, 78, 121)


def set_run_font(run, family: str, size: float, bold: bool = False, color: RGBColor = BLACK) -> None:
    run.font.name = family
    run._element.rPr.rFonts.set(qn("w:eastAsia"), family)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def format_paragraph(paragraph, *, size: float = 9.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY) -> None:
    paragraph.alignment = align
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    paragraph.paragraph_format.line_spacing = 1.15


def append_answer(
    cell,
    text: str,
    *,
    lead: str = "填写内容：",
    size: float = 9.5,
) -> None:
    paragraph = cell.add_paragraph()
    format_paragraph(paragraph, size=size)
    lead_run = paragraph.add_run(lead)
    set_run_font(lead_run, "宋体", size, True, DARK_BLUE)
    body = paragraph.add_run(text)
    set_run_font(body, "宋体", size, False, BLACK)


def append_plain(cell, text: str, *, size: float = 9.5) -> None:
    paragraph = cell.add_paragraph()
    format_paragraph(paragraph, size=size)
    run = paragraph.add_run(text)
    set_run_font(run, "宋体", size, False, BLACK)


def find_paragraph(cell, prefix: str):
    for paragraph in cell.paragraphs:
        if paragraph.text.strip().startswith(prefix):
            return paragraph
    raise KeyError(f"Paragraph starting with {prefix!r} not found")


def set_cell_value(
    table,
    row: int,
    column: int,
    value: object,
    *,
    size: float = 8.2,
    center: bool = True,
    bold: bool = False,
) -> None:
    cell = table.cell(row, column)
    text = "" if value is None else str(value)
    cell.text = text
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1.0
        for run in paragraph.runs:
            set_run_font(run, "宋体", size, bold, BLACK)


def set_tc_value(tc, value: object, *, size: float = 8.2) -> None:
    text = "" if value is None else str(value)
    for child in list(tc):
        if child.tag != qn("w:tcPr"):
            tc.remove(child)
    paragraph = Paragraph(tc.add_p(), None)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(text)
    set_run_font(run, "宋体", size, False, BLACK)


def spanning_cell(table, row_index: int) -> _Cell:
    return _Cell(table.rows[row_index]._tr.tc_lst[0], table)


def set_no_split(table) -> None:
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        if tr_pr.find(qn("w:cantSplit")) is None:
            tr_pr.append(tr_pr.makeelement(qn("w:cantSplit"), {qn("w:val"): "true"}))


def set_row_no_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(tr_pr.makeelement(qn("w:cantSplit"), {qn("w:val"): "true"}))


def configure_table_header(table) -> None:
    set_no_split(table)
    header = table.rows[0]
    tr_pr = header._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(tr_pr.makeelement(qn("w:tblHeader"), {qn("w:val"): "true"}))
    for cell in header.cells:
        for paragraph in cell.paragraphs:
            paragraph.paragraph_format.keep_with_next = True


def tighten_table(table, *, top_bottom: int = 20, left_right: int = 60) -> None:
    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_mar = tc_pr.first_child_found_in("w:tcMar")
            if tc_mar is None:
                tc_mar = tc_pr.makeelement(qn("w:tcMar"), {})
                tc_pr.append(tc_mar)
            for tag, value in (
                ("top", top_bottom),
                ("bottom", top_bottom),
                ("start", left_right),
                ("end", left_right),
            ):
                node = tc_mar.find(qn(f"w:{tag}"))
                if node is None:
                    node = tc_mar.makeelement(qn(f"w:{tag}"), {})
                    tc_mar.append(node)
                node.set(qn("w:w"), str(value))
                node.set(qn("w:type"), "dxa")


def insert_picture_before(anchor, path: Path, width: float) -> None:
    paragraph = anchor.insert_paragraph_before()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.keep_with_next = True
    paragraph.add_run().add_picture(str(path), width=Inches(width))


def replace_with_caption(anchor, caption: str) -> None:
    anchor.clear()
    format_paragraph(anchor, size=9.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    anchor.paragraph_format.keep_together = True
    run = anchor.add_run(caption)
    set_run_font(run, "宋体", 9.0, False, BLACK)


def insert_picture_caption_before(anchor, path: Path, caption: str, width: float) -> None:
    picture_paragraph = anchor.insert_paragraph_before()
    picture_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture_paragraph.paragraph_format.space_before = Pt(4)
    picture_paragraph.paragraph_format.space_after = Pt(2)
    picture_paragraph.paragraph_format.keep_with_next = True
    picture_paragraph.add_run().add_picture(str(path), width=Inches(width))

    caption_paragraph = anchor.insert_paragraph_before()
    format_paragraph(caption_paragraph, size=9.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    caption_paragraph.paragraph_format.keep_together = True
    run = caption_paragraph.add_run(caption)
    set_run_font(run, "宋体", 9.0, False, BLACK)


def create_template_figures() -> dict[str, Path]:
    ASSETS.mkdir(parents=True, exist_ok=True)
    return {
        "labels": Path(r"D:\Important\3自然语言处理\NLP_Assignment\fig1_label_distribution.png"),
        "evasion": RESULT_STEP2 / "figures" / "qevasion_evasion_distribution.png",
        "lengths": ASSETS / "qevasion_length_boxplots.png",
        "confusion": RESULT_STEP2 / "figures" / "confusion_minilm_chunk_interaction_logreg.png",
        "screenshot": PROJECT_ROOT / "document_work" / "screenshots" / "run_result_screenshot.png",
    }


def fill_cover(document: Document) -> None:
    replacements = {
        15: "      报告人：  林楷轩       学号：2025152024       班级：________",
    }
    for index, value in replacements.items():
        paragraph = document.paragraphs[index]
        paragraph.clear()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(value)
        set_run_font(run, "宋体", 14, True, BLACK)


def fill_table1(table) -> None:
    stats = pd.read_csv(RESULT_STEP1 / "table1_data_statistics.csv", encoding="utf-8-sig")
    values = [
        (1, stats.iloc[0]),
        (2, stats.iloc[1]),
        (3, stats.iloc[2]),
        (4, stats.iloc[3]),
    ]
    for row_index, row in values:
        cells = table.rows[row_index]._tr.tc_lst
        set_tc_value(cells[1], f"{int(row.rows):,}")
        set_tc_value(cells[2], int(row.missing_key_rows))
        set_tc_value(cells[3], f"{row.avg_text_a_chars:.1f}")
        set_tc_value(cells[4], f"{row.avg_text_b_chars:.1f}")


def fill_table2(table) -> None:
    rows = [
        ("TF-IDF + LR", "词表维度可变", "未截断", "不适用", "max_iter=4000", "42"),
        ("预训练 MiniLM", "384", "首1400+尾600字符", "不适用", "max_iter=5000", "42"),
        ("迁移模型", "词表维度可变", "未截断", "不适用", "LR C=2.0", "42"),
    ]
    for row_index, values in enumerate(rows, start=1):
        for column_index, value in enumerate(values):
            set_cell_value(table, row_index, column_index, value, size=7.8)


def fill_table3(table) -> None:
    rows = [
        ("多数类基线", "66.88%", "22.29%", "33.33%", "26.72%", "多数类"),
        ("TF-IDF + LR", "52.27%", "40.62%", "41.83%", "40.94%", "balanced"),
        ("预训练表示", "42.86%", "35.96%", "40.23%", "35.76%", "MiniLM"),
        ("预训练模型+改进", "51.30%", "44.69%", "51.42%", "44.99%", "分块交互"),
        ("迁移数据模型", "59.10%", "59.33%", "59.00%", "58.69%", "QNLI二分类"),
    ]
    for row_index, values in enumerate(rows, start=1):
        for column_index, value in enumerate(values):
            set_cell_value(table, row_index, column_index, value, size=7.2)
    tighten_table(table)


def fill_table4(table) -> None:
    rows = [
        ("Clear Reply", 79, "33.33%", "50.63%", "40.20%"),
        ("Ambivalent Reply", 206, "76.26%", "51.46%", "61.45%"),
        ("Clear Non-Reply", 23, "24.49%", "52.17%", "33.33%"),
        ("Macro Average", 308, "44.69%", "51.42%", "44.99%"),
    ]
    for row_index, values in enumerate(rows, start=1):
        for column_index, value in enumerate(values):
            set_cell_value(table, row_index, column_index, value, size=8.0)


def fill_table5(table) -> None:
    cases = pd.read_csv(RESULT_STEP4 / "table5_error_cases.csv", encoding="utf-8-sig")
    for row_index, row in enumerate(cases.itertuples(), start=1):
        set_cell_value(table, row_index, 0, row_index, size=7.8)
        set_cell_value(table, row_index, 1, row.question_summary_zh, size=7.5, center=False)
        set_cell_value(table, row_index, 2, row.answer_summary_zh, size=7.5, center=False)
        set_cell_value(table, row_index, 3, row.true_label, size=7.5)
        set_cell_value(table, row_index, 4, row.predicted_label, size=7.5)
        set_cell_value(
            table,
            row_index,
            5,
            f"{row.error_type}：{row.reason_zh}",
            size=7.3,
            center=False,
        )


def fill_table7(table) -> None:
    rows = [
        ("原方法基线", "51.30%", "44.99%", "QEvasion 三分类最佳结果"),
        ("迁移数据基线", "59.10%", "58.69%", "QNLI 目标域 100% 训练"),
        ("直接迁移", "49.45%", "36.72%", "QEvasion 直接用于 QNLI"),
        ("适配后训练", "58.80%", "58.69%", "3,388 条源数据+目标域 100%"),
    ]
    for row_index, values in enumerate(rows, start=1):
        for column_index, value in enumerate(values):
            set_cell_value(table, row_index, column_index, value, size=7.8)


def build_template_report() -> Path:
    REPORT.parent.mkdir(parents=True, exist_ok=True)
    figures = create_template_figures()
    document = Document(TEMPLATE)
    fill_cover(document)

    top = document.tables[0]
    task_cell = top.rows[1].cells[0]
    method = task_cell.tables[0]
    table1 = task_cell.tables[1]
    table2 = task_cell.tables[2]

    append_answer(
        method.cell(1, 0),
        "安装 datasets、pandas、scikit-learn、matplotlib、seaborn 和 sentence-transformers；使用 "
        "load_dataset('ailsntua/QEvasion') 读取 train 与 test，并保存下载日期和字段信息。保留 question、"
        "interview_answer、clarity_label、evasion_label、president、title、date、url，统一构造 text_a、text_b、"
        "label 和 group 字段。QEvasion 训练集 3,448 条、测试集 308 条，核心字段缺失数为 0；原始训练集有 46 条"
        "完全重复行，按空白规范化后删除 60 条模型输入重复，正式训练 3,388 条。QNLI 采用 nyu-mll/glue 的 qnli "
        "配置，固定 30,000 条训练池和 2,000 条评估集，种子 42。",
    )
    append_answer(
        method.cell(3, 0),
        "训练集标签为 Ambivalent 2,040、Clear Reply 1,052、Clear Non-Reply 356；测试集为 206、79、23。"
        "question、interview_answer、clarity_label、evasion_label、president、title、date、url 均按文本读取，"
        "question_order、index、annotator_id 为整数，inaudible、multiple_questions、affirmative_questions 为布尔值。"
        "训练集核心字段缺失比例为 0%，annotator1、annotator2、annotator3 的缺失比例均为 100%；测试集 question、"
        "interview_answer、clarity_label 的缺失比例为 0%，title、date、president、evasion_label 的缺失比例均为 100%。"
        "训练集中 Donald J. Trump 有 1,325 条，Barack Obama 1,010 条，George W. Bush 714 条，Joseph R. Biden 399 条；"
        "共有 175 个不同 title 和 287 个采访 URL，其中“The President's News Conference”出现 1,626 次。训练集与测试集"
        "有 39 个相同采访 URL，对应训练集 590 条、测试集 118 条，因此按 URL 分组验证以避免同源泄漏。",
    )
    append_answer(
        method.cell(3, 0),
        "本任务不能只用 Accuracy 作为主指标。训练集中 Ambivalent 占 59.16%，Clear Non-Reply 只占 10.32%，"
        "测试集同样明显不均衡。若模型大量预测多数类，Accuracy 可能较高，但少数类 Recall 会很低，模型会掩盖"
        "明确回答和明确不答上的失败。Macro-F1 先分别计算三个类别的 Precision 和 Recall，再对各类 F1 等权平均；"
        "它既惩罚漏判少数类，也惩罚把其他类别误判成少数类。由于三个类别的业务代价接近，不能让样本量最大的类别"
        "主导整体评分；Macro-F1 能与混淆矩阵和类别级指标配合，定位模型究竟在哪个类别失效，因此比 Accuracy 更能"
        "反映模型是否真正区分明确回答、含糊回答和明确不答。",
    )
    fill_table1(table1)
    p_table2 = find_paragraph(task_cell, "表2")
    p_intro = p_table2.insert_paragraph_before()
    format_paragraph(p_intro)
    run = p_intro.add_run(
        "数据观察：QNLI 固定训练池正负类比例为 50.01%/49.99%，评估集为 49.45%/50.55%；"
        "QEvasion 的三类分布明显不均衡，因此迁移实验使用二分类口径，不把两类任务的原始标签直接混用。"
    )
    set_run_font(run, "宋体", 9.2, False, BLACK)
    fill_table2(table2)
    append_answer(
        spanning_cell(table1, 6),
        "基线A把 question 与 interview_answer 用“[SEP]”拼接，比较词级 unigram 和 unigram+bigram，并比较 "
        "class_weight=None 与 balanced；TF-IDF 使用 min_df=2、max_df=0.98、sublinear_tf=True，逻辑回归 C=2.0、"
        "max_iter=4000、种子 42。基线B使用 all-MiniLM-L6-v2：拼接基线将回答截成前1,400字符和后600字符并编码；"
        "改进模型分别编码问题与回答首、中、尾三个1,200字符片段，再拼接问题向量、回答均值、回答最大值、绝对差、"
        "乘积和11维文本统计量，逻辑回归 C 通过 GroupKFold 选择为1.0。",
    )
    append_answer(
        spanning_cell(table1, 8),
        "所有实验固定 Python、NumPy、scikit-learn 和分类器随机种子42。TF-IDF 输入不固定截断；MiniLM 拼接基线"
        "最多使用约2,200字符；分块模型最多3个回答片段，每片1,200字符。逻辑回归不涉及学习率，训练轮数记录为"
        "max_iter=4000或5000。输出包含 gold、prediction、is_error、各类别概率和 confidence。主实验耗时253.7秒，"
        "QNLI迁移耗时264.8秒；第一步七项确定性文件经第二次运行与 SHA-256 校验完全一致。",
    )
    append_answer(
        spanning_cell(table1, 10),
        "主指标为 Macro-F1，辅助指标为 Accuracy、各类 Precision、Recall、F1 和混淆矩阵。QEvasion 保留官方 test "
        "作为主测试集，并在训练集上采用按采访 URL 分组的5折 GroupKFold；另在删除同源采访后的190条测试子集上"
        "做敏感性分析。QNLI 固定30,000条训练池和2,000条评估集，数据效率实验比较10%、30%、100%三个比例，"
        "种子为42、52、62并报告均值和标准差。直接迁移、目标域基线和适配训练统一采用二分类标签口径。",
    )
    append_answer(
        task_cell,
        "所有模型固定随机种子 42。TF-IDF 使用词级 1-gram 或 1-2 gram、min_df=2、max_df=0.98、"
        "sublinear_tf=True，逻辑回归 C=2.0、class_weight='balanced'。MiniLM 基线将问题与回答拼接后编码；"
        "改进模型分别编码问题与回答首、中、尾 3 个片段，每段最多 1,200 字符，再拼接问题向量、回答均值、"
        "回答最大值、绝对差、乘积和 11 维文本统计量，逻辑回归 C 由 GroupKFold 选择为 1。",
    )
    append_answer(
        task_cell,
        "评价统一使用 Accuracy、Macro-Precision、Macro-Recall、Macro-F1。每个样本保存 gold、prediction、"
        "is_error、三个类别概率和 confidence；主训练耗时 253.7 秒，QNLI 迁移耗时 264.8 秒。",
    )

    process_cell = top.rows[2].cells[0]
    process_record = process_cell.tables[0]
    append_answer(
        process_record.cell(1, 0),
        "运行环境：Python 3.13.15、Windows 10、scikit-learn 1.9.0、sentence-transformers 6.1.0、"
        "PyTorch 2.14.1 CPU。数据读取、模型训练、指标生成和图表生成均由 run_step1.ps1 至 run_step4.ps1 "
        "执行。第一步七项确定性产物重跑后 SHA-256 完全一致。",
    )
    table3 = process_cell.tables[1]
    fill_table3(table3)
    find_paragraph(process_cell, "表3").paragraph_format.page_break_before = True
    p_table4 = find_paragraph(process_cell, "表4")
    p_analysis = p_table4.insert_paragraph_before()
    format_paragraph(p_analysis)
    run = p_analysis.add_run(
        "结果分析：多数类基线 Accuracy 达到 66.88%，但 Macro-F1 只有 26.72%，说明 Accuracy 被 Ambivalent 主导。"
        "TF-IDF balanced 将 Macro-F1 提高到 40.94%；最佳 MiniLM 分块交互模型在保持 51.30% Accuracy 的同时，"
        "将 Macro-F1 提高到 44.99%，三类召回率均超过 50%。按 URL 分组 CV 的 Macro-F1 为 49.37%，"
        "去除同源采访后的 190 条测试子集为 48.33%。"
    )
    set_run_font(run, "宋体", 9.2, False, BLACK)
    table4 = process_cell.tables[2]
    fill_table4(table4)

    heading = find_paragraph(process_cell, "关键图表与运行截图")
    insert_picture_caption_before(
        heading,
        figures["confusion"],
        "图1  最佳 MiniLM 分块交互模型混淆矩阵。主要错误集中在 Ambivalent 与 Clear Reply 的边界，"
        "Clear Non-Reply 的召回率为 52.17%，但精确率只有 24.49%，说明拒答与含糊回答仍难区分。",
        4.5,
    )

    p_fig1 = find_paragraph(process_cell, "图1：")
    insert_picture_before(p_fig1, figures["labels"], 5.2)
    replace_with_caption(
        p_fig1,
        "图2  QEvasion 训练集与测试集高层清晰度标签分布。Ambivalent 在两类数据中均为最多类别，"
        "Clear Non-Reply 最少，类别不均衡会导致多数类准确率偏高，因此主指标采用 Macro-F1。",
    )

    p_fig2 = find_paragraph(process_cell, "图2：")
    insert_picture_caption_before(
        p_fig2,
        figures["evasion"],
        "图3  QEvasion 训练集细粒度回避策略分布。Explicit、Dodging 和 Implicit 为主要类别，"
        "Declining to answer、Claims ignorance、Clarification 等样本较少，适合解释高层类别内部差异。",
        5.0,
    )
    insert_picture_before(p_fig2, figures["lengths"], 5.2)
    replace_with_caption(
        p_fig2,
        "图4  不同清晰度标签下的问题与回答长度箱线图。两组均显示回答长度远大于问题，且 Ambivalent 的中位长度"
        "和上四分位较高；直接截断会遗漏中后段语义，因此改进模型采用问题与回答首、中、尾片段的交互编码。",
    )

    p_fig3 = find_paragraph(process_cell, "图3：")
    insert_picture_before(p_fig3, figures["screenshot"], 5.2)
    replace_with_caption(
        p_fig3,
        "图5  实际运行结果截图。截图展示七组 QEvasion 模型指标和 QNLI 数据效率汇总，"
        "数字与 results 目录中的 CSV/JSON 文件一致，可用于复核训练与评价流程。",
    )

    analysis_cell = top.rows[3].cells[0]
    table5 = analysis_cell.tables[1]
    set_row_no_split(top.rows[3])
    append_answer(
        analysis_cell.tables[0].cell(1, 0),
        "Clear Non-Reply 样本最少且最不稳定；模型对它的召回率提升到 52.17%，但会把部分含糊回答误判为拒答。"
        "TF-IDF 更依赖否定词、转折词和回答长度等表面信号，而 MiniLM 分块模型主要改善了 Ambivalent 与"
        "Clear Non-Reply 的召回。总统来源与采访主题也会影响表达习惯，去除同源采访后 Macro-F1 为 48.33%，"
        "说明结论并非单纯依赖来源泄漏。",
    )
    fill_table5(table5)
    append_answer(
        analysis_cell,
        "五个样本覆盖长而空泛、关键短句被长回答淹没、部分回答、主题转移和标签边界模糊。"
        "共同问题是回答内部存在多个语段，单一整体向量会淡化开头明确句或尾部拒答信号。",
    )

    migration_cell = top.rows[4].cells[0]
    append_answer(
        migration_cell.tables[0].cell(1, 0),
        "本实验选择 QNLI。QEvasion 的 question、interview_answer 和 clarity_label 映射为 text_a、text_b、label；"
        "QNLI 的 question、sentence 和 entailment 标签映射到相同字段。直接迁移将 Clear Reply 映射为"
        "“包含答案”，其余两类映射为“不含答案”；适配训练先把源标签映射为二分类。",
    )
    fill_table7(migration_cell.tables[1])
    append_answer(
        migration_cell.tables[2].cell(1, 0),
        "政治问答中的“回避”和 QNLI 的“不含答案”共同点是都没有提供问题所需信息；区别是 QEvasion 还区分"
        "含糊与明确拒答，而 QNLI 只有是否包含答案。直接迁移 Macro-F1 为 36.72%，目标域重训为 58.69%，"
        "说明字段接口和评价流程可复用，但词表、长度处理和决策边界必须重新适配。",
    )

    conclusion_cell = document.tables[1].rows[0].cells[0]
    append_answer(
        conclusion_cell,
        "本实验的核心认识是，问答回避检测不是普通情感分类。模型必须判断回答是否真正覆盖问题所需信息，"
        "同一段话可能既包含短明确句，又包含大量背景、转折和后续拒答。数据集类别不均衡明显，Ambivalent 占"
        "训练集 59.16%，Clear Non-Reply 只有 10.32%，多数类基线 Accuracy 为 66.88%，但 Macro-F1 仅 26.72%。"
        "因此主指标采用 Macro-F1，并结合类别级 Precision、Recall、F1 和混淆矩阵判断模型是否真正识别少数类。",
        lead="实验总结：",
        size=9.5,
    )
    append_answer(
        conclusion_cell,
        "传统词级 TF-IDF balanced 的 Macro-F1 为 40.94%，训练快且可解释，但对否定、转折和长回答中的主题转换不敏感。"
        "MiniLM 拼接基线只有 35.76%，原因是直接截断丢失回答中后段信息。改进模型把回答切成首、中、尾三个片段，"
        "并加入问题-回答交互和文本统计特征，将 Macro-F1 提升到 44.99%。最典型错误是长回答开头有明确短句但结尾转题，"
        "以及明确拒答后又继续解释政策。后续可引入句对 Transformer 微调、信息要件覆盖度、转折词位置和阈值校准。",
        lead="模型差异与改进：",
        size=9.5,
    )
    append_answer(
        conclusion_cell,
        "QNLI 迁移验证了统一 text_a/text_b 接口、标签适配器、随机种子和评价流程可以复用；需要修改的是领域词表、"
        "文本长度处理和目标域分类器。TF-IDF 直接迁移只有 36.72% Macro-F1，而 MiniLM 直接迁移达到 66.20%；"
        "目标域 MiniLM 在使用 10% 训练池时已达到 76.22%。实验中还遇到超长回答、同源采访泄漏和中文路径输出乱码等问题，"
        "分别通过分块编码、按采访 URL 分组验证和显式 UTF-8 输出解决。",
        lead="迁移与工程经验：",
        size=9.5,
    )

    for paragraph in conclusion_cell.paragraphs:
        if paragraph.text.startswith(("实验总结：", "模型差异与改进：", "迁移与工程经验：")):
            paragraph.paragraph_format.line_spacing = 1.05
            paragraph.paragraph_format.space_before = Pt(1)
            paragraph.paragraph_format.space_after = Pt(1)
            for run in paragraph.runs:
                run.font.size = Pt(9.0)

    for table in (
        table1,
        table2,
        table3,
        table4,
        table5,
        migration_cell.tables[1],
    ):
        configure_table_header(table)
    set_row_no_split(document.tables[1].rows[0])
    document.save(REPORT)
    return REPORT


def main() -> None:
    configure_logging(PROJECT_ROOT / "logs" / "build_template_report.log")
    result = build_template_report()
    print(result)


if __name__ == "__main__":
    main()
