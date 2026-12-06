from __future__ import annotations

import os
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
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


def insert_answer_after(
    anchor,
    text: str,
    *,
    lead: str = "实际做法与结果：",
    size: float = 9.2,
):
    paragraph_element = OxmlElement("w:p")
    anchor._p.addnext(paragraph_element)
    paragraph = Paragraph(paragraph_element, anchor._parent)
    format_paragraph(paragraph, size=size)
    lead_run = paragraph.add_run(lead)
    set_run_font(lead_run, "宋体", size, True, DARK_BLUE)
    body = paragraph.add_run(text)
    set_run_font(body, "宋体", size, False, BLACK)
    return paragraph


def insert_picture_caption_after(anchor, path: Path, caption: str, width: float):
    picture_element = OxmlElement("w:p")
    anchor._p.addnext(picture_element)
    picture_paragraph = Paragraph(picture_element, anchor._parent)
    picture_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture_paragraph.paragraph_format.space_before = Pt(3)
    picture_paragraph.paragraph_format.space_after = Pt(2)
    picture_paragraph.paragraph_format.keep_with_next = True
    picture_paragraph.add_run().add_picture(str(path), width=Inches(width))

    caption_element = OxmlElement("w:p")
    picture_paragraph._p.addnext(caption_element)
    caption_paragraph = Paragraph(caption_element, picture_paragraph._parent)
    format_paragraph(caption_paragraph, size=8.8, align=WD_ALIGN_PARAGRAPH.CENTER)
    caption_paragraph.paragraph_format.keep_together = True
    run = caption_paragraph.add_run(caption)
    set_run_font(run, "宋体", 8.8, False, BLACK)
    return caption_paragraph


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


def fit_table_width(table, target_width: int = 7900) -> None:
    tbl = table._tbl
    grid_columns = list(tbl.tblGrid.gridCol_lst)
    original_widths = [
        int(column.get(qn("w:w"))) if column.get(qn("w:w")) else 1
        for column in grid_columns
    ]
    original_total = max(sum(original_widths), 1)
    scaled_widths = [
        max(1, int(round(width * target_width / original_total)))
        for width in original_widths
    ]
    scaled_widths[-1] += target_width - sum(scaled_widths)
    for column, width in zip(grid_columns, scaled_widths):
        column.set(qn("w:w"), str(width))

    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(target_width))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "0")
    tbl_ind.set(qn("w:type"), "dxa")

    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")

    for row in table.rows:
        grid_index = 0
        for tc in row._tr.tc_lst:
            span = int(tc.grid_span or 1)
            width = sum(scaled_widths[grid_index : grid_index + span])
            tc_pr = tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
            grid_index += span


def fit_all_nested_tables(document: Document, target_width: int = 7900) -> None:
    def visit(cell) -> None:
        for table in cell.tables:
            fit_table_width(table, target_width)
            for row in table.rows:
                for child_cell in row.cells:
                    visit(child_cell)

    for outer_table in document.tables:
        for row in outer_table.rows:
            for cell in row.cells:
                visit(cell)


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
        "overview": ASSETS / "qevasion_eda_overview.png",
        "lengths": ASSETS / "qevasion_length_boxplots.png",
        "confusion": RESULT_STEP2 / "figures" / "confusion_minilm_chunk_interaction_logreg.png",
        "model_comparison": RESULT_STEP4 / "figures" / "qevasion_model_comparison.png",
        "transfer": RESULT_STEP4 / "figures" / "qnli_transfer_comparison.png",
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

    data_steps = [
        (
            "安装 datasets",
            "本项目在 Python 3.13.15 环境中安装 datasets、pandas、scikit-learn、matplotlib、"
            "seaborn、sentence-transformers 和 torch，并记录版本信息。",
        ),
        (
            "使用 load_dataset",
            "使用 load_dataset('ailsntua/QEvasion') 读取 train 和 test；训练集 3,448 条，"
            "测试集 308 条，并保存下载日期、字段列表和数据源信息。",
        ),
        (
            "保留 question",
            "保留 question、interview_answer、clarity_label、evasion_label、president、title、"
            "date 和 url；分组字段 group 使用采访 URL，以避免同一采访跨集合。",
        ),
        (
            "检查缺失值",
            "核心字段 question、interview_answer、clarity_label 的缺失数均为 0；原始训练集有 46 条"
            "完全重复，统一空白规范化后检测到 60 条输入重复。",
        ),
        (
            "构造统一样本",
            "构造 text_a=question、text_b=interview_answer、label=clarity_label、group=url；"
            "QNLI 使用 question、sentence 和 entailment 标签，并固定 30,000/2,000 条实验样本。",
        ),
    ]
    for prefix, answer in data_steps:
        insert_answer_after(find_paragraph(method.cell(1, 0), prefix), answer)

    eda_first = find_paragraph(method.cell(3, 0), "统计训练集和测试集")
    eda_first_answer = insert_answer_after(
        eda_first,
        "训练集 3,448 条、测试集 308 条；question、interview_answer、clarity_label、evasion_label、"
        "president、title、date、url 为文本，question_order、index、annotator_id 为整数，"
        "inaudible、multiple_questions、affirmative_questions 为布尔值。训练集三个核心字段缺失率均为"
        "0%；测试集 question、interview_answer、clarity_label 缺失率均为 0%，title、date、president、"
        "evasion_label 缺失率均为 100%。",
    )
    insert_picture_caption_after(
        eda_first_answer,
        figures["overview"],
        "EDA 图1  样本数、关键字段缺失比例与训练集 president 分布。图中显示训练集和测试集核心字段"
        "均无缺失，而测试集元数据字段缺失；训练集由 Trump、Obama、Bush 和 Biden 四类采访构成。",
        5.0,
    )

    eda_label = find_paragraph(method.cell(3, 0), "绘制 clarity_label 和 evasion_label")
    eda_label_answer = insert_answer_after(
        eda_label,
        "高层标签中训练集为 Ambivalent 2,040、Clear Reply 1,052、Clear Non-Reply 356；测试集为"
        "206、79、23。细粒度 evasion_label 中 Explicit 1,052 条、Dodging 706 条、Implicit 488 条，"
        "其余策略依次减少；两类分布均明显不均衡。",
    )
    eda_label_caption = insert_picture_caption_after(
        eda_label_answer,
        figures["labels"],
        "EDA 图2  clarity_label 在训练集和测试集中的分布。Ambivalent 在两个数据集中均为最多类别，"
        "Clear Non-Reply 最少，说明多数类策略可能获得较高 Accuracy 但较低 Macro-F1。",
        5.0,
    )
    insert_picture_caption_after(
        eda_label_caption,
        figures["evasion"],
        "EDA 图3  evasion_label 细粒度类别分布。Explicit、Dodging 和 Implicit 占主要部分，"
        "Declining to answer、Claims ignorance 和 Clarification 等少数策略样本较少。",
        4.9,
    )

    eda_length = find_paragraph(method.cell(3, 0), "绘制 question 与 interview_answer")
    eda_length_answer = insert_answer_after(
        eda_length,
        "按 clarity_label 分别统计问题和回答的字符长度，并绘制箱线图。问题中位长度约 74 字符，"
        "回答中位长度约 1,156 字符；Ambivalent 的回答长度上四分位最高，Clear Non-Reply 相对较短。",
    )
    insert_picture_caption_after(
        eda_length_answer,
        figures["lengths"],
        "EDA 图4  question 与 interview_answer 按 clarity_label 分组的长度分布。回答远长于问题，"
        "Ambivalent 的长度分布最分散，说明截断和长文本表示会直接影响类别判断。",
        5.2,
    )

    eda_source = find_paragraph(method.cell(3, 0), "按 president 或 title")
    eda_source_answer = insert_answer_after(
        eda_source,
        "训练集中 Donald J. Trump 1,325 条、Barack Obama 1,010 条、George W. Bush 714 条、"
        "Joseph R. Biden 399 条；共有 175 个不同 title 和 287 个采访 URL，笼统标题"
        "“The President's News Conference”出现 1,626 次。训练集与测试集有 39 个相同 URL，"
        "对应训练集 590 条、测试集 118 条。测试集 title、date、president 全缺失，因此正式验证"
        "以 URL 为分组依据，并额外报告去除同源采访后的结果。",
    )
    insert_picture_caption_after(
        eda_source_answer,
        figures["overview"],
        "EDA 图5  再次展示 president 样本量与核心字段缺失情况，用于判断来源集中和元数据缺失风险。"
        "由于测试集缺少 president/title，泄漏检查使用 URL 而不是总统姓名。",
        4.8,
    )

    eda_metric = find_paragraph(method.cell(3, 0), "用不少于 150 字")
    insert_answer_after(
        eda_metric,
        "本任务不能只用 Accuracy 作为主指标。训练集中 Ambivalent 占 59.16%，Clear Non-Reply 只占"
        "10.32%，测试集同样明显不均衡。若模型大量预测多数类，Accuracy 可能较高，但少数类 Recall 会很低，"
        "模型会掩盖明确回答和明确不答上的失败。Macro-F1 先分别计算三个类别的 Precision 和 Recall，"
        "再对各类 F1 等权平均；它既惩罚漏判少数类，也惩罚把其他类别误判成少数类。由于三个类别的业务代价"
        "接近，不能让样本量最大的类别主导整体评分；Macro-F1 能与混淆矩阵和类别级指标配合，定位模型"
        "究竟在哪个类别失效，因此比 Accuracy 更能反映模型是否真正区分明确回答、含糊回答和明确不答。",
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
    p_table2.paragraph_format.page_break_before = True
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
    baseline_cell = spanning_cell(table1, 6)
    for prefix, answer in (
        (
            "基线A：",
            "实际采用 TF-IDF + Logistic Regression，分别比较 unigram/uni+bigram 与 balanced/none 四种组合。",
        ),
        (
            "将 question 与 answer",
            "输入为 question+[SEP]+answer，min_df=2、max_df=0.98、sublinear_tf=True；逻辑回归 C=2.0、"
            "max_iter=4000、种子42。balanced unigram 的 Accuracy 为52.27%，Macro-F1为40.94%。",
        ),
        ("基线B：", "实际采用 all-MiniLM-L6-v2 预训练句向量并训练逻辑回归分类器。"),
        (
            "Sentence Transformer",
            "拼接基线将回答截成前1400字符和后600字符，编码为384维向量，Accuracy为42.86%、Macro-F1为35.76%；"
            "改进模型编码问题和回答首、中、尾3个1200字符片段，并加入交互及文本统计特征，Macro-F1提升到44.99%。",
        ),
        (
            "BERT / RoBERTa",
            "未进行 BERT/RoBERTa 全参数微调；采用 MiniLM 特征级适配以控制 CPU 成本，并保持全部模型使用同一数据划分。",
        ),
        ("小型指令模型", "未混用外部 LLM 分类结果，所有主表结果均来自本地可复现实验。"),
        ("可从近期发表", "方法参考 QEvasion、GLUE/QNLI、Sentence-BERT 和 MiniLM 工作。"),
        ("所有模型必须使用", "已确认所有模型统一使用官方 test、三分类标签映射和 Macro-F1 主指标。"),
    ):
        insert_answer_after(find_paragraph(baseline_cell, prefix), answer)

    training_cell = spanning_cell(table1, 8)
    for prefix, answer in (
        ("随机种子", "固定 Python、NumPy、scikit-learn 和分类器随机种子42。"),
        (
            "预处理",
            "TF-IDF 输入不固定截断；MiniLM 拼接约2200字符；分块模型最多3片、每片1200字符；统一压缩连续空白并保留标点。",
        ),
        (
            "训练",
            "逻辑回归不涉及学习率；TF-IDF及迁移模型 max_iter=4000，MiniLM分类器 max_iter=5000，均使用 "
            "class_weight=balanced。",
        ),
        (
            "输出",
            "保存 gold、prediction、is_error、三类概率和 confidence，并输出 metrics JSON、classification report "
            "和混淆矩阵。",
        ),
        (
            "公平性",
            "QEvasion使用GroupKFold；QNLI数据效率使用42、52、62三个抽样种子，100%设置重复结果标准差为0。",
        ),
    ):
        insert_answer_after(find_paragraph(training_cell, prefix), answer)

    evaluation_cell = spanning_cell(table1, 10)
    for prefix, answer in (
        ("主指标：Macro-F1", "最终同时报告Accuracy、Macro-Precision、Macro-Recall、Macro-F1和类别级结果。"),
        ("必须提交混淆矩阵", "已比较7组本地模型并提交最佳MiniLM混淆矩阵；图1展示三类错误分布。"),
        (
            "若测试标签不可用",
            "QEvasion官方test标签可用；另构造190条去除同源采访的测试子集，训练内部采用按URL分组的5折验证。",
        ),
    ):
        insert_answer_after(find_paragraph(evaluation_cell, prefix), answer)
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
    process_answers = {
        "数据读取与标签映射": "读取 train_clean.csv 与 test_clean.csv，保留 question、interview_answer、"
        "clarity_label、evasion_label、president、title、date、url，并映射为统一 text_a/text_b/label/group。",
        "数据分布与长度分析": "训练集3,448条、测试集308条；核心字段缺失0；训练集Ambivalent 2,040、"
        "Clear Reply 1,052、Clear Non-Reply 356。结果见图2、图3和图4。",
        "模型训练": "CPU环境完成7组QEvasion模型；训练集3,388条，主实验耗时253.7秒。",
        "结果生成": "生成metrics_summary.json、table3_model_comparison.csv、table4_classification_report.csv、"
        "predictions_best_qevasion.csv及混淆矩阵。",
        "复现验证": "重新执行完整数据流程并比较七项SHA-256，结果全部一致；QNLI迁移耗时264.8秒。",
    }
    for prefix, answer in process_answers.items():
        process_paragraph = insert_answer_after(
            find_paragraph(process_record.cell(1, 0), prefix),
            answer,
        )
        if prefix == "模型训练":
            insert_picture_caption_after(
                process_paragraph,
                figures["model_comparison"],
                "过程结果图  七组QEvasion模型的Accuracy与Macro-F1。多数类和无权重模型的Accuracy较高，"
                "但MiniLM分块交互模型的Macro-F1最高。",
                4.8,
            )
    table3 = process_cell.tables[1]
    fill_table3(table3)
    find_paragraph(process_cell, "表3").paragraph_format.page_break_before = True
    p_table4 = find_paragraph(process_cell, "表4")
    p_table4.paragraph_format.page_break_before = True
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
    analysis_question_cell = analysis_cell.tables[0].cell(1, 0)
    question_1 = insert_answer_after(
        find_paragraph(analysis_question_cell, "哪个类别最难"),
        "Clear Non-Reply 支持数只有23，且与Ambivalent边界重合最多。模型中该类别Recall为52.17%，"
        "Precision仅24.49%；Ambivalent有27条被误判为Clear Non-Reply，Clear Reply也有10条被误判为Clear Non-Reply。",
    )
    insert_picture_caption_after(
        question_1,
        figures["confusion"],
        "分析图1  最佳模型混淆矩阵。对角线为正确预测，Clear Non-Reply一列包含较多来自其他类别的误判。",
        4.4,
    )
    insert_answer_after(
        find_paragraph(analysis_question_cell, "TF-IDF基线"),
        "TF-IDF 主要依赖否定词、转折词、回答长度和问题中的实体词。balanced设置提高了少数类召回，"
        "但容易把长而空泛的回答判为Ambivalent；无权重模型则倾向预测多数类。",
    )
    question_3 = insert_answer_after(
        find_paragraph(analysis_question_cell, "预训练模型相对"),
        "MiniLM分块交互模型主要提升Ambivalent和Clear Non-Reply的召回：Ambivalent Recall为51.46%，"
        "Clear Non-Reply Recall为52.17%，Macro-F1由拼接基线的35.76%提升到44.99%。",
    )
    insert_picture_caption_after(
        question_3,
        figures["model_comparison"],
        "分析图2  QEvasion模型比较。多数类和无权重模型Accuracy较高，但MiniLM分块交互模型取得最高Macro-F1。",
        4.8,
    )
    insert_answer_after(
        find_paragraph(analysis_question_cell, "模型是否在特定"),
        "总统来源和采访主题会改变词汇与表达习惯。去除与训练集同源的118条测试样本后，MiniLM在剩余190条上"
        "Macro-F1为48.33%，高于全体test的44.99%；长回答仍是主要难点，Ambivalent中位回答长度约1,156字符。",
    )
    append_answer(
        analysis_question_cell,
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
    migration_question_cell = migration_cell.tables[2].cell(1, 0)
    insert_answer_after(
        find_paragraph(migration_question_cell, "政治问答中的"),
        "共同点是都要求回答提供问题所需信息；区别是QEvasion还区分Ambivalent与Clear Non-Reply，"
        "QNLI只判断sentence是否entail问题，LCQMC看语义匹配，WildGuardMix看安全拒绝，EZ-STANCE看支持、反对或中立。",
    )
    migration_question_2 = insert_answer_after(
        find_paragraph(migration_question_cell, "原模型直接迁移"),
        "TF-IDF直接迁移Macro-F1为36.72%，目标域100%训练为58.69%；MiniLM直接迁移为66.20%，"
        "目标域10%已达到76.22%。直接迁移保留了部分通用语义，但源领域词汇和长度分布不能替代目标域标注。",
    )
    insert_picture_caption_after(
        migration_question_2,
        figures["transfer"],
        "迁移分析图  QNLI直接迁移、目标域基线与适配训练比较。直接迁移明显低于目标域训练。",
        4.8,
    )
    append_answer(
        migration_question_cell,
        "政治问答中的“回避”和 QNLI 的“不含答案”共同点是都没有提供问题所需信息；区别是 QEvasion 还区分"
        "含糊与明确拒答，而 QNLI 只有是否包含答案。直接迁移 Macro-F1 为 36.72%，目标域重训为 58.69%，"
        "说明字段接口和评价流程可复用，但词表、长度处理和决策边界必须重新适配。",
    )

    conclusion_cell = document.tables[1].rows[0].cells[0]
    conclusion_answers = {
        "问答回避检测与普通情感分类相比": "普通情感分类判断文本自身倾向，问答回避检测判断回答是否覆盖问题所需信息。"
        "同一回答可能先给出明确短句，再转向背景或拒答，标签取决于多个语段共同构成的整体语义，因此边界更复杂。",
        "传统基线与预训练模型": "TF-IDF balanced 的 Macro-F1 为40.94%，速度快、可解释，但依赖否定词、转折词和长度；"
        "MiniLM 拼接基线因截断只有35.76%，改进分块交互模型保留首中尾信息并加入文本特征，Macro-F1提升到44.99%。",
        "最典型的错误类型": "最常见的是把长而空泛或隐式回答判为明确回答，其次是关键短句被后续长回答淹没，"
        "以及拒绝回答后继续解释政策造成标签边界模糊。改进方向包括句对 Transformer 微调、问题要件覆盖度和阈值校准。",
        "迁移到新数据场景时": "统一 text_a/text_b 接口、标签适配器、随机种子和评价流程能够直接复用；"
        "需要修改的是领域词表、文本长度处理、分类器和决策边界。TF-IDF 直接迁移只有36.72%，MiniLM直接迁移达到66.20%。",
        "实验过程中遇到的工程或分析困难": "主要困难是超长回答、同源采访泄漏和中文路径输出乱码。处理方法是采用分块编码、"
        "按采访URL分组验证与同源测试清理，并显式使用UTF-8；第一步七项输出经SHA-256重跑校验完全一致。",
    }
    for prefix, answer in conclusion_answers.items():
        insert_answer_after(find_paragraph(conclusion_cell, prefix), answer, size=9.0)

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
    for parent_cell in (task_cell, process_cell, analysis_cell, migration_cell):
        for paragraph in parent_cell.paragraphs:
            text = paragraph.text.strip()
            if text.startswith(("表1", "表2", "表3", "表4", "表5", "表7")):
                paragraph.paragraph_format.keep_with_next = True
    fit_all_nested_tables(document, target_width=7900)
    document.save(REPORT)
    return REPORT


def main() -> None:
    configure_logging(PROJECT_ROOT / "logs" / "build_template_report.log")
    result = build_template_report()
    print(result)


if __name__ == "__main__":
    main()
