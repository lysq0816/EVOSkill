#!/usr/bin/env python3
"""Build the formal EVOSkill synthetic-training report from locked artifacts."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Twips


NAVY = "17365D"
BLUE = "2F5597"
ACCENT = "0F6B78"
PALE_BLUE = "EAF2F8"
PALE_TEAL = "E8F3F3"
PALE_YELLOW = "FFF4CE"
PALE_RED = "FCE8E6"
LIGHT_GRAY = "F2F4F7"
MID_GRAY = "667085"
TEXT = "1F2937"
WHITE = "FFFFFF"
PAGE_WIDTH_DXA = 9360


def parse_args() -> argparse.Namespace:
    project_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--experiment-dir", type=Path, default=project_dir)
    parser.add_argument(
        "--output",
        type=Path,
        default=project_dir.parent.parent / "docs" / "EVOSkill_关键词预警分类模型_端到端模拟训练报告.docx",
    )
    return parser.parse_args()


def load_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def load_jsonl(path: Path) -> list[dict[str, Any]]:
    return [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line]


def set_cell_shading(cell: Any, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:fill"), fill)


def set_cell_width(cell: Any, width_dxa: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")


def set_table_width(table: Any, width_dxa: int = PAGE_WIDTH_DXA) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")


def apply_table_geometry(table: Any, widths: list[int], indent_dxa: int) -> None:
    """Synchronize table, grid, column and cell widths for stable rendering."""
    if not widths or any(width <= 0 for width in widths):
        raise ValueError(f"Invalid table widths: {widths}")
    if sum(widths) != PAGE_WIDTH_DXA:
        raise ValueError(f"Table widths must sum to {PAGE_WIDTH_DXA}: {widths}")

    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    set_table_width(table)

    tbl_pr = table._tbl.tblPr
    table_indent = tbl_pr.find(qn("w:tblInd"))
    if table_indent is None:
        table_indent = OxmlElement("w:tblInd")
        tbl_pr.append(table_indent)
    table_indent.set(qn("w:type"), "dxa")
    table_indent.set(qn("w:w"), str(indent_dxa))

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        grid.append(grid_col)

    for column_index, width in enumerate(widths):
        table.columns[column_index].width = Twips(width)
    for row in table.rows:
        if len(row.cells) != len(widths):
            raise ValueError("Table row width does not match its column grid")
        for cell, width in zip(row.cells, widths):
            cell.width = Twips(width)
            set_cell_width(cell, width)


def set_cell_margins(cell: Any, top: int = 90, start: int = 100, bottom: int = 90, end: int = 100) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def add_page_number(paragraph: Any) -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instruction, separate, end])


def apply_font(run: Any, name: str = "Calibri", size: float = 10.5, bold: bool = False, color: str = TEXT) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")


def set_repeat_table_header(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_table(
    doc: Document,
    headers: list[str],
    rows: Iterable[Iterable[Any]],
    widths: list[int] | None = None,
    header_fill: str = NAVY,
    font_size: float = 9.0,
) -> Any:
    rows = [list(row) for row in rows]
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_width(table)
    if widths is None:
        base = PAGE_WIDTH_DXA // len(headers)
        widths = [base] * len(headers)
        widths[-1] += PAGE_WIDTH_DXA - sum(widths)
    header = table.rows[0]
    set_repeat_table_header(header)
    for index, (cell, text, width) in enumerate(zip(header.cells, headers, widths)):
        set_cell_width(cell, width)
        set_cell_shading(cell, header_fill)
        set_cell_margins(cell)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell.text = str(text)
        paragraph = cell.paragraphs[0]
        paragraph.paragraph_format.space_after = Pt(0)
        for run in paragraph.runs:
            apply_font(run, size=font_size, bold=True, color=WHITE)
    for row_index, values in enumerate(rows):
        cells = table.add_row().cells
        for cell, value, width in zip(cells, values, widths):
            set_cell_width(cell, width)
            set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if row_index % 2:
                set_cell_shading(cell, "F8FAFC")
            cell.text = str(value)
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.05
            for run in paragraph.runs:
                apply_font(run, size=font_size)
    apply_table_geometry(table, widths, indent_dxa=100)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return table


def add_body(doc: Document, text: str, bold_prefix: str | None = None) -> Any:
    paragraph = doc.add_paragraph()
    paragraph.style = doc.styles["Normal"]
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1.15
    if bold_prefix and text.startswith(bold_prefix):
        first = paragraph.add_run(bold_prefix)
        apply_font(first, bold=True)
        rest = paragraph.add_run(text[len(bold_prefix) :])
        apply_font(rest)
    else:
        run = paragraph.add_run(text)
        apply_font(run)
    return paragraph


def add_bullet(doc: Document, text: str, level: int = 0) -> Any:
    style = "List Bullet" if level == 0 else "List Bullet 2"
    paragraph = doc.add_paragraph(style=style)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.line_spacing = 1.08
    apply_font(paragraph.add_run(text), size=10.2)
    return paragraph


def add_number(doc: Document, text: str) -> Any:
    paragraph = doc.add_paragraph(style="List Number")
    paragraph.paragraph_format.space_after = Pt(4)
    apply_font(paragraph.add_run(text), size=10.2)
    return paragraph


def add_heading(doc: Document, text: str, level: int = 1) -> Any:
    paragraph = doc.add_heading(text, level=level)
    paragraph.paragraph_format.keep_with_next = True
    paragraph.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    paragraph.paragraph_format.space_after = Pt(6 if level == 1 else 4)
    for run in paragraph.runs:
        apply_font(run, size=16 if level == 1 else 12.5, bold=True, color=BLUE if level == 1 else NAVY)
    return paragraph


def add_callout(doc: Document, title: str, body: str, fill: str = PALE_YELLOW) -> Any:
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_width(table)
    set_repeat_table_header(table.rows[0])
    cell = table.cell(0, 0)
    set_cell_width(cell, PAGE_WIDTH_DXA)
    set_cell_margins(cell, top=130, start=170, bottom=130, end=170)
    set_cell_shading(cell, fill)
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_after = Pt(2)
    apply_font(paragraph.add_run(title), size=10.5, bold=True, color=NAVY)
    paragraph = cell.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.08
    apply_font(paragraph.add_run(body), size=9.8)
    apply_table_geometry(table, [PAGE_WIDTH_DXA], indent_dxa=170)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return table


def add_metric_strip(doc: Document, metrics: list[tuple[str, str, str]]) -> None:
    table = doc.add_table(rows=1, cols=len(metrics))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_width(table)
    width = PAGE_WIDTH_DXA // len(metrics)
    widths = [width] * len(metrics)
    widths[-1] += PAGE_WIDTH_DXA - sum(widths)
    set_repeat_table_header(table.rows[0])
    for index, (label, value, note) in enumerate(metrics):
        cell = table.cell(0, index)
        set_cell_width(cell, widths[index])
        set_cell_margins(cell, top=140, start=90, bottom=140, end=90)
        set_cell_shading(cell, PALE_BLUE if index % 2 == 0 else PALE_TEAL)
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        apply_font(p.add_run(label), size=8.4, bold=True, color=MID_GRAY)
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(1)
        apply_font(p.add_run(value), size=17, bold=True, color=BLUE)
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        apply_font(p.add_run(note), size=7.8, color=MID_GRAY)
    apply_table_geometry(table, widths, indent_dxa=90)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)


def add_figure(doc: Document, path: Path, caption: str, alt_text: str, width: float = 6.2) -> None:
    if not path.exists():
        raise FileNotFoundError(path)
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.keep_together = True
    run = paragraph.add_run()
    shape = run.add_picture(str(path), width=Inches(width))
    doc_pr = shape._inline.docPr
    doc_pr.set("descr", alt_text)
    caption_p = doc.add_paragraph()
    caption_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption_p.paragraph_format.space_after = Pt(7)
    apply_font(caption_p.add_run(caption), size=8.5, color=MID_GRAY)


def page_break(doc: Document) -> None:
    doc.add_page_break()


def percent(value: float) -> str:
    return f"{value:.2%}"


def configure_document(doc: Document, experiment_id: str) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.82)
    section.bottom_margin = Inches(0.72)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.32)
    section.footer_distance = Inches(0.35)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(TEXT)
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    for style_name in ("List Bullet", "List Bullet 2", "List Number"):
        style = styles[style_name]
        style.font.name = "Calibri"
        style.font.size = Pt(10.2)
        style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    header = section.header
    header_table = header.add_table(rows=1, cols=2, width=Inches(6.5))
    header_table.autofit = False
    set_table_width(header_table)
    set_repeat_table_header(header_table.rows[0])
    left, right = header_table.rows[0].cells
    set_cell_width(left, 6100)
    set_cell_width(right, 3260)
    for cell in (left, right):
        set_cell_margins(cell, top=0, start=0, bottom=40, end=0)
    left.text = "EVOSkill / MODEL GOVERNANCE"
    right.text = f"{experiment_id} · 合成模拟"
    right.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for cell in (left, right):
        for run in cell.paragraphs[0].runs:
            apply_font(run, size=7.8, bold=True, color=BLUE)
    apply_table_geometry(header_table, [6100, 3260], indent_dxa=0)

    footer = section.footer
    footer_p = footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    apply_font(footer_p.add_run("内部工程评估 · 非生产证明  |  "), size=7.5, color=MID_GRAY)
    add_page_number(footer_p)

    core_props = doc.core_properties
    core_props.title = "EVOSkill 关键词预警分类模型：端到端模拟训练报告"
    core_props.subject = "合成数据、模型训练、压力测试与治理建议"
    core_props.author = "EVOSkill 项目组"
    core_props.keywords = "EVOSkill, 多标签分类, 合成数据, 模型训练, 压力测试"
    core_props.comments = "全部实验数据为合成数据，不含真实客户会话。"


def build_report(project_dir: Path, output_path: Path) -> None:
    output_dir = project_dir / "output"
    artifact_dir = output_dir / "artifacts"
    figure_dir = output_dir / "figures"
    config = load_json(project_dir / "config.json")
    metrics = load_json(artifact_dir / "metrics.json")
    collection = load_json(artifact_dir / "collection_manifest.json")
    weights = load_json(artifact_dir / "model_weights.json")
    errors = load_json(artifact_dir / "error_analysis.json")
    logs = load_jsonl(artifact_dir / "training_log.jsonl")

    test = metrics["test_evaluation"]["metrics"]
    test_core = metrics["test_evaluation"]["core_model_metrics"]
    stress = metrics["stress_evaluation"]["metrics"]
    stress_core = metrics["stress_evaluation"]["core_model_metrics"]
    selection = metrics["selection"]
    candidates = metrics["candidate_validation"]
    feature_count = metrics["dataset"]["feature_count"]
    core_confidence_floor = float(config["operational_policy"]["core_confidence_floor"])
    negation_veto_version = str(config["operational_policy"]["negation_veto_version"])
    report_version = config["experiment_id"].rsplit("-", 1)[-1]

    doc = Document()
    configure_document(doc, config["experiment_id"])

    # Cover
    doc.add_paragraph().paragraph_format.space_after = Pt(38)
    kicker = doc.add_paragraph()
    kicker.alignment = WD_ALIGN_PARAGRAPH.LEFT
    apply_font(kicker.add_run("END-TO-END SIMULATION REPORT"), size=9, bold=True, color=ACCENT)
    title = doc.add_paragraph()
    title.paragraph_format.space_after = Pt(10)
    apply_font(title.add_run("EVOSkill 关键词预警分类模型"), size=26, bold=True, color=NAVY)
    subtitle = doc.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(22)
    apply_font(subtitle.add_run("从数据收集、筛选与脱敏，到模型训练、权重导出、压力测试和上线门禁"), size=13.2, color=BLUE)
    add_callout(
        doc,
        "重要披露｜合成数据模拟",
        f"本报告的 {metrics['dataset']['selected_count']:,} 条最终记录均由脚本合成，不含真实客户会话。所有指标由代码实际训练和计算，但不能外推为线上准确率、业务收益或上线审批依据。",
        PALE_YELLOW,
    )
    add_metric_strip(
        doc,
        [
            ("最终样本", f"{metrics['dataset']['selected_count']:,}", "筛选、脱敏、去重后"),
            ("统计核心", "LR-B", f"{feature_count:,} 维字符/业务特征"),
            ("主测试预警 F1", percent(test["warning"]["f1"]), "已覆盖表达分布"),
            ("压力集核心 F1", percent(stress_core["warning"]["f1"]), "纯模型分布漂移"),
        ],
    )
    doc.add_paragraph().paragraph_format.space_after = Pt(20)
    add_table(
        doc,
        ["文档项", "内容"],
        [
            ("实验 ID", config["experiment_id"]),
            ("实验日期 / 时区", f"{config['experiment_date']} / {config['timezone']}"),
            ("统计核心", selection["selected_core_model"]),
            ("运行模型", selection["operational_model"]),
            ("结论", "工程链路可复现；真实数据试点前维持 NO-GO"),
        ],
        [2600, 6760],
        header_fill=ACCENT,
        font_size=9.2,
    )
    add_body(doc, f"报告版本：{report_version}｜面向技术评审、业务治理和试点决策；代码与全部产物随仓库提交。")

    # Executive summary
    page_break(doc)
    add_heading(doc, "1. 执行摘要")
    add_callout(
        doc,
        "结论先行",
        f"完整工程链路已经跑通，且模型、阈值、置信门、否定拦截、词典兜底、数据和逐轮日志均可复核。主测试预警 F1 为 {percent(test['warning']['f1'])}；纯统计核心在全新表达模板上的预警 F1 仅 {percent(stress_core['warning']['f1'])}，加入可审计运行策略后的诊断结果为 {percent(stress['warning']['f1'])}。后一个数字属于修正后诊断，不是独立盲测，因此仍不得作为上线依据。",
        PALE_BLUE,
    )
    add_heading(doc, "1.1 本次完成的范围", 2)
    for text in (
        "构造模拟采集池，覆盖 App 在线会话、呼叫转写、投诉工单和离线案例四类来源，以及机票、酒店、火车票三条业务线。",
        "执行人工复核资格、字段质量、标签合法性、伪 PII 脱敏、精确去重和固定切分；仅 text 字段进入模型。",
        "比较关键词基线、多项式朴素贝叶斯和三组一对多逻辑回归；实际使用 Adam 训练并保留每轮损失。",
        f"导出 TF-IDF、{feature_count:,}×{metrics['dataset']['label_count']} 权重矩阵、偏置、类别权重、标签阈值、Top 特征、错误样本和独立指标复核脚本。",
        f"加入全新语义模板压力集，保留纯模型失效证据，并以 {core_confidence_floor:.2f} 置信门、{negation_veto_version} 否定拦截和可审计业务词典兜底形成混合运行方案。",
    ):
        add_bullet(doc, text)
    add_heading(doc, "1.2 决策建议", 2)
    add_table(
        doc,
        ["决策", "当前状态", "下一门槛"],
        [
            ("工程完整性", "PASS", "复现脚本、权重、日志和校验器齐全"),
            ("合成数据验收", "PASS", "主测试指标与确定性预警规则通过"),
            ("真实数据有效性", "NOT TESTED", "完成隐私审批和双人标注冻结集"),
            ("生产上线", "NO-GO", "真实冻结集、影子流量、告警容量和回滚演练均通过"),
        ],
        [1800, 1700, 5860],
    )
    add_heading(doc, "1.3 与仓库现有 R4 指标的关系", 2)
    add_body(
        doc,
        "仓库 README 当前记录的 R4 离线回归为 500 条样本、Precision 87.35%、Recall 98.66%、Accuracy 93.00%。它评估的是既有 Prompt/规则链路；本报告评估的是新建的 10 标签合成训练项目。数据、标签范围、模型和切分均不同，严禁横向排名或把二者拼成统一趋势。",
    )

    # Business design
    add_heading(doc, "2. 业务问题、标签契约与成功标准")
    add_heading(doc, "2.1 业务目标", 2)
    add_body(
        doc,
        "目标是从客户—客服会话文本中识别标准化多标签，为 EVOSkill 的坏例定位、回归治理和候选方案评审提供一个可训练、可解释、可回放的统计模型挑战者。模型不直接决定发布，也不直接输出“是否预警”。",
    )
    add_heading(doc, "2.2 不可变预警规则", 2)
    add_callout(
        doc,
        "确定性派生",
        "标签集合为空 → 不预警；标签集合仅含“【3-4分】轻度负面，失望不满” → 不预警；命中任一其他有效标签 → 预警。该规则在训练、验证、推理和报告中保持一致。",
        PALE_TEAL,
    )
    add_heading(doc, "2.3 本实验标签范围", 2)
    label_rows = []
    for label in config["labels"]:
        role = "非预警副标签" if label in config["non_warning_labels"] else "预警主标签"
        label_rows.append((label, role, collection["label_counts_by_split"]["train"][label]))
    add_table(doc, ["标签", "业务角色", "训练集支持数"], label_rows, [6100, 1800, 1460])
    add_body(
        doc,
        "范围声明：本次仅覆盖 9 个代表性预警主标签和 1 个轻度负面副标签，用于验证完整训练工程；不声称替代仓库完整的 36 标签 Prompt 体系。",
    )
    add_heading(doc, "2.4 验收指标", 2)
    for text in (
        "主指标：预警 Precision、Recall、F1；Recall 是风险底线，Precision 约束人工复核负担。",
        "标签指标：Micro-F1、Macro-F1、Hamming Loss、Exact Match；Macro-F1 防止高频轻度负面掩盖小类。",
        "工程指标：无跨切分会话、无跨切分精确重复记录、输入字段白名单、测试与压力指标可独立重算。",
    ):
        add_bullet(doc, text)

    # Data
    add_heading(doc, "3. 数据收集模拟、筛选与隐私控制")
    add_heading(doc, "3.1 模拟收集框架", 2)
    add_table(
        doc,
        ["维度", "覆盖", "设计目的"],
        [
            ("来源渠道", "App 会话 / 呼叫转写 / 投诉工单 / 离线案例", "模拟多渠道格式与上下文差异"),
            ("业务线", "机票 / 酒店 / 火车票", "覆盖行程、入住、退改等常见语境"),
            ("场景", "正例 / 难负例 / 轻度负面 / 中性", "让模型学习“出现词”与“成立标签”的区别"),
            ("标注状态", "reviewed / unreviewed / conflict", "复现人工复核与冲突剔除门禁"),
            ("隐私", "伪手机号、邮箱、证件、订单号", "验证脱敏而不接触任何真实个人信息"),
        ],
        [1500, 3500, 4360],
    )
    add_heading(doc, "3.2 数据漏斗", 2)
    funnel = collection["funnel"]
    add_table(
        doc,
        ["步骤", "剩余记录", "剔除 / 变化"],
        [
            ("候选池", f"{funnel['raw_candidates']:,}", "—"),
            ("人工复核资格", f"{funnel['reviewed_eligible']:,}", f"剔除 {collection['rejection_counts']['non_reviewed_or_conflict']} 条未复核/冲突"),
            ("质量与 schema", f"{funnel['quality_and_schema_pass']:,}", f"剔除 {collection['rejection_counts']['quality']} 条空白或过短记录"),
            ("精确去重后", f"{funnel['deduplicated_final']:,}", f"剔除 {collection['rejection_counts']['exact_duplicate']} 条重复"),
        ],
        [2400, 1900, 5060],
    )
    add_figure(
        doc,
        figure_dir / "data_funnel.png",
        "图 1｜合成候选数据的筛选漏斗",
        "从 2964 条合成候选记录，经复核、质量校验和去重，得到 2613 条最终样本的漏斗图。",
    )
    add_callout(
        doc,
        "隐私控制",
        f"共 {collection['pii_masked_records']} 条记录触发伪 PII 掩码。原始值本身也是脚本生成；仓库仅保留合成原始候选和脱敏后训练数据，不含真实用户数据。",
        PALE_TEAL,
    )

    # Split
    add_heading(doc, "4. 数据切分、覆盖与泄漏控制")
    add_heading(doc, "4.1 双层评估设计", 2)
    split_counts = collection["split_counts"]
    add_table(
        doc,
        ["切分", "记录数", "用途", "是否参与选择"],
        [
            ("Train", f"{split_counts['train']:,}", "拟合词表、IDF 和模型权重", "是"),
            ("Validation", f"{split_counts['validation']:,}", "早停、阈值、候选模型选择", "是"),
            ("Primary Test", f"{split_counts['test']:,}", "已覆盖语义模板的后续时间窗", "否"),
            ("Stress", f"{split_counts['stress']:,}", "完整留出的第 6 组表达模板", "否；用于压力诊断"),
        ],
        [1700, 1300, 4100, 2260],
    )
    checks = collection["isolation_and_coverage_checks"]
    add_heading(doc, "4.2 隔离检查", 2)
    add_table(
        doc,
        ["检查项", "结果", "解释"],
        [
            ("精确重复记录跨切分", checks["exact_records_crossing_splits"], "应为 0；防止完全相同文本泄漏"),
            ("会话 ID 跨切分", checks["sessions_crossing_splits"], "应为 0；防止同一会话拆到不同切分"),
            ("压力模板进入主切分", checks["stress_template_groups_crossing_primary_splits"], "应为 0；保留新表达压力"),
            ("主模板跨时间窗", checks["semantic_template_groups_crossing_primary_splits"], "设计为 >0；模拟同意图后续时间段"),
        ],
        [2900, 1200, 5260],
    )
    add_figure(
        doc,
        figure_dir / "class_distribution.png",
        "图 2｜四个切分的标签支持数",
        "训练、验证、主测试和压力集在十个标签上的样本分布柱状图。",
    )
    add_callout(
        doc,
        "口径注意",
        "主测试衡量“同类表达、后续时间窗”的插值能力；压力集衡量“整句表达模板从未出现”的外推能力。两者回答不同问题，不能只报主测试。",
        PALE_YELLOW,
    )

    # Candidate selection
    add_heading(doc, "5. 模型候选、特征与选择逻辑")
    add_heading(doc, "5.1 候选模型", 2)
    candidate_rows = []
    display_names = {
        "keyword_rule_baseline": "关键词规则基线",
        "multinomial_naive_bayes": "多项式朴素贝叶斯",
        "logistic_regression/lr_a": "逻辑回归 LR-A",
        "logistic_regression/lr_b": "逻辑回归 LR-B",
        "logistic_regression/lr_c": "逻辑回归 LR-C",
    }
    for name, result in candidates.items():
        value = result["validation_metrics"]
        candidate_rows.append(
            (
                display_names.get(name, name),
                percent(value["warning"]["precision"]),
                percent(value["warning"]["recall"]),
                percent(value["warning"]["f1"]),
                percent(value["macro"]["f1"]),
                f"{result['selection_score']:.4f}",
            )
        )
    add_table(
        doc,
        ["候选", "预警 P", "预警 R", "预警 F1", "Macro-F1", "综合分"],
        candidate_rows,
        [2700, 1250, 1250, 1350, 1450, 1360],
        font_size=8.7,
    )
    add_figure(
        doc,
        figure_dir / "candidate_comparison.png",
        "图 3｜验证集候选模型比较",
        "关键词基线、朴素贝叶斯与三组逻辑回归候选的验证指标对比。",
    )
    add_heading(doc, "5.2 选择理由", 2)
    add_body(
        doc,
        f"验证综合分最高的是多项式朴素贝叶斯（{selection['best_candidate_score']:.4f}）；LR-B 为 {selection['selection_score']:.4f}，差值处于 {selection['near_tie_margin']:.3f} 的预注册近似并列带内。项目选择 LR-B 作为统计核心，理由是它支持逐轮增量训练、类别权重、连续概率校准和清晰的权重方向分析。该选择不使用主测试或压力集。",
    )
    add_heading(doc, "5.3 输入特征", 2)
    for text in (
        "中文字符 2–4 gram TF-IDF；词表和 IDF 仅在 Train 上拟合。",
        f"sublinear TF，L2 行归一化，最低文档频次 2，上限 10,000；最终保留 {feature_count:,} 个特征。",
        "附加业务指示特征仅来自公开标签词典，不含 review_labels、warning、标注理由、场景类别或模板组。",
        f"运行层先用 {core_confidence_floor:.2f} 全局置信门抑制刚越过单标签阈值的边界命中，再按标签拦截被明确否定/假设的核心命中，最后由高置信词典追加成立标签；三步均有版本和触发来源。",
    ):
        add_bullet(doc, text)

    # Training
    add_heading(doc, "6. 权重参数与实际训练过程")
    add_heading(doc, "6.1 优化设置", 2)
    selected_candidate = candidates[selection["selected_core_model"]]
    hp = selected_candidate["hyperparameters"]
    add_table(
        doc,
        ["参数", "取值", "作用"],
        [
            ("优化器", hp["optimizer"], "对每个标签的一对多逻辑回归权重做 Adam 更新"),
            ("学习率", hp["learning_rate"], "LR-B 候选的步长"),
            ("L2", hp["l2"], "抑制大权重并改善稳定性"),
            ("Batch size", hp["batch_size"], "每次梯度更新的样本数"),
            ("最大 Epoch", hp["max_epochs"], "训练上限"),
            ("早停耐心", hp["early_stopping_patience"], "验证损失无改善的容忍轮数"),
            ("最佳 Epoch", selected_candidate["best_epoch"], "按验证损失恢复最佳权重"),
            ("正类权重上限", hp["positive_weight_cap"], "缓解稀有标签负样本占优"),
        ],
        [2400, 1700, 5260],
    )
    add_heading(doc, "6.2 损失函数和训练轨迹", 2)
    add_body(
        doc,
        f"对 {metrics['dataset']['label_count']} 个标签分别计算带正类权重的 Binary Cross-Entropy，并加入 L2 正则；共享字符/业务特征矩阵，输出 {feature_count:,}×{metrics['dataset']['label_count']} 的完整权重。每轮记录 train_loss、validation_loss、Macro-F1 和预警 F1，早停后恢复最低验证损失对应参数。",
    )
    add_figure(
        doc,
        figure_dir / "training_curve.png",
        "图 4｜LR-B 逐轮训练与早停曲线",
        "逻辑回归 LR-B 的训练损失、验证损失与指标随 epoch 的变化，标注最佳早停轮次。",
    )
    add_heading(doc, "6.3 类别权重、偏置与阈值", 2)
    weight_rows = []
    for label in config["labels"]:
        item = weights["labels"][label]
        weight_rows.append(
            (
                label,
                f"{item['positive_class_weight']:.2f}",
                f"{item['bias']:.3f}",
                f"{item['decision_threshold']:.2f}",
                f"{item['l2_norm']:.2f}",
            )
        )
    add_table(
        doc,
        ["标签", "正类权重", "偏置", "阈值", "权重 L2"],
        weight_rows,
        [5000, 1250, 1000, 1000, 1110],
        font_size=8.3,
    )
    add_body(doc, "完整浮点权重在 model_bundle.npz；model_weights.json 同时给出每个标签的 Top 正/负特征和权重范数。")

    # Primary results
    add_heading(doc, "7. 主测试结果：已覆盖表达分布")
    add_metric_strip(
        doc,
        [
            ("预警 Precision", percent(test["warning"]["precision"]), f"FP={test['warning']['fp']}"),
            ("预警 Recall", percent(test["warning"]["recall"]), f"FN={test['warning']['fn']}"),
            ("预警 F1", percent(test["warning"]["f1"]), f"N={test['sample_count']}"),
            ("Macro-F1", percent(test["macro"]["f1"]), "10 标签等权"),
        ],
    )
    add_heading(doc, "7.1 核心与运行层", 2)
    add_table(
        doc,
        ["方案", "预警 P", "预警 R", "预警 F1", "Macro-F1", "完全匹配"],
        [
            ("LR-B 统计核心", percent(test_core["warning"]["precision"]), percent(test_core["warning"]["recall"]), percent(test_core["warning"]["f1"]), percent(test_core["macro"]["f1"]), percent(test_core["exact_match_accuracy"])),
            ("混合运行模型", percent(test["warning"]["precision"]), percent(test["warning"]["recall"]), percent(test["warning"]["f1"]), percent(test["macro"]["f1"]), percent(test["exact_match_accuracy"])),
        ],
        [2200, 1250, 1250, 1350, 1450, 1860],
        font_size=8.8,
    )
    add_figure(
        doc,
        figure_dir / "warning_confusion_matrix.png",
        "图 5｜主测试集预警混淆矩阵（混合运行模型）",
        f"主测试 {test['sample_count']} 条记录的预警混淆矩阵：TP {test['warning']['tp']}、FP {test['warning']['fp']}、FN {test['warning']['fn']}、TN {test['warning']['tn']}。",
        width=4.7,
    )
    add_heading(doc, "7.2 分标签结果", 2)
    per_label_rows = []
    for label, value in test["per_label"].items():
        per_label_rows.append(
            (label, value["support"], percent(value["precision"]), percent(value["recall"]), percent(value["f1"]))
        )
    add_table(
        doc,
        ["标签", "Support", "P", "R", "F1"],
        per_label_rows,
        [5200, 1000, 1050, 1050, 1060],
        font_size=8.4,
    )
    add_callout(
        doc,
        "为什么分数接近满分",
        "主测试与训练集共享前 5 组语义模板，仅时间窗和槽位组合不同。它证明工程实现能学习已覆盖表达，不证明面对真实新话术仍有同等表现。压力测试才用于暴露这一风险。",
        PALE_YELLOW,
    )

    # Stress
    add_heading(doc, "8. 压力测试与一次架构修正")
    add_heading(doc, "8.1 纯统计核心的失败", 2)
    add_body(
        doc,
        f"压力集把每类第 6 个整句模板完全排除在训练、验证和主测试之外。LR-B 核心仅识别 {stress_core['warning']['tp']} 个预警，漏掉 {stress_core['warning']['fn']} 个；预警 Recall 为 {percent(stress_core['warning']['recall'])}、F1 为 {percent(stress_core['warning']['f1'])}。这说明字符 n-gram 模型高度依赖已见句式，主测试的满分不具备外推性。",
    )
    add_heading(doc, "8.2 混合兜底的修正", 2)
    add_body(
        doc,
        f"修正方案保留 LR-B 的连续概率与分标签阈值，对核心命中再施加 {core_confidence_floor:.2f} 全局置信门，并用 {negation_veto_version} 按标签否定拦截移除不成立的核心命中；高置信词典只在无明确否定/假设语句时追加成立标签。最终预警仍由统一标签规则派生。该方案更符合 EVOSkill 的治理定位：统计模型负责归纳，显式策略负责关键已知风险和可回归性。",
    )
    add_table(
        doc,
        ["压力方案", "TP", "FP", "FN", "Precision", "Recall", "F1", "Macro-F1"],
        [
            ("LR-B 核心", stress_core["warning"]["tp"], stress_core["warning"]["fp"], stress_core["warning"]["fn"], percent(stress_core["warning"]["precision"]), percent(stress_core["warning"]["recall"]), percent(stress_core["warning"]["f1"]), percent(stress_core["macro"]["f1"])),
            ("混合运行模型", stress["warning"]["tp"], stress["warning"]["fp"], stress["warning"]["fn"], percent(stress["warning"]["precision"]), percent(stress["warning"]["recall"]), percent(stress["warning"]["f1"]), percent(stress["macro"]["f1"])),
        ],
        [1800, 700, 700, 700, 1250, 1150, 1150, 1910],
        font_size=8.2,
    )
    add_figure(
        doc,
        figure_dir / "stress_warning_confusion_matrix.png",
        "图 6｜留出模板压力集预警混淆矩阵（修正后）",
        f"压力集 {metrics['dataset']['splits']['stress']} 条记录的混合运行模型预警混淆矩阵：TP {stress['warning']['tp']}、FP {stress['warning']['fp']}、FN {stress['warning']['fn']}、TN {stress['warning']['tn']}。",
        width=4.7,
    )
    add_callout(
        doc,
        f"不能把 {percent(stress['warning']['f1'])} 当成盲测",
        f"压力集首先暴露了核心模型失败，随后又用于检查兜底修正，因此修正后的 {percent(stress['warning']['f1'])} 是 post-mitigation diagnostic。它验证修正方向，但估计偏乐观；真实上线门槛必须来自另建、冻结且未参与任何设计的人工标注集。",
        PALE_RED,
    )

    # Error analysis
    add_heading(doc, "9. 错误分析与风险登记")
    primary_counts = errors["primary_test"]["category_counts"]
    stress_counts = errors["held_out_template_stress"]["category_counts"]
    stress_core_errors = errors["held_out_template_stress_core"]
    add_heading(doc, "9.1 错误概览", 2)
    add_table(
        doc,
        ["评估集", "错误类型", "数量", "业务影响"],
        [
            ("Primary Test", "标签多报但预警不变", primary_counts.get("label_extra_without_warning_change", 0), "影响标签解释，不改变预警动作"),
            ("Stress / 修正后", "预警误报", stress_counts.get("warning_false_positive", 0), "增加人工复核负担"),
            ("Stress / 修正前", "预警漏报", stress_core["warning"]["fn"], "分布漂移下的核心风险"),
        ],
        [1900, 2700, 1000, 3760],
    )
    add_figure(
        doc,
        figure_dir / "stress_core_error_breakdown.png",
        "图 7｜压力集纯核心错误分型",
        "保留修正前 LR-B 核心在完全留出表达模板上的错误证据。",
    )
    add_heading(doc, "9.2 代表性修正前 badcase", 2)
    stress_examples = stress_core_errors["sample_errors"][:4]
    example_rows = []
    for item in stress_examples:
        example_rows.append(
            (
                item["sample_id"],
                item["text"].replace("\n", " / ")[:120],
                "、".join(item["predicted_labels"]) or "无",
                item["category"],
            )
        )
    add_table(
        doc,
        ["样本", "合成文本（截断）", "预测标签", "分型"],
        example_rows,
        [1100, 4550, 2050, 1660],
        font_size=7.9,
    )
    add_heading(doc, "9.3 根因和处置", 2)
    for text in (
        f"纯核心在压力集漏报 {stress_core['warning']['fn']} 条，说明字符片段对全新整句表达的迁移能力有限；这是主测试高分不能外推的首要风险证据。",
        f"{core_confidence_floor:.2f} 置信门和 {negation_veto_version} 否定拦截可抑制边界/否定语境误报，但也可能压低复杂复合语句的风险召回；必须用独立真实冻结集重新校准。",
        "词典兜底对已知表达有效，但无法覆盖隐喻、错别字、跨轮指代和未登记新风险；所有词典变更必须走版本化回归。",
        "在真实数据通过前，模型只能作为离线 challenger 或影子观测，不应直接触发生产动作。",
    ):
        add_bullet(doc, text)

    # Deployment/governance
    add_heading(doc, "10. 接入 EVOSkill 的建议架构")
    add_heading(doc, "10.1 推荐数据流", 2)
    flow_rows = [
        ("1", "采样层", "按渠道/业务线抽样；隐私审批、脱敏和保留期限"),
        ("2", "标注层", "双人独立标注；争议仲裁；理由不进入模型输入"),
        ("3", "训练层", "固定数据版本；Train 拟合；Validation 早停/阈值"),
        ("4", "评估层", "冻结测试、保护集、分布压力集；输出 badcase 簇"),
        ("5", "运行层", f"LR 概率 + {core_confidence_floor:.2f} 置信门 + 否定拦截 + 版本化词典兜底；标签派生预警"),
        ("6", "EVOSkill 治理", "候选 Prompt/模型只做 challenger；离线回归、人工复核、发布门禁"),
        ("7", "监控与回滚", "漂移、误报容量、漏报抽检、版本关联和一键回滚"),
    ]
    add_table(doc, ["步骤", "组件", "职责"], flow_rows, [850, 1900, 6610], header_fill=ACCENT)
    add_heading(doc, "10.2 推理输出契约", 2)
    add_table(
        doc,
        ["字段", "示例", "约束"],
        [
            ("predicted_labels", "[\"投诉\", \"【3-4分】轻度负面…\"]", "仅允许配置中的标准标签"),
            ("warning", "true", "由标签集合确定性派生，禁止模型直接写入"),
            ("probabilities", "投诉=0.84", "用于审计与阈值分析，不代替业务标签"),
            ("trigger_source", "core / confidence_gate / negation_veto / taxonomy_guard", "明确标签来自权重模型还是显式策略"),
            ("model_version", config["experiment_id"], "与数据、配置、权重、词典和报告绑定"),
        ],
        [1900, 3100, 4360],
    )
    add_heading(doc, "10.3 发布门禁", 2)
    for text in (
        "禁止自动发布：任何模型或词典更新均需离线回归、保护集无倒退、人工复核和显式批准。",
        "词典与权重分别版本化：可单独回滚；错误样本必须能够追溯到数据版本、模型版本和触发来源。",
        "线上先影子：不改变客户或客服流程，仅记录建议标签，与现有规则/Prompt 并行比对。",
        "保留确定性预警派生：新增标签必须先定义是否属于非预警集合，再进入训练与推理。",
    ):
        add_bullet(doc, text)

    # Pilot
    add_heading(doc, "11. 真实数据四周试点方案与上线门槛")
    add_heading(doc, "11.1 四周计划", 2)
    add_table(
        doc,
        ["周期", "工作", "交付物 / 门槛"],
        [
            ("第 1 周", "隐私审批、抽样框架、标签手册、双人标注培训", "至少 300 条校准样本；争议类别清单"),
            ("第 2 周", "按渠道/业务线/标签分层标注；冻结测试集", "≥1,500 条训练/验证；≥500 条盲测；会话级隔离"),
            ("第 3 周", "基线、TF-IDF、轻量编码器比较；阈值与告警容量", "候选矩阵、错误簇、保护集、容量评估"),
            ("第 4 周", "影子流量、人工复核、漂移观测、回滚演练", "评审包；仅门槛全过方可申请灰度"),
        ],
        [1300, 4300, 3760],
    )
    add_heading(doc, "11.2 建议硬门槛", 2)
    add_table(
        doc,
        ["门槛", "建议值", "说明"],
        [
            ("盲测预警 Recall", "≥98%", "延续 EVOSkill 对漏报的优先级；按高风险标签单独审查"),
            ("盲测预警 Precision", "≥88% 或不低于当前基线", "同时验证人工复核容量"),
            ("高风险标签 Recall", "自身/信息安全 ≥99%", "样本不足时使用置信区间和保护集，不只看点估计"),
            ("跨切分会话/重复记录", "0", "任何泄漏直接判定实验无效"),
            ("保护集回归", "0 个已知严重 badcase 复发", "所有已关闭问题进入冻结保护集"),
            ("影子误报容量", "≤业务确认上限", "按日/班次评估，而非只看百分比"),
            ("可回滚性", "演练通过", "模型、阈值、词典和 Prompt 均可恢复"),
        ],
        [2600, 2150, 4610],
    )
    add_heading(doc, "11.3 监控看板", 2)
    for text in (
        "数据：渠道/业务线占比、字符长度、未知词片段、脱敏命中率、标签先验漂移。",
        "模型：分标签预测率、概率分布、置信门抑制率、否定拦截率、核心与词典兜底的分歧率。",
        "业务：每日预警量、人工确认率、漏报抽检、高风险标签 SLA、回滚次数。",
        "治理：数据版本、配置版本、模型版本、词典版本、评审人、发布时间和回滚点。",
    ):
        add_bullet(doc, text)

    # Reproducibility
    add_heading(doc, "12. 可复现性、产物清单与限制")
    add_heading(doc, "12.1 一键复现", 2)
    command_box = (
        "python run_simulation.py --config config.json --output-dir output\n"
        "python verify_artifacts.py --project-dir . --output-dir output\n"
        "python predict.py --text \"我要正式投诉，请登记编号\"\n"
        "python build_report.py --experiment-dir . --output ../../docs/EVOSkill_关键词预警分类模型_端到端模拟训练报告.docx"
    )
    add_callout(doc, "PowerShell / Python 3.11+", command_box, LIGHT_GRAY)
    add_heading(doc, "12.2 核心产物", 2)
    add_table(
        doc,
        ["产物", "用途"],
        [
            ("output/data/raw_candidates.jsonl", "含 review 状态与伪 PII 的合成候选池"),
            ("output/data/synthetic_warning_dataset.jsonl", "脱敏、筛选、去重并固定 split 的最终数据"),
            ("output/artifacts/model_bundle.npz", f"词表、IDF、{feature_count:,}×{metrics['dataset']['label_count']} 权重、偏置、阈值、类别权重"),
            ("output/artifacts/model_weights.json", "逐标签参数、权重范数与 Top 特征"),
            ("output/artifacts/training_log.jsonl", "三组 LR 候选的逐 Epoch 日志"),
            ("output/artifacts/metrics.json", "验证、主测试、压力核心与混合修正指标"),
            ("output/artifacts/error_analysis.json", "可定位错误样本与分型"),
            ("predict.py / verify_artifacts.py", "单条推理与测试、压力指标独立重算"),
        ],
        [3950, 5410],
        font_size=8.6,
    )
    add_heading(doc, "12.3 复现锚点", 2)
    add_table(
        doc,
        ["项目", "值"],
        [
            ("随机种子", config["random_seed"]),
            ("选取记录", f"{metrics['dataset']['selected_count']:,}"),
            ("特征数 / 标签数", f"{feature_count:,} / {metrics['dataset']['label_count']}"),
            ("独立复核", "测试集与压力集指标均可由 verify_artifacts.py 重算"),
            ("训练日志记录", len(logs)),
        ],
        [3000, 6360],
        font_size=8.7,
    )
    add_heading(doc, "12.4 已知限制", 2)
    for text in (
        "全部数据为模板化合成文本；没有真实表达噪声、ASR 错误、长对话指代、方言、错别字和运营分布漂移。",
        "标签范围是 10 个代表标签，不是完整 36 标签体系；新增标签会改变负样本构成、阈值和预警容量。",
        "压力集被用于发现问题并验证修正，修正后数字不是独立盲测。",
        "置信门、否定拦截与词典兜底都依赖人工治理；门槛过高会漏报、否定范围过宽会错杀、词典过宽会误报，必须持续通过 badcase 与保护集演进。",
        "当前权重适合演示可复现流程，不得直接接入真实客户生产链路。",
    ):
        add_bullet(doc, text)
    add_callout(
        doc,
        "最终结论",
        "项目完成了“数据—训练—权重—评估—报告—复核”的全链路模拟，并清楚证明主测试高分不足以代表新表达泛化。建议将本项目作为真实数据试点的工程骨架和 challenger，不作为生产模型。",
        PALE_BLUE,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)


def main() -> None:
    args = parse_args()
    build_report(args.experiment_dir.resolve(), args.output.resolve())
    print(args.output.resolve())


if __name__ == "__main__":
    main()
