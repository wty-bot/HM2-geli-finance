# -*- coding: utf-8 -*-
"""
Generate the public submission company analysis report for Gree Electric Appliances.

Outputs:
- 02_分析产出/报告/格力电器_公司分析报告.docx
- 02_分析产出/图表/公司分析图表/*.png
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
REPORT_DIR = ROOT / "02_分析产出" / "报告"
CHART_DIR = ROOT / "02_分析产出" / "图表"
DATA_DIR = CHART_DIR / "数据表"
PUBLIC_CHART_DIR = CHART_DIR / "公司分析图表"
OUT_DOCX = REPORT_DIR / "格力电器_公司分析报告.docx"
FIN_XLSX = DATA_DIR / "格力电器_2020-2025_财务分析图表数据.xlsx"
VAL_XLSX = DATA_DIR / "格力电器_2020-2025_估值图表数据.xlsx"
FIN_REPORT_DOCX = REPORT_DIR / "格力电器_2020-2025_财务分析报告.docx"

THEME = "低增长不等于低价值：格力电器的重估逻辑"


class CaptionManager:
    def __init__(self) -> None:
        self.figure_no = 0
        self.table_no = 0

    def figure(self, title: str) -> str:
        self.figure_no += 1
        return f"图 {self.figure_no} {title}"

    def table(self, title: str) -> str:
        self.table_no += 1
        return f"表 {self.table_no} {title}"


def ensure_dirs() -> None:
    for path in [REPORT_DIR, PUBLIC_CHART_DIR]:
        path.mkdir(parents=True, exist_ok=True)
    for old_chart in PUBLIC_CHART_DIR.glob("*.png"):
        old_chart.unlink()


def fmt_num(value: Any, digits: int = 1) -> str:
    if value is None or pd.isna(value):
        return "-"
    return f"{float(value):,.{digits}f}"


def fmt_pct(value: Any, digits: int = 1, already_pct: bool = False) -> str:
    if value is None or pd.isna(value):
        return "-"
    v = float(value) if already_pct else float(value) * 100
    return f"{v:.{digits}f}%"


def fmt_ratio(value: Any, digits: int = 1) -> str:
    if value is None or pd.isna(value):
        return "-"
    return f"{float(value):.{digits}f}x"


def fmt_money_100m(value: Any, digits: int = 1) -> str:
    if value is None or pd.isna(value):
        return "-"
    return fmt_num(float(value) / 1e8, digits)


def setup_matplotlib() -> None:
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "Arial Unicode MS"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.dpi"] = 170
    plt.rcParams["font.size"] = 10


def extract_docx_tables(path: Path) -> list[list[dict[str, str]]]:
    document = Document(path)
    extracted: list[list[dict[str, str]]] = []
    for table in document.tables:
        headers = [cell.text.strip() for cell in table.rows[0].cells]
        rows: list[dict[str, str]] = []
        for row in table.rows[1:]:
            values = [cell.text.strip() for cell in row.cells]
            rows.append({headers[i]: values[i] if i < len(values) else "" for i in range(len(headers))})
        extracted.append(rows)
    return extracted


def find_table(tables: list[list[dict[str, str]]], required_headers: list[str]) -> list[dict[str, str]]:
    required = set(required_headers)
    for rows in tables:
        if rows and required.issubset(rows[0].keys()):
            return rows
    return []


def load_data() -> dict[str, Any]:
    return {
        "fin": pd.read_excel(FIN_XLSX, sheet_name="十八步指标"),
        "assessment": pd.read_excel(FIN_XLSX, sheet_name="达标测评"),
        "score": pd.read_excel(FIN_XLSX, sheet_name="评分"),
        "peer_fin": pd.read_excel(FIN_XLSX, sheet_name="横向对比"),
        "dcf_history": pd.read_excel(VAL_XLSX, sheet_name="DCF历史FCFF"),
        "dcf_forecast": pd.read_excel(VAL_XLSX, sheet_name="DCF预测FCFF"),
        "dcf_summary": pd.read_excel(VAL_XLSX, sheet_name="DCF摘要"),
        "dcf_scenarios": pd.read_excel(VAL_XLSX, sheet_name="DCF情景分析"),
        "wacc_sensitivity": pd.read_excel(VAL_XLSX, sheet_name="WACC_g敏感性"),
        "growth_margin_sensitivity": pd.read_excel(VAL_XLSX, sheet_name="增长_利润率敏感性"),
        "valuation_peer": pd.read_excel(VAL_XLSX, sheet_name="同业估值"),
        "relative": pd.read_excel(VAL_XLSX, sheet_name="相对估值结果"),
        "rim_input": pd.read_excel(VAL_XLSX, sheet_name="RIM输入摘要"),
        "rim_schedule": pd.read_excel(VAL_XLSX, sheet_name="RIM预测表"),
        "rim_sensitivity": pd.read_excel(VAL_XLSX, sheet_name="RIM敏感性"),
        "financial_report_tables": extract_docx_tables(FIN_REPORT_DOCX),
    }


def save_charts(data: dict[str, Any]) -> dict[str, Path]:
    setup_matplotlib()
    paths: dict[str, Path] = {}
    fin = data["fin"].sort_values("年份")
    score = data["score"].sort_values("年份")
    peer = data["valuation_peer"].copy()
    relative = data["relative"].copy()
    dcf = data["dcf_summary"].iloc[0]
    rim = data["rim_input"].iloc[0]

    p = PUBLIC_CHART_DIR / "01_收入利润ROE.png"
    fig, ax1 = plt.subplots(figsize=(7.8, 4.2))
    ax1.bar(fin["年份"] - 0.15, fin["营业收入"] / 1e8, width=0.3, color="#74A9CF", label="营业收入")
    ax1.bar(fin["年份"] + 0.15, fin["归母净利润"] / 1e8, width=0.3, color="#7FC97F", label="归母净利润")
    ax1.set_ylabel("亿元")
    ax2 = ax1.twinx()
    ax2.plot(fin["年份"], fin["ROE"], color="#B2182B", marker="o", linewidth=2.2, label="ROE")
    ax2.set_ylabel("ROE（%）")
    ax1.set_title("收入下行与 ROE 韧性并存")
    handles1, labels1 = ax1.get_legend_handles_labels()
    handles2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(handles1 + handles2, labels1 + labels2, loc="upper left", frameon=False)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["收入利润ROE"] = p

    p = PUBLIC_CHART_DIR / "02_现金债务安全垫.png"
    fig, ax = plt.subplots(figsize=(7.8, 4.2))
    ax.plot(fin["年份"], fin["准货币资金"] / 1e8, marker="o", color="#2166AC", label="准货币资金")
    ax.plot(fin["年份"], fin["有息负债"] / 1e8, marker="o", color="#D6604D", label="有息负债")
    ax.bar(fin["年份"], fin["准货币资金-有息负债"] / 1e8, color="#B8E186", alpha=0.75, label="安全垫")
    ax.axhline(0, color="#777777", linewidth=0.8)
    ax.set_ylabel("亿元")
    ax.set_title("现金安全垫仍为正但逐步收窄")
    ax.legend(frameon=False)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["现金债务安全垫"] = p

    p = PUBLIC_CHART_DIR / "03_十八步评分趋势.png"
    fig, ax = plt.subplots(figsize=(7.4, 3.8))
    ax.plot(score["年份"], score["得分"], marker="o", color="#4D9221", linewidth=2.4)
    ax.fill_between(score["年份"], score["得分"], 70, color="#C7E9C0", alpha=0.5)
    ax.axhline(90, color="#2166AC", linestyle="--", linewidth=1, label="优秀线")
    ax.axhline(80, color="#7F7F7F", linestyle="--", linewidth=1, label="良好线")
    ax.set_ylim(70, 95)
    ax.set_ylabel("分")
    ax.set_title("十八步评分维持良好区间")
    ax.legend(frameon=False)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["十八步评分趋势"] = p

    p = PUBLIC_CHART_DIR / "04_同业财务对标.png"
    latest_peer = peer[["公司", "营业收入增速", "ROE", "股息率_TTM"]].copy()
    x = np.arange(len(latest_peer["公司"]))
    width = 0.24
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    ax.bar(x - width, latest_peer["营业收入增速"] * 100, width, label="收入增速", color="#EF8A62")
    ax.bar(x, latest_peer["ROE"] * 100, width, label="ROE", color="#67A9CF")
    ax.bar(x + width, latest_peer["股息率_TTM"] * 100, width, label="股息率", color="#A6D854")
    ax.axhline(0, color="#666666", linewidth=0.8)
    ax.set_xticks(x)
    ax.set_xticklabels(latest_peer["公司"])
    ax.set_ylabel("%")
    ax.set_title("同业对比：增长承压但回报率与股息率突出")
    ax.legend(frameon=False, ncol=3)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["同业财务对标"] = p

    p = PUBLIC_CHART_DIR / "05_同业估值对比.png"
    fig, axes = plt.subplots(1, 3, figsize=(9.0, 3.6))
    axes[0].bar(peer["公司"], peer["PE_TTM"], color="#91BFDB")
    axes[0].set_title("PE TTM")
    axes[0].set_ylabel("倍")
    axes[1].bar(peer["公司"], peer["PB"], color="#A6D854")
    axes[1].set_title("PB")
    axes[1].set_ylabel("倍")
    axes[2].bar(peer["公司"], peer["股息率_TTM"] * 100, color="#FEE08B")
    axes[2].set_title("股息率TTM")
    axes[2].set_ylabel("%")
    for ax in axes:
        ax.tick_params(axis="x", rotation=18)
    fig.suptitle("估值折价与股息优势同时存在")
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["同业估值对比"] = p

    p = PUBLIC_CHART_DIR / "06_估值结果区间.png"
    valuation_rows = [
        ("2025年末股价", float(dcf["current_price"])),
        ("相对估值", float(relative.loc[relative["方法"] == "加权结论", "每股价值"].iloc[0])),
        ("RIM", float(rim["implied_price"])),
        ("DCF", float(dcf["implied_price"])),
    ]
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    names = [x[0] for x in valuation_rows]
    values = [x[1] for x in valuation_rows]
    colors = ["#BDBDBD", "#80B1D3", "#8DD3C7", "#FDB462"]
    ax.bar(names, values, color=colors)
    ax.set_ylabel("元/股")
    ax.set_title("多方法估值指向安全边际")
    for i, v in enumerate(values):
        ax.text(i, v + 1, f"{v:.1f}", ha="center", fontsize=10)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["估值结果区间"] = p

    return paths


def set_run_font(run, font_name: str, size: Pt | None = None, bold: bool | None = None) -> None:
    if size is not None:
        run.font.size = size
    if bold is not None:
        run.bold = bold
    run.font.name = font_name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{attr}"), font_name)


def set_style_font(style, font_name: str, size: Pt | None = None, color: RGBColor | None = None) -> None:
    style.font.name = font_name
    if size is not None:
        style.font.size = size
    if color is not None:
        style.font.color.rgb = color
    rpr = style._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{attr}"), font_name)


def style_doc(document: Document) -> None:
    set_style_font(document.styles["Normal"], "宋体", Pt(11))
    set_style_font(document.styles["Title"], "黑体", Pt(20), RGBColor(31, 78, 121))
    for style_name, size in [("Heading 1", Pt(16)), ("Heading 2", Pt(14)), ("Heading 3", Pt(12))]:
        set_style_font(document.styles[style_name], "黑体", size, RGBColor(31, 78, 121))
    set_style_font(document.styles["Table Grid"], "宋体", Pt(9.5))
    section = document.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)


def apply_fonts_to_document(document: Document) -> None:
    for paragraph in document.paragraphs:
        style_name = paragraph.style.name if paragraph.style else ""
        font_name = "黑体" if style_name.startswith("Heading") or style_name == "Title" else "宋体"
        for run in paragraph.runs:
            set_run_font(run, font_name)
        paragraph.paragraph_format.line_spacing = 1.25
        paragraph.paragraph_format.space_after = Pt(5)
        if (
            paragraph.text.strip()
            and not style_name.startswith("Heading")
            and style_name != "Title"
            and paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER
        ):
            paragraph.paragraph_format.first_line_indent = Pt(22)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for para in cell.paragraphs:
                    para.paragraph_format.space_after = Pt(1)
                    para.paragraph_format.line_spacing = 1.15
                    para.paragraph_format.first_line_indent = Pt(0)
                    for run in para.runs:
                        set_run_font(run, "宋体", run.font.size or Pt(9.5))


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def add_para(document: Document, text: str, bold_prefix: str | None = None) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_prefix and text.startswith(bold_prefix):
        run = paragraph.add_run(bold_prefix)
        set_run_font(run, "宋体", Pt(11), True)
        run = paragraph.add_run(text[len(bold_prefix) :])
        set_run_font(run, "宋体", Pt(11))
    else:
        run = paragraph.add_run(text)
        set_run_font(run, "宋体", Pt(11))


def add_caption(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(text)
    set_run_font(run, "宋体", Pt(9.5))


def add_picture(document: Document, path: Path, caption: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    run.add_picture(str(path), width=Inches(6.4))
    add_caption(document, caption)


def add_table(
    document: Document,
    rows: list[dict[str, Any]],
    columns: list[tuple[str, str]],
    caption: str,
    font_size: Pt = Pt(9.5),
    header_fill: str = "D9EAF7",
) -> None:
    table = document.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    table.autofit = True
    hdr = table.rows[0].cells
    for i, (_, title) in enumerate(columns):
        hdr[i].text = title
        set_cell_shading(hdr[i], header_fill)
        for para in hdr[i].paragraphs:
            for run in para.runs:
                set_run_font(run, "宋体", font_size, True)
    for row in rows:
        cells = table.add_row().cells
        for i, (key, _) in enumerate(columns):
            cells[i].text = str(row.get(key, ""))
            for para in cells[i].paragraphs:
                for run in para.runs:
                    set_run_font(run, "宋体", font_size)
    add_caption(document, caption)


def assessment_value(assessment: pd.DataFrame, year: int, indicator: str, column: str) -> str:
    row = assessment[(assessment["年份"] == year) & (assessment["指标名称"] == indicator)]
    if row.empty:
        return "-"
    value = row[column].iloc[0]
    return "-" if pd.isna(value) else str(value)


def trend_text(assessment: pd.DataFrame, indicators: list[str]) -> str:
    parts: list[str] = []
    for indicator in indicators:
        start = assessment_value(assessment, 2020, indicator, "实际值")
        end = assessment_value(assessment, 2025, indicator, "实际值")
        if start != "-" or end != "-":
            parts.append(f"{indicator}：{start}→{end}")
    return "；".join(parts)


def status_text(assessment: pd.DataFrame, indicators: list[str]) -> str:
    parts: list[str] = []
    for indicator in indicators:
        actual = assessment_value(assessment, 2025, indicator, "实际值")
        status = assessment_value(assessment, 2025, indicator, "是否达标")
        parts.append(f"{indicator}{actual}，{status}")
    return "；".join(parts)


def conclusion_text(assessment: pd.DataFrame, indicators: list[str]) -> str:
    rows = assessment[assessment["指标名称"].isin(indicators)]
    if rows.empty:
        return "-"
    passed = int((rows["是否达标"] == "达标").sum())
    total = int(len(rows))
    latest_rows = rows[rows["年份"] == 2025]
    latest_passed = int((latest_rows["是否达标"] == "达标").sum())
    return f"2020-2025 年累计 {passed}/{total} 达标；2025 年 {latest_passed}/{len(latest_rows)} 达标"


DIMENSION_ANALYSIS = {
    "审计意见": "连续标准无保留意见为后续判断提供可靠数据基础。对价值重估而言，财务数据可信度不是短板，因此争议主要集中在增长和资本效率，而不是报表可靠性。",
    "资产规模": "资产规模并未呈现持续扩张，2024-2025 年增长转弱，与成熟行业阶段一致。该结果支持本报告不采用高成长叙事，而把估值核心放在资产存量的盈利效率。",
    "偿债安全": "资产负债率处于 60%上下，但准货币资金仍覆盖有息负债。偿债风险不是核心矛盾，真正需要跟踪的是安全垫收窄后高分红和资金效率是否仍能维持。",
    "商业信用": "应付预收长期高于应收预付，说明公司在上下游结算中仍有商业信用优势。这是成熟龙头维持现金流质量的重要来源，也支撑红利属性。",
    "应收质量": "应收类资产占比持续较低，收入确认后的回款风险可控。该维度说明收入下滑更多来自需求和竞争环境，而非通过放松信用政策堆收入。",
    "固定资产": "固定资产和在建工程占比不高，公司并非高资本开支驱动型扩张。该结构有利于自由现金流释放，也符合成熟现金流资产的估值框架。",
    "投资类资产": "投资类资产占比多期高于标准，显示资金沉淀和资产效率问题。该因素解释了市场对公司估值折价，也要求后续观察资金配置是否更多回归主业和股东回报。",
    "存货、商誉与MScore": "存货和商誉整体风险可控，但 MScore 个别年份触发警示，说明需要结合应收、毛利、资产质量和应计项目持续复核盈余质量。整体看，爆雷风险不是主要矛盾。",
    "营业收入": "收入增长率是最核心的扣分项。2024-2025 年连续下滑表明增长逻辑弱化，本报告的投资主线因此不是成长反转，而是低增长环境下现金流和 ROE 的再定价。",
    "毛利率": "毛利率低于高毛利标准但近年保持韧性。对格力而言，毛利率能否维持在较高区间，是收入下滑背景下保护利润和 DCF 价值的关键。",
    "营运能力": "总资产周转率低于标准，存货周转仍相对可用。资产效率偏弱与高现金、金融资产和收入放缓有关，是 PB 折价的重要来源。",
    "成本管控": "费用对毛利的消耗程度仍需改善。若收入低速运行，费用率稳定性将直接决定主营利润率能否支撑 ROE。",
    "研发销售费用": "销售费用率可控，但研发费用率低于标准，说明公司在长期产品升级和第二增长曲线上的投入强度仍需提升。该问题会压制成长型估值。",
    "主营利润": "主营利润率近年改善，主营利润占营业利润比例较高，说明利润仍主要来自主业。该维度支撑估值不能只按收入下滑简单下修。",
    "净利润现金流": "净利润现金比率多数年份能覆盖甚至显著高于 100%，2025 年修复明显。利润现金含量是高分红和现金流估值成立的核心证据。",
    "ROE与成长": "ROE 持续处于较高水平，但归母净利润增长不稳定。RIM 的关键不是短期 EPS 增速，而是 ROE 是否长期高于资本成本。",
    "资本开支": "资本开支强度整体不高，成熟阶段不需要大规模扩产即可维持经营。该结构提升自由现金流可分配性，是红利型资金关注的重点。",
    "分红分析": "分红强度较高，构成股东回报底线。但分红必须继续由经营现金流覆盖，否则高股息将从估值支撑转为资金消耗压力。",
}


DIMENSIONS = [
    ("审计意见", ["审计质量"], "标准无保留意见且会计师事务所质量较高"),
    ("资产规模", ["总资产增长率"], "总资产增长率不应持续为负"),
    ("偿债安全", ["资产负债率", "准货币资金与有息负债之差"], "资产负债率可控且准货币资金覆盖有息负债"),
    ("商业信用", ["两头吃能力"], "应付预收大于应收预付"),
    ("应收质量", ["应收类资产占比"], "应收类资产占总资产比例较低"),
    ("固定资产", ["固定资产工程占比"], "固定资产和在建工程占比不过高"),
    ("投资类资产", ["投资类资产占比"], "投资类资产占比不过高，资金主要服务主业"),
    ("存货、商誉与MScore", ["存货占比", "商誉占比", "MScore"], "存货和商誉风险可控，MScore 不触发高风险"),
    ("营业收入", ["营业收入增长率"], "收入增长应保持正向或具备修复趋势"),
    ("毛利率", ["毛利率"], "毛利率体现产品竞争力和成本传导能力"),
    ("营运能力", ["存货周转率", "总资产周转率"], "存货和总资产周转效率不应持续恶化"),
    ("成本管控", ["期间费用率占毛利率比"], "期间费用对毛利的消耗程度应可控"),
    ("研发销售费用", ["研发费用率", "销售费用率"], "研发投入保持强度，销售费用率保持合理"),
    ("主营利润", ["主营利润率", "主营利润占营业利润比"], "主营利润率较高且营业利润主要来自主业"),
    ("净利润现金流", ["净利润现金比率"], "经营现金流能够覆盖净利润"),
    ("ROE与成长", ["ROE", "归母净利润增长率"], "ROE 保持高位，利润增长具备稳定性"),
    ("资本开支", ["购建长期资产现金支出比率"], "资本开支与经营现金流匹配"),
    ("分红分析", ["分红比率"], "分红强度较高且可由现金流支持"),
]


def build_dimension_rows(assessment: pd.DataFrame) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for dimension, indicators, standard in DIMENSIONS:
        rows.append(
            {
                "分析维度": dimension,
                "核心指标": "、".join(indicators),
                "判断标准": standard,
                "2020-2025表现": trend_text(assessment, indicators),
                "2025年状态": status_text(assessment, indicators),
                "达标结论": conclusion_text(assessment, indicators),
                "解释和分析": DIMENSION_ANALYSIS[dimension],
            }
        )
    return rows


def format_peer_value(indicator: str, value: Any) -> str:
    if value is None or pd.isna(value):
        return "-"
    if indicator == "营业收入":
        return fmt_money_100m(value)
    if indicator in {"营业收入增长率", "毛利率", "资产负债率", "期间费用率", "ROE", "净利润现金比率", "分红比率"}:
        return fmt_pct(value, already_pct=True)
    if indicator in {"总资产周转率", "存货周转率"}:
        return fmt_ratio(value)
    return fmt_num(value)


PEER_ANALYSIS = {
    "营业收入": "规模仍高于可比均值，但规模优势已经不能自动转化为成长溢价。",
    "营业收入增长率": "增速弱于可比均值，是低估值折价的最直接来源。",
    "毛利率": "盈利韧性仍有优势，说明公司并非单纯依靠降价维持收入。",
    "资产负债率": "杠杆水平需要结合现金储备判断，不能只看负债率单项。",
    "总资产周转率": "资产效率偏弱，是高现金和投资类资产沉淀带来的主要副作用。",
    "存货周转率": "存货效率仍需跟踪渠道动销和需求恢复。",
    "期间费用率": "费用控制决定收入低速阶段的利润保护能力。",
    "ROE": "ROE 仍具竞争力，是 RIM 与 PB 估值修复的核心支点。",
    "净利润现金比率": "现金含量强于均值时，可提高高分红逻辑的可信度。",
    "分红比率": "股东回报强度较高，是红利和价值资金配置的重要理由。",
}


def build_peer_latest_rows(peer_fin: pd.DataFrame) -> list[dict[str, str]]:
    latest = peer_fin[peer_fin["年份"] == 2025].copy()
    rows: list[dict[str, str]] = []
    for _, row in latest.iterrows():
        indicator = str(row["指标"])
        rows.append(
            {
                "指标": indicator,
                "格力2025": format_peer_value(indicator, row["数值"]),
                "可比均值": format_peer_value(indicator, row["可比公司均值"]),
                "相对位置": str(row["相对均值"]),
                "投资含义": PEER_ANALYSIS.get(indicator, "该指标用于补充判断公司在同业中的相对位置。"),
            }
        )
    return rows


def rel_value(relative: pd.DataFrame, method: str) -> float:
    return float(relative.loc[relative["方法"] == method, "每股价值"].iloc[0])


def table_from_records(records: list[dict[str, str]], columns: list[str]) -> list[dict[str, str]]:
    return [{col: row.get(col, "") for col in columns} for row in records]


def build_report(data: dict[str, Any], charts: dict[str, Path]) -> None:
    fin = data["fin"].sort_values("年份")
    assessment = data["assessment"]
    score = data["score"].sort_values("年份")
    peer_fin = data["peer_fin"]
    peer = data["valuation_peer"].copy()
    dcf_history = data["dcf_history"].copy()
    dcf_forecast = data["dcf_forecast"].copy()
    dcf = data["dcf_summary"].iloc[0]
    scenarios = data["dcf_scenarios"].copy()
    wacc_sensitivity = data["wacc_sensitivity"].copy()
    growth_margin_sensitivity = data["growth_margin_sensitivity"].copy()
    relative = data["relative"].copy()
    rim = data["rim_input"].iloc[0]
    rim_schedule = data["rim_schedule"].copy()
    rim_sensitivity = data["rim_sensitivity"].copy()
    finance_tables = data["financial_report_tables"]

    latest = fin[fin["年份"] == 2025].iloc[0]
    current_price = float(dcf["current_price"])
    dcf_price = float(dcf["implied_price"])
    relative_price = rel_value(relative, "加权结论")
    rim_price = float(rim["implied_price"])
    blended_price = dcf_price * 0.35 + relative_price * 0.35 + rim_price * 0.30
    target_low = relative_price
    target_high = dcf_price

    summary_table = find_table(finance_tables, ["维度", "核心事实", "质量判断"])
    linkage_table = find_table(finance_tables, ["链条", "三表证据", "含义"])
    finance_signal_table = find_table(finance_tables, ["类别", "内容"])
    cap = CaptionManager()

    doc = Document()
    style_doc(doc)
    doc.add_heading("格力电器公司分析报告", level=0)
    subtitle = doc.add_paragraph("核心论点：" + THEME)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in subtitle.runs:
        set_run_font(run, "黑体", Pt(13), True)
    doc.add_paragraph("估值基准：2025 年末 / 2025 年报基准口径").alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("一、投资摘要与核心论点", level=1)
    add_para(
        doc,
        f"格力电器的核心投资逻辑是：低增长不等于低价值。2025 年公司营业收入 {latest['营业收入']/1e8:.1f} 亿元，同比下降 {abs(latest['营业收入增长率']):.1f}%，"
        f"归母净利润 {latest['归母净利润']/1e8:.1f} 亿元，同比下降 {abs(latest['归母净利润增长率']):.1f}%，收入和利润均已体现成熟白电龙头的增长压力。"
        f"但公司 2025 年 ROE 仍为 {latest['ROE']:.1f}%，经营活动现金流量净额 {latest['经营活动现金流量净额']/1e8:.1f} 亿元，净利润现金比率 {latest['净利润现金比率']:.1f}%，"
        "低增长并未同步演化为盈利质量和现金流质量的失效。"
    )
    add_para(
        doc,
        f"以 2025 年末收盘价 {current_price:.2f} 元为基准，DCF、相对估值和 RIM 分别得到 {dcf_price:.1f} 元、"
        f"{relative_price:.1f} 元和 {rim_price:.1f} 元的每股价值，综合估值中枢约 {blended_price:.1f} 元。"
        f"考虑到相对估值更贴近短中期市场倍数约束，DCF 更体现长期现金流价值，本报告采用 {target_low:.1f}-{target_high:.1f} 元作为合理价值观察区间。"
    )
    add_table(
        doc,
        [
            {"项目": "投资评级", "结论": "推荐，偏价值配置", "论据": "低估值、高股息、ROE 与经营现金流仍能支撑成熟龙头价值"},
            {"项目": "核心论点", "结论": THEME, "论据": "收入降速解释估值折价，现金流、ROE 和股息率解释重估空间"},
            {"项目": "主要支撑", "结论": "现金流、高 ROE、低估值", "论据": f"2025 年 ROE {latest['ROE']:.1f}%，净利润现金比率 {latest['净利润现金比率']:.1f}%，PE TTM 约 7.1x"},
            {"项目": "主要约束", "结论": "增长放缓与资产效率", "论据": "收入连续承压、总资产周转率偏低、投资类资产占比偏高"},
            {"项目": "适配资金", "结论": "红利型、价值型、稳健型资金", "论据": "预期收益更来自分红、估值修复和现金流确定性，而不是高增长弹性"},
        ],
        [("项目", "项目"), ("结论", "结论"), ("论据", "核心依据")],
        cap.table("投资摘要与核心依据"),
    )

    doc.add_heading("二、公司业务与行业定位", level=1)
    add_para(
        doc,
        "格力电器的价值判断应从行业阶段出发。公司核心业务仍以空调和白电制造为主，品牌、渠道、制造体系和供应链能力构成竞争基础。"
        "但白电行业已由渗透率提升阶段转向存量更新阶段，需求受地产后周期、消费信心、价格竞争、天气和渠道库存共同影响，"
        "行业属性决定了估值框架需要从成长溢价切换到盈利韧性、现金回报和股东分配能力。"
    )
    add_para(
        doc,
        "在这一阶段，公司的投资价值主要由 ROE、经营现金流和分红能力证明。与美的集团相比，格力业务结构更集中，增长弹性和全球化、多元化叙事更弱，因此应给予一定折价；"
        "与海信家电相比，格力规模、盈利能力和现金回报更强；与春兰股份相比，格力仍属于具备核心竞争力和资本市场关注度的成熟龙头。"
    )
    add_table(
        doc,
        [
            {"维度": "业务阶段", "判断": "成熟替换期", "投资含义": "估值重点从高成长切换至现金流、ROE 和分红"},
            {"维度": "竞争基础", "判断": "品牌、渠道、制造和供应链", "投资含义": "解释毛利率和经营现金流仍具韧性的来源"},
            {"维度": "估值属性", "判断": "价值型、红利型、成熟龙头", "投资含义": "适合用 DCF、相对估值和 RIM 交叉验证"},
            {"维度": "主要折价", "判断": "收入增速、业务集中、资产效率", "投资含义": "估值修复需要收入企稳和资金效率改善配合"},
        ],
        [("维度", "维度"), ("判断", "判断"), ("投资含义", "投资含义")],
        cap.table("业务定位与投资含义"),
    )

    doc.add_heading("三、财务报表分析", level=1)
    add_para(
        doc,
        "财务报表是判断高分红成熟龙头能否重估的基础。若收入下行已经破坏盈利质量，或经营现金流无法覆盖分红，低估值就可能只是基本面下行的反映；"
        "若资产负债表仍有安全垫、主业盈利仍具韧性、利润能够转化为现金流，则高分红和低估值具备更强的投资含义。"
    )

    doc.add_heading("3.1 十八步财务分析总览", level=2)
    add_picture(doc, charts["十八步评分趋势"], cap.figure("2020-2025 年十八步评分趋势"))
    add_para(
        doc,
        "十八步评分显示，格力电器 2020-2025 年均处于“良好”区间，2023 年和 2025 年达到 88 分。"
        "这说明公司并非财务质量恶化型标的，主要问题集中在成长性、资产效率和部分投入结构，而非审计可靠性、偿债安全或利润现金含量。"
        "因此，低估值能否修复，取决于高 ROE、现金流和分红能否持续证明成熟龙头的资产质量。"
    )
    add_table(
        doc,
        [
            {"年份": int(r["年份"]), "得分": f"{r['得分']:.0f}", "等级": r["等级"], "主要扣分项": r["主要扣分项"]}
            for _, r in score.iterrows()
        ],
        [("年份", "年份"), ("得分", "十八步得分"), ("等级", "等级"), ("主要扣分项", "主要扣分项")],
        cap.table("2020-2025 年十八步评分"),
    )
    add_para(
        doc,
        "下表按 18 个财务维度汇总达标情况。优势维度主要集中在审计质量、商业信用、应收质量、现金流和 ROE；"
        "压力维度主要集中在收入增长、资产效率、投资类资产占比和研发投入强度。二者共同构成“高分红成熟龙头”的完整财务画像。"
    )
    add_table(
        doc,
        build_dimension_rows(assessment),
        [
            ("分析维度", "分析维度"),
            ("核心指标", "核心指标"),
            ("判断标准", "判断标准"),
            ("2020-2025表现", "2020-2025 表现"),
            ("2025年状态", "2025 年状态"),
            ("达标结论", "达标结论"),
            ("解释和分析", "解释和分析"),
        ],
        cap.table("十八步财务分析维度汇总"),
        font_size=Pt(9),
    )

    doc.add_heading("3.2 资产负债表质量：安全垫仍在，资产效率是折价来源", level=2)
    add_picture(doc, charts["现金债务安全垫"], cap.figure("准货币资金、有息负债与现金安全垫"))
    add_para(
        doc,
        f"资产负债表显示，公司并非短期偿债压力驱动的低估值标的。2025 年准货币资金为 {latest['准货币资金']/1e8:.1f} 亿元，"
        f"有息负债为 {latest['有息负债']/1e8:.1f} 亿元，准货币资金仍高于有息负债 {latest['准货币资金-有息负债']/1e8:.1f} 亿元。"
        "这一结构为分红、回购和经营周转提供基础，也降低了 DCF 中债务压力对股权价值的侵蚀。"
    )
    add_para(
        doc,
        "但资产负债表同时解释了估值折价。公司资产规模大、现金和金融资产较重，总资产周转率偏低；投资类资产占比多期高于十八步标准，"
        "说明部分资产并未直接转化为主业增长和经营效率。换言之，安全垫支撑价值下限，资产效率则限制估值上修速度。"
    )
    add_table(
        doc,
        [
            {
                "年份": int(r["年份"]),
                "资产合计": fmt_money_100m(r["资产合计"]),
                "资产负债率": fmt_pct(r["资产负债率"], already_pct=True),
                "准货币资金": fmt_money_100m(r["准货币资金"]),
                "有息负债": fmt_money_100m(r["有息负债"]),
                "安全垫": fmt_money_100m(r["准货币资金-有息负债"]),
                "应收占比": fmt_pct(r["应收类资产占总资产比率"], already_pct=True),
                "存货占比": fmt_pct(r["存货占总资产比率"], already_pct=True),
                "投资类资产占比": fmt_pct(r["投资类资产占总资产比率"], already_pct=True),
            }
            for _, r in fin.iterrows()
        ],
        [
            ("年份", "年份"),
            ("资产合计", "资产合计(亿元)"),
            ("资产负债率", "资产负债率"),
            ("准货币资金", "准货币资金(亿元)"),
            ("有息负债", "有息负债(亿元)"),
            ("安全垫", "安全垫(亿元)"),
            ("应收占比", "应收占比"),
            ("存货占比", "存货占比"),
            ("投资类资产占比", "投资类资产占比"),
        ],
        cap.table("资产负债表关键质量指标"),
        font_size=Pt(9),
    )

    doc.add_heading("3.3 利润表质量：收入承压，但主业利润池尚未失效", level=2)
    add_picture(doc, charts["收入利润ROE"], cap.figure("收入、归母净利润与 ROE"))
    add_para(
        doc,
        "利润表需要区分“增长放缓”和“盈利能力塌陷”。格力电器收入端已经承压，不能再按高成长逻辑估值；"
        "但毛利率、主营利润率和 ROE 并未同步坍塌，说明公司仍能在低增长环境下保留一定价格、成本和费用控制能力。"
    )
    add_para(
        doc,
        f"2025 年公司毛利率为 {latest['毛利率']:.1f}%，主营利润率为 {latest['主营利润率']:.1f}%，ROE 为 {latest['ROE']:.1f}%。",
        "如果后续收入只是低速运行而不是继续快速收缩，较高利润率将成为 DCF 和 RIM 的核心支撑；反之，若价格竞争压低毛利率，"
        "估值修复将首先受到压制。"
    )
    add_table(
        doc,
        [
            {
                "年份": int(r["年份"]),
                "营业收入": fmt_money_100m(r["营业收入"]),
                "收入增速": fmt_pct(r["营业收入增长率"], already_pct=True),
                "毛利率": fmt_pct(r["毛利率"], already_pct=True),
                "期间费用率": fmt_pct(r["期间费用率"], already_pct=True),
                "研发费用率": fmt_pct(r["研发费用率"], already_pct=True),
                "主营利润率": fmt_pct(r["主营利润率"], already_pct=True),
                "归母净利润": fmt_money_100m(r["归母净利润"]),
                "ROE": fmt_pct(r["ROE"], already_pct=True),
            }
            for _, r in fin.iterrows()
        ],
        [
            ("年份", "年份"),
            ("营业收入", "营业收入(亿元)"),
            ("收入增速", "收入增速"),
            ("毛利率", "毛利率"),
            ("期间费用率", "期间费用率"),
            ("研发费用率", "研发费用率"),
            ("主营利润率", "主营利润率"),
            ("归母净利润", "归母净利润(亿元)"),
            ("ROE", "ROE"),
        ],
        cap.table("利润表关键质量指标"),
        font_size=Pt(9),
    )

    doc.add_heading("3.4 现金流量表质量：分红逻辑的核心证据", level=2)
    add_para(
        doc,
        f"现金流量表是高分红逻辑的核心校验。2025 年经营活动现金流量净额为 {latest['经营活动现金流量净额']/1e8:.1f} 亿元，"
        f"净利润现金比率达到 {latest['净利润现金比率']:.1f}%，说明利润在当期能够较好转化为经营现金流。"
        "这也是格力可以被红利型和价值型资金关注的核心原因。"
    )
    add_para(
        doc,
        "现金流分析也提示边界。2021 年净利润现金比率偏低，说明公司现金流会受到营运资本、票据结算和上下游信用安排影响；"
        "高分红并非无条件可持续，必须持续由经营现金流覆盖。如果未来收入继续下滑并压缩经营现金流，高股息逻辑会从估值支撑变为风险来源。"
    )
    add_table(
        doc,
        [
            {
                "年份": int(r["年份"]),
                "净利润": fmt_money_100m(r["净利润"]),
                "经营现金流": fmt_money_100m(r["经营活动现金流量净额"]),
                "净利润现金比率": fmt_pct(r["净利润现金比率"], already_pct=True),
                "购建长期资产现金": fmt_money_100m(r["购建长期资产支付现金"]),
                "购建比率": fmt_pct(r["购建长期资产现金支出比率"], already_pct=True),
                "分红现金支出": fmt_money_100m(r["分配股利利润或偿付利息支付现金"]),
                "分红比率": fmt_pct(r["分红比率"], already_pct=True),
            }
            for _, r in fin.iterrows()
        ],
        [
            ("年份", "年份"),
            ("净利润", "净利润(亿元)"),
            ("经营现金流", "经营现金流(亿元)"),
            ("净利润现金比率", "净利润现金比率"),
            ("购建长期资产现金", "购建长期资产现金(亿元)"),
            ("购建比率", "购建比率"),
            ("分红现金支出", "分红现金支出(亿元)"),
            ("分红比率", "分红比率"),
        ],
        cap.table("现金流量表关键质量指标"),
        font_size=Pt(9),
    )

    doc.add_heading("3.5 三表联动与财务状况总结", level=2)
    add_para(
        doc,
        "三表联动后，格力的财务图景较清晰：资产负债表提供安全垫，利润表显示收入下行但盈利能力仍有韧性，现金流量表证明利润具备较高现金含量。"
        "这组证据表明，格力不是高成长标的，但也不是财务质量恶化标的，其价值更接近低估值、高分红、高 ROE 的成熟白电龙头。"
    )
    if linkage_table:
        add_table(doc, table_from_records(linkage_table, ["链条", "三表证据", "含义"]), [("链条", "链条"), ("三表证据", "三表证据"), ("含义", "含义")], cap.table("三表联动分析"))
    if summary_table:
        add_table(doc, table_from_records(summary_table, ["维度", "核心事实", "质量判断"]), [("维度", "维度"), ("核心事实", "核心事实"), ("质量判断", "质量判断")], cap.table("财务状况总结"))
    if finance_signal_table:
        add_table(doc, table_from_records(finance_signal_table, ["类别", "内容"]), [("类别", "类别"), ("内容", "内容")], cap.table("财务亮点、风险与跟踪事项"))

    doc.add_heading("四、行业对标分析", level=1)
    add_para(
        doc,
        "行业对标显示，格力的折价并非孤立存在。与美的集团相比，公司增长和业务多元化弱一些，估值折价有合理基础；"
        "但从 ROE、净利润现金比率和股息率看，格力仍保留成熟龙头的资本回报特征。对基金投资而言，关键不是否认增长压力，而是判断增长压力是否已经被估值充分反映。"
    )
    add_picture(doc, charts["同业财务对标"], cap.figure("同业财务指标对标"))
    add_para(
        doc,
        "自身趋势看，格力收入增速在 2024-2025 年转弱，这是估值折价的首要原因；同业对比看，公司 ROE 与股息率仍具优势。"
        "这意味着市场的核心分歧不是“公司好不好”，而是“成熟龙头的高回报是否足以补偿低增长”。"
    )
    add_table(
        doc,
        build_peer_latest_rows(peer_fin),
        [("指标", "指标"), ("格力2025", "格力 2025"), ("可比均值", "可比均值"), ("相对位置", "相对位置"), ("投资含义", "投资含义")],
        cap.table("2025 年财务指标同业对标"),
    )
    add_para(
        doc,
        "公司层面对标进一步强化这一结论。美的集团业务更均衡、全球化和多元化程度更高，因而享有更高估值；"
        "格力估值更低、股息率更高，更适合价值和红利属性定位。海信家电具备一定成长弹性，但规模和现金回报不及格力；"
        "春兰股份与格力在业务品类上有交集，但规模、流动性和经营质量差异较大，只适合作为估值下沿观察。"
    )
    add_picture(doc, charts["同业估值对比"], cap.figure("同业估值与股息率对比"))
    add_table(
        doc,
        [
            {
                "公司": r["公司"],
                "PE": fmt_ratio(r["PE_TTM"]),
                "PB": fmt_ratio(r["PB"], 2),
                "EV/EBITDA": fmt_ratio(r["EV_EBITDA"]),
                "股息率": fmt_pct(r["股息率_TTM"]),
                "ROE": fmt_pct(r["ROE"]),
                "收入增速": fmt_pct(r["营业收入增速"]),
                "对标结论": "目标公司" if r["公司"] == "格力电器" else "核心可比" if r["公司"] in ["美的集团", "海信家电"] else "辅助参考",
            }
            for _, r in peer.iterrows()
        ],
        [
            ("公司", "公司"),
            ("PE", "PE TTM"),
            ("PB", "PB"),
            ("EV/EBITDA", "EV/EBITDA"),
            ("股息率", "股息率"),
            ("ROE", "ROE"),
            ("收入增速", "收入增速"),
            ("对标结论", "对标结论"),
        ],
        cap.table("同业估值与经营质量对比"),
    )

    doc.add_heading("五、盈利预测与关键假设", level=1)
    add_para(
        doc,
        "盈利预测采用审慎的成熟期假设。2024-2025 年收入连续承压后，基准情形不假设需求快速反转，而是假设 2026 年收入仍有小幅下行压力，"
        "随后逐步回到低个位数修复。利润率假设低于 2025 年高位，但保留品牌、渠道和成本控制带来的经营韧性。"
        "这一预测路径更贴近白电行业存量更新阶段，也避免将估值结论建立在激进增长假设之上。"
    )
    add_table(
        doc,
        [
            {"假设项": "2026-2030 年收入增速", "基准取值": "-2.0%/0.0%/0.5%/1.0%/1.0%", "设置逻辑": "承认成熟行业和收入下行惯性，不假设快速反弹"},
            {"假设项": "EBIT率", "基准取值": "19.0%-19.5%", "设置逻辑": "低于 2025 年高位，但保留品牌、渠道和成本控制带来的利润率韧性"},
            {"假设项": "有效税率", "基准取值": fmt_pct(dcf["tax_rate"]), "设置逻辑": "采用近年经营税率中枢，避免单年扰动"},
            {"假设项": "折旧摊销率", "基准取值": fmt_pct(dcf["da_pct"]), "设置逻辑": "成熟制造企业折旧摊销相对稳定"},
            {"假设项": "资本开支率", "基准取值": fmt_pct(dcf["capex_pct"]), "设置逻辑": "公司不是高资本开支扩张阶段，自由现金流具备释放条件"},
            {"假设项": "永续增长率", "基准取值": fmt_pct(dcf["terminal_growth"]), "设置逻辑": "低于长期名义增长和无风险利率，避免终值过度乐观"},
            {"假设项": "RIM折现率", "基准取值": fmt_pct(rim["discount_rate"]), "设置逻辑": "用较保守股权资本成本检验 ROE 是否持续覆盖资本成本"},
            {"假设项": "RIM稳态ROE", "基准取值": fmt_pct(rim["target_roe"]), "设置逻辑": "让高 ROE 向稳态回归，避免无限外推当前高回报"},
        ],
        [("假设项", "假设项"), ("基准取值", "基准取值"), ("设置逻辑", "设置逻辑")],
        cap.table("盈利预测与估值关键假设"),
    )
    add_table(
        doc,
        [
            {"项目": "2026E", "收入": f"{rim['forecast_revenue_2026']:.1f} 亿元", "净利润": f"{rim['forecast_profit_2026']:.1f} 亿元", "EPS": f"{rim['fy1_eps']:.2f} 元"},
            {"项目": "2027E", "收入": f"{rim['forecast_revenue_2027']:.1f} 亿元", "净利润": f"{rim['forecast_profit_2027']:.1f} 亿元", "EPS": f"{rim['fy2_eps']:.2f} 元"},
            {"项目": "2028E", "收入": f"{rim['forecast_revenue_2028']:.1f} 亿元", "净利润": f"{rim['forecast_profit_2028']:.1f} 亿元", "EPS": f"{rim['fy3_eps']:.2f} 元"},
        ],
        [("项目", "预测年度"), ("收入", "收入预测"), ("净利润", "净利润预测"), ("EPS", "EPS")],
        cap.table("2026-2028 年一致预期摘要"),
    )

    doc.add_heading("六、估值分析", level=1)
    add_picture(doc, charts["估值结果区间"], cap.figure("2025 年末股价与多方法估值结果"))
    add_para(
        doc,
        "估值结果显示，市场对增长放缓已经给出明显折价。2025 年末公司 PE TTM 约 7.1x、PB 约 1.56x、股息率约 7.4%，"
        "估值水平显著低于具备更强成长和多元化叙事的同业龙头。DCF、相对估值和 RIM 分别从现金流、市场倍数和高 ROE 剩余收益三个角度检验低估值是否合理。"
    )

    doc.add_heading("6.1 DCF估值：经营现金流价值检验", level=2)
    add_para(
        doc,
        "DCF 采用 FCFF 企业自由现金流模型。计算链条为：FCFF = EBIT × (1 - 有效税率) + 折旧摊销 - 资本开支 - 营运资本增加；"
        "企业价值 = 显性期 FCFF 现值 + 永续期终值现值；股权价值 = 企业价值 - 净债务；每股价值 = 股权价值 / 总股本。"
        "使用 FCFF 的原因在于格力现金和有息负债同时较高，先估企业整体经营现金流，再进行净债务调整，更能避免融资结构扭曲经营价值。"
    )
    add_para(
        doc,
        "历史 FCFF 显示，公司自由现金流并非线性稳定，但资本开支强度整体不高，经营现金流具备释放基础。"
        f"2025 年收入虽承压，但 EBIT 率仍处较高区间，经营现金流达到 {latest['经营活动现金流量净额']/1e8:.1f} 亿元。"
        "在这种财务结构下，DCF 的关键变量不是收入高增长，而是利润率、资本开支和营运资本是否维持在可控区间。"
    )
    add_table(
        doc,
        [
            {"年份": int(r["年份"]), "营业收入": fmt_money_100m(r["营业收入"]), "EBIT率": fmt_pct(r["EBIT率"]), "FCFF": fmt_money_100m(r["FCFF"]), "FCFF率": fmt_pct(r["FCFF率"])}
            for _, r in dcf_history.iterrows()
        ],
        [("年份", "年份"), ("营业收入", "营业收入(亿元)"), ("EBIT率", "EBIT率"), ("FCFF", "FCFF(亿元)"), ("FCFF率", "FCFF率")],
        cap.table("历史 FCFF 测算"),
    )
    add_table(
        doc,
        [
            {
                "年份": f"{int(r['年份'])}E",
                "收入增速": fmt_pct(r["收入增速"]),
                "营业收入": fmt_money_100m(r["营业收入"]),
                "EBIT率": fmt_pct(r["EBIT率"]),
                "FCFF": fmt_money_100m(r["FCFF"]),
                "FCFF现值": fmt_money_100m(r["FCFF现值"]),
            }
            for _, r in dcf_forecast.iterrows()
        ],
        [("年份", "年份"), ("收入增速", "收入增速"), ("营业收入", "营业收入(亿元)"), ("EBIT率", "EBIT率"), ("FCFF", "FCFF(亿元)"), ("FCFF现值", "FCFF现值(亿元)")],
        cap.table("DCF 显性期 FCFF 预测"),
    )
    add_table(
        doc,
        [
            {"项目": "无风险利率", "数值": fmt_pct(dcf["risk_free"]), "解释": "作为股权资本成本和折现率的基础"},
            {"项目": "Beta", "数值": f"{dcf['beta']:.2f}", "解释": "反映白电龙头权益波动风险"},
            {"项目": "权益风险溢价", "数值": fmt_pct(dcf["erp"]), "解释": "补偿股票相对无风险资产的风险"},
            {"项目": "WACC", "数值": fmt_pct(dcf["wacc"]), "解释": "DCF 折现率，基准值保持审慎"},
            {"项目": "永续增长率", "数值": fmt_pct(dcf["terminal_growth"]), "解释": "低于无风险利率和长期名义增长，体现成熟行业约束"},
            {"项目": "终值现值占EV", "数值": fmt_pct(dcf["terminal_value_pct_ev"]), "解释": "终值占比较高，提示利润率和永续增长假设必须保守"},
            {"项目": "DCF每股价值", "数值": f"{dcf_price:.1f} 元", "解释": f"较 2025 年末股价空间 {fmt_pct(dcf['upside'])}"},
        ],
        [("项目", "项目"), ("数值", "数值"), ("解释", "解释")],
        cap.table("DCF 折现率、终值与估值结果"),
    )
    add_table(
        doc,
        [
            {"情景": r["情景"], "收入假设": r["收入假设"], "EBIT率": r["EBIT率假设"], "WACC": fmt_pct(r["WACC"]), "永续增长率": fmt_pct(r["永续增长率"]), "每股价值": f"{r['每股价值']:.1f} 元", "空间": fmt_pct(r["较年末股价空间"])}
            for _, r in scenarios.iterrows()
        ],
        [("情景", "情景"), ("收入假设", "收入假设"), ("EBIT率", "EBIT率"), ("WACC", "WACC"), ("永续增长率", "永续增长率"), ("每股价值", "每股价值"), ("空间", "较年末股价空间")],
        cap.table("DCF 情景分析"),
        font_size=Pt(9),
    )
    add_para(
        doc,
        "DCF 结论应作为长期现金流价值的中高区间参考，而不是短期目标价承诺。若收入继续下滑或 WACC 上行，估值会明显下降；"
        "若公司维持较高 EBIT 率和低资本开支，当前股价则仍存在安全边际。"
    )

    doc.add_heading("6.2 相对估值：市场倍数约束下的短中期定价锚", level=2)
    add_para(
        doc,
        "相对估值用于约束 DCF 的乐观性。格力适用 PE、PB、EV/EBITDA 与股息率四种口径：PE 对应稳定盈利，PB 对应高 ROE 与净资产质量，"
        "EV/EBITDA 剔除净现金和债务结构差异，股息率刻画成熟龙头的收益底线。"
        "不重点使用 PEG，是因为公司不再处于高成长阶段；不重点使用 PS，是因为收入规模本身无法解释利润率、现金流和分红价值。"
    )
    add_para(
        doc,
        "目标倍数不直接套用同业中位数，而是在核心可比公司基础上给予折价。折价原因包括收入连续承压、业务结构更集中、资产效率偏弱以及资本市场对治理和多元化兑现的谨慎。"
        "因此，相对估值结果低于 DCF 和 RIM，可以作为短中期市场定价锚。"
    )
    add_table(
        doc,
        [
            {"方法": r["方法"], "每股价值": f"{r['每股价值']:.1f} 元", "解释": "用于交叉验证市场可接受倍数" if r["方法"] != "加权结论" else "短中期估值区间下沿"}
            for _, r in relative.iterrows()
        ],
        [("方法", "估值方法"), ("每股价值", "每股价值"), ("解释", "解释")],
        cap.table("相对估值结果"),
    )
    add_para(
        doc,
        f"相对估值加权每股价值为 {relative_price:.1f} 元，较 2025 年末股价仍有空间，但显著低于 DCF 和 RIM。"
        "这说明市场当前交易的不是高成长预期，而是对收入修复、ROE 稳定和分红可持续性的折价确认。"
    )

    doc.add_heading("6.3 RIM估值：高 ROE 能否转化为剩余收益", level=2)
    add_para(
        doc,
        "RIM 以当前每股净资产为起点，计算未来 ROE 超过股权资本成本的部分。核心公式为：股权价值 = 当前每股净资产 + 未来剩余收益现值；"
        "剩余收益 = 期初每股净资产 × (ROE - 股权资本成本)。格力 2025 年 ROE 仍接近 20%，如果未来 ROE 持续高于 10% 折现率，"
        "账面净资产就不应只按低 PB 定价。"
    )
    add_table(
        doc,
        [
            {"项目": "2025年末BVPS", "取值": f"{rim['bvps']:.2f} 元", "解释": "作为剩余收益模型的资本底座"},
            {"项目": "2026E/2027E/2028E EPS", "取值": f"{rim['fy1_eps']:.2f}/{rim['fy2_eps']:.2f}/{rim['fy3_eps']:.2f} 元", "解释": "作为显性期盈利路径"},
            {"项目": "折现率", "取值": fmt_pct(rim["discount_rate"]), "解释": "检验 ROE 是否覆盖股东资本成本"},
            {"项目": "分红支付率", "取值": fmt_pct(rim["payout_ratio"]), "解释": "决定留存收益和 BVPS 滚动"},
            {"项目": "稳态ROE", "取值": fmt_pct(rim["target_roe"]), "解释": "体现高 ROE 逐步回归但仍高于资本成本"},
        ],
        [("项目", "项目"), ("取值", "取值"), ("解释", "解释")],
        cap.table("RIM 关键输入假设"),
    )
    selected_rim = pd.concat([rim_schedule.head(5), rim_schedule.tail(2)]).drop_duplicates(subset=["年份"])
    add_table(
        doc,
        [
            {"年份": int(r["年份"]), "EPS": f"{r['EPS']:.2f}", "期初BVPS": f"{r['期初BVPS']:.2f}", "ROE": fmt_pct(r["ROE"]), "超额ROE": fmt_pct(r["超额ROE"]), "总P/B": f"{r['总P/B']:.2f}x", "隐含价格": f"{r['隐含价格']:.1f} 元"}
            for _, r in selected_rim.iterrows()
        ],
        [("年份", "年份"), ("EPS", "EPS"), ("期初BVPS", "期初BVPS"), ("ROE", "ROE"), ("超额ROE", "超额ROE"), ("总P/B", "总P/B"), ("隐含价格", "隐含价格")],
        cap.table("RIM 剩余收益路径"),
    )
    sens_row = rim_sensitivity[np.isclose(rim_sensitivity["折现率"], 0.10)]
    sens_text = ""
    if not sens_row.empty:
        sr = sens_row.iloc[0]
        sens_text = f"在 10.0% 折现率下，稳态 ROE 16.0%、18.1%、20.0% 对应每股价值约 {sr['TargetROE=16.0%']:.1f} 元、{sr['TargetROE=18.1%']:.1f} 元、{sr['TargetROE=20.0%']:.1f} 元。"
    add_para(
        doc,
        f"RIM 基准每股价值为 {rim_price:.1f} 元，高于相对估值结果，原因是 RIM 对长期高 ROE 给予了更充分确认。"
        f"{sens_text} 这意味着 RIM 的核心风险不是单年 EPS 波动，而是 ROE 是否持续高于资本成本以及分红支付率是否稳定。"
    )

    doc.add_heading("6.4 综合估值判断", level=2)
    add_table(
        doc,
        [
            {"方法": "DCF", "每股价值": f"{dcf_price:.1f} 元", "权重": "35%", "定位": "长期现金流价值中高区间"},
            {"方法": "相对估值", "每股价值": f"{relative_price:.1f} 元", "权重": "35%", "定位": "短中期市场倍数锚"},
            {"方法": "RIM", "每股价值": f"{rim_price:.1f} 元", "权重": "30%", "定位": "高 ROE 剩余收益检验"},
            {"方法": "综合中枢", "每股价值": f"{blended_price:.1f} 元", "权重": "合计", "定位": "兼顾市场折价与内在价值"},
        ],
        [("方法", "方法"), ("每股价值", "每股价值"), ("权重", "权重"), ("定位", "定位")],
        cap.table("综合估值判断"),
    )
    add_para(
        doc,
        f"综合来看，{target_low:.1f}-{target_high:.1f} 元区间更适合作为合理价值观察区间。区间下沿来自相对估值，反映市场短期折价；"
        "区间上沿来自 DCF，反映长期现金流价值。若公司收入降幅收敛、ROE 稳定且分红保持，股价更可能向区间中枢修复；"
        "若收入继续下行、ROE 明显回落或高分红难以由经营现金流覆盖，则估值修复逻辑需要下修。"
    )

    doc.add_heading("七、投资吸引力与基金配置价值", level=1)
    add_para(
        doc,
        "格力电器的投资吸引力不在于高弹性增长，而在于成熟龙头的风险收益比。"
        "对公募红利和价值风格资金而言，公司高股息率、低估值、经营现金流和 ROE 共同构成配置理由；"
        "对私募中长期价值策略而言，分红收益可以覆盖等待期，估值修复则提供潜在收益弹性。"
    )
    add_table(
        doc,
        [
            {"资金类型": "公募红利/价值基金", "适配性": "较高", "配置逻辑": "高股息率和现金流质量提供收益底线，低估值提供修复空间"},
            {"资金类型": "私募中长期价值策略", "适配性": "较高", "配置逻辑": "可用分红收益等待收入企稳、ROE 稳定和估值折价收敛"},
            {"资金类型": "稳健收益权益仓", "适配性": "较高", "配置逻辑": "成熟白电龙头波动逻辑更偏现金回报和防御属性"},
            {"资金类型": "成长风格基金", "适配性": "较低", "配置逻辑": "收入增速和业务弹性不足，难以支撑成长风格估值"},
            {"资金类型": "短期交易资金", "适配性": "一般", "配置逻辑": "缺乏明确短期催化，投资收益更依赖中期修复"},
        ],
        [("资金类型", "资金类型"), ("适配性", "适配性"), ("配置逻辑", "配置逻辑")],
        cap.table("基金配置适配性"),
    )
    add_para(
        doc,
        "因此，若以“最具投资潜力”定义为成长最快，格力并不是最佳答案；但若以风险调整后收益、分红回报和估值修复空间衡量，"
        "格力在成熟龙头中具备较高配置价值。增长降速不是投资逻辑的终点，现金流和高 ROE 才是判断重估能否成立的关键。"
    )

    doc.add_heading("八、风险因素与跟踪指标", level=1)
    add_para(
        doc,
        "风险主要集中在增长压力是否进一步传导至现金流和 ROE。凡是会削弱经营现金流、ROE 或分红能力的因素，都会削弱重估逻辑。"
        "投资跟踪不应只看股价波动，而应持续观察收入、利润率、现金流、分红和资产效率是否支持价值重估。"
    )
    add_table(
        doc,
        [
            {"风险": "收入继续下滑", "风险机制": "成熟行业需求弱化或竞争加剧导致收入基数继续收缩", "影响指标": "收入增速、EBIT率、FCFF", "可能后果": "DCF 显性期现金流下修，相对估值倍数难以修复"},
            {"风险": "ROE 快速回落", "风险机制": "利润率下降或资产周转恶化使高 ROE 不可持续", "影响指标": "毛利率、总资产周转率、ROE", "可能后果": "RIM 估值和 PB 支撑显著下降"},
            {"风险": "分红政策弱化", "风险机制": "经营现金流不足或资本配置变化导致现金分红下降", "影响指标": "每股分红、分红比率、经营现金流", "可能后果": "高股息逻辑削弱，红利资金配置意愿下降"},
            {"风险": "资产效率改善不足", "风险机制": "现金和投资类资产沉淀，无法转化为主业增长或股东回报", "影响指标": "投资类资产占比、总资产周转率、净现金使用效率", "可能后果": "市场长期给予低 PB 和治理折价"},
            {"风险": "竞争与成本压力", "风险机制": "同业价格竞争、原材料波动或渠道库存压力压缩利润率", "影响指标": "毛利率、期间费用率、渠道库存", "可能后果": "现金流和 ROE 同时承压，价值重估延后"},
        ],
        [("风险", "风险"), ("风险机制", "风险机制"), ("影响指标", "影响指标"), ("可能后果", "可能后果")],
        cap.table("风险因素与跟踪指标"),
        font_size=Pt(9),
    )

    doc.add_heading("九、最终投资结论", level=1)
    add_para(
        doc,
        "格力电器的投资结论可以概括为：低增长不等于低价值。财务报表显示，公司成长性明显弱化，但资产负债表仍有安全垫，"
        "利润表没有出现主业盈利能力塌陷，现金流量表能够支撑分红逻辑；行业对标显示，格力增长弱于更均衡的同业龙头，但 ROE、股息率和低估值仍具配置吸引力；"
        "估值分析显示，相对估值提供保守下沿，DCF 与 RIM 显示内在价值高于现价。"
    )
    add_para(
        doc,
        f"因此，格力电器适合作为红利型、价值型和稳健型基金的配置标的。以 2025 年末 {current_price:.2f} 元股价为基准，"
        f"合理价值观察区间为 {target_low:.1f}-{target_high:.1f} 元，综合估值中枢约 {blended_price:.1f} 元。"
        "后续需要重点跟踪收入降幅是否收敛、ROE 是否维持在较高水平、经营现金流是否持续覆盖分红，以及资产效率和资金配置是否改善。"
    )

    doc.add_heading("附录：数据口径", level=1)
    add_para(
        doc,
        "本报告财务数据采用公司 2020-2025 年年度报告及公开结构化财务数据；行情和估值数据采用 2025-12-31 年末口径；"
        "盈利预测采用公开一致预期。估值结果用于研究分析，不构成收益承诺。"
    )

    apply_fonts_to_document(doc)
    doc.save(OUT_DOCX)


def validate_report() -> None:
    doc = Document(OUT_DOCX)
    text_parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            text_parts.append("\t".join(cell.text for cell in row.cells))
    text = "\n".join(text_parts)
    banned = ["课程", "讲义", "本地", "仓库", "AnySearch", "skill", "AI", "协作", "修改过程", "根据你的要求", "Codex", "问财", "Wind", "作业"]
    found = [term for term in banned if term in text]
    if found:
        raise ValueError(f"报告存在非公开口径词：{found}")
    required = ["核心论点", "低增长不等于低价值", "财务报表分析", "十八步财务分析总览", "行业对标分析", "DCF估值", "相对估值", "RIM估值", "投资结论"]
    missing = [term for term in required if term not in text]
    if missing:
        raise ValueError(f"报告缺少必要结构：{missing}")


def main() -> None:
    ensure_dirs()
    data = load_data()
    charts = save_charts(data)
    build_report(data, charts)
    validate_report()
    print(f"Generated: {OUT_DOCX}")
    print(f"Generated charts: {PUBLIC_CHART_DIR}")


if __name__ == "__main__":
    main()
