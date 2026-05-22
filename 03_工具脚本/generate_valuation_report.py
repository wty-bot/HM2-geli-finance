# -*- coding: utf-8 -*-
"""
Generate Gree Electric Appliances 2020-2025 valuation deliverables.

Outputs:
- 01_原始资料/估值原始数据/*
- 02_分析产出/估值模型/格力电器_2020-2025_DCF估值模型.xlsx
- 02_分析产出/估值模型/格力电器_2020-2025_RIM估值模型.xlsx
- 02_分析产出/图表/数据表/格力电器_2020-2025_估值图表数据.xlsx
- 02_分析产出/图表/估值图表/*.png
- 02_分析产出/报告/格力电器_2020-2025_估值报告.docx
- 02_分析产出/报告/估值复检记录.md
"""

from __future__ import annotations

import json
import math
import os
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import xlsxwriter
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "01_原始资料" / "估值原始数据"
FIN_XLSX = ROOT / "02_分析产出" / "图表" / "数据表" / "格力电器_2020-2025_财务分析图表数据.xlsx"
RAW_STATEMENT_DIR = ROOT / "01_原始资料" / "三大报表原始数据" / "东方财富"
REPORT_DIR = ROOT / "02_分析产出" / "报告"
CHART_DIR = ROOT / "02_分析产出" / "图表"
VALUATION_CHART_DIR = CHART_DIR / "估值图表"
MODEL_DIR = ROOT / "02_分析产出" / "估值模型"
OUT_DOCX = REPORT_DIR / "格力电器_2020-2025_估值报告.docx"
OUT_MODEL = MODEL_DIR / "格力电器_2020-2025_DCF估值模型.xlsx"
OUT_RIM_MODEL = MODEL_DIR / "格力电器_2020-2025_RIM估值模型.xlsx"
OUT_CHART_DATA = CHART_DIR / "数据表" / "格力电器_2020-2025_估值图表数据.xlsx"
OUT_CHECK = REPORT_DIR / "估值复检记录.md"
RIM_WIND_TEMPLATE = Path(r"D:\ClaudeProjects\price action\RIM@20260513(1)\RIM估值Wind-A股模版(2)(1).xlsx")
LIBREOFFICE_EXE = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")

PUBLIC_SEARCH_CLI = Path(os.environ["PUBLIC_SEARCH_CLI"]) if os.environ.get("PUBLIC_SEARCH_CLI") else None
BASE_DATE = "20251231"
YEARS = list(range(2020, 2026))
FORECAST_YEARS = list(range(2026, 2031))

COMPANIES = {
    "000651.SZ": {"name": "格力电器", "raw_dir": "格力电器", "market": "000651 20251231"},
    "000333.SZ": {"name": "美的集团", "raw_dir": "美的集团", "market": "000333 20251231"},
    "000921.SZ": {"name": "海信家电", "raw_dir": "海信家电", "market": "000921 20251231"},
    "600854.SH": {"name": "春兰股份", "raw_dir": "春兰股份", "market": "600854 20251231"},
}

MARKET_FALLBACK = {
    "000651.SZ": {
        "amount": 2027975.877,
        "change": -0.31,
        "circ_mv": 22181955.6503,
        "close": 40.22,
        "dv_ratio": 5.8335,
        "dv_ttm": 7.4373,
        "high": 40.81,
        "low": 40.15,
        "open": 40.56,
        "pb": 1.5599,
        "pct_chg": -0.7649,
        "pe": 6.9999,
        "pe_ttm": 7.1103,
        "pre_close": 40.53,
        "ps": 1.191,
        "ps_ttm": 1.2542,
        "total_mv": 22528853.8903,
        "trade_date": "20251231",
        "ts_code": "000651.SZ",
        "turnover_rate": 0.912,
        "vol": 502972.68,
    },
    "000333.SZ": {
        "amount": 2256598.466,
        "change": -0.7,
        "circ_mv": 53496745.8105,
        "close": 78.15,
        "dv_ratio": 3.8272,
        "dv_ttm": 5.1371,
        "high": 80.28,
        "low": 77.85,
        "open": 78.87,
        "pb": 2.7313,
        "pct_chg": -0.8878,
        "pe": 15.4078,
        "pe_ttm": 13.2772,
        "pre_close": 78.85,
        "ps": 1.4584,
        "ps_ttm": 1.3159,
        "total_mv": 59377596.4947,
        "trade_date": "20251231",
        "ts_code": "000333.SZ",
        "turnover_rate": 0.4204,
        "vol": 287758.22,
    },
    "000921.SZ": {
        "amount": 248689.601,
        "change": -0.35,
        "circ_mv": 2277861.8307,
        "close": 24.81,
        "dv_ratio": 4.0848,
        "dv_ttm": 4.9537,
        "high": 25.58,
        "low": 24.76,
        "open": 25.27,
        "pb": 2.03,
        "pct_chg": -1.3911,
        "pe": 10.2627,
        "pe_ttm": 10.2054,
        "pre_close": 25.16,
        "ps": 0.3705,
        "ps_ttm": 0.3667,
        "total_mv": 3435840.5653,
        "trade_date": "20251231",
        "ts_code": "000921.SZ",
        "turnover_rate": 1.0859,
        "vol": 99702.26,
    },
    "600854.SH": {
        "amount": 32444.655,
        "change": 0.05,
        "circ_mv": 259209.8105,
        "close": 4.99,
        "dv_ratio": 2.8056,
        "dv_ttm": 2.4048,
        "high": 4.99,
        "low": 4.88,
        "open": 4.94,
        "pb": 1.0574,
        "pct_chg": 1.0121,
        "pe": 19.4405,
        "pe_ttm": 21.7133,
        "pre_close": 4.94,
        "ps": 28.1811,
        "ps_ttm": 26.761,
        "total_mv": 259209.8105,
        "trade_date": "20251231",
        "ts_code": "600854.SH",
        "turnover_rate": 1.2641,
        "vol": 65662.42,
    },
}


def ensure_dirs() -> None:
    for p in [RAW_DIR, REPORT_DIR, CHART_DIR, CHART_DIR / "数据表", VALUATION_CHART_DIR, MODEL_DIR]:
        p.mkdir(parents=True, exist_ok=True)


def safe_float(value: Any) -> float:
    if value is None:
        return 0.0
    try:
        if pd.isna(value):
            return 0.0
    except Exception:
        pass
    try:
        return float(value)
    except Exception:
        return 0.0


def div(a: float, b: float) -> float | None:
    if abs(b) < 1e-12:
        return None
    return a / b


def fmt_yi(value: float | None, digits: int = 1) -> str:
    if value is None:
        return "-"
    return f"{value / 1e8:,.{digits}f}"


def fmt_pct(value: float | None, digits: int = 1) -> str:
    if value is None:
        return "-"
    return f"{value * 100:.{digits}f}%"


def fmt_x(value: float | None, digits: int = 1) -> str:
    if value is None:
        return "-"
    return f"{value:.{digits}f}x"


def run_public_search(args: list[str], out_name: str) -> str:
    if PUBLIC_SEARCH_CLI is None or not PUBLIC_SEARCH_CLI.exists():
        return ""
    cmd = [sys.executable, str(PUBLIC_SEARCH_CLI), *args]
    try:
        result = subprocess.run(
            cmd,
            cwd=str(ROOT),
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
        )
        text = result.stdout
        if result.stderr.strip():
            text += "\n\n[stderr]\n" + result.stderr
        (RAW_DIR / out_name).write_text(text, encoding="utf-8")
        return text
    except Exception as exc:
        msg = f"Public search command failed: {cmd}\n{exc}"
        (RAW_DIR / out_name).write_text(msg, encoding="utf-8")
        return ""


def parse_first_json(markdown: str) -> dict[str, Any] | None:
    for match in re.finditer(r"\{[^\n]*\}", markdown):
        try:
            data = json.loads(match.group(0))
            if "ts_code" in data and "trade_date" in data:
                return data
        except Exception:
            continue
    return None


def collect_raw_market_data() -> pd.DataFrame:
    run_public_search(
        [
            "batch_search",
            "--query",
            "东方财富 A股 历史估值 PE PB 接口 000651",
            "--query",
            "AkShare A股 个股 市盈率 市净率 股息率 历史 接口",
            "--query",
            "Tushare daily_basic pe pb dividend yield 接口",
            "--query",
            "A股 个股 历史估值 接口 PE PB 股息率",
        ],
        "估值数据接口检索记录.md",
    )
    run_public_search(
        [
            "batch_search",
            "--query",
            "2025年12月31日 中债 10年期 国债 收益率",
            "--query",
            "2025年末 10年期国债收益率 中国",
            "--query",
            "中国 10年国债收益率 2025-12-31",
        ],
        "无风险利率检索记录.md",
    )

    rows: list[dict[str, Any]] = []
    raw_bundle: dict[str, Any] = {}
    for ts_code, info in COMPANIES.items():
        text = run_public_search(
            [
                "search",
                info["market"],
                "--domain",
                "finance",
                "--sub_domain",
                "finance.cn_stock",
                "--zone",
                "cn",
                "--max_results",
                "5",
            ],
            f"{ts_code}_{BASE_DATE}_日线估值原始返回.md",
        )
        item = parse_first_json(text)
        if not item or str(item.get("trade_date")) != BASE_DATE:
            item = MARKET_FALLBACK[ts_code]
        raw_bundle[ts_code] = item
        item = dict(item)
        item["公司"] = info["name"]
        item["总市值_元"] = safe_float(item.get("total_mv")) * 10000
        item["流通市值_元"] = safe_float(item.get("circ_mv")) * 10000
        rows.append(item)

    (RAW_DIR / f"A股日线估值_{BASE_DATE}.json").write_text(
        json.dumps(raw_bundle, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    df = pd.DataFrame(rows)
    df.to_csv(RAW_DIR / f"A股日线估值_{BASE_DATE}.csv", index=False, encoding="utf-8-sig")
    return df


def load_financial_sheets() -> dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(FIN_XLSX)
    data: dict[str, pd.DataFrame] = {}
    for sheet in xls.sheet_names:
        df = pd.read_excel(FIN_XLSX, sheet_name=sheet)
        if "公司" in df.columns and "年份" in df.columns and not df.empty:
            name = str(df["公司"].dropna().iloc[0])
            if name in {v["name"] for v in COMPANIES.values()}:
                data[name] = df
    return data


def load_raw_statement(company_dir: str) -> pd.DataFrame:
    csv_path = next((RAW_STATEMENT_DIR / company_dir).glob("*.csv"))
    return pd.read_csv(csv_path)


def first_by_year(raw: pd.DataFrame, year: int, field: str) -> float:
    if field not in raw.columns:
        return 0.0
    sub = raw[raw["年份"] == year][field].dropna()
    return safe_float(sub.iloc[0]) if not sub.empty else 0.0


def build_company_metrics(fin: dict[str, pd.DataFrame], market: pd.DataFrame) -> pd.DataFrame:
    rows = []
    market_by_code = {r["ts_code"]: r for _, r in market.iterrows()}
    for ts_code, info in COMPANIES.items():
        name = info["name"]
        df = fin[name].copy()
        latest = df[df["年份"] == 2025].iloc[0]
        raw = load_raw_statement(info["raw_dir"])
        da = first_by_year(raw, 2025, "FA_IR_DEPR") + first_by_year(raw, 2025, "IA_AMORTIZE")
        tax = first_by_year(raw, 2025, "INCOME_TAX")
        total_profit = first_by_year(raw, 2025, "TOTAL_PROFIT")
        tax_rate = div(tax, total_profit) or 0.15
        share_capital = first_by_year(raw, 2025, "SHARE_CAPITAL")
        eps = first_by_year(raw, 2025, "BASIC_EPS")
        dividend_cash = first_by_year(raw, 2025, "ASSIGN_DIVIDEND_PORFIT")
        mkt = market_by_code[ts_code]
        market_cap = safe_float(mkt["总市值_元"])
        debt = safe_float(latest["有息负债"])
        quasi_cash = safe_float(latest["准货币资金"])
        net_debt = debt - quasi_cash
        ebit = safe_float(latest["营业利润"])
        ebitda = ebit + da
        ev = market_cap + net_debt
        rows.append(
            {
                "代码": ts_code,
                "公司": name,
                "收盘价": safe_float(mkt["close"]),
                "总市值": market_cap,
                "PE_TTM": safe_float(mkt["pe_ttm"]),
                "PE_LYR": safe_float(mkt["pe"]),
                "PB": safe_float(mkt["pb"]),
                "PS_TTM": safe_float(mkt["ps_ttm"]),
                "股息率_TTM": safe_float(mkt["dv_ttm"]) / 100,
                "营业收入": safe_float(latest["营业收入"]),
                "营业收入增速": safe_float(latest["营业收入增长率"]) / 100,
                "营业利润": ebit,
                "归母净利润": safe_float(latest["归母净利润"]),
                "归母权益": safe_float(latest["归母所有者权益"]),
                "ROE": safe_float(latest["ROE"]) / 100,
                "经营现金流": safe_float(latest["经营活动现金流量净额"]),
                "CapEx": safe_float(latest["购建长期资产支付现金"]),
                "D&A": da,
                "EBITDA": ebitda,
                "有息负债": debt,
                "准货币资金": quasi_cash,
                "净债务": net_debt,
                "EV": ev,
                "EV_EBITDA": ev / ebitda if ebitda else None,
                "有效税率": tax_rate,
                "股本": share_capital,
                "EPS": eps,
                "现金分红": dividend_cash,
            }
        )
    return pd.DataFrame(rows)


@dataclass
class DcfResult:
    hist: pd.DataFrame
    forecast: pd.DataFrame
    summary: dict[str, float]
    scenarios: pd.DataFrame
    sensitivity_wacc_g: pd.DataFrame
    sensitivity_growth_margin: pd.DataFrame


@dataclass
class RimResult:
    inputs: dict[str, float | str]
    schedule: pd.DataFrame
    sensitivity: pd.DataFrame
    summary: dict[str, float]


def build_dcf(fin: dict[str, pd.DataFrame], metrics: pd.DataFrame) -> DcfResult:
    gree = fin["格力电器"].copy()
    raw = load_raw_statement("格力电器")
    hist_rows = []
    for year in YEARS:
        row = gree[gree["年份"] == year].iloc[0]
        da = first_by_year(raw, year, "FA_IR_DEPR") + first_by_year(raw, year, "IA_AMORTIZE")
        income_tax = first_by_year(raw, year, "INCOME_TAX")
        total_profit = first_by_year(raw, year, "TOTAL_PROFIT")
        tax_rate = div(income_tax, total_profit) or 0.15
        revenue = safe_float(row["营业收入"])
        ebit = safe_float(row["营业利润"])
        nwc = safe_float(row["应收预付"]) + safe_float(row["存货"]) - safe_float(row["应付预收"])
        prev_nwc = None
        if year - 1 in list(gree["年份"]):
            prev = gree[gree["年份"] == year - 1]
            if not prev.empty:
                prev_row = prev.iloc[0]
                prev_nwc = (
                    safe_float(prev_row["应收预付"])
                    + safe_float(prev_row["存货"])
                    - safe_float(prev_row["应付预收"])
                )
        delta_nwc = 0.0 if prev_nwc is None else nwc - prev_nwc
        fcff = ebit * (1 - tax_rate) + da - safe_float(row["购建长期资产支付现金"]) - delta_nwc
        hist_rows.append(
            {
                "年份": year,
                "营业收入": revenue,
                "收入增速": safe_float(row["营业收入增长率"]) / 100 if year != 2020 else np.nan,
                "EBIT": ebit,
                "EBIT率": div(ebit, revenue),
                "D&A": da,
                "CapEx": safe_float(row["购建长期资产支付现金"]),
                "营运资本": nwc,
                "营运资本增加": delta_nwc,
                "FCFF": fcff,
                "FCFF率": div(fcff, revenue),
                "有效税率": tax_rate,
            }
        )
    hist = pd.DataFrame(hist_rows)

    gree_metrics = metrics[metrics["公司"] == "格力电器"].iloc[0]
    revenue = hist.iloc[-1]["营业收入"]
    assumptions = {
        "growth": [-0.020, 0.000, 0.005, 0.010, 0.010],
        "ebit_margin": [0.190, 0.190, 0.192, 0.194, 0.195],
        "tax_rate": min(max(hist["有效税率"].tail(3).mean(), 0.14), 0.18),
        "da_pct": min(max((hist["D&A"] / hist["营业收入"]).tail(3).mean(), 0.025), 0.035),
        "capex_pct": min(max((hist["CapEx"] / hist["营业收入"]).tail(3).mean(), 0.010), 0.020),
        "nwc_pct_delta_rev": -0.02,
        "risk_free": 0.0185,
        "beta": 1.10,
        "erp": 0.0625,
        "pretax_debt_cost": 0.025,
        "terminal_growth": 0.012,
    }
    cost_equity = assumptions["risk_free"] + assumptions["beta"] * assumptions["erp"]
    after_tax_debt = assumptions["pretax_debt_cost"] * (1 - assumptions["tax_rate"])
    market_cap = safe_float(gree_metrics["总市值"])
    debt = safe_float(gree_metrics["有息负债"])
    quasi_cash = safe_float(gree_metrics["准货币资金"])
    net_debt = debt - quasi_cash
    gross_capital = market_cap + debt
    equity_weight = market_cap / gross_capital
    debt_weight = debt / gross_capital
    wacc = cost_equity if net_debt < 0 else cost_equity * equity_weight + after_tax_debt * debt_weight

    f_rows = []
    prev_rev = revenue
    for i, year in enumerate(FORECAST_YEARS):
        rev = prev_rev * (1 + assumptions["growth"][i])
        ebit = rev * assumptions["ebit_margin"][i]
        nopat = ebit * (1 - assumptions["tax_rate"])
        da = rev * assumptions["da_pct"]
        capex = rev * assumptions["capex_pct"]
        delta_nwc = (rev - prev_rev) * assumptions["nwc_pct_delta_rev"]
        fcff = nopat + da - capex - delta_nwc
        discount_period = i + 0.5
        discount_factor = 1 / ((1 + wacc) ** discount_period)
        f_rows.append(
            {
                "年份": year,
                "营业收入": rev,
                "收入增速": assumptions["growth"][i],
                "EBIT率": assumptions["ebit_margin"][i],
                "EBIT": ebit,
                "NOPAT": nopat,
                "D&A": da,
                "CapEx": capex,
                "营运资本增加": delta_nwc,
                "FCFF": fcff,
                "折现期": discount_period,
                "折现因子": discount_factor,
                "FCFF现值": fcff * discount_factor,
            }
        )
        prev_rev = rev
    forecast = pd.DataFrame(f_rows)
    terminal_fcf = forecast.iloc[-1]["FCFF"] * (1 + assumptions["terminal_growth"])
    terminal_value = terminal_fcf / (wacc - assumptions["terminal_growth"])
    pv_terminal = terminal_value / ((1 + wacc) ** 4.5)
    pv_fcf = forecast["FCFF现值"].sum()
    ev = pv_fcf + pv_terminal
    equity_value = ev - net_debt
    shares = safe_float(gree_metrics["股本"])
    implied_price = equity_value / shares
    current_price = safe_float(gree_metrics["收盘价"])
    summary = {
        **assumptions,
        "cost_equity": cost_equity,
        "after_tax_debt": after_tax_debt,
        "equity_weight": equity_weight,
        "debt_weight": debt_weight,
        "wacc": wacc,
        "terminal_fcf": terminal_fcf,
        "terminal_value": terminal_value,
        "pv_terminal": pv_terminal,
        "pv_fcf": pv_fcf,
        "enterprise_value": ev,
        "net_debt": net_debt,
        "equity_value": equity_value,
        "shares": shares,
        "implied_price": implied_price,
        "current_price": current_price,
        "upside": implied_price / current_price - 1,
        "terminal_value_pct_ev": pv_terminal / ev,
    }

    def scenario_price(
        growths: list[float],
        margins: list[float],
        scenario_wacc: float,
        terminal_g: float,
    ) -> tuple[float, float, float]:
        prev = revenue
        scenario_pv = 0.0
        scenario_fcfs: list[float] = []
        for i, (gr, mg) in enumerate(zip(growths, margins)):
            rev_next = prev * (1 + gr)
            ebit_next = rev_next * mg
            fcf_next = (
                ebit_next * (1 - assumptions["tax_rate"])
                + rev_next * assumptions["da_pct"]
                - rev_next * assumptions["capex_pct"]
                - (rev_next - prev) * assumptions["nwc_pct_delta_rev"]
            )
            scenario_fcfs.append(fcf_next)
            scenario_pv += fcf_next / ((1 + scenario_wacc) ** (i + 0.5))
            prev = rev_next
        scenario_tv = scenario_fcfs[-1] * (1 + terminal_g) / (scenario_wacc - terminal_g)
        scenario_pv_tv = scenario_tv / ((1 + scenario_wacc) ** 4.5)
        scenario_ev = scenario_pv + scenario_pv_tv
        scenario_price_value = (scenario_ev - net_debt) / shares
        return scenario_price_value, scenario_pv_tv / scenario_ev, scenario_ev / safe_float(gree_metrics["EBITDA"])

    scenario_specs = [
        {
            "情景": "悲观情景",
            "收入假设": "-4.0%/-1.0%/0.0%/0.5%/0.5%",
            "EBIT率假设": "18.0%-19.0%",
            "WACC": 0.095,
            "永续增长率": 0.010,
            "growths": [-0.040, -0.010, 0.000, 0.005, 0.005],
            "margins": [0.180, 0.182, 0.185, 0.188, 0.190],
        },
        {
            "情景": "审慎基准",
            "收入假设": "-2.0%/0.0%/0.5%/1.0%/1.0%",
            "EBIT率假设": "19.0%-19.5%",
            "WACC": wacc,
            "永续增长率": assumptions["terminal_growth"],
            "growths": assumptions["growth"],
            "margins": assumptions["ebit_margin"],
        },
        {
            "情景": "乐观情景",
            "收入假设": "0.0%/0.5%/1.0%/1.5%/1.5%",
            "EBIT率假设": "19.5%-20.0%",
            "WACC": 0.0815,
            "永续增长率": 0.015,
            "growths": [0.000, 0.005, 0.010, 0.015, 0.015],
            "margins": [0.195, 0.197, 0.198, 0.199, 0.200],
        },
    ]
    scenario_rows = []
    for spec in scenario_specs:
        price_value, tv_pct, ev_ebitda = scenario_price(
            spec["growths"], spec["margins"], spec["WACC"], spec["永续增长率"]
        )
        scenario_rows.append(
            {
                "情景": spec["情景"],
                "收入假设": spec["收入假设"],
                "EBIT率假设": spec["EBIT率假设"],
                "WACC": spec["WACC"],
                "永续增长率": spec["永续增长率"],
                "每股价值": price_value,
                "较年末股价空间": price_value / current_price - 1,
                "终值现值占EV": tv_pct,
                "隐含EV/EBITDA": ev_ebitda,
            }
        )
    scenarios = pd.DataFrame(scenario_rows)

    wacc_axis = [wacc - 0.01, wacc - 0.005, wacc, wacc + 0.005, wacc + 0.01]
    g_axis = [0.006, 0.009, assumptions["terminal_growth"], 0.015, 0.018]
    sens_rows = []
    for rw in wacc_axis:
        row = {"WACC": rw}
        for tg in g_axis:
            tv = forecast.iloc[-1]["FCFF"] * (1 + tg) / (rw - tg)
            pv_tv = tv / ((1 + rw) ** 4.5)
            pv = sum(f / ((1 + rw) ** p) for f, p in zip(forecast["FCFF"], forecast["折现期"]))
            row[f"g={tg:.1%}"] = (pv + pv_tv - net_debt) / shares
        sens_rows.append(row)
    sensitivity_wacc_g = pd.DataFrame(sens_rows)

    growth_axis = [-0.020, -0.005, 0.005, 0.015, 0.025]
    margin_axis = [0.180, 0.190, 0.195, 0.200, 0.208]
    gm_rows = []
    for mg in margin_axis:
        row = {"EBIT率": mg}
        for gr in growth_axis:
            rev = revenue
            pv = 0.0
            fcfs = []
            for i in range(5):
                rev_next = rev * (1 + gr)
                ebit = rev_next * mg
                fcf = ebit * (1 - assumptions["tax_rate"]) + rev_next * assumptions["da_pct"] - rev_next * assumptions["capex_pct"] - (rev_next - rev) * assumptions["nwc_pct_delta_rev"]
                fcfs.append(fcf)
                pv += fcf / ((1 + wacc) ** (i + 0.5))
                rev = rev_next
            tv = fcfs[-1] * (1 + assumptions["terminal_growth"]) / (wacc - assumptions["terminal_growth"])
            row[f"收入CAGR={gr:.1%}"] = (pv + tv / ((1 + wacc) ** 4.5) - net_debt) / shares
        gm_rows.append(row)
    sensitivity_growth_margin = pd.DataFrame(gm_rows)
    return DcfResult(hist, forecast, summary, scenarios, sensitivity_wacc_g, sensitivity_growth_margin)


def relative_valuation(metrics: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, float]]:
    peers = metrics[metrics["公司"].isin(["美的集团", "海信家电"])].copy()
    gree = metrics[metrics["公司"] == "格力电器"].iloc[0]
    peer_median_pe = peers["PE_TTM"].median()
    peer_median_pb = peers["PB"].median()
    peer_median_ev_ebitda = peers["EV_EBITDA"].median()
    target_pe = min(peer_median_pe * 0.85, 10.0)
    target_pb = min(peer_median_pb * 0.85, 2.0)
    target_ev_ebitda = min(peer_median_ev_ebitda * 0.85, 7.0)
    eps_price = target_pe * gree["EPS"]
    bps_price = target_pb * (gree["归母权益"] / gree["股本"])
    ev_value = target_ev_ebitda * gree["EBITDA"]
    ev_price = (ev_value - gree["净债务"]) / gree["股本"]
    div_target_price = (gree["现金分红"] / gree["股本"]) / 0.065
    prices = [eps_price, bps_price, ev_price, div_target_price]
    weights = [0.35, 0.25, 0.25, 0.15]
    weighted_price = sum(p * w for p, w in zip(prices, weights))
    summary = {
        "peer_median_pe": peer_median_pe,
        "peer_median_pb": peer_median_pb,
        "peer_median_ev_ebitda": peer_median_ev_ebitda,
        "target_pe": target_pe,
        "target_pb": target_pb,
        "target_ev_ebitda": target_ev_ebitda,
        "eps_price": eps_price,
        "bps_price": bps_price,
        "ev_price": ev_price,
        "div_target_price": div_target_price,
        "weighted_price": weighted_price,
        "relative_upside": weighted_price / gree["收盘价"] - 1,
    }
    return metrics, summary


def write_rim_raw_record() -> None:
    text = "\n".join(
        [
            "# RIM一致预期录入记录",
            "",
            "更新日期：2026-05-22",
            "",
            "## 数据口径",
            "",
            "- 数据来自用户提供的公开一致预期查询结果截图。",
            "- 估值报告统一采用 2025 年末 / 2025 年报基准口径；一致预期用于 RIM 显性期 EPS 输入。",
            "",
            "## 录入数据",
            "",
            "| 指标 | 2026E | 2027E | 2028E |",
            "|---|---:|---:|---:|",
            "| 预测每股收益 EPS（元） | 5.42 | 5.70 | 6.01 |",
            "| 预测净利润增长率 | 4.67% | 5.23% | 5.42% |",
            "| 预测净利润（亿元） | 303.59 | 319.47 | 336.78 |",
            "| 预测营业收入增长率 | 4.49% | 4.14% | 3.75% |",
            "| 预测营业收入（亿元） | 1,780.96 | 1,854.62 | 1,924.26 |",
            "| 预测市盈率 | 7.15 | 6.79 | 6.44 |",
            "| 预测 PEG | 1.53 | 1.30 | 1.19 |",
            "",
            "## RIM使用字段",
            "",
            "- FY1 EPS：2026E EPS = 5.42 元。",
            "- FY2 EPS：2027E EPS = 5.70 元。",
            "- FY3 EPS：2028E EPS = 6.01 元。",
            "- Ltg 初始锚：2028E EPS / 2027E EPS - 1 = 5.44%。",
        ]
    )
    (RAW_DIR / "i问财_RIM一致预期录入记录.md").write_text(text, encoding="utf-8")


def build_rim(metrics: pd.DataFrame) -> RimResult:
    gree = metrics[metrics["公司"] == "格力电器"].iloc[0]
    current_price = safe_float(gree["收盘价"])
    shares = safe_float(gree["股本"])
    bvps = safe_float(gree["归母权益"]) / shares
    current_eps = 5.20
    dividend_per_share = 3.00
    payout_ratio = dividend_per_share / current_eps
    fy1_eps = 5.42
    fy2_eps = 5.70
    fy3_eps = 6.01
    ltg = fy3_eps / fy2_eps - 1
    discount_rate = 0.10
    current_fiscal_month = 12
    target_terminal_eps_growth = 0.08

    def run_model(target_roe: float, r: float = discount_rate) -> tuple[pd.DataFrame, dict[str, float]]:
        years = list(range(2026, 2038))
        eps: list[float | None] = [None] * 12
        eps[0], eps[1], eps[2] = fy1_eps, fy2_eps, fy3_eps
        for i in range(3, 7):
            eps[i] = float(eps[i - 1]) * (1 + ltg)
        beginning_bv: list[float | None] = [None] * 12
        beginning_bv[0] = bvps
        for i in range(1, 7):
            beginning_bv[i] = float(beginning_bv[i - 1]) + float(eps[i - 1]) * (1 - payout_ratio)
        roe: list[float | None] = [None] * 12
        roe[0] = float(eps[0]) / float(beginning_bv[0])
        for i in range(1, 7):
            roe[i] = float(eps[i]) / float(beginning_bv[i])
        for i in range(7, 12):
            roe[i] = float(roe[i - 1]) + (target_roe - float(roe[6])) / 5
        abnormal_roe = [float(x) - r for x in roe]
        bv_growth = [0.0] * 12
        for i in range(1, 12):
            bv_growth[i] = float(roe[i - 1]) * (1 - payout_ratio)
        compounded_growth = [1.0] * 12
        for i in range(1, 12):
            compounded_growth[i] = compounded_growth[i - 1] * (1 + bv_growth[i])
        growth_aroe = [compounded_growth[i] * abnormal_roe[i] for i in range(12)]
        discount_factor = [0.0] * 12
        discount_factor[0] = 1 + r
        for i in range(1, 12):
            discount_factor[i] = discount_factor[i - 1] * (1 + r)
        add_pb = [growth_aroe[i] / discount_factor[i] for i in range(12)]
        cum_pb: list[float] = []
        total = 1.0
        for item in add_pb:
            total += item
            cum_pb.append(total)
        perpetuity_pb = [growth_aroe[i] / r / discount_factor[i] for i in range(12)]
        total_pb = [cum_pb[i] + perpetuity_pb[i] for i in range(12)]
        implied_price = [
            total_pb[i] * bvps * (1 + r * current_fiscal_month / 12)
            for i in range(12)
        ]
        check_bv: list[float] = [0.0] * 12
        implied_eps: list[float] = [0.0] * 12
        implied_eps_growth: list[float | None] = [None] * 12
        check_bv[0] = bvps
        implied_eps[0] = float(eps[0])
        for i in range(1, 12):
            check_bv[i] = check_bv[i - 1] * (1 + float(roe[i - 1]) * (1 - payout_ratio))
            implied_eps[i] = check_bv[i] * float(roe[i])
            implied_eps_growth[i] = implied_eps[i] / implied_eps[i - 1] - 1
        rows = []
        for i, year in enumerate(years):
            rows.append(
                {
                    "年份": year,
                    "EPS": eps[i],
                    "期初BVPS": beginning_bv[i],
                    "ROE": roe[i],
                    "超额ROE": abnormal_roe[i],
                    "BV增长率": bv_growth[i],
                    "复合增长因子": compounded_growth[i],
                    "growth_AROE": growth_aroe[i],
                    "折现因子": discount_factor[i],
                    "新增P/B": add_pb[i],
                    "累计P/B": cum_pb[i],
                    "永续P/B": perpetuity_pb[i],
                    "总P/B": total_pb[i],
                    "隐含价格": implied_price[i],
                    "校验BVPS": check_bv[i],
                    "校验EPS": implied_eps[i],
                    "隐含EPS增速": implied_eps_growth[i],
                }
            )
        summary = {
            "target_roe": target_roe,
            "discount_rate": r,
            "implied_price": implied_price[-1],
            "actual_price": current_price,
            "upside": implied_price[-1] / current_price - 1,
            "terminal_implied_eps_growth": float(implied_eps_growth[-1]),
            "final_pb": total_pb[-1],
            "initial_bvps": bvps,
        }
        return pd.DataFrame(rows), summary

    lo, hi = 0.05, 0.30
    for _ in range(80):
        mid = (lo + hi) / 2
        _, test_summary = run_model(mid)
        if test_summary["terminal_implied_eps_growth"] < target_terminal_eps_growth:
            lo = mid
        else:
            hi = mid
    target_roe = (lo + hi) / 2
    schedule, summary = run_model(target_roe)

    sensitivity_rows = []
    target_axis = [0.16, 0.17, target_roe, 0.19, 0.20]
    rate_axis = [0.08, 0.09, 0.10, 0.11, 0.12]
    for r_value in rate_axis:
        rec: dict[str, float | str] = {"折现率": r_value}
        for target in target_axis:
            _, temp = run_model(target, r_value)
            rec[f"TargetROE={target:.1%}"] = temp["implied_price"]
        sensitivity_rows.append(rec)

    inputs = {
        "company": "格力电器",
        "ticker": "000651.SZ",
        "base_date": "2025-12-31",
        "current_price": current_price,
        "bvps": bvps,
        "current_eps": current_eps,
        "fy1_eps": fy1_eps,
        "fy2_eps": fy2_eps,
        "fy3_eps": fy3_eps,
        "ltg": ltg,
        "discount_rate": discount_rate,
        "payout_ratio": payout_ratio,
        "dividend_per_share": dividend_per_share,
        "shares": shares,
        "parent_equity": safe_float(gree["归母权益"]),
        "dividend_yield": dividend_per_share / current_price,
        "next_fiscal_year": 2026,
        "current_fiscal_month": current_fiscal_month,
        "target_roe": target_roe,
        "target_terminal_eps_growth": target_terminal_eps_growth,
        "forecast_revenue_2026": 1780.96,
        "forecast_revenue_2027": 1854.62,
        "forecast_revenue_2028": 1924.26,
        "forecast_profit_2026": 303.59,
        "forecast_profit_2027": 319.47,
        "forecast_profit_2028": 336.78,
    }
    return RimResult(inputs, schedule, pd.DataFrame(sensitivity_rows), summary)


def setup_matplotlib() -> None:
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "Arial Unicode MS"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.dpi"] = 160


def save_charts(dcf: DcfResult, metrics: pd.DataFrame, rel: dict[str, float]) -> dict[str, Path]:
    setup_matplotlib()
    paths: dict[str, Path] = {}

    p = VALUATION_CHART_DIR / "01_历史收入与FCFF.png"
    fig, ax1 = plt.subplots(figsize=(7.2, 4.0))
    ax1.bar(dcf.hist["年份"], dcf.hist["营业收入"] / 1e8, color="#7FB3D5", label="营业收入")
    ax1.set_ylabel("营业收入（亿元）")
    ax2 = ax1.twinx()
    ax2.plot(dcf.hist["年份"], dcf.hist["FCFF"] / 1e8, color="#C0392B", marker="o", label="FCFF")
    ax2.set_ylabel("FCFF（亿元）")
    ax1.set_title("格力电器历史收入与自由现金流")
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["历史收入与FCFF"] = p

    p = VALUATION_CHART_DIR / "02_DCF估值桥.png"
    bridge = pd.Series(
        {
            "显性期FCFF现值": dcf.summary["pv_fcf"] / 1e8,
            "终值现值": dcf.summary["pv_terminal"] / 1e8,
            "净现金调整": -dcf.summary["net_debt"] / 1e8,
            "股权价值": dcf.summary["equity_value"] / 1e8,
        }
    )
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    colors = ["#7FB3D5", "#2874A6", "#58D68D", "#1F4E79"]
    ax.bar(bridge.index, bridge.values, color=colors)
    ax.set_ylabel("亿元")
    ax.set_title("DCF 估值构成")
    ax.tick_params(axis="x", rotation=18)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["DCF估值桥"] = p

    p = VALUATION_CHART_DIR / "03_WACC终值增长敏感性.png"
    sens = dcf.sensitivity_wacc_g.set_index("WACC")
    fig, ax = plt.subplots(figsize=(7.0, 4.6))
    im = ax.imshow(sens.values, cmap="RdYlGn", aspect="auto")
    ax.set_xticks(range(sens.shape[1]), sens.columns)
    ax.set_yticks(range(sens.shape[0]), [f"{x:.1%}" for x in sens.index])
    ax.set_xlabel("永续增长率")
    ax.set_ylabel("WACC")
    ax.set_title("每股价值敏感性（元）")
    for i in range(sens.shape[0]):
        for j in range(sens.shape[1]):
            ax.text(j, i, f"{sens.values[i, j]:.1f}", ha="center", va="center", fontsize=9)
    fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["敏感性"] = p

    p = VALUATION_CHART_DIR / "04_同业估值倍数.png"
    fig, axes = plt.subplots(1, 2, figsize=(8.0, 4.0))
    axes[0].bar(metrics["公司"], metrics["PE_TTM"], color="#7FB3D5")
    axes[0].set_title("PE TTM")
    axes[0].tick_params(axis="x", rotation=20)
    axes[1].bar(metrics["公司"], metrics["PB"], color="#58D68D")
    axes[1].set_title("PB")
    axes[1].tick_params(axis="x", rotation=20)
    fig.suptitle("2025 年末同业估值对比")
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["同业估值倍数"] = p

    p = VALUATION_CHART_DIR / "05_相对估值结果.png"
    result = pd.Series(
        {
            "PE": rel["eps_price"],
            "PB": rel["bps_price"],
            "EV/EBITDA": rel["ev_price"],
            "股息率": rel["div_target_price"],
            "加权结论": rel["weighted_price"],
            "年末股价": float(metrics.loc[metrics["公司"] == "格力电器", "收盘价"].iloc[0]),
        }
    )
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    ax.bar(result.index, result.values, color=["#7FB3D5", "#58D68D", "#F5B041", "#AF7AC5", "#1F4E79", "#BFC9CA"])
    ax.set_ylabel("元/股")
    ax.set_title("相对估值方法结果")
    ax.tick_params(axis="x", rotation=18)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["相对估值结果"] = p
    return paths


def save_rim_charts(rim: RimResult) -> dict[str, Path]:
    setup_matplotlib()
    paths: dict[str, Path] = {}

    p = VALUATION_CHART_DIR / "06_RIM隐含价格路径.png"
    fig, ax = plt.subplots(figsize=(7.4, 4.0))
    ax.plot(rim.schedule["年份"], rim.schedule["隐含价格"], color="#1F4E79", marker="o", label="RIM隐含价格")
    ax.axhline(rim.summary["actual_price"], color="#C0392B", linestyle="--", linewidth=1.4, label="2025年末股价")
    ax.set_ylabel("元/股")
    ax.set_title("RIM 隐含价格路径")
    ax.legend()
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["RIM隐含价格路径"] = p

    p = VALUATION_CHART_DIR / "07_RIM敏感性.png"
    sens = rim.sensitivity.set_index("折现率")
    fig, ax = plt.subplots(figsize=(7.0, 4.6))
    im = ax.imshow(sens.values, cmap="RdYlGn", aspect="auto")
    ax.set_xticks(range(sens.shape[1]), sens.columns, rotation=15)
    ax.set_yticks(range(sens.shape[0]), [f"{x:.1%}" for x in sens.index])
    ax.set_xlabel("稳态ROE")
    ax.set_ylabel("折现率")
    ax.set_title("RIM 每股价值敏感性（元）")
    for i in range(sens.shape[0]):
        for j in range(sens.shape[1]):
            ax.text(j, i, f"{sens.values[i, j]:.1f}", ha="center", va="center", fontsize=8)
    fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    fig.tight_layout()
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    paths["RIM敏感性"] = p
    return paths


def write_chart_data(dcf: DcfResult, metrics: pd.DataFrame, rel: dict[str, float], rim: RimResult) -> None:
    rel_df = pd.DataFrame([{"方法": k, "每股价值": v} for k, v in {
        "PE": rel["eps_price"],
        "PB": rel["bps_price"],
        "EV/EBITDA": rel["ev_price"],
        "股息率": rel["div_target_price"],
        "加权结论": rel["weighted_price"],
    }.items()])
    with pd.ExcelWriter(OUT_CHART_DATA, engine="openpyxl") as writer:
        dcf.hist.to_excel(writer, sheet_name="DCF历史FCFF", index=False)
        dcf.forecast.to_excel(writer, sheet_name="DCF预测FCFF", index=False)
        pd.DataFrame([dcf.summary]).to_excel(writer, sheet_name="DCF摘要", index=False)
        dcf.scenarios.to_excel(writer, sheet_name="DCF情景分析", index=False)
        dcf.sensitivity_wacc_g.to_excel(writer, sheet_name="WACC_g敏感性", index=False)
        dcf.sensitivity_growth_margin.to_excel(writer, sheet_name="增长_利润率敏感性", index=False)
        metrics.to_excel(writer, sheet_name="同业估值", index=False)
        rel_df.to_excel(writer, sheet_name="相对估值结果", index=False)
        pd.DataFrame([rim.inputs | rim.summary]).to_excel(writer, sheet_name="RIM输入摘要", index=False)
        rim.schedule.to_excel(writer, sheet_name="RIM预测表", index=False)
        rim.sensitivity.to_excel(writer, sheet_name="RIM敏感性", index=False)


def style_excel_header(ws, row: int, col_start: int, col_end: int, title: str) -> None:
    ws.cell(row, col_start, title)
    ws.merge_cells(start_row=row, start_column=col_start, end_row=row, end_column=col_end)
    for c in range(col_start, col_end + 1):
        cell = ws.cell(row, c)
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.font = Font(name="微软雅黑", color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")


def write_dcf_model(dcf: DcfResult, metrics: pd.DataFrame) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "DCF"
    wacc_ws = wb.create_sheet("WACC")
    blue_font = Font(name="微软雅黑", color="0000FF")
    black_font = Font(name="微软雅黑", color="000000")
    green_font = Font(name="微软雅黑", color="008000")
    input_fill = PatternFill("solid", fgColor="F2F2F2")
    output_fill = PatternFill("solid", fgColor="BDD7EE")
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "格力电器 DCF 估值模型"
    ws["A2"] = "Ticker: 000651.SZ | 基准日: 2025-12-31 | 单位: 百万元人民币"
    ws["A1"].font = Font(name="微软雅黑", size=16, bold=True, color="1F4E79")
    ws["A2"].font = Font(name="微软雅黑", size=10, color="666666")

    style_excel_header(ws, 4, 1, 7, "市场数据与核心输入")
    inputs = [
        ("当前股价", dcf.summary["current_price"], "公开行情数据, 2025-12-31"),
        ("总股本（百万股）", dcf.summary["shares"] / 1e6, "东方财富三大表结构化数据, 2025年报"),
        ("有息负债", metrics.loc[metrics["公司"] == "格力电器", "有息负债"].iloc[0] / 1e6, "东方财富三大表结构化数据, 2025年报"),
        ("准货币资金", metrics.loc[metrics["公司"] == "格力电器", "准货币资金"].iloc[0] / 1e6, "年报附注拆分及东方财富三大表, 2025年报"),
        ("净债务", dcf.summary["net_debt"] / 1e6, "有息负债 - 准货币资金"),
        ("无风险利率", dcf.summary["risk_free"], "2025年末10年期国债收益率1.85%"),
        ("Beta", dcf.summary["beta"], "估值假设：成熟白电龙头低波动属性"),
        ("权益风险溢价", dcf.summary["erp"], "估值假设：A股长期权益风险溢价"),
        ("税前债务成本", dcf.summary["pretax_debt_cost"], "估值假设：年末利率环境与公司信用质量"),
        ("永续增长率", dcf.summary["terminal_growth"], "估值假设：成熟期名义增长"),
    ]
    for r, (label, value, source) in enumerate(inputs, start=5):
        ws.cell(r, 1, label)
        ws.cell(r, 2, value)
        ws.cell(r, 2).font = blue_font
        ws.cell(r, 2).fill = input_fill
        ws.cell(r, 2).comment = Comment(f"Source: {source}", "估值模型")
    ws["B10"].number_format = "0.0%"
    ws["B12"].number_format = "0.0%"
    ws["B13"].number_format = "0.0%"
    ws["B14"].number_format = "0.0%"

    style_excel_header(ws, 17, 1, 12, "历史与预测 FCFF")
    headers = ["项目", *[f"{y}A" for y in YEARS], *[f"{y}E" for y in FORECAST_YEARS]]
    for c, h in enumerate(headers, start=1):
        ws.cell(18, c, h)
        ws.cell(18, c).fill = header_fill
        ws.cell(18, c).font = Font(name="微软雅黑", bold=True)
    rows = [
        "营业收入",
        "收入增速",
        "EBIT率",
        "EBIT",
        "税率",
        "NOPAT",
        "D&A",
        "CapEx",
        "营运资本增加",
        "FCFF",
        "折现期",
        "折现因子",
        "FCFF现值",
    ]
    row_map = {}
    for r, item in enumerate(rows, start=19):
        row_map[item] = r
        ws.cell(r, 1, item)
    for i, y in enumerate(YEARS, start=2):
        h = dcf.hist[dcf.hist["年份"] == y].iloc[0]
        values = [
            h["营业收入"] / 1e6,
            h["收入增速"],
            h["EBIT率"],
            h["EBIT"] / 1e6,
            h["有效税率"],
            h["EBIT"] * (1 - h["有效税率"]) / 1e6,
            h["D&A"] / 1e6,
            h["CapEx"] / 1e6,
            h["营运资本增加"] / 1e6,
            h["FCFF"] / 1e6,
            None,
            None,
            None,
        ]
        for rr, val in zip(range(19, 32), values):
            ws.cell(rr, i, val)
            ws.cell(rr, i).font = blue_font
    for j, y in enumerate(FORECAST_YEARS, start=8):
        f = dcf.forecast[dcf.forecast["年份"] == y].iloc[0]
        prev_col = get_column_letter(j - 1)
        col = get_column_letter(j)
        ws.cell(row_map["营业收入"], j, f"={prev_col}{row_map['营业收入']}*(1+{col}{row_map['收入增速']})")
        ws.cell(row_map["收入增速"], j, f["收入增速"])
        ws.cell(row_map["EBIT率"], j, f["EBIT率"])
        ws.cell(row_map["EBIT"], j, f"={col}{row_map['营业收入']}*{col}{row_map['EBIT率']}")
        ws.cell(row_map["税率"], j, dcf.summary["tax_rate"])
        ws.cell(row_map["NOPAT"], j, f"={col}{row_map['EBIT']}*(1-{col}{row_map['税率']})")
        ws.cell(row_map["D&A"], j, f"={col}{row_map['营业收入']}*{dcf.summary['da_pct']}")
        ws.cell(row_map["CapEx"], j, f"={col}{row_map['营业收入']}*{dcf.summary['capex_pct']}")
        ws.cell(row_map["营运资本增加"], j, f"=({col}{row_map['营业收入']}-{prev_col}{row_map['营业收入']})*{dcf.summary['nwc_pct_delta_rev']}")
        ws.cell(row_map["FCFF"], j, f"={col}{row_map['NOPAT']}+{col}{row_map['D&A']}-{col}{row_map['CapEx']}-{col}{row_map['营运资本增加']}")
        ws.cell(row_map["折现期"], j, f["折现期"])
        ws.cell(row_map["折现因子"], j, f"=1/(1+WACC!B18)^{col}{row_map['折现期']}")
        ws.cell(row_map["FCFF现值"], j, f"={col}{row_map['FCFF']}*{col}{row_map['折现因子']}")
        for rr in [row_map["收入增速"], row_map["EBIT率"], row_map["税率"]]:
            ws.cell(rr, j).font = blue_font
            ws.cell(rr, j).fill = input_fill
        for rr in [row_map["营业收入"], row_map["EBIT"], row_map["NOPAT"], row_map["D&A"], row_map["CapEx"], row_map["营运资本增加"], row_map["FCFF"], row_map["折现因子"], row_map["FCFF现值"]]:
            ws.cell(rr, j).font = black_font

    style_excel_header(ws, 34, 1, 4, "估值摘要")
    summary_rows = [
        ("显性期FCFF现值", f"=SUM(H31:L31)"),
        ("终值", f"=L28*(1+$B$14)/(WACC!$B$18-$B$14)"),
        ("终值现值", f"=B36/(1+WACC!$B$18)^4.5"),
        ("企业价值", "=B35+B37"),
        ("净债务", "=B9"),
        ("股权价值", "=B38-B39"),
        ("总股本（百万股）", "=B6"),
        ("DCF每股价值", "=B40/B41"),
        ("2025年末股价", "=B5"),
        ("隐含收益率", "=B42/B43-1"),
    ]
    for r, (label, formula) in enumerate(summary_rows, start=35):
        ws.cell(r, 1, label)
        ws.cell(r, 2, formula)
        ws.cell(r, 2).font = black_font
        if "价值" in label or "收益率" in label:
            ws.cell(r, 2).fill = output_fill

    style_excel_header(ws, 47, 1, 7, "WACC vs 永续增长敏感性（元/股）")
    wacc_axis = [dcf.summary["wacc"] - 0.01, dcf.summary["wacc"] - 0.005, dcf.summary["wacc"], dcf.summary["wacc"] + 0.005, dcf.summary["wacc"] + 0.01]
    g_axis = [0.006, 0.009, dcf.summary["terminal_growth"], 0.015, 0.018]
    ws.cell(48, 1, "WACC")
    ws.cell(48, 1).fill = header_fill
    for c, g_value in enumerate(g_axis, start=2):
        ws.cell(48, c, g_value)
        ws.cell(48, c).fill = header_fill
        ws.cell(48, c).number_format = "0.0%"
    for r_idx, wacc_value in enumerate(wacc_axis, start=49):
        ws.cell(r_idx, 1, wacc_value)
        ws.cell(r_idx, 1).fill = header_fill
        ws.cell(r_idx, 1).number_format = "0.0%"
        for c_idx in range(2, 7):
            col = get_column_letter(c_idx)
            pv_terms = "+".join(
                f"{get_column_letter(fc)}{row_map['FCFF']}/(1+$A{r_idx})^{get_column_letter(fc)}{row_map['折现期']}"
                for fc in range(8, 13)
            )
            terminal = f"{get_column_letter(12)}{row_map['FCFF']}*(1+{col}$48)/($A{r_idx}-{col}$48)/(1+$A{r_idx})^4.5"
            ws.cell(r_idx, c_idx, f"=({pv_terms}+{terminal}-$B$9)/$B$6")
    ws.conditional_formatting.add(
        "B49:F53",
        ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"),
    )
    ws["D51"].fill = output_fill

    wacc_ws["A1"] = "WACC 计算"
    wacc_ws["A1"].font = Font(name="微软雅黑", size=16, bold=True, color="1F4E79")
    wacc_rows = {
        3: ("无风险利率", "=DCF!B10"),
        4: ("Beta", "=DCF!B11"),
        5: ("权益风险溢价", "=DCF!B12"),
        6: ("权益成本", "=B3+B4*B5"),
        8: ("税前债务成本", "=DCF!B13"),
        9: ("税率", "=DCF!H23"),
        10: ("税后债务成本", "=B8*(1-B9)"),
        12: ("市值", "=DCF!B5*DCF!B6"),
        13: ("有息负债", "=DCF!B7"),
        14: ("权益权重", "=B12/(B12+B13)"),
        15: ("债务权重", "=B13/(B12+B13)"),
        18: ("WACC", "=IF(DCF!B9<0,B6,B14*B6+B15*B10)"),
    }
    for r, (label, value) in wacc_rows.items():
        wacc_ws.cell(r, 1, label)
        wacc_ws.cell(r, 2, value)
        wacc_ws.cell(r, 2).font = green_font
        if r in [3, 4, 5, 8, 9, 12, 13]:
            wacc_ws.cell(r, 2).fill = input_fill
        if r == 18:
            wacc_ws.cell(r, 2).fill = output_fill

    for sheet in [ws, wacc_ws]:
        for row in sheet.iter_rows():
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")
                if cell.font.name is None:
                    cell.font = Font(name="微软雅黑")
                if isinstance(cell.value, float):
                    cell.number_format = "0.0%" if abs(cell.value) < 1 else "#,##0.0"
        for col in range(1, sheet.max_column + 1):
            sheet.column_dimensions[get_column_letter(col)].width = 15
    wb.save(OUT_MODEL)


def write_rim_model(rim: RimResult) -> None:
    if not RIM_WIND_TEMPLATE.exists():
        raise FileNotFoundError(f"RIM Wind A股模板不存在：{RIM_WIND_TEMPLATE}")

    shutil.copyfile(RIM_WIND_TEMPLATE, OUT_RIM_MODEL)
    wb = load_workbook(OUT_RIM_MODEL)
    ws = wb["A股"] if "A股" in wb.sheetnames else wb.worksheets[0]
    ws.title = "A股"

    # A股页直接沿用 Wind A股模板母版，只替换输入区，保留模板行列、合并单元格、样式和公式结构。
    ws["A1"] = str(rim.inputs["ticker"]).split(".")[0]
    ws["A2"] = rim.inputs["company"]
    ws["E2"] = rim.inputs["fy1_eps"]
    ws["F2"] = rim.inputs["fy2_eps"]
    ws["G2"] = rim.inputs["fy3_eps"]
    ws["H2"] = rim.inputs["current_eps"]
    ws["I2"] = "=(G2/F2)-1"
    ws["I3"] = "=(G2/F2)-1"
    ws["I4"] = "=((G2/F2-1)+(F2/E2-1))/2"
    ws["E3"] = rim.inputs["bvps"]
    ws["E4"] = rim.inputs["discount_rate"]
    ws["E5"] = rim.inputs["payout_ratio"]
    ws["E6"] = rim.inputs["base_date"]
    ws["E7"] = "2025-12-31"
    ws["E8"] = rim.inputs["next_fiscal_year"]
    ws["E9"] = rim.inputs["current_fiscal_month"]
    ws["E10"] = rim.inputs["target_roe"]
    ws["E11"] = "白色家电"
    ws["R32"] = rim.summary["actual_price"]

    for name in ["取数表", "计算明细", "敏感性"]:
        if name in wb.sheetnames:
            del wb[name]
    input_ws = wb.create_sheet("取数表")
    detail_ws = wb.create_sheet("计算明细")
    sens_ws = wb.create_sheet("敏感性")

    blue_font = Font(name="微软雅黑", color="0000FF")
    black_font = Font(name="微软雅黑", color="000000")
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    input_fill = PatternFill("solid", fgColor="F2F2F2")
    output_fill = PatternFill("solid", fgColor="BDD7EE")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def write_section(sheet, start_row: int, title: str, headers: list[str], rows: list[list[Any]]) -> int:
        sheet.cell(start_row, 1, title)
        sheet.cell(start_row, 1).font = Font(name="微软雅黑", bold=True, size=12, color="1F4E79")
        for c, header in enumerate(headers, start=1):
            cell = sheet.cell(start_row + 1, c, header)
            cell.font = Font(name="微软雅黑", bold=True)
            cell.fill = header_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for r_idx, row in enumerate(rows, start=start_row + 2):
            for c_idx, value in enumerate(row, start=1):
                cell = sheet.cell(r_idx, c_idx, value)
                cell.font = blue_font if c_idx == 2 and isinstance(value, (int, float)) else black_font
                cell.fill = input_fill if c_idx == 2 else PatternFill(fill_type=None)
                cell.border = border
                cell.alignment = Alignment(vertical="center")
        return start_row + 3 + len(rows)

    next_row = write_section(
        input_ws,
        1,
        "基础事实口径",
        ["项目", "取值", "口径说明"],
        [
            ["股票代码", rim.inputs["ticker"], "A股上市公司代码"],
            ["股票简称", rim.inputs["company"], "公司简称"],
            ["估值基准日", rim.inputs["base_date"], "2025年末/2025年报基准口径"],
            ["2025年末股价", rim.inputs["current_price"], "年末收盘价，元/股"],
            ["2025年末BVPS", rim.inputs["bvps"], "归母所有者权益 / 总股本，元/股"],
            ["2025 EPS", rim.inputs["current_eps"], "2025年每股收益，元/股"],
        ],
    )
    next_row = write_section(
        input_ws,
        next_row,
        "公开一致预期",
        ["项目", "2026E", "2027E", "2028E"],
        [
            ["EPS（元/股）", rim.inputs["fy1_eps"], rim.inputs["fy2_eps"], rim.inputs["fy3_eps"]],
            ["营业收入（亿元）", rim.inputs["forecast_revenue_2026"], rim.inputs["forecast_revenue_2027"], rim.inputs["forecast_revenue_2028"]],
            ["归母净利润（亿元）", rim.inputs["forecast_profit_2026"], rim.inputs["forecast_profit_2027"], rim.inputs["forecast_profit_2028"]],
        ],
    )
    write_section(
        input_ws,
        next_row,
        "模型假设",
        ["参数", "取值", "设置说明"],
        [
            ["Ltg", rim.inputs["ltg"], "2028E EPS / 2027E EPS - 1"],
            ["折现率 r", rim.inputs["discount_rate"], "RIM折现率基准假设"],
            ["分红支付率 k", rim.inputs["payout_ratio"], "每股分红 / 2025 EPS"],
            ["稳态ROE", rim.inputs["target_roe"], "使终端隐含EPS增速接近8%的校验口径"],
        ],
    )

    detail_ws["A1"] = "RIM模型计算明细"
    detail_ws["A1"].font = Font(name="微软雅黑", bold=True, size=12, color="1F4E79")
    detail_headers = ["年份", "EPS", "期初BVPS", "ROE", "超额ROE", "BV增长率", "总P/B", "隐含价格", "隐含EPS增速"]
    for c, header in enumerate(detail_headers, start=1):
        cell = detail_ws.cell(2, c, header)
        cell.font = Font(name="微软雅黑", bold=True)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_idx, (_, rec) in enumerate(rim.schedule.iterrows(), start=3):
        values = [
            rec["年份"],
            rec["EPS"],
            rec["期初BVPS"],
            rec["ROE"],
            rec["超额ROE"],
            rec["BV增长率"],
            rec["总P/B"],
            rec["隐含价格"],
            rec["隐含EPS增速"],
        ]
        for c_idx, value in enumerate(values, start=1):
            cell = detail_ws.cell(r_idx, c_idx, value)
            cell.border = border
            cell.font = black_font
            cell.alignment = Alignment(vertical="center")
    summary_row = 17
    write_section(
        detail_ws,
        summary_row,
        "输出结果",
        ["项目", "取值", "说明"],
        [
            ["最终隐含P/B", rim.summary["final_pb"], "2037年停止预测对应总P/B"],
            ["RIM每股价值", rim.summary["implied_price"], "2037年最终预测期隐含价格，元/股"],
            ["2025年末股价", rim.summary["actual_price"], "年末收盘价，元/股"],
            ["隐含空间", rim.summary["upside"], "RIM每股价值 / 2025年末股价 - 1"],
            ["终端隐含EPS增速", rim.summary["terminal_implied_eps_growth"], "长期增长合理性校验"],
        ],
    )

    sens_ws["A1"] = "RIM敏感性（元/股）"
    sens_ws["A1"].font = Font(name="微软雅黑", bold=True, size=12, color="1F4E79")
    for c, h in enumerate(rim.sensitivity.columns, start=1):
        cell = sens_ws.cell(2, c, h)
        cell.font = Font(name="微软雅黑", bold=True)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_idx, rec in enumerate(rim.sensitivity.itertuples(index=False), start=3):
        for c_idx, value in enumerate(rec, start=1):
            cell = sens_ws.cell(r_idx, c_idx, value)
            cell.border = border
            cell.font = black_font
            cell.alignment = Alignment(vertical="center")
    sens_ws.conditional_formatting.add(
        "B3:F7",
        ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"),
    )

    for sheet in [input_ws, detail_ws, sens_ws]:
        for row in sheet.iter_rows():
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")
                if cell.font.name is None:
                    cell.font = Font(name="微软雅黑")
                if isinstance(cell.value, float):
                    cell.number_format = "0.0%" if abs(cell.value) < 1 else "#,##0.00"
        for col in range(1, min(sheet.max_column, 30) + 1):
            sheet.column_dimensions[get_column_letter(col)].width = 16
    for sheet in [input_ws, detail_ws, sens_ws]:
        sheet.freeze_panes = "A2"
    populate_rim_reference_indicators(ws, rim)
    try:
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass
    wb.save(OUT_RIM_MODEL)
    recalculate_workbook(OUT_RIM_MODEL)


def populate_rim_reference_indicators(ws, rim: RimResult) -> None:
    raw = load_raw_statement("格力电器")
    fin = pd.read_excel(FIN_XLSX, sheet_name="十八步指标")
    fin = fin[(fin["公司"] == "格力电器") & (fin["年份"].between(2020, 2025))].copy()
    fin_by_year = {int(row["年份"]): row for _, row in fin.iterrows()}

    years = list(range(2025, 2002, -1))
    for offset, year in enumerate(years, start=4):
        ws.cell(41, offset, year)
    ws["A40"] = "说明：本部分指标采用公开年报及年末行情口径整理，仅作辅助参考。"

    def raw_value(year: int, field: str) -> float | None:
        if field not in raw.columns:
            return None
        sub = raw[raw["年份"] == year][field].dropna()
        if sub.empty:
            return None
        value = safe_float(sub.iloc[0])
        return value if value != 0 else 0.0

    def fin_value(year: int, field: str) -> float | None:
        row = fin_by_year.get(year)
        if row is None or field not in row.index or pd.isna(row[field]):
            return None
        return safe_float(row[field])

    net_profit_bil: dict[int, float] = {}
    for year in range(2020, 2026):
        value = fin_value(year, "净利润")
        if value is not None:
            net_profit_bil[year] = value / 1e8

    for offset, year in enumerate(years, start=4):
        values: dict[int, float | None] = {r: None for r in range(42, 59)}
        if 2020 <= year <= 2025:
            monetary = raw_value(year, "MONETARYFUNDS")
            current_liab = raw_value(year, "TOTAL_CURRENT_LIAB")
            short_loan = raw_value(year, "SHORT_LOAN")
            current_noncurrent = raw_value(year, "NONCURRENT_LIAB_1YEAR")
            values[42] = monetary / 1e8 if monetary is not None else None
            values[43] = current_liab / 1e8 if current_liab is not None else None
            values[44] = short_loan / 1e8 if short_loan is not None else None
            values[45] = current_noncurrent / 1e8 if current_noncurrent is not None else None
            values[46] = values[42] - values[43] if values[42] is not None and values[43] is not None else None
            values[51] = (fin_value(year, "营业收入") or 0) / 1e8 if fin_value(year, "营业收入") is not None else None
            values[52] = fin_value(year, "ROE")
            values[53] = net_profit_bil.get(year)
            if year in net_profit_bil and year - 1 in net_profit_bil and net_profit_bil[year - 1]:
                values[54] = net_profit_bil[year] / net_profit_bil[year - 1] - 1
            values[55] = (fin_value(year, "归母所有者权益") or 0) / 1e8 if fin_value(year, "归母所有者权益") is not None else None
            gross_margin = fin_value(year, "毛利率")
            values[56] = gross_margin / 100 if gross_margin is not None else None
            if year == 2025:
                values[47] = rim.inputs["current_price"] * rim.inputs["shares"] / 1e8
                values[58] = rim.inputs["dividend_yield"] * 100

        for row_num, value in values.items():
            cell = ws.cell(row_num, offset)
            cell.value = value
            if row_num in [54, 56]:
                cell.number_format = "0.00%"
            elif row_num == 48:
                cell.number_format = "#,##0"
            else:
                cell.number_format = "###,###,##0.0000"


def recalculate_workbook(path: Path) -> bool:
    return recalculate_workbook_with_excel_com(path) or recalculate_workbook_with_libreoffice(path)


def recalculate_workbook_with_excel_com(path: Path) -> bool:
    ps_path = str(path.resolve()).replace("'", "''")
    ps = f"""
$p = '{ps_path}'
$excel = $null
$wb = $null
try {{
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($p, 0, $false)
    $excel.CalculateFullRebuild()
    $wb.Save()
    $wb.Close($true)
    $excel.Quit()
    exit 0
}} catch {{
    if ($wb -ne $null) {{ try {{ $wb.Close($false) }} catch {{}} }}
    if ($excel -ne $null) {{ try {{ $excel.Quit() }} catch {{}} }}
    exit 1
}}
"""
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=120,
        )
        return result.returncode == 0
    except Exception:
        return False


def recalculate_workbook_with_libreoffice(path: Path) -> bool:
    if not LIBREOFFICE_EXE.exists():
        return False
    tmp_dir = path.parent / "_rim_recalc_tmp"
    out_dir = tmp_dir / "out"
    src = tmp_dir / "rim_recalc.xlsx"
    try:
        if tmp_dir.exists():
            shutil.rmtree(tmp_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(path, src)
        result = subprocess.run(
            [str(LIBREOFFICE_EXE), "--headless", "--convert-to", "xlsx", "--outdir", str(out_dir), str(src)],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=120,
        )
        converted = out_dir / src.name
        if result.returncode != 0 or not converted.exists():
            return False
        shutil.copyfile(converted, path)
        return True
    except Exception:
        return False
    finally:
        try:
            if tmp_dir.exists():
                shutil.rmtree(tmp_dir)
        except Exception:
            pass


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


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
    set_style_font(document.styles["Normal"], "宋体", size=Pt(10.5))
    set_style_font(document.styles["Title"], "黑体", size=Pt(18), color=RGBColor(31, 78, 121))
    for style_name, size in [("Heading 1", Pt(16)), ("Heading 2", Pt(14)), ("Heading 3", Pt(12))]:
        set_style_font(document.styles[style_name], "黑体", size=size, color=RGBColor(31, 78, 121))
    set_style_font(document.styles["Table Grid"], "宋体", size=Pt(10.5))
    section = document.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)


def apply_fonts_to_document(document: Document) -> None:
    for paragraph in document.paragraphs:
        style_name = paragraph.style.name if paragraph.style else ""
        font_name = "黑体" if style_name.startswith("Heading") or style_name == "Title" else "宋体"
        if style_name == "Title":
            size = Pt(18)
        elif style_name == "Heading 1":
            size = Pt(16)
        elif style_name == "Heading 2":
            size = Pt(14)
        elif style_name == "Heading 3":
            size = Pt(12)
        else:
            size = Pt(10.5)
        for run in paragraph.runs:
            set_run_font(run, font_name, size=size)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        set_run_font(run, "宋体", size=Pt(10.5))


def add_table(document: Document, rows: list[dict[str, Any]], columns: list[tuple[str, str]]) -> None:
    table = document.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, (_, title) in enumerate(columns):
        cell = hdr.cells[i]
        cell.text = title
        set_cell_shading(cell, "D9EAF7")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
    for rec in rows:
        row = table.add_row()
        for i, (col, _) in enumerate(columns):
            row.cells[i].text = str(rec.get(col, ""))
            row.cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    document.add_paragraph()


def add_picture(document: Document, path: Path) -> None:
    document.add_picture(str(path), width=Inches(6.25))
    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


def create_docx(dcf: DcfResult, metrics: pd.DataFrame, rel: dict[str, float], rim: RimResult, charts: dict[str, Path]) -> None:
    doc = Document()
    style_doc(doc)
    doc.add_heading("格力电器 2020-2025 估值报告", level=0)
    doc.add_paragraph("估值基准：2025 年末 / 2025 年报基准口径")

    gree = metrics[metrics["公司"] == "格力电器"].iloc[0]
    doc.add_heading("估值结论摘要", level=1)
    doc.add_paragraph(
        f"以 2025 年末收盘价 {gree['收盘价']:.2f} 元为基准，格力电器 PE TTM 为 {gree['PE_TTM']:.1f}x、"
        f"PB 为 {gree['PB']:.1f}x、股息率 TTM 为 {gree['股息率_TTM'] * 100:.1f}%。公司具备较强现金储备、"
        f"稳定盈利和高分红属性，但收入连续回落、白电需求成熟以及治理折价仍压制市场定价。"
        f"审慎 DCF 基准每股价值为 {dcf.summary['implied_price']:.1f} 元，相对估值加权结果为 {rel['weighted_price']:.1f} 元，"
        f"RIM 估值结果为 {rim.summary['implied_price']:.1f} 元。综合考虑同业估值约束、现金流折现和剩余收益结果，"
        "合理价值区间以相对估值结果为交易锚，以 DCF 与 RIM 作为中长期价值上沿参考。"
    )
    add_table(
        doc,
        [
            {"项目": "DCF 审慎基准每股价值", "结果": f"{dcf.summary['implied_price']:.1f} 元", "含义": f"较年末股价 {fmt_pct(dcf.summary['upside'])}"},
            {"项目": "相对估值加权每股价值", "结果": f"{rel['weighted_price']:.1f} 元", "含义": f"较年末股价 {fmt_pct(rel['relative_upside'])}"},
            {"项目": "RIM 每股价值", "结果": f"{rim.summary['implied_price']:.1f} 元", "含义": f"较年末股价 {fmt_pct(rim.summary['upside'])}"},
            {"项目": "综合判断", "结果": "低估但需折价定价", "含义": "适合价值型配置，成长型资金需等待收入修复信号"},
        ],
        [("项目", "项目"), ("结果", "结果"), ("含义", "含义")],
    )
    add_table(
        doc,
        [
            {"口径": "估值基准日", "设定": "2025-12-31 / 2025 年报", "解释": "市场价格、可比公司倍数和公司财务数据均统一到同一时点，避免跨期错配"},
            {"口径": "DCF定位", "设定": "中长期内在价值", "解释": "重点衡量主营现金流和净现金储备可支撑的价值上沿，对折现率和永续假设敏感"},
            {"口径": "相对估值定位", "设定": "短中期市场定价锚", "解释": "直接反映同业估值、增长折价和治理折价，对市场风险偏好变化更敏感"},
            {"口径": "RIM定位", "设定": "ROE与净资产回报验证", "解释": "重点检验公司未来盈利是否能持续覆盖股权资本成本，并形成剩余收益"},
            {"口径": "最终判断", "设定": "三种方法交叉验证", "解释": "不机械平均估值结果，相对估值约束交易中枢，DCF和RIM用于检验长期价值安全边际"},
        ],
        [("口径", "口径"), ("设定", "设定"), ("解释", "解释")],
    )

    doc.add_heading("一、DCF估值报告", level=1)
    doc.add_heading("1. 方法选择与估值边界", level=2)
    doc.add_paragraph(
        "DCF 部分采用 FCFF 企业自由现金流模型。格力电器处于成熟白电行业，盈利和现金流具有较强可观察性，"
        "但收入增速已经弱化，因此更适合使用保守增长、稳定利润率和较高折现率进行估值。模型先估算企业整体价值，"
        "再扣除净债务得到股权价值。由于公司处于净现金状态，净债务调整为正向贡献，但不应替代主营业务现金流本身的价值判断。"
    )
    doc.add_paragraph(
        "基本公式为：企业价值 = 显性期 FCFF 现值 + 永续期终值现值；股权价值 = 企业价值 - 净债务；"
        "每股价值 = 股权价值 / 总股本。"
    )
    doc.add_paragraph(
        "该模型的核心判断顺序为：先从历史报表还原可持续经营现金流，再根据行业成熟度和公司竞争状态设定显性期收入、利润率、"
        "资本开支与营运资本假设；随后使用反映股权资金机会成本的折现率折现现金流，并以低于长期名义经济增速的永续增长率计算终值。"
        "由于终值在成熟企业 DCF 中通常占比较高，本报告将终值占比、WACC-永续增长率敏感性以及隐含 EV/EBITDA 作为约束指标，防止估值结论仅由乐观远期假设驱动。"
    )
    doc.add_heading("2. 历史 FCFF 计算", level=2)
    add_picture(doc, charts["历史收入与FCFF"])
    hist_rows = []
    for _, r in dcf.hist.iterrows():
        hist_rows.append(
            {
                "年份": int(r["年份"]),
                "营业收入(亿元)": fmt_yi(r["营业收入"]),
                "EBIT率": fmt_pct(r["EBIT率"]),
                "FCFF(亿元)": fmt_yi(r["FCFF"]),
                "FCFF率": fmt_pct(r["FCFF率"]),
            }
        )
    add_table(doc, hist_rows, [("年份", "年份"), ("营业收入(亿元)", "营业收入(亿元)"), ("EBIT率", "EBIT率"), ("FCFF(亿元)", "FCFF(亿元)"), ("FCFF率", "FCFF率")])
    doc.add_paragraph(
        "FCFF 按“EBIT × (1 - 有效税率) + 折旧摊销 - 资本开支 - 营运资本增加”计算。"
        "该口径剔除融资结构影响，反映企业全部资本提供者可分享的经营现金流。"
        "2025 年公司营业收入降至 1,704.5 亿元，同比下降 9.9%；EBIT率为 20.3%，仍处于历史较高水平；"
        "FCFF 为 319.1 亿元，显示主业盈利和营运资本效率仍具备较强现金支撑。"
    )
    doc.add_paragraph(
        "历史 FCFF 的关键校验在于利润表、现金流量表和资产负债表之间是否一致。EBIT 代表主业税前经营利润；"
        "有效税率将经营利润转换为税后经营利润 NOPAT；折旧摊销属于非现金费用，需要加回；资本开支代表维持与更新产能所需的现金流出；"
        "营运资本增加反映存货、应收预付和应付预收占用或释放的资金。若收入下降但营运资本释放较多，FCFF 可能阶段性高于净利润，"
        "因此预测时不能简单外推单年高现金流，而要将营运资本贡献压回到可持续水平。"
    )
    add_table(
        doc,
        [
            {"项目": "EBIT", "取值逻辑": "以营业利润近似经营利润", "说明": "适用于公司金融资产和利息收支较大但主业利润仍可识别的情形"},
            {"项目": "有效税率", "取值逻辑": "所得税费用 / 利润总额", "说明": f"基准采用近年均值约 {fmt_pct(dcf.summary['tax_rate'])}，避免单年税率扰动"},
            {"项目": "折旧摊销", "取值逻辑": "固定资产折旧 + 无形资产摊销", "说明": f"预测期按收入的 {fmt_pct(dcf.summary['da_pct'])} 计提"},
            {"项目": "资本开支", "取值逻辑": "购建长期资产支付现金", "说明": f"预测期按收入的 {fmt_pct(dcf.summary['capex_pct'])} 估计，反映成熟期资本开支强度较低"},
            {"项目": "营运资本增加", "取值逻辑": "应收预付 + 存货 - 应付预收的年度变化", "说明": "公司具有渠道占款和负营运资本特征，预测期按收入增量的 -2.0% 估计"},
        ],
        [("项目", "项目"), ("取值逻辑", "取值逻辑"), ("说明", "说明")],
    )

    doc.add_heading("3. 显性期预测假设", level=2)
    assumption_rows = [
        {"假设": "收入增速", "基准值": "2026-2030 年 -2.0%/0.0%/0.5%/1.0%/1.0%", "依据": "公司 2024-2025 年收入连续下滑，白电行业进入低速成熟期，基准情形不假设快速反弹"},
        {"假设": "EBIT率", "基准值": "19.0%-19.5%", "依据": "低于 2025 年 20.3% 的高位水平，反映收入承压、竞争和渠道投入可能带来的利润率回落"},
        {"假设": "税率", "基准值": fmt_pct(dcf.summary["tax_rate"]), "依据": "采用近年有效税率均值，平滑单年税收优惠和非经常性扰动"},
        {"假设": "D&A/收入", "基准值": fmt_pct(dcf.summary["da_pct"]), "依据": "参考历史折旧摊销强度，随收入同步变化"},
        {"假设": "CapEx/收入", "基准值": fmt_pct(dcf.summary["capex_pct"]), "依据": "成熟制造龙头资本开支强度下降，但仍保留必要维护资本开支"},
        {"假设": "营运资本/收入增量", "基准值": "-2.0%", "依据": "格力长期具备应付预收占款能力，收入修复阶段营运资本仍可能贡献现金"},
    ]
    add_table(doc, assumption_rows, [("假设", "假设"), ("基准值", "基准值"), ("依据", "依据")])
    doc.add_paragraph(
        "基准预测并未假设公司重回高成长，而是将收入增长中枢压低至 0%-1% 附近；利润率也从 2025 年高位小幅回落。"
        "因此，DCF 的核心支撑并非收入扩张，而是公司在低增长环境下维持较高利润率、低资本开支和净现金状态的能力。"
    )
    forecast_rows = []
    for _, r in dcf.forecast.iterrows():
        forecast_rows.append(
            {
                "年份": f"{int(r['年份'])}E",
                "收入增速": fmt_pct(r["收入增速"]),
                "营业收入(亿元)": fmt_yi(r["营业收入"]),
                "EBIT率": fmt_pct(r["EBIT率"]),
                "FCFF(亿元)": fmt_yi(r["FCFF"]),
                "FCFF现值(亿元)": fmt_yi(r["FCFF现值"]),
            }
        )
    add_table(
        doc,
        forecast_rows,
        [("年份", "年份"), ("收入增速", "收入增速"), ("营业收入(亿元)", "营业收入(亿元)"), ("EBIT率", "EBIT率"), ("FCFF(亿元)", "FCFF(亿元)"), ("FCFF现值(亿元)", "FCFF现值(亿元)")],
    )
    doc.add_paragraph(
        "显性期采用 5 年预测，原因是白电龙头的经营变量在中短期仍能通过行业需求、价格竞争、渠道库存和原材料周期进行判断；"
        "超过 5 年后，单年收入和利润率预测的可验证性明显下降，故通过永续增长模型统一处理。2026 年收入假设下滑 2.0%，"
        "体现 2025 年收入下降后的惯性压力；2027 年后逐步回到 0%-1% 的低速增长，反映以更新需求、渠道调整和海外业务稳定为主的成熟期状态。"
        "EBIT率从 19.0% 小幅修复至 19.5%，低于 2025 年水平，既保留公司品牌、渠道和制造效率优势，也纳入价格竞争及收入规模下降对费用率的压力。"
    )

    doc.add_heading("4. 折现率与终值假设", level=2)
    discount_rows = [
        {"项目": "无风险利率", "取值": "1.85%", "说明": "采用 2025 年末 10 年期国债收益率"},
        {"项目": "Beta", "取值": "1.10", "说明": "对白电龙头稳定性和 A 股消费制造板块波动进行折中估计，较低波动防御股略上调以保守处理"},
        {"项目": "权益风险溢价", "取值": "6.25%", "说明": "采用偏保守的 A 股长期权益风险补偿假设"},
        {"项目": "权益成本", "取值": fmt_pct(dcf.summary["cost_equity"]), "说明": "无风险利率 + Beta × 权益风险溢价"},
        {"项目": "WACC", "取值": fmt_pct(dcf.summary["wacc"]), "说明": "公司处于净现金状态，基准情形按权益成本近似折现率"},
        {"项目": "永续增长率", "取值": fmt_pct(dcf.summary["terminal_growth"]), "说明": "低于长期名义 GDP 增速，体现成熟行业永续期约束"},
    ]
    add_table(doc, discount_rows, [("项目", "项目"), ("取值", "取值"), ("说明", "说明")])
    doc.add_paragraph(
        "终值采用永续增长法：终值 = 2030E FCFF × (1 + 永续增长率) / (WACC - 永续增长率)。"
        "永续增长率设为 1.2%，低于无风险利率和长期名义经济增速，目的是避免对成熟白电业务给出过高终值。"
    )
    doc.add_paragraph(
        f"WACC 的具体推导为：权益成本 = 1.85% + 1.10 × 6.25% = {fmt_pct(dcf.summary['cost_equity'])}。"
        "格力电器 2025 年末有息负债低于准货币资金，处于净现金状态，债务融资并非企业价值的主要风险来源；"
        f"因此基准折现率按权益成本近似，得到 WACC {fmt_pct(dcf.summary['wacc'])}。"
        "该处理比使用较低的税后债务成本加权更审慎，因为它没有让净现金结构机械压低折现率。"
    )
    doc.add_paragraph(
        "永续增长率的约束原则包括三点：第一，成熟白电业务长期增长不应高于长期名义经济增长；第二，永续增长率应低于 WACC，"
        "且二者差额需要足够宽，以避免终值被分母过小放大；第三，永续期假设应与显性期末的收入增速、利润率和资本开支强度一致。"
        "本报告设定 1.2% 的永续增长率，对应公司长期维持品牌和现金流优势，但不假设行业重新进入高景气扩张。"
    )

    doc.add_heading("5. DCF估值结果与情景分析", level=2)
    add_picture(doc, charts["DCF估值桥"])
    add_table(
        doc,
        [
            {"项目": "显性期 FCFF 现值", "数值": fmt_yi(dcf.summary["pv_fcf"]), "说明": "2026-2030 年现金流折现"},
            {"项目": "终值现值", "数值": fmt_yi(dcf.summary["pv_terminal"]), "说明": f"占企业价值 {fmt_pct(dcf.summary['terminal_value_pct_ev'])}"},
            {"项目": "企业价值", "数值": fmt_yi(dcf.summary["enterprise_value"]), "说明": "显性期现值 + 终值现值"},
            {"项目": "净债务", "数值": fmt_yi(dcf.summary["net_debt"]), "说明": "有息负债 - 准货币资金，负值代表净现金"},
            {"项目": "股权价值", "数值": fmt_yi(dcf.summary["equity_value"]), "说明": "企业价值 - 净债务"},
            {"项目": "每股价值", "数值": f"{dcf.summary['implied_price']:.1f} 元", "说明": f"较年末股价 {fmt_pct(dcf.summary['upside'])}"},
        ],
        [("项目", "项目"), ("数值", "数值"), ("说明", "说明")],
    )
    scenario_rows = []
    for _, r in dcf.scenarios.iterrows():
        scenario_rows.append(
            {
                "情景": r["情景"],
                "收入假设": r["收入假设"],
                "EBIT率": r["EBIT率假设"],
                "WACC": fmt_pct(r["WACC"]),
                "永续g": fmt_pct(r["永续增长率"]),
                "每股价值": f"{r['每股价值']:.1f}",
                "隐含EV/EBITDA": fmt_x(r["隐含EV/EBITDA"]),
            }
        )
    add_table(
        doc,
        scenario_rows,
        [("情景", "情景"), ("收入假设", "收入假设"), ("EBIT率", "EBIT率"), ("WACC", "WACC"), ("永续g", "永续g"), ("每股价值", "每股价值"), ("隐含EV/EBITDA", "隐含EV/EBITDA")],
    )
    add_picture(doc, charts["敏感性"])
    doc.add_paragraph(
        f"审慎基准情形下，DCF 每股价值为 {dcf.summary['implied_price']:.1f} 元，终值现值占企业价值 {fmt_pct(dcf.summary['terminal_value_pct_ev'])}。"
        "该占比仍然较高，说明长期价值主要取决于公司能否维持稳定利润率和现金流。"
        "敏感性结果显示，WACC 每上行 0.5 个百分点或永续增长率下修，估值都会明显下降。"
    )
    doc.add_paragraph(
        "情景分析用于检验基准假设是否过度依赖单一路径。悲观情景假设收入继续承压、EBIT率降至 18.0%-19.0%、WACC 提升至 9.5%，"
        "对应每股价值仍高于年末股价，主要由净现金和稳定现金流支撑；审慎基准情景反映低增长但利润率保持韧性的路径；"
        "乐观情景仅作为上沿参考，要求收入恢复温和增长、利润率重新接近 20%、资本市场风险补偿下降。"
        "因此，DCF 结果更适合解释长期价值区间，而非单独作为短期目标价。"
    )

    doc.add_heading("二、相对估值报告", level=1)
    doc.add_heading("1. 方法选择与可比范围", level=2)
    doc.add_paragraph(
        "相对估值采用 PE、PB、EV/EBITDA 与股息率四种口径。格力电器利润和现金分红稳定，PE 能反映盈利定价；"
        "公司净资产规模较大、ROE仍处高位，PB 可检验净资产回报质量；EV/EBITDA 能剔除净现金差异并观察企业价值倍数；"
        "股息率适合评估成熟现金回报资产的收益底线。PEG 和 PS 不作为核心口径，原因是公司成长性弱化，收入倍数难以充分反映利润和分红价值。"
    )
    doc.add_paragraph(
        "可比公司选择美的集团、海信家电和春兰股份。美的集团与海信家电用于主要估值锚，春兰股份规模与业务阶段差异较大，"
        "更多用于观察小规模空调企业估值下沿，不纳入目标倍数中枢计算。"
    )
    add_table(
        doc,
        [
            {"方法": "PE", "适用性": "公司盈利稳定、非经常性扰动较小", "局限": "无法直接反映净现金资产和资本结构差异"},
            {"方法": "PB", "适用性": "ROE较高且净资产质量可观察", "局限": "对轻资产品牌价值和渠道优势反映不足"},
            {"方法": "EV/EBITDA", "适用性": "剔除净现金和折旧政策差异，适合制造业横向比较", "局限": "对资本开支和营运资本差异反映不足"},
            {"方法": "股息率", "适用性": "高分红成熟公司可用收益率定价", "局限": "依赖分红政策持续性，若分红率变化则目标价需重估"},
        ],
        [("方法", "方法"), ("适用性", "适用性"), ("局限", "局限")],
    )

    doc.add_heading("2. 年末估值与经营质量对比", level=2)
    add_picture(doc, charts["同业估值倍数"])
    peer_rows = []
    for _, r in metrics.iterrows():
        peer_rows.append(
            {
                "公司": r["公司"],
                "PE TTM": fmt_x(r["PE_TTM"]),
                "PB": fmt_x(r["PB"]),
                "EV/EBITDA": fmt_x(r["EV_EBITDA"]),
                "股息率TTM": fmt_pct(r["股息率_TTM"]),
                "ROE": fmt_pct(r["ROE"]),
                "收入增速": fmt_pct(r["营业收入增速"]),
            }
        )
    add_table(doc, peer_rows, [("公司", "公司"), ("PE TTM", "PE TTM"), ("PB", "PB"), ("EV/EBITDA", "EV/EBITDA"), ("股息率TTM", "股息率TTM"), ("ROE", "ROE"), ("收入增速", "收入增速")])
    doc.add_paragraph(
        f"2025 年末格力电器 PE TTM 为 {gree['PE_TTM']:.1f}x，显著低于美的集团和海信家电中位数 {rel['peer_median_pe']:.1f}x；"
        f"PB 为 {gree['PB']:.1f}x，也低于主要可比公司中位数 {rel['peer_median_pb']:.1f}x。折价主要反映市场对收入增长、治理结构和多元化兑现的审慎预期。"
    )
    doc.add_paragraph(
        "可比公司处理遵循“业务相似优先、规模与成长阶段校正”的原则。美的集团具备更高收入规模、业务多元化和全球化程度，估值可作为行业龙头上沿；"
        "海信家电同属白电与家电制造板块，估值更能反映二线白电龙头的市场定价；春兰股份与格力在空调品类上存在可比性，"
        "但规模、盈利能力和流动性差异较大，因此只用于观察估值下沿，不参与目标倍数中位数计算。"
    )

    doc.add_heading("3. 目标倍数设定与测算步骤", level=2)
    doc.add_paragraph(
        "目标倍数不直接套用同业中位数，而是在美的集团、海信家电中位数基础上给予 15% 折价，并设置上限约束。"
        "折价原因包括：格力收入连续回落、业务结构较集中、资本市场对治理和多元化兑现仍有折价；设置上限是为避免可比公司阶段性估值波动放大目标价。"
    )
    add_table(
        doc,
        [
            {"项目": "PE目标倍数", "推导": f"核心可比公司中位数 {rel['peer_median_pe']:.1f}x × 85%，并以 10.0x 封顶", "结果": f"{rel['target_pe']:.1f}x"},
            {"项目": "PB目标倍数", "推导": f"核心可比公司中位数 {rel['peer_median_pb']:.1f}x × 85%，并以 2.0x 封顶", "结果": f"{rel['target_pb']:.1f}x"},
            {"项目": "EV/EBITDA目标倍数", "推导": f"核心可比公司中位数 {rel['peer_median_ev_ebitda']:.1f}x × 85%，并以 7.0x 封顶", "结果": f"{rel['target_ev_ebitda']:.1f}x"},
            {"项目": "目标股息率", "推导": "以成熟高分红资产要求回报率设定，较年末股息率保留安全边际", "结果": "6.5%"},
            {"项目": "方法权重", "推导": "盈利定价权重最高，净资产和企业价值倍数交叉验证，股息率用于收益底约束", "结果": "PE 35% / PB 25% / EV/EBITDA 25% / 股息率 15%"},
        ],
        [("项目", "项目"), ("推导", "推导"), ("结果", "结果")],
    )
    add_picture(doc, charts["相对估值结果"])
    add_table(
        doc,
        [
            {"方法": "PE", "计算公式": "目标PE × 2025 EPS", "目标假设": f"{rel['target_pe']:.1f}x", "每股价值": f"{rel['eps_price']:.1f} 元", "权重": "35%"},
            {"方法": "PB", "计算公式": "目标PB × 每股净资产", "目标假设": f"{rel['target_pb']:.1f}x", "每股价值": f"{rel['bps_price']:.1f} 元", "权重": "25%"},
            {"方法": "EV/EBITDA", "计算公式": "(目标倍数 × EBITDA - 净债务) / 股本", "目标假设": f"{rel['target_ev_ebitda']:.1f}x", "每股价值": f"{rel['ev_price']:.1f} 元", "权重": "25%"},
            {"方法": "股息率", "计算公式": "每股现金分红 / 目标股息率", "目标假设": "6.5%", "每股价值": f"{rel['div_target_price']:.1f} 元", "权重": "15%"},
            {"方法": "加权结果", "目标假设": "-", "每股价值": f"{rel['weighted_price']:.1f} 元", "权重": "100%"},
        ],
        [("方法", "方法"), ("计算公式", "计算公式"), ("目标假设", "目标假设"), ("每股价值", "每股价值"), ("权重", "权重")],
    )
    doc.add_paragraph(
        f"相对估值加权结果为 {rel['weighted_price']:.1f} 元，对应较 2025 年末收盘价 {fmt_pct(rel['relative_upside'])} 的空间。"
        "该结果低于 DCF 审慎基准值，主要原因是相对估值更直接反映市场对低增长、治理折价和行业成熟度的定价约束。"
    )
    doc.add_paragraph(
        "各方法权重的设置体现估值可靠性差异。PE 权重最高，是因为格力盈利基数稳定且市场最常用盈利倍数定价；PB 与 EV/EBITDA 分别从净资产回报和企业价值角度交叉验证，"
        "能够约束单一 PE 倍数可能忽视的资产质量与净现金因素；股息率权重较低但不可忽略，因为高分红是格力当前估值体系的重要支撑。"
        "加权结果不追求与DCF一致，而是作为市场可交易倍数下的目标价格中枢。"
    )

    doc.add_heading("4. 估值结论与风险", level=2)
    doc.add_paragraph(
        "综合 DCF 与相对估值，格力电器 2025 年末的核心吸引力来自低 PE、较高 ROE、净现金调整后的低企业价值倍数以及高股息回报。"
        "相对估值结果更适合作为短中期目标价锚，DCF 审慎情形则反映长期现金流价值上沿。当前估值更适合以现金流和分红为核心的价值型配置，"
        "而非依赖收入高增长的成长型定价。"
    )
    doc.add_paragraph(
        "主要风险包括：空调需求进入成熟阶段导致收入继续承压；原材料价格和渠道库存波动影响利润率；"
        "多元化业务贡献低于预期；治理折价持续存在；若无风险利率或权益风险溢价上行，DCF 估值中枢将下移。"
    )

    doc.add_heading("三、RIM估值报告", level=1)
    doc.add_heading("1. 方法选择与模型边界", level=2)
    doc.add_paragraph(
        "RIM 剩余收益模型以当前每股净资产为起点，衡量公司未来 ROE 超过股权资本成本的部分能否持续创造价值。"
        "该方法适用于账面净资产具有经济含义、盈利和 ROE 可持续性较强的成熟制造企业。格力电器具备高 ROE、稳定分红和较强现金资产基础，"
        "因此 RIM 可作为 DCF 与相对估值之外的第三重验证。"
    )
    doc.add_paragraph(
        "核心公式为：股权价值 = 当前每股净资产 + 未来剩余收益现值；剩余收益 = 期初每股净资产 × (ROE - 股权资本成本)。"
        "模型先使用一致预期 EPS 推导显性期 ROE，再通过分红率滚动每股净资产；随后将 ROE 逐步回归至稳态 ROE，"
        "并以终端隐含 EPS 增速检验长期假设是否合理。"
    )
    doc.add_paragraph(
        "在这套模板里，估值不是从利润表直接跳到价格，而是先通过“每股净资产”搭起资本底座。"
        "只要未来 ROE 高于折现率，剩余收益就会为股东价值做正贡献；若 ROE 低于折现率，则账面净资产反而难以支撑更高的估值倍数。"
        "因此，RIM 的本质是把“赚钱能力是否持续覆盖资本成本”这件事拆成一组可追踪的年份序列。"
    )

    doc.add_heading("2. 关键输入与假设", level=2)
    add_table(
        doc,
        [
            {"类别": "行情事实", "项目": "2025年末股价", "取值": f"{rim.summary['actual_price']:.2f} 元", "说明": "采用 2025 年末收盘价"},
            {"类别": "报表事实", "项目": "2025年末BVPS", "取值": f"{rim.inputs['bvps']:.2f} 元", "说明": "归母所有者权益 / 总股本"},
            {"类别": "报表事实", "项目": "当前EPS", "取值": f"{rim.inputs['current_eps']:.2f} 元", "说明": "采用 2025 年实际每股收益口径"},
        ],
        [("类别", "类别"), ("项目", "项目"), ("取值", "取值"), ("说明", "说明")],
    )
    add_table(
        doc,
        [
            {"项目": "2026E EPS", "2026E": f"{rim.inputs['fy1_eps']:.2f} 元", "2027E": "-", "2028E": "-", "说明": "公开一致预期"},
            {"项目": "2027E EPS", "2026E": "-", "2027E": f"{rim.inputs['fy2_eps']:.2f} 元", "2028E": "-", "说明": "公开一致预期"},
            {"项目": "2028E EPS", "2026E": "-", "2027E": "-", "2028E": f"{rim.inputs['fy3_eps']:.2f} 元", "说明": "公开一致预期"},
            {"项目": "预测营业收入", "2026E": f"{rim.inputs['forecast_revenue_2026']:,.2f} 亿元", "2027E": f"{rim.inputs['forecast_revenue_2027']:,.2f} 亿元", "2028E": f"{rim.inputs['forecast_revenue_2028']:,.2f} 亿元", "说明": "用于交叉观察增长口径"},
            {"项目": "预测归母净利润", "2026E": f"{rim.inputs['forecast_profit_2026']:,.2f} 亿元", "2027E": f"{rim.inputs['forecast_profit_2027']:,.2f} 亿元", "2028E": f"{rim.inputs['forecast_profit_2028']:,.2f} 亿元", "说明": "用于校验 EPS 与利润规模"},
        ],
        [("项目", "项目"), ("2026E", "2026E"), ("2027E", "2027E"), ("2028E", "2028E"), ("说明", "说明")],
    )
    add_table(
        doc,
        [
            {"假设": "Ltg", "取值": fmt_pct(rim.inputs["ltg"]), "设置方式": "2028E EPS / 2027E EPS - 1", "解释": "作为中期 EPS 增长锚，不等同于永续增长率"},
            {"假设": "折现率 r", "取值": fmt_pct(rim.inputs["discount_rate"]), "设置方式": "RIM估值常用股权资本成本口径", "解释": "较 DCF 权益成本更保守，用于检验高 ROE 的资本成本覆盖能力"},
            {"假设": "分红支付率 k", "取值": fmt_pct(rim.inputs["payout_ratio"]), "设置方式": "每股分红 3.00 元 / 2025 EPS", "解释": "决定留存收益比例和 BVPS 滚动速度"},
            {"假设": "稳态ROE", "取值": fmt_pct(rim.inputs["target_roe"]), "设置方式": "使终端隐含 EPS 增速接近 8%", "解释": "用于约束长期盈利能力，不作为任意调高估值的参数"},
        ],
        [("假设", "假设"), ("取值", "取值"), ("设置方式", "设置方式"), ("解释", "解释")],
    )
    doc.add_paragraph(
        "Ltg 只作为显性预测后的中期 EPS 增长锚，不直接代表永续增长率。由于格力所处白电行业已进入成熟阶段，"
        "模型没有继续外推高增长，而是在第七个预测年度后让 ROE 用五年时间回归至稳态水平。稳态 ROE 的确定以终端隐含 EPS 增速约 8%为校验，"
        "避免剩余收益估值对长期盈利能力作出过高或过低假设。"
    )
    add_table(
        doc,
        [
            {"计算环节": "Forecasted EPS", "含义": "2026E-2028E 采用一致预期，后续年份以 Ltg 外推", "作用": "决定利润路径和后续净资产增厚速度"},
            {"计算环节": "Beg. of year BV/Shr", "含义": "上期每股净资产 + EPS × (1 - 分红支付率)", "作用": "形成下一期 ROE 的资本基数"},
            {"计算环节": "Implied ROE", "含义": "EPS / 期初BVPS", "作用": "衡量每一年利润相对净资产的回报率"},
        ],
        [("计算环节", "计算环节"), ("含义", "含义"), ("作用", "作用")],
    )
    add_table(
        doc,
        [
            {"计算环节": "Abnormal ROE", "含义": "ROE - r", "作用": "识别超过股权资本成本的剩余收益率"},
            {"计算环节": "growth rate for B", "含义": "(1 - k) × 前一期 ROE", "作用": "刻画留存收益对账面净资产的滚动贡献"},
            {"计算环节": "Compounded growth", "含义": "逐年累乘净资产增长因子", "作用": "使剩余收益随资本基数变化而调整"},
            {"计算环节": "growth*AROE", "含义": "净资产增长因子 × 超额 ROE", "作用": "形成每期剩余收益对估值的贡献项"},
            {"计算环节": "discount rate", "含义": "逐年累乘折现因子", "作用": "将未来剩余收益折回估值基准日"},
        ],
        [("计算环节", "计算环节"), ("含义", "含义"), ("作用", "作用")],
    )
    add_table(
        doc,
        [
            {"计算环节": "Add to P/B", "含义": "每期剩余收益贡献项 / 折现因子", "作用": "计算该年度对 P/B 的新增贡献"},
            {"计算环节": "Cum P/B", "含义": "1 + 显性期 P/B 增量累加", "作用": "反映已观察预测期内的累计价值"},
            {"计算环节": "Total P/B", "含义": "显性期累计 P/B + 永续期 P/B 贡献", "作用": "得到停止预测年度的理论 P/B"},
            {"计算环节": "Implied price", "含义": "Total P/B × 当前BVPS × 月度调整", "作用": "输出对应年度的每股价值"},
        ],
        [("计算环节", "计算环节"), ("含义", "含义"), ("作用", "作用")],
    )

    doc.add_heading("3. 估值过程与结果", level=2)
    add_picture(doc, charts["RIM隐含价格路径"])
    doc.add_paragraph(
        "按模型顺序读表时，最先看的是 FY1/FY2/FY3 EPS，再看期初 BVPS、ROE 和超额 ROE。"
        "2026E、2027E、2028E 的 EPS 分别为 5.42、5.70 和 6.01 元，对应的隐含 ROE 约为 20.8%、20.1% 和 19.5%，"
        "均高于 10.0% 的折现率，说明显性期仍存在明显的正剩余收益。"
    )
    rim_rows = []
    for _, r in rim.schedule.iterrows():
        if int(r["年份"]) in [2026, 2027, 2028, 2032, 2037]:
            rim_rows.append(
                {
                    "年份": int(r["年份"]),
                    "EPS": f"{r['EPS']:.2f}" if pd.notna(r["EPS"]) else "-",
                    "ROE": fmt_pct(r["ROE"]),
                    "超额ROE": fmt_pct(r["超额ROE"]),
                    "总P/B": fmt_x(r["总P/B"]),
                    "隐含价格": f"{r['隐含价格']:.1f}",
                    "隐含EPS增速": fmt_pct(r["隐含EPS增速"]) if pd.notna(r["隐含EPS增速"]) else "-",
                }
            )
    add_table(
        doc,
        rim_rows,
        [("年份", "年份"), ("EPS", "EPS"), ("ROE", "ROE"), ("超额ROE", "超额ROE"), ("总P/B", "总P/B"), ("隐含价格", "隐含价格"), ("隐含EPS增速", "隐含EPS增速")],
    )
    doc.add_paragraph(
        "从路径看，隐含价格不是一下子跳到终点，而是沿着剩余收益持续累积、ROE 逐步回归的轨迹缓慢上升。"
        f"2026 年对应隐含价格约 {rim.schedule.iloc[0]['隐含价格']:.1f} 元，2032 年约 {rim.schedule.iloc[6]['隐含价格']:.1f} 元，"
        f"到 2037 年收敛至 {rim.summary['implied_price']:.1f} 元。"
        "这说明 RIM 的核心不是单年盈余，而是“未来多年每一年的超额 ROE 能否持续沉淀到每股净资产里”。"
    )
    add_table(
        doc,
        [
            {"项目": "最终隐含P/B", "结果": fmt_x(rim.summary["final_pb"]), "说明": "当前净资产加未来剩余收益后形成的估值倍数"},
            {"项目": "RIM每股价值", "结果": f"{rim.summary['implied_price']:.1f} 元", "说明": f"较2025年末股价 {fmt_pct(rim.summary['upside'])}"},
            {"项目": "终端隐含EPS增速", "结果": fmt_pct(rim.summary["terminal_implied_eps_growth"]), "说明": "处于长期名义增长校验区间内"},
        ],
        [("项目", "项目"), ("结果", "结果"), ("说明", "说明")],
    )
    doc.add_paragraph(
        f"在 10.0% 折现率、{fmt_pct(rim.inputs['payout_ratio'])} 分红支付率和 {fmt_pct(rim.inputs['target_roe'])} 稳态 ROE 假设下，"
        f"RIM 估值每股价值为 {rim.summary['implied_price']:.1f} 元。该结果高于相对估值结果，原因在于 RIM 对格力长期维持高于资本成本的 ROE 给予了价值确认；"
        "同时，其结论依赖 ROE 持续性和分红政策稳定性，若 ROE 回落速度快于模型假设，估值将明显下修。"
        f"分红支付率 {fmt_pct(rim.inputs['payout_ratio'])} 意味着约 {fmt_pct(1-rim.inputs['payout_ratio'])} 的利润被留存并进入净资产，"
        "这正是 BVPS 逐年上升、剩余收益可以继续滚动的基础。"
    )

    doc.add_heading("4. 敏感性与方法边界", level=2)
    add_picture(doc, charts["RIM敏感性"])
    doc.add_paragraph(
        f"敏感性矩阵显示，在折现率 10.0% 的基准格点、稳态 ROE 18.1% 的条件下，RIM 每股价值约为 {rim.summary['implied_price']:.1f} 元；"
        f"若折现率上升至 11.0%，每股价值约降至 {rim.sensitivity[rim.sensitivity['折现率']==0.11].iloc[0,3]:.1f} 元；"
        f"若稳态 ROE 下探至 16.0%，每股价值约为 {rim.sensitivity[rim.sensitivity['折现率']==0.10].iloc[0,1]:.1f} 元。"
        "这意味着 RIM 结论比 DCF 更直接地受 ROE 持续性影响。"
    )
    doc.add_paragraph(
        "RIM 对折现率和稳态 ROE 较敏感。折现率上行会压低未来剩余收益现值；稳态 ROE 下修则意味着公司长期超额收益能力下降。"
        "因此，RIM 结果应与相对估值和 DCF 共同使用：相对估值反映市场当前愿意支付的倍数，DCF 检验现金流价值，RIM 则检验高 ROE 是否能转化为持续剩余收益。"
    )

    doc.add_heading("附录：数据来源与口径", level=1)
    doc.add_paragraph(
        "财务数据采用公司 2020-2025 年年度报告及公开结构化财务数据；市场估值数据采用 2025-12-31 日线行情口径，"
        "字段包括收盘价、PE、PE TTM、PB、PS、股息率、总市值与流通市值。无风险利率采用 2025 年末 10 年期国债收益率 1.85%。"
        "RIM 显性期 EPS、收入和净利润预测采用公开一致预期，估值折现率采用 10.0%。"
    )
    apply_fonts_to_document(doc)
    doc.save(OUT_DOCX)


def write_check_record(dcf: DcfResult, metrics: pd.DataFrame, rel: dict[str, float], rim: RimResult) -> None:
    rows = [
        "# 估值复检记录",
        "",
        f"更新日期：2026-05-22",
        "",
        "## 产出文件",
        "",
        f"- 估值报告：`{OUT_DOCX.relative_to(ROOT)}`",
        f"- DCF 模型：`{OUT_MODEL.relative_to(ROOT)}`",
        f"- RIM 模型：`{OUT_RIM_MODEL.relative_to(ROOT)}`",
        f"- 图表数据：`{OUT_CHART_DATA.relative_to(ROOT)}`",
        f"- 图表图片：`{VALUATION_CHART_DIR.relative_to(ROOT)}`",
        f"- 新增原始数据：`{RAW_DIR.relative_to(ROOT)}`",
        "",
        "## 新增原始数据归档",
        "",
        "- `估值数据接口检索记录.md`：估值数据接口检索记录。",
        "- `无风险利率检索记录.md`：2025 年末 10 年期国债收益率检索记录。",
        "- `A股日线估值_20251231.json/csv`：四家可比公司 2025-12-31 日线行情与估值字段。",
        "- `{股票代码}_20251231_日线估值原始返回.md`：单公司查询原始返回。",
        "- `i问财_RIM一致预期录入记录.md`：RIM 模型使用的一致预期 EPS、收入和净利润录入记录。",
        "",
        "## 关键口径",
        "",
        "- 估值基准统一为 2025 年末 / 2025 年报基准口径。",
        "- 市值字段采用日线估值数据中的 total_mv，单位按万元转换为元。",
        "- 企业价值 EV = 总市值 + 有息负债 - 准货币资金。",
        "- DCF 采用 FCFF 口径，显性期为 2026-2030 年，终值采用 Gordon 永续增长模型。",
        "- WACC 使用 2025 年末 10 年期国债收益率 1.85%、Beta 1.10、权益风险溢价 6.25%；净现金公司按权益资本成本近似折现率。",
        "- RIM 采用 2026-2028 年一致预期 EPS，折现率为 10.0%，稳态 ROE 以终端隐含 EPS 增速约 8%为校验。",
        "",
        "## 主要校验",
        "",
        f"- 格力电器 2025 年末收盘价：{metrics.loc[metrics['公司']=='格力电器','收盘价'].iloc[0]:.2f} 元。",
        f"- 格力电器 2025 年末 PE TTM：{metrics.loc[metrics['公司']=='格力电器','PE_TTM'].iloc[0]:.2f}x；PB：{metrics.loc[metrics['公司']=='格力电器','PB'].iloc[0]:.2f}x。",
        f"- DCF 审慎基准每股价值：{dcf.summary['implied_price']:.2f} 元；终值现值占企业价值：{dcf.summary['terminal_value_pct_ev']:.1%}。",
        f"- 相对估值加权每股价值：{rel['weighted_price']:.2f} 元。",
        f"- RIM 每股价值：{rim.summary['implied_price']:.2f} 元；终端隐含 EPS 增速：{rim.summary['terminal_implied_eps_growth']:.1%}。",
        "",
        "## 方法边界",
        "",
        "- DCF 对 WACC 与永续增长率敏感，适合作为内在价值中枢参考，不宜机械视为短期目标价。",
        "- 相对估值已对可比公司中位数进行折价处理，以反映格力收入增长弱化和治理折价。",
        "- RIM 对稳态 ROE 与折现率敏感，适合作为 ROE 持续性和净资产回报质量的交叉验证。",
        "- 春兰股份规模较小，估值波动较大，未纳入核心目标倍数中枢。",
    ]
    OUT_CHECK.write_text("\n".join(rows), encoding="utf-8")


def main() -> None:
    ensure_dirs()
    write_rim_raw_record()
    market = collect_raw_market_data()
    fin = load_financial_sheets()
    metrics = build_company_metrics(fin, market)
    dcf = build_dcf(fin, metrics)
    metrics, rel = relative_valuation(metrics)
    rim = build_rim(metrics)
    charts = save_charts(dcf, metrics, rel)
    charts.update(save_rim_charts(rim))
    write_chart_data(dcf, metrics, rel, rim)
    write_dcf_model(dcf, metrics)
    write_rim_model(rim)
    create_docx(dcf, metrics, rel, rim, charts)
    write_check_record(dcf, metrics, rel, rim)
    print(f"Generated: {OUT_DOCX}")
    print(f"Generated: {OUT_MODEL}")
    print(f"Generated: {OUT_RIM_MODEL}")
    print(f"Generated: {OUT_CHART_DATA}")
    print(f"Generated: {OUT_CHECK}")


if __name__ == "__main__":
    main()
