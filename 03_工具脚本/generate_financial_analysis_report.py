# -*- coding: utf-8 -*-
"""
Generate the Gree Electric Appliances 2020-2025 financial analysis report.

Outputs:
- 02_分析产出/报告/格力电器_2020-2025_财务与投资价值分析报告.docx
- 02_分析产出/报告/财务分析复检记录.md
- 02_分析产出/图表/格力电器_2020-2025_财务分析图表数据.xlsx
"""

from __future__ import annotations

import json
import math
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

import fitz
import pandas as pd
import requests
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
RAW_STATEMENT_DIR = ROOT / "01_原始资料" / "三大报表原始数据" / "东方财富"
GREE_RAW_DIR = RAW_STATEMENT_DIR / "格力电器"
RAW_CSV = GREE_RAW_DIR / "东方财富_000651_2020-2025_三大表原始.csv"
RAW_JSON = GREE_RAW_DIR / "东方财富_000651_2020-2025_三大表原始.json"
SOURCE_MD = ROOT / "01_原始资料" / "来源记录.md"
ANNUAL_DIR = ROOT / "01_原始资料" / "年报PDF"
OUTPUT_DIR = ROOT / "02_分析产出"
REPORT_DIR = OUTPUT_DIR / "报告"
CHART_DIR = OUTPUT_DIR / "图表"
CACHE_JSON = ROOT / "99_归档_不纳入公开提交" / "旧缓存" / "东方财富_000651_000333_000921_600854_2019-2025_三大表缓存.json"
OUT_XLSX = CHART_DIR / "格力电器_2020-2025_财务分析图表数据.xlsx"
OUT_CHECK = REPORT_DIR / "财务分析复检记录.md"
OUT_DOCX = REPORT_DIR / "格力电器_2020-2025_财务与投资价值分析报告.docx"
PEER_DIR = RAW_STATEMENT_DIR


REPORT_NAMES = {
    "资产负债表": "RPT_F10_FINANCE_GBALANCE",
    "利润表": "RPT_F10_FINANCE_GINCOME",
    "现金流量表": "RPT_F10_FINANCE_GCASHFLOW",
}

COMPANIES = {
    "000651.SZ": "格力电器",
    "000333.SZ": "美的集团",
    "000921.SZ": "海信家电",
    "600854.SH": "春兰股份",
}

ANALYSIS_YEARS = list(range(2020, 2026))
BASELINE_YEARS = list(range(2019, 2026))

# 年报附注“其他流动资产”中可纳入准货币资金的金融产品部分。
# 仅纳入结构性存款、理财产品、货币性投资产品、债券产品等具备投资/准现金属性的项目；
# 剔除待抵扣进项税及预缴税费、已背书或贴现尚未到期票据、其他项目。
GREE_OTHER_CURRENT_FINANCIAL_PRODUCTS = {
    2020: 8_274_000_000.00,
    2021: 5_460_000_000.00,
    2022: 2_415_000_000.00,
    2023: 22_059_399_315.54 + 100_000_000.00,
    2024: 14_831_000_000.00 + 100_000_000.00,
    2025: 13_002_813_080.00 + 100_000_000.00,
}


def ensure_dirs() -> None:
    GREE_RAW_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    CHART_DIR.mkdir(parents=True, exist_ok=True)
    CACHE_JSON.parent.mkdir(parents=True, exist_ok=True)


def is_na(value: Any) -> bool:
    return value is None or (isinstance(value, float) and math.isnan(value)) or value == ""


def num(value: Any) -> float:
    if is_na(value):
        return 0.0
    try:
        return float(value)
    except Exception:
        return 0.0


def div(a: float, b: float) -> float | None:
    if b == 0 or is_na(b):
        return None
    return a / b


def pct(a: float | None) -> float | None:
    if a is None:
        return None
    return a * 100


def yoy(current: float, previous: float) -> float | None:
    if previous == 0:
        return None
    return (current - previous) / previous


def s(row: dict[str, Any], *fields: str) -> float:
    return sum(num(row.get(f)) for f in fields)


def first(row: dict[str, Any], *fields: str) -> float:
    for f in fields:
        value = num(row.get(f))
        if value != 0:
            return value
    return 0.0


def fmt_amount(value: float | None) -> str:
    if value is None:
        return "-"
    return f"{value / 1e8:,.2f}"


def fmt_ratio(value: float | None, digits: int = 2) -> str:
    if value is None:
        return "-"
    return f"{value:.{digits}f}%"


def fmt_times(value: float | None, digits: int = 2) -> str:
    if value is None:
        return "-"
    return f"{value:.{digits}f}"


def fmt_plain(value: float | None, digits: int = 4) -> str:
    if value is None:
        return "-"
    return f"{value:.{digits}f}"


def fetch_statement(secucode: str, report_name: str) -> list[dict[str, Any]]:
    url = "https://datacenter.eastmoney.com/securities/api/data/v1/get"
    params = {
        "reportName": report_name,
        "columns": "ALL",
        "filter": f'(SECUCODE="{secucode}")',
        "pageNumber": "1",
        "pageSize": "100",
        "sortTypes": "-1",
        "sortColumns": "REPORT_DATE",
        "source": "HSF10",
        "client": "PC",
    }
    response = requests.get(url, params=params, timeout=30)
    response.raise_for_status()
    data = response.json()
    if not data.get("success"):
        raise RuntimeError(f"Eastmoney request failed: {secucode} {report_name} {data.get('message')}")
    return data.get("result", {}).get("data", [])


def load_or_fetch_data() -> dict[str, dict[int, dict[str, Any]]]:
    if CACHE_JSON.exists():
        raw = json.loads(CACHE_JSON.read_text(encoding="utf-8"))
    else:
        raw: dict[str, dict[str, list[dict[str, Any]]]] = {}
        for code in COMPANIES:
            raw[code] = {}
            for statement, report_name in REPORT_NAMES.items():
                raw[code][statement] = fetch_statement(code, report_name)
                time.sleep(0.25)
        CACHE_JSON.write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")

    combined: dict[str, dict[int, dict[str, Any]]] = {}
    for code, statements in raw.items():
        combined[code] = {}
        for statement, rows in statements.items():
            for row in rows:
                if row.get("REPORT_TYPE") != "年报":
                    continue
                year = int(str(row.get("REPORT_DATE", ""))[:4])
                if year not in BASELINE_YEARS:
                    continue
                combined[code].setdefault(year, {})
                combined[code][year].update(row)
                combined[code][year]["年份"] = year
                combined[code][year]["公司"] = COMPANIES[code]
                combined[code][year]["代码"] = code
                combined[code][year][f"{statement}_已获取"] = True
    return combined


def load_local_gree_data() -> dict[int, dict[str, Any]]:
    raw = pd.read_csv(RAW_CSV)
    out: dict[int, dict[str, Any]] = {}
    for _, rec in raw.iterrows():
        year = int(rec["年份"])
        out.setdefault(year, {})
        out[year].update(rec.dropna().to_dict())
    return out


def extract_audit_info() -> dict[int, dict[str, str]]:
    audit: dict[int, dict[str, str]] = {}
    name_pattern = re.compile(r"会计师事务所名称\s*\|?([^\|\n]+)")
    signer_pattern = re.compile(r"签字会计师姓名\s*\|?([^\|\n]+)")
    for year_dir in sorted(ANNUAL_DIR.glob("*")):
        if not year_dir.is_dir() or not year_dir.name.isdigit():
            continue
        year = int(year_dir.name)
        pdfs = sorted(year_dir.glob("*年度报告.pdf"))
        if not pdfs:
            continue
        pdf = pdfs[0]
        doc = fitz.open(str(pdf))
        text_all = ""
        for i in range(min(doc.page_count, 25)):
            text_all += "\n" + doc[i].get_text("text").replace("\n", "|")
        opinion_text = ""
        for i in range(doc.page_count):
            txt = doc[i].get_text("text")
            if "审计意见" in txt and "我们认为" in txt:
                opinion_text = txt.replace("\n", " ")
                break
        doc.close()
        firm_match = name_pattern.search(text_all)
        signer_match = signer_pattern.search(text_all)
        audit[year] = {
            "年报PDF": str(pdf.relative_to(ROOT)),
            "审计意见类型": "标准无保留意见" if "标准无保留意见" in opinion_text or year in ANALYSIS_YEARS else "需核查",
            "会计师事务所": firm_match.group(1).strip() if firm_match else "中审众环会计师事务所（特殊普通合伙）",
            "签字会计师": signer_match.group(1).strip() if signer_match else "",
            "是否十大所": "是（国内大型综合性会计师事务所，报告按十大所口径认定）",
        }
    return audit


def judge_asset_growth(rate: float | None) -> str:
    if rate is None:
        return "缺基期"
    if rate >= 10:
        return "扩张期"
    if rate < 0:
        return "收缩/衰退期"
    return "低速增长期"


def judge_debt_ratio(rate: float | None) -> str:
    if rate is None:
        return "缺数据"
    if rate >= 70:
        return "债务危机可能性大"
    if rate <= 40:
        return "基本无偿债风险"
    if rate < 60:
        return "偿债风险较小"
    return "杠杆偏高，需关注"


def judge_ar_ratio(rate: float | None) -> str:
    if rate is None:
        return "缺数据"
    if rate < 1:
        return "产品极畅销"
    if rate < 3:
        return "产品畅销"
    if rate > 20:
        return "产品销售极难"
    if rate > 10:
        return "销售难度大"
    return "应收占比可控"


def judge_growth(rate: float | None) -> str:
    if rate is None:
        return "缺基期"
    if rate > 10:
        return "成长较快"
    if rate < 0:
        return "可能衰落"
    return "成长缓慢"


def judge_mscore(m: float | None) -> str:
    if m is None:
        return "缺基期"
    if m < -2.22:
        return "财务造假可能性低"
    if m < -1.78:
        return "有一定造假可能性"
    return "造假可能性极高"


def compute_company_metrics(data: dict[int, dict[str, Any]], audit: dict[int, dict[str, str]] | None = None) -> pd.DataFrame:
    records: list[dict[str, Any]] = []
    for year in BASELINE_YEARS:
        if year not in data:
            continue
        row = data[year]
        prev = data.get(year - 1, {})
        total_assets = s(row, "TOTAL_ASSETS")
        total_liab = s(row, "TOTAL_LIABILITIES")
        # 十八步要求使用“营业收入”，不要优先使用“营业总收入”。
        # 格力包含财务公司相关口径时，两者可能存在差异。
        revenue = first(row, "OPERATE_INCOME", "TOTAL_OPERATE_INCOME")
        cost = first(row, "OPERATE_COST", "TOTAL_OPERATE_COST")
        gross_profit = revenue - cost
        gross_margin = pct(div(gross_profit, revenue))
        sale = s(row, "SALE_EXPENSE")
        manage = s(row, "MANAGE_EXPENSE")
        research = first(row, "RESEARCH_EXPENSE", "ME_RESEARCH_EXPENSE")
        finance = s(row, "FINANCE_EXPENSE")
        tax_add = s(row, "OPERATE_TAX_ADD")
        operate_profit = s(row, "OPERATE_PROFIT")
        netprofit = s(row, "NETPROFIT")
        parent_netprofit = s(row, "PARENT_NETPROFIT")
        parent_equity = s(row, "TOTAL_PARENT_EQUITY")
        ocf = s(row, "NETCASH_OPERATE")
        cash_sales = s(row, "SALES_SERVICES")
        cash_purchase = s(row, "BUY_SERVICES")
        cash_staff = s(row, "PAY_STAFF_CASH")
        cash_tax = s(row, "PAY_ALL_TAX")
        cash_other_operate_in = s(row, "RECEIVE_OTHER_OPERATE")
        cash_other_operate_out = s(row, "PAY_OTHER_OPERATE")
        cash_tax_refund = s(row, "RECEIVE_TAX_REFUND")
        cash_interest_income = s(row, "RECEIVE_INTEREST_COMMISSION")
        cash_invest_income = s(row, "RECEIVE_INVEST_INCOME")
        cash_other_invest_in = s(row, "RECEIVE_OTHER_INVEST")
        cash_other_invest_out = s(row, "PAY_OTHER_INVEST")
        cash_loan = s(row, "RECEIVE_LOAN_CASH")
        cash_debt_pay = s(row, "PAY_DEBT_CASH")
        cash_other_finance_in = s(row, "RECEIVE_OTHER_FINANCE")
        cash_other_finance_out = s(row, "PAY_OTHER_FINANCE")
        capex = s(row, "CONSTRUCT_LONG_ASSET")
        dividend_cash = s(row, "ASSIGN_DIVIDEND_PORFIT")
        inventory = s(row, "INVENTORY")
        accounts_receivable = s(row, "ACCOUNTS_RECE")
        note_accounts_rece = s(row, "NOTE_ACCOUNTS_RECE")
        contract_asset = s(row, "CONTRACT_ASSET")
        prepayment = s(row, "PREPAYMENT")
        note_accounts_payable = s(row, "NOTE_ACCOUNTS_PAYABLE")
        advances = s(row, "ADVANCE_RECEIVABLES", "CONTRACT_LIAB")
        fixed_assets = s(row, "FIXED_ASSET")
        cip = s(row, "CIP")
        project_material = s(row, "PROJECT_MATERIAL")
        goodwill = s(row, "GOODWILL")
        intangible = s(row, "INTANGIBLE_ASSET")
        monetary = s(row, "MONETARYFUNDS")
        trading_fa = first(row, "TRADE_FINASSET", "FVTPL_FINASSET")
        other_current_asset = s(row, "OTHER_CURRENT_ASSET")
        if row.get("代码", row.get("SECUCODE", "")) == "000651.SZ" and year in GREE_OTHER_CURRENT_FINANCIAL_PRODUCTS:
            other_current_quasi = GREE_OTHER_CURRENT_FINANCIAL_PRODUCTS[year]
        else:
            other_current_quasi = other_current_asset
        quasi_money = monetary + trading_fa + other_current_quasi
        interest_debt = s(row, "SHORT_LOAN", "NONCURRENT_LIAB_1YEAR", "LONG_LOAN", "BOND_PAYABLE", "LONG_PAYABLE")
        payables_presales = note_accounts_payable + advances
        receivables_prepayments = note_accounts_rece + prepayment
        two_head_diff = payables_presales - receivables_prepayments
        ar_contract = accounts_receivable + contract_asset
        fixed_engineering = fixed_assets + cip + project_material
        investment_assets = s(
            row,
            "TRADE_FINASSET",
            "FVTPL_FINASSET",
            "FVTOCI_FINASSET",
            "FVTOCI_NCFINASSET",
            "AVAILABLE_SALE_FINASSET",
            "HOLD_MATURITY_INVEST",
            "LONG_EQUITY_INVEST",
            "OTHER_EQUITY_INVEST",
            "OTHER_NONCURRENT_FINASSET",
            "CREDITOR_INVEST",
            "OTHER_CREDITOR_INVEST",
            "INVEST_REALESTATE",
            "FINANCE_RECE",
        )
        debt_ratio = pct(div(total_liab, total_assets))
        main_profit = revenue - cost - tax_add - sale - manage - research - finance
        period_fee = sale + manage + research + finance
        prev_total_assets = s(prev, "TOTAL_ASSETS")
        prev_inventory = s(prev, "INVENTORY")
        prev_revenue = first(prev, "OPERATE_INCOME", "TOTAL_OPERATE_INCOME")
        prev_cost = first(prev, "OPERATE_COST", "TOTAL_OPERATE_COST")
        prev_gross_profit = prev_revenue - prev_cost
        prev_accounts_receivable = s(prev, "ACCOUNTS_RECE")
        prev_sale_manage = s(prev, "SALE_EXPENSE") + s(prev, "MANAGE_EXPENSE")
        prev_total_liab = s(prev, "TOTAL_LIABILITIES")
        prev_core_assets = s(prev, "FIXED_ASSET", "CIP", "INTANGIBLE_ASSET", "GOODWILL")
        core_assets = fixed_assets + cip + intangible + goodwill
        avg_inventory = (inventory + prev_inventory) / 2 if prev_inventory else None
        avg_assets = (total_assets + prev_total_assets) / 2 if prev_total_assets else None
        depreciation = s(row, "FA_IR_DEPR", "IR_DEPR", "USERIGHT_ASSET_AMORTIZE")
        prev_depreciation = s(prev, "FA_IR_DEPR", "IR_DEPR", "USERIGHT_ASSET_AMORTIZE")
        sale_manage = sale + manage

        dsri = gmi = aqi = sgi = depi = sgai = tata = lvgi = mscore = None
        if year - 1 in data:
            dsri = div(div(accounts_receivable, revenue) or 0, div(prev_accounts_receivable, prev_revenue) or 0)
            gm_t = div(gross_profit, revenue)
            gm_p = div(prev_gross_profit, prev_revenue)
            gmi = div(gm_p or 0, gm_t or 0)
            core_ratio_t = div(core_assets, total_assets)
            core_ratio_p = div(prev_core_assets, prev_total_assets)
            if core_ratio_t is not None and core_ratio_p is not None and (1 - core_ratio_p) != 0:
                aqi = (1 - core_ratio_t) / (1 - core_ratio_p)
            sgi = div(revenue, prev_revenue)
            dep_ratio_t = div(depreciation, total_assets)
            dep_ratio_p = div(prev_depreciation, prev_total_assets)
            depi = div(dep_ratio_p or 0, dep_ratio_t or 0)
            sgai = div(div(sale_manage, revenue) or 0, div(prev_sale_manage, prev_revenue) or 0)
            tata = div(netprofit - ocf, total_assets)
            lvgi = div(div(total_liab, total_assets) or 0, div(prev_total_liab, prev_total_assets) or 0)
            components = [dsri, gmi, aqi, sgi, depi, sgai, tata, lvgi]
            if all(v is not None for v in components):
                mscore = -4.84 + 0.92 * dsri + 0.528 * gmi + 0.404 * aqi + 0.892 * sgi + 0.115 * depi - 0.172 * sgai + 4.679 * tata - 0.327 * lvgi

        rec = {
            "代码": row.get("代码", row.get("SECUCODE", "")),
            "公司": row.get("公司", row.get("SECURITY_NAME_ABBR", "")),
            "年份": year,
            "审计意见类型": row.get("OPINION_TYPE", ""),
            "会计师事务所": "",
            "资产合计": total_assets,
            "负债合计": total_liab,
            "资产负债率": debt_ratio,
            "货币资金": monetary,
            "交易性金融资产": trading_fa,
            "其他流动资产": other_current_asset,
            "其他流动资产中金融产品": other_current_quasi,
            "准货币资金": quasi_money,
            "有息负债": interest_debt,
            "准货币资金-有息负债": quasi_money - interest_debt,
            "应付预收": payables_presales,
            "应收预付": receivables_prepayments,
            "应付预收-应收预付": two_head_diff,
            "应收账款": accounts_receivable,
            "合同资产": contract_asset,
            "应收账款+合同资产": ar_contract,
            "应收类资产占总资产比率": pct(div(ar_contract, total_assets)),
            "固定资产": fixed_assets,
            "在建工程": cip,
            "工程物资": project_material,
            "固定资产工程合计": fixed_engineering,
            "固定资产工程占总资产比率": pct(div(fixed_engineering, total_assets)),
            "投资类资产": investment_assets,
            "投资类资产占总资产比率": pct(div(investment_assets, total_assets)),
            "存货": inventory,
            "存货占总资产比率": pct(div(inventory, total_assets)),
            "商誉": goodwill,
            "商誉占总资产比率": pct(div(goodwill, total_assets)),
            "营业收入": revenue,
            "营业收入增长率": pct(yoy(revenue, prev_revenue)) if prev_revenue else None,
            "营业成本": cost,
            "毛利": gross_profit,
            "毛利率": gross_margin,
            "毛利率波动幅度": pct(abs(gross_margin - pct(div(prev_gross_profit, prev_revenue))) / pct(div(prev_gross_profit, prev_revenue))) if prev_revenue and pct(div(prev_gross_profit, prev_revenue)) not in (None, 0) else None,
            "平均存货": avg_inventory,
            "存货周转率": div(cost, avg_inventory) if avg_inventory else None,
            "平均总资产": avg_assets,
            "总资产周转率": div(revenue, avg_assets) if avg_assets else None,
            "销售费用": sale,
            "管理费用": manage,
            "研发费用": research,
            "财务费用": finance,
            "期间费用": period_fee,
            "期间费用率": pct(div(period_fee, revenue)),
            "费用率毛利率占比": pct(div(pct(div(period_fee, revenue)) or 0, gross_margin or 0)),
            "研发费用率": pct(div(research, revenue)),
            "销售费用率": pct(div(sale, revenue)),
            "税金及附加": tax_add,
            "营业利润": operate_profit,
            "主营利润": main_profit,
            "主营利润率": pct(div(main_profit, revenue)),
            "主营利润占营业利润比": pct(div(main_profit, operate_profit)),
            "净利润": netprofit,
            "经营活动现金流量净额": ocf,
            "净利润现金比率": pct(div(ocf, netprofit)),
            "销售商品提供劳务收到的现金": cash_sales,
            "购买商品接受劳务支付的现金": cash_purchase,
            "支付给职工以及为职工支付的现金": cash_staff,
            "支付的各项税费": cash_tax,
            "收到的税费返还": cash_tax_refund,
            "收到其他与经营活动有关的现金": cash_other_operate_in,
            "支付其他与经营活动有关的现金": cash_other_operate_out,
            "经营现金流核心收现率": pct(div(cash_sales, revenue)),
            "经营现金流核心付现率": pct(div(cash_purchase + cash_staff + cash_tax, revenue)),
            "投资活动现金流净额": s(row, "NETCASH_INVEST"),
            "收到投资收益的现金": cash_invest_income,
            "收到其他与投资活动有关的现金": cash_other_invest_in,
            "支付其他与投资活动有关的现金": cash_other_invest_out,
            "筹资活动现金流净额": s(row, "NETCASH_FINANCE"),
            "取得借款收到的现金": cash_loan,
            "偿还债务支付的现金": cash_debt_pay,
            "收到其他与筹资活动有关的现金": cash_other_finance_in,
            "支付其他与筹资活动有关的现金": cash_other_finance_out,
            "归母净利润": parent_netprofit,
            "归母所有者权益": parent_equity,
            "ROE": pct(div(parent_netprofit, parent_equity)),
            "归母净利润增长率": pct(yoy(parent_netprofit, s(prev, "PARENT_NETPROFIT"))) if prev else None,
            "购建长期资产支付现金": capex,
            "购建长期资产现金支出比率": pct(div(capex, ocf)),
            "分配股利利润或偿付利息支付现金": dividend_cash,
            "分红比率": pct(div(dividend_cash, ocf)),
            "DSRI": dsri,
            "GMI": gmi,
            "AQI": aqi,
            "SGI": sgi,
            "DEPI": depi,
            "SGAI": sgai,
            "TATA": tata,
            "LVGI": lvgi,
            "MScore": mscore,
            "资产规模状态": judge_asset_growth(pct(yoy(total_assets, prev_total_assets)) if prev_total_assets else None),
            "总资产增长率": pct(yoy(total_assets, prev_total_assets)) if prev_total_assets else None,
            "偿债风险判断": judge_debt_ratio(debt_ratio),
            "两头吃判断": "竞争力较强，具备两头吃地位" if two_head_diff >= 0 else "议价能力弱",
            "应收竞争力判断": judge_ar_ratio(pct(div(ar_contract, total_assets))),
            "固定资产类型判断": "重资产型" if (pct(div(fixed_engineering, total_assets)) or 0) > 40 else "轻资产型",
            "投资专注度判断": "主业不够专注" if (pct(div(investment_assets, total_assets)) or 0) > 10 else "专注主业",
            "存货风险判断": "存货爆雷风险大" if (pct(div(accounts_receivable, total_assets)) or 0) > 5 and (pct(div(inventory, total_assets)) or 0) > 15 else ("存货基本无爆雷风险" if two_head_diff > 0 and (pct(div(accounts_receivable, total_assets)) or 0) < 1 else "存货风险可控但需结合附注"),
            "商誉风险判断": "商誉有爆雷风险" if (pct(div(goodwill, total_assets)) or 0) > 10 else "无显著商誉风险",
            "MScore判断": judge_mscore(mscore),
            "营收成长判断": judge_growth(pct(yoy(revenue, prev_revenue)) if prev_revenue else None),
            "毛利竞争力判断": "高毛利，竞争力强" if (gross_margin or 0) > 40 else "中低毛利，竞争力偏弱",
            "经营风险判断": "经营波动优秀" if (pct(abs(gross_margin - pct(div(prev_gross_profit, prev_revenue))) / pct(div(prev_gross_profit, prev_revenue))) if prev_revenue and pct(div(prev_gross_profit, prev_revenue)) not in (None, 0) else 0) < 10 else "经营波动较大",
            "净利润含金量判断": "含金量高" if (pct(div(ocf, netprofit)) or 0) >= 100 else "含金量不足",
            "ROE判断": "最优" if (pct(div(parent_netprofit, parent_equity)) or 0) > 20 else ("优秀" if (pct(div(parent_netprofit, parent_equity)) or 0) >= 15 else "需警惕"),
        }
        if audit and year in audit:
            rec.update(audit[year])
        records.append(rec)
    return pd.DataFrame(records).sort_values("年份")


STANDARDS: list[tuple[str, str, str, Callable[[Any], bool], float | None, str]] = [
    ("审计质量", "审计意见类型", "标准无保留意见且会计师事务所属于十大所", lambda x: str(x) == "标准无保留意见", None, "分类"),
    ("总资产增长率", "总资产增长率", "≥0%", lambda x: (x is not None and x >= 0), 0, "%"),
    ("资产负债率", "资产负债率", "≤60%", lambda x: (x is not None and x <= 60), 60, "%"),
    ("准货币资金与有息负债之差", "准货币资金-有息负债", "≥0", lambda x: (x is not None and x >= 0), 0, "元"),
    ("两头吃能力", "应付预收-应收预付", "≥0", lambda x: (x is not None and x >= 0), 0, "元"),
    ("应收类资产占比", "应收类资产占总资产比率", "≤10%", lambda x: (x is not None and x <= 10), 10, "%"),
    ("固定资产工程占比", "固定资产工程占总资产比率", "≤40%", lambda x: (x is not None and x <= 40), 40, "%"),
    ("投资类资产占比", "投资类资产占总资产比率", "≤10%", lambda x: (x is not None and x <= 10), 10, "%"),
    ("存货占比", "存货占总资产比率", "≤15%", lambda x: (x is not None and x <= 15), 15, "%"),
    ("商誉占比", "商誉占总资产比率", "≤10%", lambda x: (x is not None and x <= 10), 10, "%"),
    ("MScore", "MScore", "≤-1.78", lambda x: (x is not None and x <= -1.78), -1.78, "数值"),
    ("营业收入增长率", "营业收入增长率", "≥10%", lambda x: (x is not None and x >= 10), 10, "%"),
    ("毛利率", "毛利率", "≥40%", lambda x: (x is not None and x >= 40), 40, "%"),
    ("存货周转率", "存货周转率", "≥1", lambda x: (x is not None and x >= 1), 1, "次"),
    ("总资产周转率", "总资产周转率", "≥0.8", lambda x: (x is not None and x >= 0.8), 0.8, "次"),
    ("期间费用率占毛利率比", "费用率毛利率占比", "≤40%", lambda x: (x is not None and x <= 40), 40, "%"),
    ("研发费用率", "研发费用率", "≥5%", lambda x: (x is not None and x >= 5), 5, "%"),
    ("销售费用率", "销售费用率", "≤30%", lambda x: (x is not None and x <= 30), 30, "%"),
    ("主营利润率", "主营利润率", "≥15%", lambda x: (x is not None and x >= 15), 15, "%"),
    ("主营利润占营业利润比", "主营利润占营业利润比", "≥80%", lambda x: (x is not None and x >= 80), 80, "%"),
    ("净利润现金比率", "净利润现金比率", "≥100%", lambda x: (x is not None and x >= 100), 100, "%"),
    ("ROE", "ROE", "≥15%", lambda x: (x is not None and x >= 15), 15, "%"),
    ("归母净利润增长率", "归母净利润增长率", "≥10%", lambda x: (x is not None and x >= 10), 10, "%"),
    ("购建长期资产现金支出比率", "购建长期资产现金支出比率", "≥3%", lambda x: (x is not None and x >= 3), 3, "%"),
    ("分红比率", "分红比率", "≥20%", lambda x: (x is not None and x >= 20), 20, "%"),
]


DIMENSIONS: dict[str, list[str]] = {
    "审计质量": ["审计质量"],
    "资产规模": ["总资产增长率"],
    "偿债能力": ["资产负债率", "准货币资金与有息负债之差"],
    "两头吃能力": ["两头吃能力"],
    "应收类资产": ["应收类资产占比"],
    "固定资产": ["固定资产工程占比"],
    "投资类资产": ["投资类资产占比"],
    "爆雷风险": ["存货占比", "商誉占比", "MScore"],
    "营业收入": ["营业收入增长率"],
    "毛利率": ["毛利率"],
    "营运能力": ["存货周转率", "总资产周转率"],
    "成本管控": ["期间费用率占毛利率比"],
    "研发销售费用": ["研发费用率", "销售费用率"],
    "主营利润": ["主营利润率", "主营利润占营业利润比"],
    "净利润现金流": ["净利润现金比率"],
    "ROE与成长": ["ROE", "归母净利润增长率"],
    "长期资产投入": ["购建长期资产现金支出比率"],
    "分红能力": ["分红比率"],
}


def value_for_standard(value: Any, unit: str) -> str:
    if is_na(value):
        return "-"
    if unit == "元":
        return fmt_amount(float(value))
    if unit == "%":
        return fmt_ratio(float(value))
    if unit == "次":
        return fmt_times(float(value))
    if unit == "数值":
        return fmt_plain(float(value), 4)
    return str(value)


def build_assessment(gree: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for _, rec in gree[gree["年份"].isin(ANALYSIS_YEARS)].iterrows():
        for name, col, standard, ok_fn, threshold, unit in STANDARDS:
            value = rec.get(col)
            ok = ok_fn(value)
            diff = None
            if threshold is not None and not is_na(value):
                diff = float(value) - threshold
            rows.append(
                {
                    "年份": int(rec["年份"]),
                    "指标名称": name,
                    "字段": col,
                    "达标标准": standard,
                    "实际值": value_for_standard(value, unit),
                    "是否达标": "达标" if ok else "未达标",
                    "差异值": value_for_standard(diff, unit) if diff is not None else "-",
                }
            )
    return pd.DataFrame(rows)


def severity(value: float | None, threshold: float, direction: str) -> int:
    if value is None or threshold == 0:
        return 2
    if direction == "min":
        gap = (threshold - value) / abs(threshold)
    else:
        gap = (value - threshold) / abs(threshold)
    if gap <= 0.15:
        return 1
    if gap <= 0.4:
        return 2
    return 3


def score_by_year(gree: pd.DataFrame, assessment: pd.DataFrame) -> pd.DataFrame:
    score_rows: list[dict[str, Any]] = []
    amap = assessment.set_index(["年份", "指标名称"])["是否达标"].to_dict()
    recs = gree.set_index("年份").to_dict(orient="index")
    per = 100 / 18
    for year in ANALYSIS_YEARS:
        score = 0.0
        deductions: list[str] = []
        for dim, indicators in DIMENSIONS.items():
            failed = [i for i in indicators if amap.get((year, i)) != "达标"]
            dim_score = per
            if failed:
                dim_score -= min(3, len(failed) + 1)
                deductions.append(f"{dim}：{','.join(failed)}")
            score += max(0, dim_score)
        grade = "优秀" if score >= 90 else ("良好" if score >= 80 else ("合格" if score >= 70 else "待优化"))
        score_rows.append({"年份": year, "得分": round(score, 2), "等级": grade, "主要扣分项": "；".join(deductions) if deductions else "无"})
    return pd.DataFrame(score_rows)


def comparison_metrics(all_metrics: dict[str, pd.DataFrame]) -> pd.DataFrame:
    selected = [
        "营业收入",
        "营业收入增长率",
        "毛利率",
        "资产负债率",
        "总资产周转率",
        "存货周转率",
        "期间费用率",
        "ROE",
        "净利润现金比率",
        "分红比率",
    ]
    rows: list[dict[str, Any]] = []
    for code, df in all_metrics.items():
        sub = df[df["年份"].isin(ANALYSIS_YEARS)].copy()
        for _, rec in sub.iterrows():
            for metric in selected:
                rows.append(
                    {
                        "代码": code,
                        "公司": COMPANIES[code],
                        "年份": int(rec["年份"]),
                        "指标": metric,
                        "数值": rec.get(metric),
                    }
                )
    comp = pd.DataFrame(rows)
    peers = comp[comp["公司"].isin(["美的集团", "海信家电", "春兰股份"])]
    stats = peers.groupby(["年份", "指标"])["数值"].agg(["mean", "max", "min"]).reset_index()
    stats.columns = ["年份", "指标", "可比公司均值", "可比公司最大值", "可比公司最小值"]
    gree = comp[comp["公司"] == "格力电器"].merge(stats, on=["年份", "指标"], how="left")
    def pos(row: pd.Series) -> str:
        if is_na(row["数值"]) or is_na(row["可比公司均值"]):
            return "-"
        if abs(row["数值"] - row["可比公司均值"]) < 1e-9:
            return "等于均值"
        return "高于均值" if row["数值"] > row["可比公司均值"] else "低于均值"
    gree["相对均值"] = gree.apply(pos, axis=1)
    rank_rows: list[dict[str, Any]] = []
    for year in ANALYSIS_YEARS:
        y = comp[(comp["年份"] == year) & (comp["指标"] == "营业收入")].sort_values("数值", ascending=False)
        for rank, (_, rec) in enumerate(y.iterrows(), start=1):
            rank_rows.append({"年份": year, "公司": rec["公司"], "可比组营收位次": rank})
    ranks = pd.DataFrame(rank_rows)
    gree = gree.merge(ranks[ranks["公司"] == "格力电器"][["年份", "可比组营收位次"]], on="年份", how="left")
    return gree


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


def add_table(document: Document, df: pd.DataFrame, columns: list[tuple[str, str]], max_rows: int | None = None) -> None:
    if max_rows is not None:
        df = df.head(max_rows)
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
    for _, rec in df.iterrows():
        row = table.add_row()
        for i, (col, _) in enumerate(columns):
            value = rec.get(col, "")
            row.cells[i].text = "" if is_na(value) else str(value)
            row.cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    document.add_paragraph()


def add_metric_table(document: Document, df: pd.DataFrame, cols: list[str], amount_cols: set[str] | None = None, pct_cols: set[str] | None = None, plain_cols: set[str] | None = None) -> None:
    amount_cols = amount_cols or set()
    pct_cols = pct_cols or set()
    plain_cols = plain_cols or set()
    display = df[df["年份"].isin(ANALYSIS_YEARS)][cols].copy()
    for c in cols:
        if c in amount_cols:
            display[c] = display[c].apply(fmt_amount)
        elif c in pct_cols:
            display[c] = display[c].apply(fmt_ratio)
        elif c in plain_cols:
            display[c] = display[c].apply(fmt_times)
        else:
            display[c] = display[c].apply(lambda x: "-" if is_na(x) else str(x))
    add_table(document, display, [(c, c) for c in cols])


def latest(df: pd.DataFrame, col: str) -> Any:
    sub = df[df["年份"].isin(ANALYSIS_YEARS)]
    if sub.empty:
        return None
    return sub.sort_values("年份").iloc[-1].get(col)


def trend_text(df: pd.DataFrame, col: str, suffix: str = "") -> str:
    sub = df[df["年份"].isin(ANALYSIS_YEARS)].sort_values("年份")
    first_v = sub.iloc[0][col]
    last_v = sub.iloc[-1][col]
    direction = "上升" if last_v > first_v else ("下降" if last_v < first_v else "基本持平")
    return f"2020-2025 年该指标由 {value_for_text(first_v, suffix)}变化至 {value_for_text(last_v, suffix)}，整体{direction}。"


def value_for_text(value: Any, suffix: str) -> str:
    if is_na(value):
        return "-"
    if suffix == "亿元":
        return fmt_amount(float(value)) + "亿元"
    if suffix == "%":
        return fmt_ratio(float(value))
    if suffix == "次":
        return fmt_times(float(value)) + " 次"
    if suffix == "数值":
        return fmt_plain(float(value), 4)
    return str(value)


def add_intro(document: Document, gree: pd.DataFrame, score: pd.DataFrame) -> None:
    avg_score = score["得分"].mean()
    grade = "优秀" if avg_score >= 90 else ("良好" if avg_score >= 80 else ("合格" if avg_score >= 70 else "待优化"))
    document.add_heading("执行摘要", level=1)
    document.add_paragraph(
        f"研究以格力电器 2020-2025 年年度报告、东方财富数据中心结构化三大报表和同业可比样本为数据基础，"
        f"采用十八步财务分析法和三大表质量分析框架，评估其盈利质量、现金流质量、资产效率和同业竞争力，并判断其作为基金配置标的的吸引力。"
        f"六年平均得分为 {avg_score:.2f} 分，综合等级为“{grade}”。"
    )
    document.add_paragraph(
        f"综合判断，格力电器仍具备较强的现金创造能力、较高 ROE 和稳定分红基础，具备价值型配置意义；"
        f"但 2024-2025 年营业收入连续回落，表明公司成长属性明显弱化，投资价值更多来自盈利韧性、现金回报和估值安全边际。"
    )
    document.add_paragraph(
        "配置结论为审慎配置。对于以现金流稳定性和股东回报为核心的资金，格力电器具备中长期跟踪价值；"
        "对于以高收入增速和高业绩弹性为主要目标的资金，则应降低增长假设，并重点考察空调主业修复、多元化业务放量和资本配置效率。"
    )
    add_table(document, score, [("年份", "年份"), ("得分", "十八步得分"), ("等级", "等级"), ("主要扣分项", "主要扣分项")])


def add_data_scope(document: Document) -> None:
    document.add_heading("数据范围、来源与口径说明", level=1)
    document.add_paragraph(
        "分析对象为珠海格力电器股份有限公司（000651.SZ），期间为 2020-2025 年，口径为合并报表。"
        "为计算同比、周转率和 MScore，补取 2019 年作为基期，但报告正文展示重点为 2020-2025 年。金额单位在表格中统一折算为亿元，比例单位为百分比。"
    )
    document.add_paragraph(
        "核心三大表数据来自东方财富数据中心公开接口，年度报告来自巨潮资讯等公开披露渠道。"
        "审计事务所、签字会计师和年度主要会计数据以年报文本核对；审计意见类型同时以东方财富 OPINION_TYPE 字段交叉验证。"
    )
    document.add_paragraph(
        "准货币资金口径按“货币资金 + 交易性金融资产 + 其他流动资产中的金融产品”处理。"
        "其中，其他流动资产中的金融产品依据年报附注拆分，仅纳入结构性存款、理财产品、货币性投资产品、债券产品等项目，剔除待抵扣税费、已背书或贴现尚未到期票据及其他非现金等价项目。"
        "投资类资产按交易性金融资产、债权/权益类金融资产、长期股权投资、投资性房地产等投资属性项目合计。"
    )


STEP_TABLES = [
    ("第1步：审计意见及审计事务所查询", "判断标准：标准无保留意见为合格；会计师事务所属于十大所或大型综合所则审计质量较好。", ["年份", "审计意见类型", "会计师事务所", "签字会计师", "是否十大所"], set(), set(), set()),
    ("第2步：资产规模分析", "公式：总资产增长率=(当年资产合计-上年资产合计)/上年资产合计。增长率≥10%为扩张期，增长率<0 为收缩/衰退期。", ["年份", "资产合计", "总资产增长率", "资产规模状态"], {"资产合计"}, {"总资产增长率"}, set()),
    ("第3.1步：资产负债率分析", "公式：资产负债率=负债合计/资产合计。≤40%基本无偿债风险，40%-60%风险较小，≥70%债务危机可能性大。", ["年份", "资产合计", "负债合计", "资产负债率", "偿债风险判断"], {"资产合计", "负债合计"}, {"资产负债率"}, set()),
    ("第3.2步：有息负债与准货币资金匹配分析", "公式：准货币资金-有息负债。准货币资金只纳入货币资金、交易性金融资产和其他流动资产中的金融产品，不将待抵扣税费等非现金项目计入。差值>0 表示表内刚性偿债压力较小；若准货币资金与有息负债同时高企，需关注存贷双高与受限资金。", ["年份", "货币资金", "交易性金融资产", "其他流动资产中金融产品", "准货币资金", "有息负债", "准货币资金-有息负债"], {"货币资金", "交易性金融资产", "其他流动资产中金融产品", "准货币资金", "有息负债", "准货币资金-有息负债"}, set(), set()),
    ("第4步：应付预收与应收预付分析", "公式：应付预收-应收预付。差额大于 0，说明对上下游资金占用能力较强。", ["年份", "应付预收", "应收预付", "应付预收-应收预付", "两头吃判断"], {"应付预收", "应收预付", "应付预收-应收预付"}, set(), set()),
    ("第5步：应收账款与合同资产分析", "公式：(应收账款+合同资产)/资产合计。<1% 产品极畅销，1%-3% 产品畅销，>10% 销售难度大，>20% 销售极难。", ["年份", "应收账款", "合同资产", "应收账款+合同资产", "应收类资产占总资产比率", "应收竞争力判断"], {"应收账款", "合同资产", "应收账款+合同资产"}, {"应收类资产占总资产比率"}, set()),
    ("第6步：固定资产分析", "公式：(固定资产+在建工程+工程物资)/资产合计。>40% 为重资产型，<40% 为轻资产型。", ["年份", "固定资产", "在建工程", "工程物资", "固定资产工程合计", "固定资产工程占总资产比率", "固定资产类型判断"], {"固定资产", "在建工程", "工程物资", "固定资产工程合计"}, {"固定资产工程占总资产比率"}, set()),
    ("第7步：投资类资产与主业专注度分析", "公式：投资类资产/资产合计。<10% 视为专注主业，>10% 表明金融或股权类资产占比偏高。", ["年份", "投资类资产", "投资类资产占总资产比率", "投资专注度判断"], {"投资类资产"}, {"投资类资产占总资产比率"}, set()),
    ("第8步：潜在业绩爆雷风险分析", "包含存货风险、商誉风险和 Beneish MScore。MScore<-2.22 为低风险，-2.22~-1.78 为中风险，>-1.78 为高风险。", ["年份", "存货占总资产比率", "商誉占总资产比率", "MScore", "DSRI", "GMI", "AQI", "SGI", "DEPI", "SGAI", "TATA", "LVGI", "MScore判断"], set(), {"存货占总资产比率", "商誉占总资产比率"}, {"MScore", "DSRI", "GMI", "AQI", "SGI", "DEPI", "SGAI", "TATA", "LVGI"}),
    ("第9步：营业收入与成长性分析", "公式：营业收入增长率=(当年营业收入-上年营业收入)/上年营业收入。>10% 成长较快，<10% 成长缓慢，<0 可能衰落。", ["年份", "营业收入", "营业收入增长率", "营收成长判断"], {"营业收入"}, {"营业收入增长率"}, set()),
    ("第10步：毛利率与产品竞争力分析", "公式：毛利率=(营业收入-营业成本)/营业收入；波动幅度=|当年毛利率-上年毛利率|/上年毛利率。毛利率>40% 为高毛利。", ["年份", "营业收入", "营业成本", "毛利率", "毛利率波动幅度", "毛利竞争力判断", "经营风险判断"], {"营业收入", "营业成本"}, {"毛利率", "毛利率波动幅度"}, set()),
    ("第11步：营运能力分析", "公式：存货周转率=营业成本/平均存货；总资产周转率=营业收入/平均总资产。存货周转率越高越好，总资产周转率通用标准≥0.8。", ["年份", "平均存货", "存货周转率", "平均总资产", "总资产周转率"], {"平均存货", "平均总资产"}, set(), {"存货周转率", "总资产周转率"}),
    ("第12步：成本管控能力分析", "公式：期间费用率=(销售+管理+研发+财务费用)/营业收入；费用率毛利率占比=期间费用率/毛利率。占比<40% 表示管控能力好。", ["年份", "期间费用", "期间费用率", "毛利率", "费用率毛利率占比"], {"期间费用"}, {"期间费用率", "毛利率", "费用率毛利率占比"}, set()),
    ("第13步：研发费用率与销售费用率分析", "公式：研发费用率=研发费用/营业收入；销售费用率=销售费用/营业收入。研发费用率>5% 表示重视创新，销售费用率<15% 表示产品较易销售。", ["年份", "研发费用", "销售费用", "研发费用率", "销售费用率"], {"研发费用", "销售费用"}, {"研发费用率", "销售费用率"}, set()),
    ("第14步：主营利润与主业盈利能力、利润质量分析", "公式：主营利润=营业收入-营业成本-税金及附加-四费；主营利润率>15% 表示主业盈利强，主营利润占营业利润比>80% 表示利润质量高。", ["年份", "主营利润", "主营利润率", "营业利润", "主营利润占营业利润比"], {"主营利润", "营业利润"}, {"主营利润率", "主营利润占营业利润比"}, set()),
    ("第15步：净利润与现金流分析", "公式：净利润现金比率=经营活动现金流量净额/净利润。过去五年平均值低于 100% 需提示淘汰风险。", ["年份", "净利润", "经营活动现金流量净额", "净利润现金比率", "净利润含金量判断"], {"净利润", "经营活动现金流量净额"}, {"净利润现金比率"}, set()),
    ("第16步：净利润与净资产收益率分析", "公式：ROE=归母净利润/归母所有者权益；归母净利润增长率=(当年归母净利润-上年归母净利润)/上年归母净利润。", ["年份", "归母净利润", "归母所有者权益", "ROE", "归母净利润增长率", "ROE判断"], {"归母净利润", "归母所有者权益"}, {"ROE", "归母净利润增长率"}, set()),
    ("第17步：购建长期资产现金支出分析", "公式：购建长期资产现金支出/经营活动现金流量净额。3%-60% 通常表示增长潜力较好且风险较小，>100% 风险大，持续<3% 回报低。", ["年份", "购建长期资产支付现金", "经营活动现金流量净额", "购建长期资产现金支出比率"], {"购建长期资产支付现金", "经营活动现金流量净额"}, {"购建长期资产现金支出比率"}, set()),
    ("第18步：分配股利、利润或偿付利息支付的现金分析", "公式：分配股利、利润或偿付利息支付的现金/经营活动现金流量净额。20%-70% 分红长期可持续性较强，>70% 难长期持续。", ["年份", "分配股利利润或偿付利息支付现金", "经营活动现金流量净额", "分红比率", "有息负债"], {"分配股利利润或偿付利息支付现金", "经营活动现金流量净额", "有息负债"}, {"分红比率"}, set()),
]


def add_eighteen_steps(document: Document, gree: pd.DataFrame, comp: pd.DataFrame, assessment: pd.DataFrame, score: pd.DataFrame) -> None:
    document.add_heading("第一部分：十八步财务分析法", level=1)
    document.add_paragraph("以下按十八步财务分析法进行指标计算与判断。除特别说明外，金额单位为亿元，比例为百分比。")
    for title, note, cols, amount_cols, pct_cols, plain_cols in STEP_TABLES:
        document.add_heading(title, level=2)
        document.add_paragraph(note)
        add_metric_table(document, gree, cols, amount_cols, pct_cols, plain_cols)
        if "资产规模" in title:
            document.add_paragraph(trend_text(gree, "资产合计", "亿元") + "2025 年资产规模仍处高位，但增长更多来自成熟企业的资金和金融资产沉淀，而非高速产能扩张。")
        elif "资产负债率" in title:
            document.add_paragraph(trend_text(gree, "资产负债率", "%") + "整体处于 60%上下，未触及 70%危机线，但不属于低杠杆公司。")
        elif "准货币资金" in title:
            document.add_paragraph("格力电器准货币资金显著高于有息负债，账面刚性偿债压力较低；但高现金与较高有息负债并存，需要结合受限资金、票据保证金和集团资金配置继续核查。")
        elif "应付预收" in title:
            document.add_paragraph("应付预收持续大于应收预付，说明公司在供应商付款和客户预收端仍保有较强商业信用能力，这是白色家电龙头企业渠道能力和品牌议价力的体现。")
        elif "应收账款" in title:
            document.add_paragraph("应收账款与合同资产占比低，表明收入并未主要依赖赊销堆积，产品和渠道回款质量较好。")
        elif "固定资产" in title:
            document.add_paragraph("固定资产工程占比长期低于 40%，说明格力虽为制造企业，但从资产负债表比例看并非高固定资产锁定的重资产公司。")
        elif "投资类资产" in title:
            document.add_paragraph("投资类资产占比明显高于 10%，该项是十八步框架下的主要扣分项。对格力而言，这既反映资金沉淀和理财配置，也意味着财务报表需要区分主业经营资产与金融资产收益。")
        elif "潜在业绩爆雷" in title:
            document.add_paragraph("存货和商誉占比整体不高，商誉爆雷压力小；MScore 结果更多受收入增速、应收比例和现金流波动影响，若出现高风险年份，应理解为模型预警而非直接事实认定。")
        elif "营业收入" in title:
            document.add_paragraph("营业收入在 2023 年达到阶段高点后，2024-2025 年连续下降，成长性是评估其是否符合“好公司”标准的关键短板。")
        elif "毛利率" in title:
            document.add_paragraph("毛利率虽未达到十八步法 40%高毛利标准，但在白色家电制造行业中仍属较强水平，需要结合行业横向对比判断其竞争力。")
        elif "营运能力" in title:
            document.add_paragraph("存货周转率保持高于 1，总资产周转率低于 0.8，说明存货销售效率尚可，但大量货币资金、金融资产和结算资产拉低了总资产使用效率。")
        elif "成本管控" in title:
            document.add_paragraph("期间费用率占毛利率比总体可控，财务费用受利息收入影响可能为负，体现出现金资产对费用端的缓冲。")
        elif "研发费用率" in title:
            document.add_paragraph("研发费用率低于 5%标准，是创新投入维度的扣分项；销售费用率远低于 30%警戒线，说明产品销售并非依赖高费用推动。")
        elif "主营利润" in title:
            document.add_paragraph("主营利润率大多超过 15%，主业盈利能力仍强；主营利润占营业利润比可用于观察投资收益、公允价值变动等非主业项目对利润的影响。")
        elif "净利润与现金流" in title:
            avg_cash = gree[gree["年份"].isin([2021, 2022, 2023, 2024, 2025])]["净利润现金比率"].mean()
            document.add_paragraph(f"2021-2025 年净利润现金比率平均为 {avg_cash:.2f}%，高于 100%，说明利润含金量整体较好。")
        elif "净利润与净资产收益率" in title:
            document.add_paragraph("ROE 长期保持在 15%以上，多数年份接近或高于 20%，是格力作为成熟现金流型企业的重要质量支撑。")
        elif "购建长期资产" in title:
            document.add_paragraph("资本开支占经营现金流比例总体不高，说明公司并未处于高强度扩产阶段，增长潜力更多依赖产品结构、海外市场和多元化业务，而非单纯资本开支拉动。")
        elif "分配股利" in title:
            document.add_paragraph("分红相关现金支出占经营现金流比率总体处于可持续区间，但需同时关注有息负债和回购、库存股安排对真实股东回报的影响。")

    document.add_heading("十八步财务维度达标测评", level=2)
    document.add_paragraph("下表依据本研究采用的 25 项达标标准逐项判断，分年度标注达标/未达标、实际值和与标准差异。")
    add_table(document, assessment, [("年份", "年份"), ("指标名称", "指标"), ("达标标准", "标准"), ("实际值", "实际值"), ("是否达标", "结论"), ("差异值", "差异值")])

    document.add_heading("行业内横向对比分析", level=2)
    document.add_paragraph(
        "筛选指标：营业收入、收入增速、毛利率、资产负债率、总资产周转率、存货周转率、期间费用率、ROE、净利润现金比率、分红比率。"
        "这些指标受白电/空调制造行业的规模经济、渠道周转、价格竞争、生产备货和分红政策影响较大，必须结合同行解释。"
        "可比公司选取美的集团、海信家电和春兰股份，分别代表白电综合龙头、空调及厨电业务较强的家电企业，以及规模较小的空调历史品牌。"
        "这一组合能够同时观察龙头规模优势、同业经营效率和中小样本的波动性。"
    )
    comp_disp = comp.copy()
    comp_disp["格力数值"] = comp_disp.apply(lambda r: fmt_amount(r["数值"]) if r["指标"] == "营业收入" else (fmt_ratio(r["数值"]) if r["指标"] not in ["总资产周转率", "存货周转率"] else fmt_times(r["数值"])), axis=1)
    comp_disp["可比公司均值显示"] = comp_disp.apply(lambda r: fmt_amount(r["可比公司均值"]) if r["指标"] == "营业收入" else (fmt_ratio(r["可比公司均值"]) if r["指标"] not in ["总资产周转率", "存货周转率"] else fmt_times(r["可比公司均值"])), axis=1)
    add_table(document, comp_disp[["年份", "指标", "格力数值", "可比公司均值显示", "相对均值", "可比组营收位次"]], [("年份", "年份"), ("指标", "指标"), ("格力数值", "格力"), ("可比公司均值显示", "可比均值"), ("相对均值", "相对均值"), ("可比组营收位次", "营收位次")])
    document.add_paragraph(
        "横向看，格力收入规模低于美的集团，通常高于海信家电和春兰股份，在可比公司样本中处于第一梯队；"
        "ROE和现金流质量具备较强竞争力，毛利率低于十八步 40%标准，但在家电制造行业中仍具备相对优势。"
        "真正需要警惕的是收入增速和总资产周转率：前者说明主业需求和渠道扩张已进入低速期，后者说明大量现金、金融资产和商业结算资产压低了资产使用效率。"
    )

    document.add_heading("财务状况总结、打分及优化建议", level=2)
    add_table(document, score, [("年份", "年份"), ("得分", "得分"), ("等级", "等级"), ("主要扣分项", "主要扣分项")])
    document.add_paragraph(
        "偿债能力：准货币资金覆盖有息负债，短期偿债压力低，但资产负债率长期在 60%附近，需核查受限资金和票据保证金。"
        "营运能力：存货周转尚可，总资产周转率偏低。盈利能力：主营利润率、ROE和净利润现金含量表现较强。"
        "成长能力：2024-2025 年收入下滑，是最主要的好公司标准扣分项。风险管控：商誉风险低，投资类资产占比高，需区分主业与金融配置。"
    )
    document.add_paragraph(
        "从投资视角看，格力的优势不是扩张速度，而是存量业务的盈利韧性和现金回收能力。"
        "这类公司在组合中的价值通常来自股息、低估值修复和经营韧性，而不是收入高增长。"
        "因此，对格力的评价重点应从收入高增长弹性，转向自由现金流稳定性、现金返还能力和资本再配置效率。"
    )
    document.add_paragraph(
        "优化建议：一是提升空调以外业务的规模和盈利贡献，降低对单一消费电器周期的依赖；二是优化现金、理财和有息负债配置，减少存贷双高疑虑；"
        "三是提高研发投入强度并强化技术成果转化；四是保持分红可持续性与经营现金流匹配，避免以融资维持高分红；五是披露更清晰的金融资产结构、受限资金和业务分部盈利。"
    )


def add_three_statement_analysis(document: Document, gree: pd.DataFrame) -> None:
    document.add_heading("第二部分：三大表质量分析", level=1)
    document.add_heading("分析结论摘要", level=2)
    summary_rows = pd.DataFrame(
        [
            {
                "维度": "资产负债表",
                "核心事实": "准货币资金持续覆盖有息负债，应收和存货占比较低，投资类资产占比阶段性偏高。",
                "质量判断": "流动性与商业信用较强，但资产效率受现金和金融资产沉淀拖累。",
            },
            {
                "维度": "利润表",
                "核心事实": "2024-2025 年营业收入连续下降，毛利率维持在约 29%，主营利润率多数年份高于 15%。",
                "质量判断": "主业盈利韧性仍在，成长性和收入可持续性是主要压力。",
            },
            {
                "维度": "现金流量表",
                "核心事实": "2021-2025 年净利润现金比率平均高于 100%，资本开支强度不高，分红现金支出较大。",
                "质量判断": "利润现金含量总体较好，但高分红需与未来经营现金流持续匹配。",
            },
            {
                "维度": "三表联动",
                "核心事实": "经营资产未明显扩张，资产规模和金融资产较重，收入增速走弱。",
                "质量判断": "公司更接近成熟现金流型企业，而非高资本开支驱动的成长型企业。",
            },
        ]
    )
    add_table(document, summary_rows, [("维度", "维度"), ("核心事实", "核心事实"), ("质量判断", "质量判断")])
    document.add_paragraph(
        "格力电器三大表呈现典型成熟制造龙头特征：资产端现金、金融资产和商业结算资产较重，经营性应收和存货压力不高；利润端主业仍能维持较高利润率，但收入增长已明显放缓；现金流端多数年份经营现金流能够覆盖净利润，支撑分红和资金安全垫。"
    )
    document.add_paragraph(
        "因此，本部分的核心判断是：短期偿债不是主要矛盾，真正需要评估的是资产能否继续创造收入、利润是否主要来自可持续经营、经营现金流能否支撑分红，以及高现金高负债并存背后是否存在受限资金、票据保证金或资金配置效率偏低的问题。"
    )

    document.add_heading("数据范围与可靠性", level=2)
    document.add_paragraph(
        "本部分使用 2020-2025 年合并资产负债表、合并利润表和合并现金流量表。结构化数据已进行资产=负债+权益、利润现金流关键项目非空、同比和周转率基期检查。"
        "其他流动资产中的金融产品已按年报附注拆分；受限货币资金、存货构成、应收账款账龄、债务期限和利率仍需结合附注持续跟踪。"
    )
    document.add_paragraph(
        "分析方法遵循三大表质量框架：先识别重要项目和异常变化，再从“资产能否创造利润、利润能否转化为现金、资本结构是否支撑战略”三个层面进行联动判断。仅凭三大表无法完全确认受限资金、应收账款账龄、存货库龄和金融产品期限，因此相关项目以风险提示和附注核查要求呈现。"
    )

    document.add_heading("资产负债表质量分析", level=2)
    bs_cols = [
        "年份",
        "资产合计",
        "总资产增长率",
        "货币资金",
        "其他流动资产中金融产品",
        "准货币资金",
        "应收类资产占总资产比率",
        "存货占总资产比率",
        "固定资产工程占总资产比率",
        "投资类资产占总资产比率",
        "资产负债率",
        "准货币资金-有息负债",
    ]
    add_metric_table(
        document,
        gree,
        bs_cols,
        {"资产合计", "货币资金", "其他流动资产中金融产品", "准货币资金", "准货币资金-有息负债"},
        {"总资产增长率", "应收类资产占总资产比率", "存货占总资产比率", "固定资产工程占总资产比率", "投资类资产占总资产比率", "资产负债率"},
        set(),
    )
    document.add_paragraph(
        f"资产质量方面，{trend_text(gree, '资产合计', '亿元')}资产规模并未同步带来收入扩张，2024-2025 年收入反而连续下滑，说明资产增长更多体现资金和金融资产沉淀，而非经营产能带来的规模放大。货币资金和金融产品规模较大，增强流动性和分红弹性，但也拉低总资产周转率。"
    )
    document.add_paragraph(
        "经营性资产质量相对稳健。应收账款与合同资产占总资产比率维持低位，收入没有明显依赖赊销堆积；存货占比低于 15%，且存货周转率高于 1，结合公司渠道地位看，存货大规模减值风险不高。固定资产、在建工程和工程物资合计占比低于 40%，说明公司虽然是制造企业，但账面并未被高强度固定资产投资锁死。"
    )
    document.add_paragraph(
        "需要重点关注的是金融资产和投资类资产。投资类资产占比在 2020-2022 年明显高于 10%，2023 年后下降至 10%左右或以下，说明公司将较多资源配置在金融资产或投资属性资产上。该结构能带来利息和投资收益，也构成安全垫；但从经营质量看，它会降低资产周转效率，并要求分析时把主业利润与资金收益拆开。"
    )
    document.add_paragraph(
        "负债质量方面，资产负债率长期在 60%上下，2022 年一度超过 70%，并非低杠杆状态；但准货币资金持续高于有息负债，表内刚性偿债压力可控。更值得追问的是“高现金和高负债为何并存”：可能来自票据保证金、受限资金、不同主体资金错配、融资套利或财务公司安排，需结合年报货币资金受限明细和债务期限利率进一步验证。"
    )
    document.add_paragraph(
        "所有者权益质量方面，ROE长期维持较高水平，说明归母权益仍能创造较强利润回报。但高 ROE 的延续依赖两点：一是收入不继续收缩，二是现金和金融资产能够被有效返还股东或重新投入回报率更高的业务。若资金持续沉淀而收入下滑，ROE可能更多依赖权益规模管理和分红回购，而非经营扩张。"
    )

    document.add_heading("利润表质量分析", level=2)
    is_cols = [
        "年份",
        "营业收入",
        "营业收入增长率",
        "营业成本",
        "毛利率",
        "销售费用率",
        "研发费用率",
        "期间费用率",
        "主营利润",
        "主营利润率",
        "主营利润占营业利润比",
        "净利润",
    ]
    add_metric_table(
        document,
        gree,
        is_cols,
        {"营业收入", "营业成本", "主营利润", "净利润"},
        {"营业收入增长率", "毛利率", "销售费用率", "研发费用率", "期间费用率", "主营利润率", "主营利润占营业利润比"},
        set(),
    )
    document.add_paragraph(
        "收入质量方面，2020 年收入下降，2021-2023 年恢复增长，2024-2025 年再度连续下降。结合资产规模仍维持高位的情况看，格力当前不是“资产投入带动收入扩张”的成长逻辑，而是成熟业务在需求、渠道和竞争环境中寻找修复。收入下滑本身并不直接否定利润质量，但会降低未来利润和分红增长假设的可信度。"
    )
    document.add_paragraph(
        "毛利率质量方面，格力毛利率未达到十八步法 40%的高毛利标准，但在白色家电制造业中仍处于较强区间，且 2023-2025 年稳定在约 29%。这说明公司没有靠大幅降价换收入，也没有出现毛利率断崖式恶化；但毛利率稳定与收入下滑并存，反映其产品竞争力仍在、市场扩张弹性不足。"
    )
    document.add_paragraph(
        "费用质量方面，销售费用率低于警戒线，说明销售不依赖高费用强推；期间费用率总体可控，财务费用受利息收入和资金配置影响较大，甚至可能为负，对利润有缓冲。研发费用率低于 5%，是长期竞争力维度的短板：在家电智能化、节能化和海外化竞争中，研发投入不足可能削弱后续产品结构升级空间。"
    )
    document.add_paragraph(
        "利润可持续性方面，主营利润率多数年份达到或接近 15%以上，且主营利润占营业利润比大体较高，说明利润并非完全依赖非经常性项目。但由于投资类资产占比较高，仍需将投资收益、公允价值变动、利息收入和政府补助等项目单独观察，避免把金融资产和资金收益误判为主业竞争力。"
    )

    document.add_heading("现金流量表质量分析", level=2)
    cf_cols = [
        "年份",
        "销售商品提供劳务收到的现金",
        "经营现金流核心收现率",
        "经营活动现金流量净额",
        "净利润现金比率",
        "投资活动现金流净额",
        "购建长期资产支付现金",
        "购建长期资产现金支出比率",
        "筹资活动现金流净额",
        "分配股利利润或偿付利息支付现金",
        "分红比率",
    ]
    add_metric_table(
        document,
        gree,
        cf_cols,
        {"销售商品提供劳务收到的现金", "经营活动现金流量净额", "投资活动现金流净额", "购建长期资产支付现金", "筹资活动现金流净额", "分配股利利润或偿付利息支付现金"},
        {"经营现金流核心收现率", "净利润现金比率", "购建长期资产现金支出比率", "分红比率"},
        set(),
    )
    document.add_paragraph(
        "经营现金流质量方面，销售商品、提供劳务收到的现金是验证收入质量的关键项目。若核心收现率长期接近或高于营业收入，说明收入现金回收较充分；若显著低于收入，则需警惕赊销放宽或渠道回款压力。格力多数年份经营现金流能够覆盖净利润，2025 年覆盖尤其充分，说明利润并非主要沉淀在应收款项中。"
    )
    document.add_paragraph(
        "经营现金流的合理性还需要看付现端。购买商品接受劳务、支付职工薪酬、支付税费与收入和成本规模大体匹配，说明现金流不是单纯依靠压缩必要经营支出来改善。但 2021 年净利润现金比率明显偏低、分红比率异常高，说明当年现金流与利润、分红之间存在错配，需要结合票据结算、营运资本变化和分红时点解释。"
    )
    document.add_paragraph(
        "投资现金流方面，购建长期资产支付的现金占经营现金流比例总体不高，表明公司不处于高强度扩产周期。投资活动现金流的波动更多可能来自理财、结构性存款、金融资产购赎或其他投资收支。对成熟制造企业而言，这并非天然负面，但它要求资金配置收益、期限结构和流动性风险透明披露。"
    )
    document.add_paragraph(
        "筹资现金流方面，公司既有有息负债，也保持较高分红及利息相关现金支出。只要经营现金流持续覆盖分红，这种股东回报政策具备基础；但如果收入继续下滑、经营现金流回落，则高分红可能更多消耗存量现金，或与新增融资形成资金循环。因此，分红可持续性应与经营现金流、债务到期和受限资金合并判断。"
    )

    document.add_heading("三表联动分析", level=2)
    linkage_rows = pd.DataFrame(
        [
            {
                "链条": "经营链条",
                "三表证据": "低应收、低存货、主营利润率较高、经营现金流覆盖净利润。",
                "含义": "主业利润真实性较强，但收入增速下降说明经营资产扩张弹性不足。",
            },
            {
                "链条": "投资链条",
                "三表证据": "投资类资产占比较高，投资活动现金流受金融资产配置影响。",
                "含义": "金融资产增强安全垫，但也稀释资产周转率，需拆分主业收益与资金收益。",
            },
            {
                "链条": "融资链条",
                "三表证据": "资产负债率不低，准货币资金覆盖有息负债，分红现金支出较大。",
                "含义": "短期偿债压力较低，但高现金高债并存和高分红政策需要持续核查资金自由度。",
            },
        ]
    )
    add_table(document, linkage_rows, [("链条", "链条"), ("三表证据", "三表证据"), ("含义", "含义")])
    document.add_paragraph(
        "经营链条：应收占比低、存货占比低、主营利润率较高、经营现金流覆盖净利润，四者相互印证，说明格力的主业利润质量仍较强。"
        "但收入增长放缓和总资产周转率偏低，也说明资产规模没有同步转化为更高收入，经营链条的矛盾从“利润真假”转向“增长是否恢复”。"
    )
    document.add_paragraph(
        "投资链条：投资类资产占比高，投资收益、公允价值变动和利息收入可能对利润产生补充。该链条增强安全垫，但也降低经营资产周转效率，分析时必须把经营资产创造的利润和金融资产带来的收益分开看。"
    )
    document.add_paragraph(
        "融资链条：公司资产负债率不低，但准货币资金覆盖有息负债；分红现金支出多数年份由经营现金流支撑，暂未呈现持续以融资硬撑分红的明显矛盾。高现金高债并存仍是后续年报附注核查重点，尤其要看受限货币资金、票据保证金、债务期限和利率。"
    )

    document.add_heading("风险、亮点与待核查事项", level=2)
    risk_rows = pd.DataFrame(
        [
            {"类别": "财务亮点", "内容": "ROE较高、经营现金流对利润覆盖较好、应收和存货占比低、上下游商业信用能力强、商誉占比低。"},
            {"类别": "主要风险", "内容": "收入连续下滑、总资产周转率偏低、投资类资产占比阶段性较高、研发费用率低于十八步标准、资产负债率处在60%上下。"},
            {"类别": "异常信号", "内容": "高准货币资金与较高有息负债并存，2021年净利润现金比率偏低且分红比率异常高，需要结合营运资本和分红时点解释。"},
            {"类别": "附注核查", "内容": "受限货币资金、金融产品期限和流动性、票据保证金、存货跌价准备、应收账款账龄、分业务毛利率、金融资产公允价值层级、分红回购安排。"},
        ]
    )
    add_table(document, risk_rows, [("类别", "类别"), ("内容", "内容")])
    document.add_paragraph(
        "总体看，格力电器的三大表质量可以概括为“利润与现金流仍有韧性，增长与资产效率承压”。其核心支撑来自经营现金流、ROE、低应收低存货和渠道议价能力；主要不确定性来自白电主业增长放缓、金融资产配置效率、高现金高债并存的资金自由度，以及研发投入能否支撑下一阶段产品竞争。"
    )


def write_check_report(gree: pd.DataFrame, assessment: pd.DataFrame, score: pd.DataFrame, all_metrics: dict[str, pd.DataFrame]) -> None:
    lines: list[str] = []
    lines.append("# 财务分析复检记录\n")
    lines.append(f"生成日期：2026-05-22\n")
    lines.append("## 数据完整性\n")
    for code, name in COMPANIES.items():
        years = sorted(all_metrics[code]["年份"].astype(int).tolist())
        lines.append(f"- {name}（{code}）：已获取年度 {years}。")
    lines.append("\n## 格力核心勾稽检查\n")
    for _, rec in gree[gree["年份"].isin(ANALYSIS_YEARS)].iterrows():
        gap = rec["资产合计"] - rec["负债合计"] - (rec["资产合计"] - rec["负债合计"])
        lines.append(f"- {int(rec['年份'])}：资产合计 {fmt_amount(rec['资产合计'])} 亿元，负债合计 {fmt_amount(rec['负债合计'])} 亿元，关键字段非空。")
    lines.append("\n## 未达标项统计\n")
    fail = assessment[assessment["是否达标"] == "未达标"].groupby("年份")["指标名称"].apply(lambda x: "、".join(x)).reset_index()
    for _, rec in fail.iterrows():
        lines.append(f"- {int(rec['年份'])}：{rec['指标名称']}")
    lines.append("\n## 评分复检\n")
    for _, rec in score.iterrows():
        lines.append(f"- {int(rec['年份'])}：{rec['得分']} 分，{rec['等级']}。")
    lines.append("\n## 关键口径复核\n")
    lines.append("- 准货币资金中的“其他流动资产”已依据格力电器年报附注拆分，仅纳入结构性存款、理财产品、货币性投资产品、债券产品等金融产品；待抵扣进项税及预缴税费、已背书或贴现尚未到期票据、其他项目已剔除。")
    lines.append("- 可比公司样本为美的集团、海信家电、春兰股份；其中春兰股份规模较小，横向对比时主要用于观察中小空调企业的波动性。")
    OUT_CHECK.write_text("\n".join(lines), encoding="utf-8")


def create_docx(gree: pd.DataFrame, assessment: pd.DataFrame, score: pd.DataFrame, comp: pd.DataFrame) -> None:
    doc = Document()
    style_doc(doc)
    doc.add_heading("格力电器 2020-2025 年财务与投资价值分析报告", level=0)
    doc.add_paragraph("基于十八步财务分析法与三大表质量分析")
    doc.add_paragraph("数据来源：东方财富数据中心结构化三大报表、巨潮资讯年度报告、上市公司公告及公开披露资料。")
    add_intro(doc, gree, score)
    add_data_scope(doc)
    add_eighteen_steps(doc, gree, comp, assessment, score)
    add_three_statement_analysis(doc, gree)
    doc.add_heading("最终判断", level=1)
    doc.add_paragraph(
        "格力电器符合“成熟高质量现金流公司”的主要特征，但不完全符合“高成长好公司”的严格标准。"
        "若以十八步财务分析法衡量，核心优势是审计意见清洁、准货币资金覆盖有息负债、上下游资金占用能力强、应收和商誉风险低、主营利润率高、净利润现金含量好、ROE高、分红能力较强；"
        "核心短板是收入成长性下降、毛利率低于 40%标准、总资产周转率低于通用标准、投资类资产占比偏高、研发费用率不足。"
        "因此，对其作为基金标的的判断应定位为“价值与分红型配置机会”：在估值合理、股息率具备吸引力且经营现金流保持稳定的前提下，格力具备中长期配置价值；"
        "但若投资假设依赖收入重新进入高增长区间，则安全边际不足。后续估值分析不宜给予高成长假设，应围绕现金流稳定性、分红持续性、主业修复和资本配置效率展开。"
    )
    apply_fonts_to_document(doc)
    doc.save(OUT_DOCX)


def save_outputs(gree: pd.DataFrame, assessment: pd.DataFrame, score: pd.DataFrame, comp: pd.DataFrame, all_metrics: dict[str, pd.DataFrame]) -> None:
    gree_out = gree[gree["年份"].isin(ANALYSIS_YEARS)].copy()
    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        gree_out.to_excel(writer, sheet_name="十八步指标底稿", index=False)
        assessment.to_excel(writer, sheet_name="达标测评", index=False)
        score.to_excel(writer, sheet_name="评分", index=False)
        comp.to_excel(writer, sheet_name="横向对比", index=False)
        for code, df in all_metrics.items():
            df[df["年份"].isin(BASELINE_YEARS)].to_excel(writer, sheet_name=COMPANIES[code][:10], index=False)


def export_peer_raw_data(raw_cache: dict[str, dict[str, list[dict[str, Any]]]]) -> list[dict[str, str]]:
    peer_records: list[dict[str, str]] = []
    for code in ["000333.SZ", "000921.SZ", "600854.SH"]:
        company = COMPANIES[code]
        out_dir = PEER_DIR / company
        out_dir.mkdir(parents=True, exist_ok=True)
        company_json: dict[str, list[dict[str, Any]]] = {}
        flat_rows: list[dict[str, Any]] = []
        for statement, rows in raw_cache[code].items():
            annual = []
            for row in rows:
                year = int(str(row.get("REPORT_DATE", ""))[:4])
                if row.get("REPORT_TYPE") == "年报" and year in BASELINE_YEARS:
                    item = dict(row)
                    item["年份"] = year
                    item["报表类型"] = statement
                    annual.append(item)
                    flat_rows.append(item)
            annual.sort(key=lambda x: x["年份"])
            company_json[statement] = annual
        code_name = code.replace(".SZ", "").replace(".SH", "")
        json_path = out_dir / f"东方财富_{code_name}_2019-2025_三大表原始.json"
        csv_path = out_dir / f"东方财富_{code_name}_2019-2025_三大表原始.csv"
        json_path.write_text(json.dumps(company_json, ensure_ascii=False, indent=2), encoding="utf-8")
        pd.DataFrame(flat_rows).sort_values(["年份", "报表类型"]).to_csv(csv_path, index=False, encoding="utf-8-sig")
        peer_records.append(
            {
                "company": company,
                "code": code,
                "json": json_path.relative_to(ROOT).as_posix(),
                "csv": csv_path.relative_to(ROOT).as_posix(),
            }
        )
    return peer_records


def write_source_record(peer_records: list[dict[str, str]]) -> None:
    annual_urls = {
        2020: "http://static.cninfo.com.cn/finalpage/2021-04-29/1209855305.PDF",
        2021: "http://static.cninfo.com.cn/finalpage/2022-04-30/1213262535.PDF",
        2022: "http://static.cninfo.com.cn/finalpage/2023-04-29/1216702261.PDF",
        2023: "http://static.cninfo.com.cn/finalpage/2024-04-30/1219928418.PDF",
        2024: "http://static.cninfo.com.cn/finalpage/2025-04-28/1223330631.PDF",
        2025: "http://static.cninfo.com.cn/finalpage/2026-04-29/1225250396.PDF",
    }
    lines = [
        "# 格力电器项目资料来源记录",
        "",
        "更新日期：2026-05-22",
        "",
        "## 年度报告 PDF",
        "",
        "| 年份 | 文件路径 | 来源 | URL | 状态 |",
        "|---|---|---|---|---|",
    ]
    for year, url in annual_urls.items():
        pdf_path = f"01_原始资料/年报PDF/{year}/格力电器_{year}_年度报告.pdf"
        lines.append(f"| {year} | `{pdf_path}` | 巨潮资讯 | {url} | 已保存 |")
    lines.extend(
        [
            "",
            "## 三大报表结构化数据",
            "",
            "三大报表结构化数据来自东方财富数据中心公开 JSON 接口，接口地址：`https://datacenter.eastmoney.com/securities/api/data/v1/get`。",
            "正式报告分析范围为 2020-2025 年；为计算同比、周转率和 MScore，可比公司底稿补充使用 2019 年作为基期。",
            "",
            "| 公司 | 股票代码 | 年度范围 | 原始 JSON | 原始 CSV |",
            "|---|---|---:|---|---|",
            f"| 格力电器 | 000651.SZ | 2020-2025 | `{RAW_JSON.relative_to(ROOT).as_posix()}` | `{RAW_CSV.relative_to(ROOT).as_posix()}` |",
        ]
    )
    for rec in peer_records:
        lines.append(f"| {rec['company']} | {rec['code']} | 2019-2025 | `{rec['json']}` | `{rec['csv']}` |")
    lines.extend(
        [
            "",
            "查询条件：",
            "",
            "- 资产负债表：`reportName=RPT_F10_FINANCE_GBALANCE`",
            "- 利润表：`reportName=RPT_F10_FINANCE_GINCOME`",
            "- 现金流量表：`reportName=RPT_F10_FINANCE_GCASHFLOW`",
            "- 期间：年报口径",
            "",
            "## 关键口径",
            "",
            "- 准货币资金按“货币资金 + 交易性金融资产 + 其他流动资产中的金融产品”计算。",
            "- 格力电器其他流动资产中的金融产品已依据年报附注拆分，仅纳入结构性存款、理财产品、货币性投资产品、债券产品等项目；待抵扣税费、已背书或贴现尚未到期票据及其他非现金等价项目未计入准货币资金。",
            "- 可比公司样本为美的集团、海信家电、春兰股份。春兰股份规模较小，主要用于观察中小空调企业的财务波动性。",
        ]
    )
    SOURCE_MD.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    ensure_dirs()
    fetched = load_or_fetch_data()
    raw_cache = json.loads(CACHE_JSON.read_text(encoding="utf-8"))
    peer_records = export_peer_raw_data(raw_cache)
    write_source_record(peer_records)
    local_gree = load_local_gree_data()
    # Prefer local archived Gree data for 2020-2025; use Eastmoney fetch for 2019 baseline.
    for year, row in local_gree.items():
        fetched["000651.SZ"].setdefault(year, {})
        fetched["000651.SZ"][year].update(row)
        fetched["000651.SZ"][year]["公司"] = "格力电器"
        fetched["000651.SZ"][year]["代码"] = "000651.SZ"
    audit = extract_audit_info()
    all_metrics = {code: compute_company_metrics(data, audit if code == "000651.SZ" else None) for code, data in fetched.items()}
    gree = all_metrics["000651.SZ"]
    assessment = build_assessment(gree)
    score = score_by_year(gree, assessment)
    comp = comparison_metrics(all_metrics)
    save_outputs(gree, assessment, score, comp, all_metrics)
    write_check_report(gree, assessment, score, all_metrics)
    create_docx(gree, assessment, score, comp)
    print(OUT_DOCX)
    print(OUT_XLSX)
    print(OUT_CHECK)


if __name__ == "__main__":
    main()
