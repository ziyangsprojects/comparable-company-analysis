from __future__ import annotations

from copy import copy
from datetime import datetime, timezone
import json
import math
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
WORK = ROOT / "work"
OUTPUT = ROOT / "Comparable_Company_Analysis_KO.xlsx"
TICKERS = ["KO", "PEP", "KDP", "MNST", "CELH", "COCO", "COKE"]
PEERS = ["PEP", "KDP", "MNST", "CELH", "COCO", "COKE"]

NAVY = "17365D"
ACCENT = "1F6E8C"
LIGHT_BLUE = "DCE6F1"
PALE_BLUE = "EDF3F8"
LIGHT_GREEN = "E4EEDC"
LIGHT_GRAY = "F2F2F2"
MID_GRAY = "A6A6A6"
DARK = "1F1F1F"
WHITE = "FFFFFF"
INPUT_BLUE = "0000FF"
FORMULA_BLACK = "000000"
CROSS_GREEN = "008000"
YELLOW = "FFF2CC"
RED = "C00000"
THIN_GRAY = Side(style="thin", color="D9E1F2")
MEDIUM_NAVY = Side(style="medium", color=NAVY)
FMT_MN = '#,##0.0,,;(#,##0.0,,);-'
FMT_PRICE = '$#,##0.00'
FMT_MULT = '0.0"x"'
FMT_PCT = '0.0%'
FMT_INT = '#,##0'

COMPARABILITY = {
    "KO": ("Target", "Global non-alcoholic beverage brand owner; valuation target."),
    "PEP": ("High", "Global beverages and snacks; less pure-play but highly relevant in scale and brands."),
    "KDP": ("High", "Non-alcoholic beverages with coffee and soft-drink exposure; similar brand-led model."),
    "MNST": ("Medium", "Energy-drink pure play; higher growth and margins increase multiple dispersion."),
    "CELH": ("Medium-Low", "High-growth energy drinks; smaller scale and material convertible preferred equity."),
    "COCO": ("Medium-Low", "Coconut-water focused; smaller, higher-growth branded beverage company."),
    "COKE": ("Low-Medium", "Coca-Cola bottler; same ecosystem but different bottling and distribution economics."),
}


def load_inputs() -> list[dict]:
    companies = []
    for ticker in TICKERS:
        income = pd.read_csv(DATA / f"{ticker}_yahoo_income.csv")
        income.columns = income.columns.str.replace(" ", "", regex=False)
        balance = pd.read_csv(DATA / f"{ticker}_yahoo_balance.csv")
        balance.columns = balance.columns.str.replace(" ", "", regex=False)
        stock = pd.read_csv(DATA / f"{ticker}_yahoo_stock_info.csv").iloc[0]
        current = income.iloc[0]
        prior = income.iloc[1]
        bs = balance.iloc[0]

        required_income = ["TotalRevenue", "EBITDA", "EBIT", "NetIncome", "DilutedAverageShares"]
        required_balance = ["CashCashEquivalentsAndShortTermInvestments"]
        for field in required_income:
            if field not in current or pd.isna(current[field]):
                raise ValueError(f"{ticker}: missing FY2025 {field}")
        for field in required_balance:
            if field not in bs or pd.isna(bs[field]):
                raise ValueError(f"{ticker}: missing FY2025 {field}")
        if not str(current["date"]).startswith("2025") or not str(prior["date"]).startswith("2024"):
            raise ValueError(f"{ticker}: unexpected fiscal periods {current['date']} / {prior['date']}")
        if stock["currency"] != "USD":
            raise ValueError(f"{ticker}: non-USD market data")

        implied_shares = stock.get("impliedSharesOutstanding")
        shares = implied_shares if pd.notna(implied_shares) else stock["sharesOutstanding"]
        debt_value = bs.get("TotalDebt")
        if pd.isna(debt_value):
            long_term_fields = ["LongTermDebt", "LongTermDebtAndCapitalLeaseObligation", "CurrentDebt"]
            if any(pd.notna(bs.get(field)) for field in long_term_fields):
                raise ValueError(f"{ticker}: TotalDebt is missing but other debt fields are populated")
            debt_value = 0.0
        preferred = bs.get("PreferredStockEquity", bs.get("PreferredStock", 0.0))
        preferred = 0.0 if pd.isna(preferred) else preferred
        minority = bs.get("MinorityInterest", 0.0)
        minority = 0.0 if pd.isna(minority) else minority
        market_timestamp = datetime.fromtimestamp(int(stock["regularMarketTime"]), timezone.utc)
        company = {
            "ticker": ticker,
            "name": stock["longName"],
            "industry": stock["industry"],
            "role": "Target" if ticker == "KO" else "Selected peer",
            "comparability": COMPARABILITY[ticker][0],
            "rationale": COMPARABILITY[ticker][1],
            "price": float(stock["regularMarketPrice"]),
            "shares": float(shares),
            "basic_shares": float(stock["sharesOutstanding"]),
            "debt": float(debt_value),
            "preferred": float(preferred),
            "minority": float(minority),
            "cash": float(bs["CashCashEquivalentsAndShortTermInvestments"]),
            "revenue": float(current["TotalRevenue"]),
            "prior_revenue": float(prior["TotalRevenue"]),
            "ebitda": float(current["EBITDA"]),
            "ebit": float(current["EBIT"]),
            "net_income": float(current["NetIncome"]),
            "diluted_avg_shares": float(current["DilutedAverageShares"]),
            "provider_market_cap": float(stock["marketCap"]),
            "provider_ev": float(stock["enterpriseValue"]),
            "income_date": str(current["date"]),
            "balance_date": str(bs["date"]),
            "prior_income_date": str(prior["date"]),
            "market_timestamp": market_timestamp.isoformat(),
            "currency": stock["currency"],
            "retrieved_income": datetime.fromtimestamp((DATA / f"{ticker}_yahoo_income.csv").stat().st_mtime, timezone.utc).isoformat(),
            "retrieved_balance": datetime.fromtimestamp((DATA / f"{ticker}_yahoo_balance.csv").stat().st_mtime, timezone.utc).isoformat(),
            "retrieved_stock": datetime.fromtimestamp((DATA / f"{ticker}_yahoo_stock_info.csv").stat().st_mtime, timezone.utc).isoformat(),
            "lease_note": float(bs.get("Leases", 0.0)) if pd.notna(bs.get("Leases", 0.0)) else 0.0,
        }
        numeric_fields = ["price", "shares", "debt", "preferred", "minority", "cash", "revenue", "prior_revenue", "ebitda", "ebit", "net_income"]
        if any(not math.isfinite(company[field]) for field in numeric_fields):
            raise ValueError(f"{ticker}: non-finite required input")
        difference = company["price"] * company["shares"] - company["provider_market_cap"]
        if abs(difference) > 1_000_000:
            raise ValueError(f"{ticker}: market-cap reconciliation failed by ${difference:,.0f}")
        companies.append(company)
    market_dates = {company["market_timestamp"][:10] for company in companies}
    if len(market_dates) != 1:
        raise ValueError(f"Market timestamps are not aligned: {sorted(market_dates)}")
    WORK.mkdir(exist_ok=True)
    (WORK / "verified_inputs.json").write_text(json.dumps(companies, indent=2) + "\n")
    return companies


def base_sheet(ws, zoom=90):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.oddFooter.center.text = "Comparable Company Analysis | Public data | Educational work sample"
    ws.oddFooter.right.text = "Page &P of &N"


def title(ws, cell_range, text, subtitle=None):
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = text
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(name="Arial", size=18, bold=True, color=WHITE)
    cell.alignment = Alignment(vertical="center")
    cell.border = Border(bottom=MEDIUM_NAVY)
    ws.row_dimensions[cell.row].height = 32
    if subtitle:
        row = cell.row + 1
        start = cell_range.split(":")[0][0]
        end = cell_range.split(":")[1][0]
        ws.merge_cells(f"{start}{row}:{end}{row}")
        ws[f"{start}{row}"] = subtitle
        ws[f"{start}{row}"].font = Font(name="Arial", size=10, italic=True, color="595959")


def section(ws, row, start_col, end_col, text, fill=ACCENT):
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    cell = ws.cell(row, start_col, text)
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 21


def style_header(cell):
    cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    cell.font = Font(name="Arial", size=9, bold=True, color=NAVY)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(bottom=Side(style="thin", color=NAVY))


def style_body(cell, align="right", wrap=False):
    cell.font = Font(name="Arial", size=9, color=DARK)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    cell.border = Border(bottom=Side(style="hair", color="E7E6E6"))


def input_cell(cell, value, number_format=None, align="right", wrap=False):
    cell.value = value
    style_body(cell, align=align, wrap=wrap)
    cell.font = copy(cell.font)
    cell.font = Font(name="Arial", size=9, color=INPUT_BLUE, bold=False)
    if number_format:
        cell.number_format = number_format


def formula_cell(cell, formula, number_format=None, cross_sheet=False, align="right"):
    cell.value = formula
    style_body(cell, align=align)
    cell.font = Font(name="Arial", size=9, color=CROSS_GREEN if cross_sheet else FORMULA_BLACK)
    if number_format:
        cell.number_format = number_format


def set_widths(ws, widths):
    for column, width in widths.items():
        ws.column_dimensions[column].width = width


def build_workbook(companies):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    comps = wb.create_sheet("Comps")
    valuation = wb.create_sheet("Valuation")
    sensitivity = wb.create_sheet("Sensitivity")
    sources = wb.create_sheet("Sources")
    checks = wb.create_sheet("Checks")
    wb.properties.title = "Comparable Company Analysis — The Coca-Cola Company"
    wb.properties.subject = "FY2025A public-company trading comparables"
    wb.properties.creator = "Public-market valuation work sample"
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except AttributeError:
        pass

    # COMPS: selected output and auditable database on one sheet.
    base_sheet(comps, zoom=75)
    title(comps, "B2:V2", "Comparable Company Analysis — The Coca-Cola Company", "Trading comparables | FY2025A financials | Market snapshot 2026-11-25 | USD values displayed in $mn unless per share")
    metadata = [("B4", "Year Set", "C4", "FY2025A"), ("F4", "Target", "G4", "KO"), ("J4", "Currency", "K4", "USD"), ("N4", "Peer Set", "O4", "6 selected peers")]
    for label_cell, label, value_cell, value in metadata:
        comps[label_cell] = label
        comps[label_cell].font = Font(name="Arial", size=9, bold=True, color=NAVY)
        input_cell(comps[value_cell], value, align="left")
    section(comps, 6, 2, 6, "Company / Market Data")
    section(comps, 6, 7, 12, "Capitalization")
    section(comps, 6, 13, 18, "FY2025A Financials / Operating Metrics")
    section(comps, 6, 19, 22, "Trading Multiples — FY2025A")
    headers = ["Company", "Ticker", "Comparability", "Price ($)", "Implied Shares (mn)", "Market Cap ($mn)", "Total Debt ($mn)", "Preferred ($mn)", "Minority Interest ($mn)", "Cash & ST Inv. ($mn)", "Enterprise Value ($mn)", "Revenue ($mn)", "EBITDA ($mn)", "EBIT ($mn)", "Net Income ($mn)", "Revenue Growth", "EBITDA Margin", "EV / Revenue", "EV / EBITDA", "EV / EBIT", "P / E"]
    for col, header in enumerate(headers, 2):
        comps.cell(7, col, header)
        style_header(comps.cell(7, col))
    comps.row_dimensions[7].height = 39

    db_header_row = 27
    db_start = 28
    db_columns = ["Company", "Ticker", "Role", "Comparability", "Selection Rationale", "Price (USD)", "Implied Shares", "Total Debt (USD)", "Preferred (USD)", "Minority Interest (USD)", "Cash & ST Inv. (USD)", "Revenue FY2025 (USD)", "Revenue FY2024 (USD)", "EBITDA FY2025 (USD)", "EBIT FY2025 (USD)", "Net Income FY2025 (USD)", "Diluted Avg. Shares", "Provider Market Cap (USD)", "Provider EV (USD)", "Income Period", "Balance Period", "Prior Income Period", "Market Timestamp UTC", "Currency", "Industry", "Source Key"]
    section(comps, 26, 2, 27, "DATABASE — raw public inputs; blue font = hardcoded source data", fill=NAVY)
    for col, header in enumerate(db_columns, 2):
        comps.cell(db_header_row, col, header)
        style_header(comps.cell(db_header_row, col))
    comps.row_dimensions[db_header_row].height = 42
    db_row = {}
    for index, company in enumerate(companies):
        row = db_start + index
        db_row[company["ticker"]] = row
        values = [company["name"], company["ticker"], company["role"], company["comparability"], company["rationale"], company["price"], company["shares"], company["debt"], company["preferred"], company["minority"], company["cash"], company["revenue"], company["prior_revenue"], company["ebitda"], company["ebit"], company["net_income"], company["diluted_avg_shares"], company["provider_market_cap"], company["provider_ev"], company["income_date"], company["balance_date"], company["prior_income_date"], company["market_timestamp"], company["currency"], company["industry"], f"YF-{company['ticker']}-FY2025A"]
        for col, value in enumerate(values, 2):
            fmt = None
            align = "left" if col in [2, 3, 4, 5, 6, 20, 21, 22, 23, 24, 25, 26, 27] else "right"
            if col == 7:
                fmt = FMT_PRICE
            elif col in [8, 18, 19, 20]:
                fmt = FMT_MN
            elif col in range(9, 18):
                fmt = FMT_MN
            input_cell(comps.cell(row, col), value, fmt, align=align, wrap=col in [2, 5, 6, 26])
        comps.row_dimensions[row].height = 36

    main_row = {}
    for index, company in enumerate(companies):
        row = 8 + index
        main_row[company["ticker"]] = row
        db = db_row[company["ticker"]]
        same_sheet_links = {
            2: f"=B{db}", 3: f"=C{db}", 4: f"=E{db}", 5: f"=G{db}", 6: f"=H{db}",
            8: f"=I{db}", 9: f"=J{db}", 10: f"=K{db}", 11: f"=L{db}", 13: f"=M{db}",
            14: f"=O{db}", 15: f"=P{db}", 16: f"=Q{db}",
        }
        for col in range(2, 23):
            style_body(comps.cell(row, col), align="left" if col in [2, 3, 4] else "right", wrap=col == 4)
        for col, formula in same_sheet_links.items():
            fmt = FMT_PRICE if col == 5 else FMT_MN if col in [6, 8, 9, 10, 11, 13, 14, 15, 16] else None
            formula_cell(comps.cell(row, col), formula, fmt, align="left" if col in [2, 3, 4] else "right")
        formula_cell(comps.cell(row, 7), f"=E{row}*F{row}", FMT_MN)
        formula_cell(comps.cell(row, 12), f"=G{row}+H{row}+I{row}+J{row}-K{row}", FMT_MN)
        formula_cell(comps.cell(row, 17), f'=IFERROR(M{row}/N{db}-1,"NM")', FMT_PCT)
        formula_cell(comps.cell(row, 18), f'=IFERROR(N{row}/M{row},"NM")', FMT_PCT)
        formula_cell(comps.cell(row, 19), f'=IF(M{row}>0,L{row}/M{row},"NM")', FMT_MULT)
        formula_cell(comps.cell(row, 20), f'=IF(N{row}>0,L{row}/N{row},"NM")', FMT_MULT)
        formula_cell(comps.cell(row, 21), f'=IF(O{row}>0,L{row}/O{row},"NM")', FMT_MULT)
        formula_cell(comps.cell(row, 22), f'=IF(P{row}>0,G{row}/P{row},"NM")', FMT_MULT)
        if company["ticker"] == "KO":
            for col in range(2, 23):
                comps.cell(row, col).fill = PatternFill("solid", fgColor=PALE_BLUE)
                comps.cell(row, col).font = copy(comps.cell(row, col).font)
                comps.cell(row, col).font = Font(name="Arial", size=9, bold=True, color=comps.cell(row, col).font.color.rgb if comps.cell(row, col).font.color and comps.cell(row, col).font.color.type == "rgb" else FORMULA_BLACK)
        comps.row_dimensions[row].height = 28

    stats = {16: ("Peer Mean", "AVERAGE"), 17: ("Peer Median", "MEDIAN"), 18: ("Peer Min", "MIN"), 19: ("Peer 25th Percentile", "QUARTILE"), 20: ("Peer 75th Percentile", "QUARTILE"), 21: ("Peer Max", "MAX")}
    for row, (label, function) in stats.items():
        comps.cell(row, 2, label)
        style_body(comps.cell(row, 2), align="left")
        for col in range(2, 23):
            comps.cell(row, col).fill = PatternFill("solid", fgColor=LIGHT_GREEN if row in [16, 17] else LIGHT_GRAY)
        for col in range(17, 23):
            letter = get_column_letter(col)
            if function == "QUARTILE":
                quartile = 1 if row == 19 else 3
                formula = f"={function}({letter}$9:{letter}$14,{quartile})"
            else:
                formula = f"={function}({letter}$9:{letter}$14)"
            formula_cell(comps.cell(row, col), formula, FMT_PCT if col in [17, 18] else FMT_MULT)
            comps.cell(row, col).font = Font(name="Arial", size=9, bold=row in [16, 17], color=FORMULA_BLACK)
    comps.merge_cells("B23:V23")
    comps["B23"] = "Target excluded from peer statistics. NM values would be excluded by Excel aggregation. Multiples use FY2025A financials; prices and share counts use the dated market snapshot."
    comps["B23"].font = Font(name="Arial", size=9, italic=True, color="595959")
    comps.auto_filter.ref = "B7:V14"
    comps.freeze_panes = "E8"
    comps.print_area = "B2:V23"
    set_widths(comps, {"B": 31, "C": 10, "D": 16, "E": 14, "F": 16, "G": 17, "H": 16, "I": 15, "J": 17, "K": 17, "L": 18, "M": 17, "N": 16, "O": 16, "P": 17, "Q": 14, "R": 14, "S": 13, "T": 13, "U": 13, "V": 12})
    for col in range(23, 28):
        comps.column_dimensions[get_column_letter(col)].width = 22
    comps.conditional_formatting.add("Q8:R14", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    comps.conditional_formatting.add("S8:V14", ColorScaleRule(start_type="min", start_color="63BE7B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="F8696B"))

    # VALUATION: target inputs and three independent multiple bridges.
    base_sheet(valuation, zoom=85)
    title(valuation, "B2:O2", "Implied Valuation — The Coca-Cola Company", "Selected-peer multiples × FY2025A target metrics | Enterprise-to-equity bridge | USD values displayed in $mn except per share")
    section(valuation, 4, 2, 3, "Target Inputs")
    valuation["B5"] = "Metric"
    valuation["C5"] = "Value"
    style_header(valuation["B5"])
    style_header(valuation["C5"])
    target_inputs = [("Current Share Price", "Comps!E8", FMT_PRICE), ("Implied Shares", "Comps!F8", FMT_MN), ("Total Debt", "Comps!H8", FMT_MN), ("Preferred Equity", "Comps!I8", FMT_MN), ("Minority Interest", "Comps!J8", FMT_MN), ("Cash & ST Investments", "Comps!K8", FMT_MN), ("Revenue FY2025A", "Comps!M8", FMT_MN), ("EBITDA FY2025A", "Comps!N8", FMT_MN), ("EBIT FY2025A", "Comps!O8", FMT_MN), ("Net Income FY2025A", "Comps!P8", FMT_MN), ("Current Enterprise Value", "Comps!L8", FMT_MN), ("Current Market Cap", "Comps!G8", FMT_MN)]
    for row, (label, reference, fmt) in enumerate(target_inputs, 6):
        valuation.cell(row, 2, label)
        style_body(valuation.cell(row, 2), align="left")
        formula_cell(valuation.cell(row, 3), f"={reference}", fmt, cross_sheet=True)
    # Input rows are C6:C17: price C6, shares C7, debt C8, preferred C9,
    # minority C10, cash C11, revenue C12, EBITDA C13, EBIT C14, NI C15.
    section(valuation, 19, 2, 15, "Calculating Implied Share Price")
    bridge_headers = {"B20": "Scenario", "C20": "EV / EBITDA", "D20": "Implied EV ($mn)", "E20": "Implied Equity ($mn)", "F20": "Implied Price", "H20": "EV / EBIT", "I20": "Implied EV ($mn)", "J20": "Implied Equity ($mn)", "K20": "Implied Price", "M20": "P / E", "N20": "Implied Equity ($mn)", "O20": "Implied Price"}
    for cell, value in bridge_headers.items():
        valuation[cell] = value
        style_header(valuation[cell])
    scenarios = [(21, "Min", 18), (22, "25th Percentile", 19), (23, "Median", 17), (24, "Mean", 16), (25, "75th Percentile", 20), (26, "Max", 21)]
    for row, label, comps_stat_row in scenarios:
        valuation.cell(row, 2, label)
        style_body(valuation.cell(row, 2), align="left")
        formula_cell(valuation.cell(row, 3), f"=Comps!T${comps_stat_row}", FMT_MULT, cross_sheet=True)
        formula_cell(valuation.cell(row, 4), f"=C{row}*$C$13", FMT_MN)
        formula_cell(valuation.cell(row, 5), f"=D{row}-$C$8-$C$9-$C$10+$C$11", FMT_MN)
        formula_cell(valuation.cell(row, 6), f"=E{row}/$C$7", FMT_PRICE)
        formula_cell(valuation.cell(row, 8), f"=Comps!U${comps_stat_row}", FMT_MULT, cross_sheet=True)
        formula_cell(valuation.cell(row, 9), f"=H{row}*$C$14", FMT_MN)
        formula_cell(valuation.cell(row, 10), f"=I{row}-$C$8-$C$9-$C$10+$C$11", FMT_MN)
        formula_cell(valuation.cell(row, 11), f"=J{row}/$C$7", FMT_PRICE)
        formula_cell(valuation.cell(row, 13), f"=Comps!V${comps_stat_row}", FMT_MULT, cross_sheet=True)
        formula_cell(valuation.cell(row, 14), f"=M{row}*$C$15", FMT_MN)
        formula_cell(valuation.cell(row, 15), f"=N{row}/$C$7", FMT_PRICE)
        if label == "Median":
            for col in [2, 3, 4, 5, 6, 8, 9, 10, 11, 13, 14, 15]:
                valuation.cell(row, col).fill = PatternFill("solid", fgColor=YELLOW)
    valuation.merge_cells("B28:O28")
    valuation["B28"] = "Percentiles describe peer dispersion, not confidence intervals. P/E goes directly to implied equity; EV multiples use the debt/preferred/minority/cash bridge."
    valuation["B28"].font = Font(name="Arial", size=9, italic=True, color="595959")
    chart_headers = ["Method", "25th Percentile", "Median", "75th Percentile", "Current Price"]
    for col, header in enumerate(chart_headers, 2):
        valuation.cell(30, col, header)
        style_header(valuation.cell(30, col))
    chart_rows = [(31, "EV / EBITDA", "F"), (32, "EV / EBIT", "K"), (33, "P / E", "O")]
    for row, label, column in chart_rows:
        valuation.cell(row, 2, label)
        style_body(valuation.cell(row, 2), align="left")
        for col, source_row in zip([3, 4, 5], [22, 23, 25]):
            formula_cell(valuation.cell(row, col), f"={column}{source_row}", FMT_PRICE)
        formula_cell(valuation.cell(row, 6), "=$C$6", FMT_PRICE)
    valuation.freeze_panes = "B20"
    valuation.print_area = "B2:O33"
    set_widths(valuation, {"B": 25, "C": 17, "D": 18, "E": 19, "F": 15, "G": 3, "H": 15, "I": 18, "J": 19, "K": 15, "L": 3, "M": 14, "N": 19, "O": 15})

    # SENSITIVITY: formula-only grids driven by target metrics and peer medians.
    base_sheet(sensitivity, zoom=90)
    title(sensitivity, "B2:J2", "Sensitivity Analysis — The Coca-Cola Company", "Implied share price under varying target fundamentals and selected-peer median multiples")
    section(sensitivity, 5, 2, 8, "EV / EBITDA — Implied Share Price")
    sensitivity["B7"] = "FY2025A EBITDA / Multiple"
    style_header(sensitivity["B7"])
    ebitda_offsets = [-2, -1, 0, 1, 2]
    for col, offset in enumerate(ebitda_offsets, 3):
        formula = "=Comps!$T$17" if offset == 0 else f"=Comps!$T$17{'+' if offset > 0 else ''}{offset}"
        formula_cell(sensitivity.cell(7, col), formula, FMT_MULT, cross_sheet=offset == 0)
        style_header(sensitivity.cell(7, col))
    ebitda_factors = [-0.10, -0.05, 0.0, 0.05, 0.10]
    for row, factor in enumerate(ebitda_factors, 8):
        factor_text = f"{factor:+.2f}" if factor else "+0"
        formula = f"=Comps!$N$8*(1{factor_text})"
        formula_cell(sensitivity.cell(row, 2), formula, FMT_MN, cross_sheet=False)
        for col in range(3, 8):
            formula = f"=(($B{row}*{get_column_letter(col)}$7)-Comps!$H$8-Comps!$I$8-Comps!$J$8+Comps!$K$8)/Comps!$F$8"
            formula_cell(sensitivity.cell(row, col), formula, FMT_PRICE)
    sensitivity.conditional_formatting.add("C8:G12", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    sensitivity["E10"].fill = PatternFill("solid", fgColor=YELLOW)

    section(sensitivity, 15, 2, 8, "P / E — Implied Share Price")
    sensitivity["B16"] = "FY2025A Net Income / P/E"
    style_header(sensitivity["B16"])
    pe_offsets = [-10, -5, 0, 5, 10]
    for col, offset in enumerate(pe_offsets, 3):
        formula = "=Comps!$V$17" if offset == 0 else f"=Comps!$V$17{'+' if offset > 0 else ''}{offset}"
        formula_cell(sensitivity.cell(16, col), formula, FMT_MULT, cross_sheet=offset == 0)
        style_header(sensitivity.cell(16, col))
    for row, factor in enumerate(ebitda_factors, 17):
        factor_text = f"{factor:+.2f}" if factor else "+0"
        formula = f"=Comps!$P$8*(1{factor_text})"
        formula_cell(sensitivity.cell(row, 2), formula, FMT_MN)
        for col in range(3, 8):
            formula = f"=($B{row}*{get_column_letter(col)}$16)/Comps!$F$8"
            formula_cell(sensitivity.cell(row, col), formula, FMT_PRICE)
    sensitivity.conditional_formatting.add("C17:G21", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    sensitivity["E19"].fill = PatternFill("solid", fgColor=YELLOW)
    sensitivity.merge_cells("B24:H25")
    sensitivity["B24"] = "Base cases are highlighted. Multiples are shifted around the selected-peer median; target metrics vary ±10%. Sensitivity is mechanical and does not represent forecast probabilities."
    sensitivity["B24"].font = Font(name="Arial", size=9, italic=True, color="595959")
    sensitivity["B24"].alignment = Alignment(wrap_text=True, vertical="top")
    sensitivity.print_area = "B2:H25"
    set_widths(sensitivity, {"B": 29, "C": 17, "D": 17, "E": 17, "F": 17, "G": 17, "H": 4})

    # SOURCES: every external value traces to plain-text source names and URLs.
    base_sheet(sources, zoom=85)
    title(sources, "B2:I2", "Sources, Reporting Periods, and Data Conventions", "Plain-text citations for all hardcoded market and financial inputs")
    source_headers = ["Company", "Ticker", "Input Category", "Source Name", "Source URL", "Period / As-of", "Retrieved UTC", "Source Fields / Notes"]
    for col, header in enumerate(source_headers, 2):
        sources.cell(5, col, header)
        style_header(sources.cell(5, col))
    row = 6
    for company in companies:
        ticker = company["ticker"]
        entries = [
            ("Market Data", "Yahoo Finance — Stock Info", f"https://finance.yahoo.com/quote/{ticker}/", company["market_timestamp"], company["retrieved_stock"], "regularMarketPrice, impliedSharesOutstanding, sharesOutstanding, marketCap; delayed quote"),
            ("Annual Income Statement", "Yahoo Finance — Annual Financials", f"https://finance.yahoo.com/quote/{ticker}/financials/", company["income_date"], company["retrieved_income"], "Total Revenue, EBITDA, EBIT, Net Income, Diluted Average Shares; FY2024 revenue used only for growth"),
            ("Annual Balance Sheet", "Yahoo Finance — Balance Sheet", f"https://finance.yahoo.com/quote/{ticker}/balance-sheet/", company["balance_date"], company["retrieved_balance"], "Total Debt, Cash & Short-Term Investments, Preferred Stock Equity, Minority Interest"),
        ]
        for category, source_name, url, period, retrieved, notes in entries:
            values = [company["name"], ticker, category, source_name, url, period, retrieved, notes]
            for col, value in enumerate(values, 2):
                input_cell(sources.cell(row, col), value, align="left", wrap=col in [2, 6, 9])
            sources.row_dimensions[row].height = 33
            row += 1
    filings = pd.read_csv(DATA / "KO_sec_filings.csv").iloc[0]
    sec_values = ["The Coca-Cola Company", "KO", "SEC Filing Cross-Reference", "SEC EDGAR — FY2025 Form 10-K", filings["sec_url"], f"Filing {filings['filing_date']} / Report {filings['report_date']}", datetime.fromtimestamp((DATA / "KO_sec_filings.csv").stat().st_mtime, timezone.utc).isoformat(), f"Accession {filings['accession']}; structured-statement endpoint was unavailable, so workbook financial values use Yahoo-parsed statements"]
    for col, value in enumerate(sec_values, 2):
        input_cell(sources.cell(row, col), value, align="left", wrap=col in [2, 6, 9])
    sec_row = row
    row += 3
    section(sources, row, 2, 9, "Data Conventions and Limitations")
    conventions = [
        "Year Set is FY2025A only. FY2024A revenue is used solely to calculate FY2025A revenue growth; no forward estimates are presented.",
        "Market prices and share counts are from the 2026-11-25 regular-market snapshot. Financial statements are FY2025A, so this is not a contemporaneous LTM valuation.",
        "All financial values are stored in raw USD and displayed in $mn through Excel number formats. Shares are stored as actual counts and displayed in millions; no formula performs unit conversion.",
        "Market capitalization = regularMarketPrice × impliedSharesOutstanding. This is essential for COKE's multiple share classes: implied shares 66,564,294 versus basic shares 56,517,334.",
        "Cash includes cash equivalents and short-term investments. Enterprise value = market cap + debt + preferred + minority interest − cash.",
        "CELT preferred equity is $1,759.975mn and is included in EV. Missing preferred/minority fields are set to zero only when absent from the source statement.",
        "MNST has no reported TotalDebt, LongTermDebt, or CurrentDebt; borrowings are set to zero. Its $33.456mn lease field is disclosed but excluded because the source does not classify it as debt and no lease-adjusted EBITDA is used.",
        "Provider EV is shown in DATABASE for information only. It uses the provider's latest capital-structure data and should not equal this workbook's FY2025A-balance EV exactly.",
        "Peer selection involves judgment. COKE has lower operating comparability as a bottler; CELH/COCO/MNST have different growth and scale profiles. Median and interquartile outputs are intended to reduce, not eliminate, these differences.",
        "This workbook is a public-data educational work sample, not investment advice, a fairness opinion, or a current trading recommendation.",
    ]
    # Correct a deliberate ticker typo in the convention before writing.
    conventions[5] = conventions[5].replace("CELT", "CELH")
    for note in conventions:
        row += 1
        sources.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        sources.cell(row, 2, "• " + note)
        sources.cell(row, 2).font = Font(name="Arial", size=9, color=DARK)
        sources.cell(row, 2).alignment = Alignment(wrap_text=True, vertical="top")
        sources.row_dimensions[row].height = 30
    sources.freeze_panes = "B6"
    sources.auto_filter.ref = f"B5:I{sec_row}"
    set_widths(sources, {"B": 30, "C": 10, "D": 25, "E": 34, "F": 66, "G": 26, "H": 27, "I": 75})
    sources.print_area = f"B2:I{row}"

    # CHECKS: numerical tie-outs and coverage checks.
    base_sheet(checks, zoom=90)
    title(checks, "B2:G2", "Workbook Checks", "Formula, source-reconciliation, and coverage checks | PASS required before delivery")
    check_headers = ["Check", "Ticker", "Calculated", "Reference", "Difference", "Status"]
    for col, header in enumerate(check_headers, 2):
        checks.cell(5, col, header)
        style_header(checks.cell(5, col))
    for index, company in enumerate(companies):
        row = 6 + index
        main = main_row[company["ticker"]]
        db = db_row[company["ticker"]]
        checks.cell(row, 2, "Market Cap Reconciliation")
        checks.cell(row, 3, company["ticker"])
        formula_cell(checks.cell(row, 4), f"=Comps!G{main}", FMT_MN, cross_sheet=True)
        formula_cell(checks.cell(row, 5), f"=Comps!S{db}", FMT_MN, cross_sheet=True)
        formula_cell(checks.cell(row, 6), f"=D{row}-E{row}", FMT_MN)
        formula_cell(checks.cell(row, 7), f'=IF(ABS(F{row})<1000000,"PASS","FAIL")', align="center")
    for index, company in enumerate(companies):
        row = 15 + index
        main = main_row[company["ticker"]]
        checks.cell(row, 2, "EV / EBITDA Reconciliation")
        checks.cell(row, 3, company["ticker"])
        formula_cell(checks.cell(row, 4), f"=Comps!L{main}/Comps!N{main}", FMT_MULT, cross_sheet=True)
        formula_cell(checks.cell(row, 5), f"=Comps!T{main}", FMT_MULT, cross_sheet=True)
        formula_cell(checks.cell(row, 6), f"=D{row}-E{row}", '0.000000')
        formula_cell(checks.cell(row, 7), f'=IF(ABS(F{row})<0.000001,"PASS","FAIL")', align="center")
    special_checks = [
        (24, "EV / EBITDA Median Bridge", "KO", "=Valuation!F23*Valuation!C7+Valuation!C8+Valuation!C9+Valuation!C10-Valuation!C11", "=Valuation!D23", FMT_MN),
        (25, "P / E Median Bridge", "KO", "=Valuation!O23*Valuation!C7", "=Valuation!N23", FMT_MN),
        (26, "Core Financial Coverage", "All", "=COUNT(Comps!M28:M34,Comps!O28:O34,Comps!P28:P34,Comps!Q28:Q34)", "=28", FMT_INT),
        (27, "Market Snapshot Coverage", "All", '=COUNTIF(Comps!X28:X34,"2026-11-25*")', "=7", FMT_INT),
        (28, "Positive EV / EBITDA Prices", "KO", '=COUNTIF(Valuation!F21:F26,">0")', "=6", FMT_INT),
    ]
    for row, label, ticker, calculated, reference, fmt in special_checks:
        checks.cell(row, 2, label)
        checks.cell(row, 3, ticker)
        formula_cell(checks.cell(row, 4), calculated, fmt, cross_sheet=True)
        formula_cell(checks.cell(row, 5), reference, fmt)
        formula_cell(checks.cell(row, 6), f"=D{row}-E{row}", fmt)
        formula_cell(checks.cell(row, 7), f'=IF(ABS(F{row})<0.000001,"PASS","FAIL")', align="center")
    section(checks, 31, 2, 7, "Overall Status")
    checks["B32"] = "All checks"
    formula_cell(checks["G32"], '=IF(COUNTIF(G6:G28,"FAIL")=0,"PASS","FAIL")', align="center")
    checks["G32"].font = Font(name="Arial", size=12, bold=True, color=NAVY)
    checks.merge_cells("B34:G36")
    checks["B34"] = "Checks validate internal arithmetic and selected source reconciliations. They do not prove peer comparability, accounting normalization, or investment merit. Provider EV is intentionally not used as a tie-out because its capital-structure period differs from FY2025A."
    checks["B34"].alignment = Alignment(wrap_text=True, vertical="top")
    checks["B34"].font = Font(name="Arial", size=9, italic=True, color="595959")
    for row in list(range(6, 13)) + list(range(15, 22)) + list(range(24, 29)):
        style_body(checks.cell(row, 2), align="left", wrap=True)
        style_body(checks.cell(row, 3), align="center")
    checks.print_area = "B2:G36"
    set_widths(checks, {"B": 36, "C": 12, "D": 23, "E": 23, "F": 20, "G": 14})

    # SUMMARY: cover, headline metrics, sheet guide, and a real chart.
    base_sheet(summary, zoom=90)
    title(summary, "B2:N2", "Comparable Company Analysis", "The Coca-Cola Company (NYSE: KO) | FY2025A | Public-data valuation work sample")
    summary.merge_cells("B4:N4")
    summary["B4"] = "Market snapshot: 2026-11-25 | Currency: USD | Financial values displayed in $mn except per share | Six selected beverage peers"
    summary["B4"].font = Font(name="Arial", size=10, color="595959")
    section(summary, 6, 2, 4, "Current Market Snapshot")
    section(summary, 6, 6, 8, "Selected-Peer Median Multiples")
    section(summary, 6, 10, 12, "Median Implied KO Share Price")
    current_metrics = [("Share Price", "=Comps!E8", FMT_PRICE), ("Market Cap", "=Comps!G8", FMT_MN), ("Enterprise Value", "=Comps!L8", FMT_MN), ("Current EV / EBITDA", "=Comps!T8", FMT_MULT)]
    for row, (label, formula, fmt) in enumerate(current_metrics, 7):
        summary.cell(row, 2, label)
        style_body(summary.cell(row, 2), align="left")
        formula_cell(summary.cell(row, 3), formula, fmt, cross_sheet=True)
        summary.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
    peer_metrics = [("EV / EBITDA", "=Comps!T17"), ("EV / EBIT", "=Comps!U17"), ("P / E", "=Comps!V17"), ("EV / Revenue", "=Comps!S17")]
    for row, (label, formula) in enumerate(peer_metrics, 7):
        summary.cell(row, 6, label)
        style_body(summary.cell(row, 6), align="left")
        formula_cell(summary.cell(row, 7), formula, FMT_MULT, cross_sheet=True)
        summary.merge_cells(start_row=row, start_column=7, end_row=row, end_column=8)
    implied_metrics = [("EV / EBITDA", "=Valuation!F23"), ("EV / EBIT", "=Valuation!K23"), ("P / E", "=Valuation!O23"), ("Current Price", "=Comps!E8")]
    for row, (label, formula) in enumerate(implied_metrics, 7):
        summary.cell(row, 10, label)
        style_body(summary.cell(row, 10), align="left")
        formula_cell(summary.cell(row, 11), formula, FMT_PRICE, cross_sheet=True)
        summary.merge_cells(start_row=row, start_column=11, end_row=row, end_column=12)

    section(summary, 13, 2, 6, "Workbook Guide")
    guide = [("Comps", "Peer table, trading multiples, and raw DATABASE"), ("Valuation", "Enterprise-to-equity bridges and implied prices"), ("Sensitivity", "Target-metric and multiple sensitivities"), ("Sources", "Citations, reporting periods, and conventions"), ("Checks", "Arithmetic, reconciliation, and coverage checks")]
    for row, (sheet, description) in enumerate(guide, 14):
        summary.cell(row, 2, sheet)
        summary.cell(row, 2).font = Font(name="Arial", size=9, bold=True, color=ACCENT)
        summary.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)
        summary.cell(row, 3, description)
        summary.cell(row, 3).font = Font(name="Arial", size=9, color=DARK)
    section(summary, 13, 8, 14, "Interpretation / Judgment")
    interpretations = [
        "Compare KO's current multiples with peer medians; a gap is a prompt to investigate, not proof of mispricing.",
        "MNST, CELH, and COCO lift the upper valuation range through different growth and margin profiles.",
        "COKE is less operationally comparable because bottling economics differ from KO's concentrate model.",
        "The three methods can diverge because margins, D&A, capital structure, and earnings conversion differ.",
        "FY2025A statements are paired with a later market snapshot; this is not a contemporaneous LTM analysis.",
        "Educational analysis only — not investment advice or a fairness opinion.",
    ]
    for row, text in enumerate(interpretations, 14):
        summary.merge_cells(start_row=row, start_column=8, end_row=row, end_column=14)
        summary.cell(row, 8, "• " + text)
        summary.cell(row, 8).font = Font(name="Arial", size=9, color=DARK)
        summary.cell(row, 8).alignment = Alignment(wrap_text=True, vertical="top")
        summary.row_dimensions[row].height = 28

    section(summary, 22, 2, 14, "Implied Share Price by Valuation Method")
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.style = 10
    chart.title = "KO Implied Share Price — Peer Percentiles"
    chart.x_axis.title = "Method"
    chart.y_axis.title = "USD per Share"
    chart.y_axis.scaling.min = 0
    chart.gapWidth = 60
    data = Reference(valuation, min_col=3, max_col=5, min_row=30, max_row=33)
    categories = Reference(valuation, min_col=2, min_row=31, max_row=33)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    for series, color in zip(chart.series, ["A5B4D4", ACCENT, NAVY]):
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.solidFill = color

    current_price = LineChart()
    current_data = Reference(valuation, min_col=6, max_col=6, min_row=30, max_row=33)
    current_price.add_data(current_data, titles_from_data=True)
    current_price.set_categories(categories)
    current_series = current_price.series[0]
    current_series.graphicalProperties.line.solidFill = RED
    current_series.graphicalProperties.line.width = 25000
    current_series.graphicalProperties.line.dashStyle = "dash"
    current_series.smooth = False
    chart += current_price

    chart.height = 9
    chart.width = 22
    chart.legend.position = "b"
    summary.add_chart(chart, "B24")
    summary.print_area = "B2:N43"
    set_widths(summary, {"B": 23, "C": 17, "D": 15, "E": 3, "F": 21, "G": 15, "H": 14, "I": 3, "J": 22, "K": 16, "L": 14, "M": 10, "N": 10})

    # Consistent default font/alignment on any otherwise unstyled populated cells.
    for ws in wb.worksheets:
        for row_cells in ws.iter_rows():
            for cell in row_cells:
                if cell.value is not None and cell.font.name != "Arial":
                    cell.font = copy(cell.font)
                    cell.font = Font(name="Arial", size=cell.font.sz or 9, bold=cell.font.bold, italic=cell.font.italic, color=cell.font.color)
    wb.save(OUTPUT)
    return OUTPUT


def main():
    companies = load_inputs()
    output = build_workbook(companies)
    check = load_workbook(output, data_only=False)
    chart_count = 0
    for ws in check.worksheets:
        for chart in ws._charts:
            assert chart.series, f"Chart without series on {ws.title}"
            chart_count += 1
    assert chart_count == 1, f"Expected one prepared chart, found {chart_count}"
    print(f"Workbook: {output}")
    print(f"Companies: {len(companies)} (target + {len(PEERS)} selected peers)")
    print(f"Market snapshot: {companies[0]['market_timestamp']}")
    print(f"Charts verified: {chart_count}")
    print(f"Formula cells: {sum(1 for ws in check for row in ws.iter_rows() for cell in row if cell.data_type == 'f')}")


if __name__ == "__main__":
    main()
