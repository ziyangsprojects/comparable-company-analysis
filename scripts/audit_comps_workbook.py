from __future__ import annotations

import csv
import json
import math
from pathlib import Path
import statistics

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
WORK = ROOT / "work"
ORIGINAL = ROOT / "Comparable_Company_Analysis_KO.xlsx"
CALCULATED = ORIGINAL  # Audit the cached values in the actual delivery workbook.
TICKERS = ["KO", "PEP", "KDP", "MNST", "CELH", "COCO", "COKE"]
PEERS = TICKERS[1:]
SHEETS = ["Summary", "Comps", "Valuation", "Sensitivity", "Sources", "Checks"]
ERROR_VALUES = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}


def read_csv(name: str) -> list[dict[str, str]]:
    with (DATA / name).open(newline="", encoding="utf-8") as handle:
        return [
            {key.replace(" ", ""): value for key, value in row.items()}
            for row in csv.DictReader(handle)
        ]


def number(row: dict[str, str], field: str, default: float | None = None) -> float:
    value = row.get(field, "")
    if value is None or value.strip() == "":
        if default is not None:
            return default
        raise ValueError(f"Missing numeric field: {field}")
    return float(value)


def independent_inputs(ticker: str) -> dict[str, float]:
    income = read_csv(f"{ticker}_yahoo_income.csv")
    balance = read_csv(f"{ticker}_yahoo_balance.csv")[0]
    stock = read_csv(f"{ticker}_yahoo_stock_info.csv")[0]
    current, prior = income[:2]
    assert current["date"].startswith("2025") and prior["date"].startswith("2024")
    implied = stock.get("impliedSharesOutstanding", "")
    shares = float(implied) if implied else number(stock, "sharesOutstanding")
    debt = number(balance, "TotalDebt", 0.0)
    if debt == 0.0:
        assert all(not balance.get(field, "") for field in ["TotalDebt", "LongTermDebt", "LongTermDebtAndCapitalLeaseObligation", "CurrentDebt"])
    preferred = number(balance, "PreferredStockEquity", number(balance, "PreferredStock", 0.0))
    minority = number(balance, "MinorityInterest", 0.0)
    result = {
        "price": number(stock, "regularMarketPrice"),
        "shares": shares,
        "debt": debt,
        "preferred": preferred,
        "minority": minority,
        "cash": number(balance, "CashCashEquivalentsAndShortTermInvestments"),
        "revenue": number(current, "TotalRevenue"),
        "prior_revenue": number(prior, "TotalRevenue"),
        "ebitda": number(current, "EBITDA"),
        "ebit": number(current, "EBIT"),
        "net_income": number(current, "NetIncome"),
    }
    result["market_cap"] = result["price"] * result["shares"]
    result["ev"] = result["market_cap"] + result["debt"] + result["preferred"] + result["minority"] - result["cash"]
    result["growth"] = result["revenue"] / result["prior_revenue"] - 1
    result["margin"] = result["ebitda"] / result["revenue"]
    result["ev_revenue"] = result["ev"] / result["revenue"]
    result["ev_ebitda"] = result["ev"] / result["ebitda"]
    result["ev_ebit"] = result["ev"] / result["ebit"]
    result["pe"] = result["market_cap"] / result["net_income"]
    return result


def assert_close(actual: float, expected: float, label: str) -> None:
    assert isinstance(actual, (int, float)), f"{label}: non-numeric cached result {actual!r}"
    assert math.isfinite(actual), f"{label}: non-finite result"
    assert math.isclose(actual, expected, rel_tol=1e-9, abs_tol=1e-6), f"{label}: {actual} != {expected}"


def main() -> None:
    original = load_workbook(ORIGINAL, data_only=False)
    calculated_book = load_workbook(CALCULATED, data_only=True)
    calculated_by_name = {}
    # The formula engine uppercases worksheet names in its verification copy.
    for sheet in calculated_book.worksheets:
        calculated_by_name[sheet.title] = sheet
        calculated_by_name[sheet.title.title()] = sheet
    assert original.sheetnames == SHEETS, original.sheetnames
    assert {name.upper() for name in calculated_book.sheetnames} == {name.upper() for name in SHEETS}, calculated_book.sheetnames
    assert ORIGINAL.stat().st_size > 0

    chart_count = sum(len(sheet._charts) for sheet in original.worksheets)
    # openpyxl reads only the bar portion of a combined bar/line chart.
    # Count both chart types directly in the preserved OOXML package.
    from zipfile import ZipFile
    import xml.etree.ElementTree as ET

    chart_namespace = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
    with ZipFile(ORIGINAL) as archive:
        chart_parts = [
            name for name in archive.namelist()
            if name.startswith("xl/charts/chart") and name.endswith(".xml")
        ]
        series_count = 0
        for part in chart_parts:
            root = ET.fromstring(archive.read(part))
            series_count += len(root.findall(".//c:barChart/c:ser", chart_namespace))
            series_count += len(root.findall(".//c:lineChart/c:ser", chart_namespace))
    assert chart_count == 1 and series_count == 4, (chart_count, series_count)

    missing_cache = []
    formula_errors = []
    formula_count = 0
    for sheet in original.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formula_count += 1
                    cached = calculated_by_name[sheet.title][cell.coordinate].value
                    if cached is None:
                        missing_cache.append(f"{sheet.title}!{cell.coordinate}")
                    if isinstance(cached, str) and cached in ERROR_VALUES:
                        formula_errors.append(f"{sheet.title}!{cell.coordinate}: {cached}")
    assert formula_count == 432, formula_count
    assert not missing_cache, missing_cache
    assert not formula_errors, formula_errors

    inputs = {ticker: independent_inputs(ticker) for ticker in TICKERS}
    comps = calculated_by_name["Comps"]
    columns = {
        "price": "E", "shares": "F", "market_cap": "G", "debt": "H", "preferred": "I",
        "minority": "J", "cash": "K", "ev": "L", "revenue": "M", "ebitda": "N",
        "ebit": "O", "net_income": "P", "growth": "Q", "margin": "R",
        "ev_revenue": "S", "ev_ebitda": "T", "ev_ebit": "U", "pe": "V",
    }
    for index, ticker in enumerate(TICKERS, 8):
        for metric, column in columns.items():
            assert_close(comps[f"{column}{index}"].value, inputs[ticker][metric], f"{ticker} {metric}")

    medians = {metric: statistics.median(inputs[ticker][metric] for ticker in PEERS) for metric in ["ev_revenue", "ev_ebitda", "ev_ebit", "pe"]}
    for metric, cell in {"ev_revenue": "S17", "ev_ebitda": "T17", "ev_ebit": "U17", "pe": "V17"}.items():
        assert_close(comps[cell].value, medians[metric], f"Peer median {metric}")
    for metric, column in {"growth": "Q", "margin": "R", "ev_revenue": "S", "ev_ebitda": "T", "ev_ebit": "U", "pe": "V"}.items():
        first_quartile, _, third_quartile = statistics.quantiles(
            [inputs[ticker][metric] for ticker in PEERS], n=4, method="inclusive"
        )
        assert_close(comps[f"{column}19"].value, first_quartile, f"Peer 25th percentile {metric}")
        assert_close(comps[f"{column}20"].value, third_quartile, f"Peer 75th percentile {metric}")

    ko = inputs["KO"]
    valuation = calculated_by_name["Valuation"]
    net_debt_bridge = -ko["debt"] - ko["preferred"] - ko["minority"] + ko["cash"]
    implied = {
        "EV / EBITDA": (medians["ev_ebitda"] * ko["ebitda"] + net_debt_bridge) / ko["shares"],
        "EV / EBIT": (medians["ev_ebit"] * ko["ebit"] + net_debt_bridge) / ko["shares"],
        "P / E": medians["pe"] * ko["net_income"] / ko["shares"],
    }
    for method, cell in {"EV / EBITDA": "F23", "EV / EBIT": "K23", "P / E": "O23"}.items():
        assert_close(valuation[cell].value, implied[method], f"Median implied price {method}")
    assert_close(valuation["C6"].value, ko["price"], "KO current share price")
    assert_close(calculated_by_name["Sensitivity"]["E10"].value, implied["EV / EBITDA"], "EV/EBITDA sensitivity base")
    assert_close(calculated_by_name["Sensitivity"]["E19"].value, implied["P / E"], "P/E sensitivity base")

    checks = calculated_by_name["Checks"]
    status_cells = [f"G{row}" for row in list(range(6, 13)) + list(range(15, 22)) + list(range(24, 29))] + ["G32"]
    statuses = {cell: checks[cell].value for cell in status_cells}
    assert all(status == "PASS" for status in statuses.values()), statuses

    report = {
        "status": "PASS",
        "sheets": original.sheetnames,
        "formula_count": formula_count,
        "calculated_formula_results_checked": formula_count - len(missing_cache),
        "formula_errors": formula_errors,
        "chart_count": chart_count,
        "chart_series_count": series_count,
        "current": {"price": ko["price"], "market_cap_usd": ko["market_cap"], "ev_usd": ko["ev"], "ev_ebitda": ko["ev_ebitda"]},
        "peer_medians": medians,
        "median_implied_share_prices": implied,
        "checks": statuses,
        "validation_method": "Formula verification copy plus independent recomputation from raw source CSVs",
    }
    WORK.mkdir(exist_ok=True)
    (WORK / "audit_results.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, indent=2))


if __name__ == "__main__":
    main()
