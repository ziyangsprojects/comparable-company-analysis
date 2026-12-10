# Comparable Company Analysis — The Coca-Cola Company

A formula-driven trading-comps workbook valuing The Coca-Cola Company (NYSE: KO) against six selected beverage companies using public market data and FY2025A financial statements.

> **Work-sample status:** Educational analysis using public data. It is not investment advice, a fairness opinion, or a current trading recommendation.

**Main deliverable:** [Comparable_Company_Analysis_KO.xlsx](Comparable_Company_Analysis_KO.xlsx)

![Implied share-price chart](docs/valuation-chart.png)

## Objective

The workbook addresses three questions:

- How do KO's current trading multiples compare with selected beverage peers?
- What implied share prices result from applying peer EV/EBITDA, EV/EBIT, and P/E multiples to KO's FY2025A financials?
- How sensitive are the implied values to changes in target fundamentals and selected multiples?

The analysis is a relative-valuation exercise. Differences between implied and current prices are prompts for further investigation, not standalone evidence of mispricing.

## Selected peer set

| Ticker | Company | Comparability consideration |
|---|---|---|
| PEP | PepsiCo | Global beverage and snack brands; similar scale, but less pure-play |
| KDP | Keurig Dr Pepper | Non-alcoholic beverages with coffee and soft-drink exposure |
| MNST | Monster Beverage | Energy-drink pure play with different growth and margin characteristics |
| CELH | Celsius Holdings | Smaller, high-growth energy-drink company |
| COCO | Vita Coco | Focused branded coconut-water business with different scale and growth |
| COKE | Coca-Cola Consolidated | Same ecosystem, but bottling economics differ from KO's concentrate model |

The target is excluded from peer statistics. Median and interquartile outputs reduce, but do not eliminate, differences in growth, margins, scale, and business model.

## Valuation outputs

Market reference price: **$97.59 per share**, from the 2026-11-25 market snapshot.

| Method | 25th Percentile | Median | 75th Percentile |
|---|---:|---:|---:|
| EV / EBITDA | $61.96 | $97.89 | $156.02 |
| EV / EBIT | $78.30 | $104.19 | $149.97 |
| P / E | $75.34 | $105.53 | $145.01 |

These outputs apply peer dispersion to one historical target-year dataset. They are not probability-weighted price targets.

## Workbook structure

| Sheet | Purpose |
|---|---|
| `Summary` | Market snapshot, median multiples, implied prices, interpretation, and valuation chart |
| `Comps` | Selected-peer table, growth/margin analysis, trading multiples, summary statistics, and raw `DATABASE` block |
| `Valuation` | Target inputs and enterprise-to-equity bridges across six peer-statistic cases |
| `Sensitivity` | EV/EBITDA and P/E sensitivity grids around target metrics and median multiples |
| `Sources` | Plain-text source URLs, reporting periods, retrieval timestamps, and data conventions |
| `Checks` | Arithmetic, reconciliation, coverage, and overall-status checks |

## Methodology

### Market value and enterprise value

```text
Market capitalization = current share price × implied shares outstanding

Enterprise value = market capitalization + total debt + preferred equity
                   + minority interest − cash and short-term investments
```

Implied shares outstanding are used for market capitalization, including the treatment of COKE's multiple share classes.

### Trading multiples and implied valuation

The workbook calculates EV/Revenue, EV/EBITDA, EV/EBIT, and P/E. The implied-price bridges use:

```text
Implied EV = selected peer multiple × KO target metric
Implied equity value = implied EV − debt − preferred − minority interest + cash
Implied share price = implied equity value / implied shares outstanding
```

For P/E, the calculation goes directly from earnings to equity value. Summary statistics include mean, median, minimum, maximum, and inclusive 25th/75th percentiles.

### Sensitivity analysis

- EV/EBITDA: median multiple shifted by ±2.0x and target EBITDA varied by ±10%.
- P/E: median multiple shifted by ±10.0x and target net income varied by ±10%.
- Base cases are highlighted; the grids are mechanical sensitivities, not forecast probabilities.

## Data conventions

- **Year set:** FY2025A; FY2024A revenue is used only for revenue-growth calculations.
- **Market snapshot:** 2026-11-25 delayed regular-market data.
- **Financial inputs:** Yahoo Finance annual income statements and balance sheets, with plain-text URLs and retrieval timestamps in `Sources`.
- **SEC cross-reference:** KO's FY2025 Form 10-K is identified in `Sources`; workbook financial values use the cited Yahoo-parsed statements.
- **Units:** raw USD values are stored in cells and displayed in $mn through number formats; per-share values remain USD per share.

Pairing FY2025A statements with a later market snapshot means this is **not a contemporaneous LTM valuation**.

## Validation

The corrected workbook has been recalculated and audited:

- 432 formula cells checked;
- zero formula errors and zero missing cached values;
- 20 internal reconciliation and coverage checks passed;
- peer medians and inclusive quartiles independently recomputed from the source CSVs;
- valuation bridges and sensitivity base cases independently reconciled;
- chart structure verified with three percentile-bar series and one current-price line.

These checks establish internal consistency, not peer comparability, accounting normalization, or investment merit.

## Rebuild and audit

The delivered workbook already contains calculated values. To regenerate its formulas from the included CSV inputs:

```bash
python3 -m pip install pandas openpyxl
python3 scripts/build_comps_workbook.py
```

Open the regenerated workbook in Excel or WPS with automatic calculation enabled, recalculate and save it, then run:

```bash
python3 scripts/audit_comps_workbook.py
```

The audit requires cached formula results in the saved workbook.

## Limitations

- Peer selection and accounting normalization require judgment.
- Historical trading multiples do not incorporate forward operating expectations.
- Growth, margins, capital structure, and earnings conversion differ across peers.
- Source-provider fields may have different reporting dates or classifications.
- Percentiles describe peer dispersion, not statistical confidence intervals.
- No DCF, forward-estimate, lease-adjustment, or investment-recommendation analysis is included.
