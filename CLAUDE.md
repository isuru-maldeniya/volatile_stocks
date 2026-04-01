# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Single-script Python project that calculates **tradability scores** for stocks listed on the Colombo Stock Exchange (CSE). It fetches live market data from CSE's API, computes rolling metrics (volume, turnover, volatility, ATR, consistency), and outputs results as JSON, Excel, and an interactive Plotly HTML chart.

## Running

```bash
python3 calculate_volatility_index.py
```

This fetches all CSE shares, computes tradability scores with a 0.3s rate-limit delay per stock, and writes three output files: `tradability_scores.json`, `tradability_scores.xlsx`, `tradability_scores.html`.

## Dependencies

```bash
pip3 install requests plotly openpyxl
```

## Architecture

Everything lives in `calculate_volatility_index.py`:

- **Data fetching**: `get_all_shares()` hits `/api/tradeSummary`; `get_company_chart_data()` hits `/api/companyChartDataByStock` with a stock ID and period (default 5 = ~5 years).
- **Rank calculations**: Five metrics computed over a rolling window (default 20 days): `calculate_volume_rank`, `calculate_turnover_value_rank`, `calculate_volatility_rank` (stdev of daily returns), `calculate_atr_rank` (ATR as % of close), `calculate_consistency_rank` (days with volume > 1000).
- **Tradability score**: Weighted composite in `calculate_tradability_scores()` — weights are volume 0.35, turnover 0.25, volatility 0.20, ATR 0.10, consistency 0.10. Evaluated over the last 220 trading days using a 20-day lookback window.
- **Output**: `save_to_excel()` writes a symbol×date matrix; `plot_tradability_scores()` generates an interactive Plotly chart.

## CSE API Notes

- Chart data fields: `p` = price/close, `h` = high, `l` = low, `q` = volume, `t` = timestamp (milliseconds).
- API requires specific headers including `origin: https://www.cse.lk`.
