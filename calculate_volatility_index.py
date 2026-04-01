import json
import statistics
import time
from datetime import datetime, timezone

import plotly.graph_objects as go
import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


def get_all_shares() -> list[dict]:
    """Fetch all shares from the CSE trade summary endpoint."""
    url = "https://www.cse.lk/api/tradeSummary"
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "en",
        "content-type": "application/json",
        "origin": "https://www.cse.lk",
        "referer": "https://www.cse.lk/",
        "user-agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
    }
    body = {"headers": {"normalizedNames": {}}}
    response = requests.post(url, headers=headers, json=body)
    response.raise_for_status()
    return response.json()["reqTradeSummery"]


def get_company_chart_data(stock_id: int, period: int = 5) -> dict:
    url = "https://www.cse.lk/api/companyChartDataByStock"
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "en",
        "origin": "https://www.cse.lk",
        "referer": "https://www.cse.lk/equity/company-data",
        "user-agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
    }
    data = {
        "stockId": stock_id,
        "period": period,
    }
    response = requests.post(url, headers=headers, data=data)
    response.raise_for_status()
    return response.json()


def calculate_volume_rank(chart_data: list[dict], days: int = 20) -> float:
    """Average traded volume over the last N days."""
    recent = chart_data[-days:]
    volumes = [day["q"] for day in recent]
    return sum(volumes) / len(volumes)


def calculate_turnover_value_rank(chart_data: list[dict], days: int = 20) -> float:
    """Volume_Rank * last_trade_price (most recent day)."""
    volume_rank = calculate_volume_rank(chart_data, days)
    last_trade_price = chart_data[-1]["p"]
    return volume_rank * last_trade_price


def calculate_volatility_rank(chart_data: list[dict], days: int = 20) -> float:
    """Standard deviation of daily returns over the last N days."""
    recent = chart_data[-(days + 1):]  # need one extra day for first return
    daily_returns = []
    for i in range(1, len(recent)):
        prev_price = recent[i - 1]["p"]
        curr_price = recent[i]["p"]
        if prev_price and prev_price != 0:
            daily_returns.append((curr_price - prev_price) / prev_price)
    if len(daily_returns) < 2:
        return 0.0
    return statistics.stdev(daily_returns)


def calculate_atr_rank(chart_data: list[dict], days: int = 20) -> float:
    """ATR as a percentage of the most recent close price.

    True Range = MAX(high - low, |high - prev_close|, |low - prev_close|)
    ATR = AVG(True Range) over N days
    ATR_Rank = (ATR / close) * 100
    """
    recent = chart_data[-days:]
    true_ranges = []
    for i, day in enumerate(recent):
        high = day["h"]
        low = day["l"]
        idx_in_full = len(chart_data) - days + i
        if idx_in_full > 0:
            prev_close = chart_data[idx_in_full - 1]["p"]
        else:
            prev_close = day["p"]
        tr = max(high - low, abs(high - prev_close), abs(low - prev_close))
        true_ranges.append(tr)
    atr = sum(true_ranges) / len(true_ranges)
    close = chart_data[-1]["p"]
    if close == 0:
        return 0.0
    return (atr / close) * 100


def calculate_consistency_rank(chart_data: list[dict], days: int = 20) -> int:
    """Count of trading days in last N days where volume > 1000."""
    recent = chart_data[-days:]
    return sum(1 for day in recent if day["q"] > 1000)


def calculate_tradability_scores(chart_data: list[dict], eval_days: int = 220, window: int = 20) -> list[dict]:
    """Calculate Tradability Score for each of the last eval_days days.

    For each day, uses a rolling 20-day lookback window to compute the 5 ranks,
    then combines them into a weighted Tradability Score.

    Requires at least (eval_days + window) records in chart_data.
    """
    min_required = eval_days + window + 1
    if len(chart_data) < min_required:
        eval_days = len(chart_data) - window - 1

    if eval_days <= 0:
        return []

    scores = []
    for day_idx in range(len(chart_data) - eval_days, len(chart_data)):
        slice_end = day_idx + 1
        data_slice = chart_data[:slice_end]

        volume = calculate_volume_rank(data_slice, window)
        turnover = calculate_turnover_value_rank(data_slice, window)
        volatility = calculate_volatility_rank(data_slice, window)
        atr = calculate_atr_rank(data_slice, window)
        consistency = calculate_consistency_rank(data_slice, window)

        tradability_score = (
            0.35 * volume
            + 0.25 * turnover
            + 0.20 * volatility
            + 0.10 * atr
            + 0.10 * consistency
        )

        scores.append({
            "timestamp": chart_data[day_idx]["t"],
            "last_trade_price": chart_data[day_idx]["p"],
            "volume_rank": round(volume, 2),
            "turnover_value_rank": round(turnover, 2),
            "volatility_rank": round(volatility, 6),
            "atr_rank": round(atr, 4),
            "consistency_rank": consistency,
            "tradability_score": round(tradability_score, 2),
        })

    return scores


def process_all_shares() -> dict:
    """Fetch all shares, then calculate tradability scores for each one.

    Returns a dict keyed by stock symbol with tradability scores as values.
    """
    print("Fetching all shares from CSE...")
    shares = get_all_shares()
    print(f"Found {len(shares)} shares.\n")

    results = {}
    for i, share in enumerate(shares):
        stock_id = share.get("id")
        symbol = share.get("symbol", f"UNKNOWN_{stock_id}")

        print(f"[{i + 1}/{len(shares)}] Processing {symbol} (id={stock_id})...")

        try:
            chart_result = get_company_chart_data(stock_id=stock_id, period=5)
            chart_data = chart_result.get("chartData", [])

            if len(chart_data) < 22:  # need at least window + 2 days
                print(f"  Skipped: only {len(chart_data)} records (need at least 22)")
                continue

            scores = calculate_tradability_scores(chart_data)
            results[symbol] = scores
            print(f"  Done: {len(scores)} daily scores calculated.")

        except Exception as e:
            print(f"  Error: {e}")

        time.sleep(0.3)  # rate limit to avoid overwhelming the API

    return results


def save_to_excel(all_scores: dict, output_path: str = "tradability_scores.xlsx"):
    """Save tradability scores to an Excel file as a matrix.

    Rows = share symbols, Columns = dates, Cells = Tradability Score.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Tradability Scores"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    center = Alignment(horizontal="center")

    # Collect all unique dates across all symbols and sort them
    all_dates = set()
    for scores in all_scores.values():
        for s in scores:
            date_str = datetime.fromtimestamp(
                s["timestamp"] / 1000, tz=timezone.utc
            ).strftime("%Y-%m-%d")
            all_dates.add(date_str)
    all_dates = sorted(all_dates)

    # Sort symbols by their latest tradability score descending
    sorted_symbols = sorted(
        all_scores.keys(),
        key=lambda sym: all_scores[sym][-1]["tradability_score"] if all_scores[sym] else 0,
        reverse=True,
    )

    # Header row: "Symbol" + dates
    cell = ws.cell(row=1, column=1, value="Symbol")
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center
    for col_idx, date_str in enumerate(all_dates, 2):
        cell = ws.cell(row=1, column=col_idx, value=date_str)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center

    # Build a date-to-column index for fast lookup
    date_col = {d: idx for idx, d in enumerate(all_dates, 2)}

    # Data rows
    for row_idx, symbol in enumerate(sorted_symbols, 2):
        ws.cell(row=row_idx, column=1, value=symbol)
        for s in all_scores[symbol]:
            date_str = datetime.fromtimestamp(
                s["timestamp"] / 1000, tz=timezone.utc
            ).strftime("%Y-%m-%d")
            col = date_col[date_str]
            ws.cell(row=row_idx, column=col, value=s["tradability_score"])

    # Column widths
    ws.column_dimensions["A"].width = 15
    for col_idx in range(2, len(all_dates) + 2):
        ws.column_dimensions[
            ws.cell(row=1, column=col_idx).column_letter
        ].width = 12

    wb.save(output_path)
    print(f"Excel saved to {output_path}")


def plot_tradability_scores(all_scores: dict, output_path: str = "tradability_scores.html"):
    """Plot interactive zoomable tradability scores chart. Opens in browser."""
    fig = go.Figure()

    # Sort symbols by latest score descending for consistent legend ordering
    sorted_symbols = sorted(
        all_scores.keys(),
        key=lambda sym: all_scores[sym][-1]["tradability_score"] if all_scores[sym] else 0,
        reverse=True,
    )

    for symbol in sorted_symbols:
        scores = all_scores[symbol]
        if not scores:
            continue
        dates = [
            datetime.fromtimestamp(s["timestamp"] / 1000, tz=timezone.utc).strftime("%Y-%m-%d")
            for s in scores
        ]
        values = [s["tradability_score"] for s in scores]
        fig.add_trace(go.Scatter(
            x=dates,
            y=values,
            mode="lines",
            name=symbol,
            hovertemplate="%{fullData.name}<br>Date: %{x}<br>Score: %{y:.2f}<extra></extra>",
        ))

    fig.update_layout(
        title="Tradability Score Over Time",
        xaxis_title="Date",
        yaxis_title="Tradability Score",
        hovermode="x unified",
        legend=dict(font=dict(size=9)),
        xaxis=dict(rangeslider=dict(visible=True)),
    )

    fig.write_html(output_path)
    print(f"Interactive chart saved to {output_path}")


if __name__ == "__main__":
    all_scores = process_all_shares()

    # Save to JSON
    ## with open("tradability_scores.json", "w") as f:
    ##     json.dump(all_scores, f, indent=2)
    ## print("\nJSON saved to tradability_scores.json")

    # Save to Excel
    ## save_to_excel(all_scores)

    # Top 25 shares by weighted mean of last 20 days' tradability scores
    # Weights: linearly increasing (day 1 gets weight 1, day 20 gets weight 20)
    top_n = 15
    lookback = 20
    weighted_means = {}
    for symbol, scores in all_scores.items():
        recent = scores[-lookback:]
        if not recent:
            continue
        weights = list(range(1, len(recent) + 1))
        total_weight = sum(weights)
        weighted_mean = sum(
            w * s["tradability_score"] for w, s in zip(weights, recent)
        ) / total_weight
        weighted_means[symbol] = weighted_mean

    sorted_shares = sorted(weighted_means.items(), key=lambda x: x[1], reverse=True)[:top_n]

    print(f"\n{'='*50}")
    print(f"Top {top_n} Shares by Weighted Mean Tradability Score (Last {lookback} Days)")
    print(f"{'='*50}")
    print(f"{'Rank':<6}{'Symbol':<12}{'Weighted Mean':>15}")
    print(f"{'-'*33}")
    for rank, (symbol, score) in enumerate(sorted_shares, 1):
        print(f"{rank:<6}{symbol:<12}{score:>15.2f}")

    # Plot chart for only the top 25 shares
    top_symbols = {symbol for symbol, _ in sorted_shares}
    filtered_scores = {sym: scores for sym, scores in all_scores.items() if sym in top_symbols}
    plot_tradability_scores(filtered_scores)
