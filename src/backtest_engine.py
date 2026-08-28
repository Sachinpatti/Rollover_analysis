"""
Backtest engine for running rollover analysis across multiple months
and computing signal accuracy against actual next-month price movements.
"""

from datetime import datetime
from typing import Dict, List, Optional, Tuple
import pandas as pd

from src.data_fetcher import get_recent_expiry_dates
from src.rollover_engine import generate_rollover_dataframe, compute_single_expiry_metrics


def run_backtest(
    num_months: int,
    reference_date: Optional[datetime] = None,
) -> Tuple[pd.DataFrame, List[Tuple[datetime, pd.DataFrame, str]]]:
    """
    Run rollover analysis for the last `num_months` expiry dates.

    Returns:
        - combined_df: A unified DataFrame with all months' signals and an
          'Expiry_Date' column.
        - monthly_results: List of (expiry_date, df_raw, rollover_col_name)
          tuples for individual report generation.
    """
    if reference_date is None:
        reference_date = datetime.now()

    expiry_dates = get_recent_expiry_dates(reference_date, count=num_months)

    monthly_results = []
    all_rows = []

    for i, expiry_date in enumerate(expiry_dates):
        date_str = expiry_date.strftime("%Y-%m-%d")
        month_label = expiry_date.strftime("%b %Y")
        print(f"\n[Backtest] Processing {month_label} expiry ({date_str}) "
              f"[{i + 1}/{len(expiry_dates)}]...")

        try:
            df_raw, rollover_col = generate_rollover_dataframe(expiry_date)
            monthly_results.append((expiry_date, df_raw, rollover_col))

            # Normalize the rollover column name to a generic one for the
            # combined DataFrame
            df_copy = df_raw.copy()
            df_copy["Expiry_Date"] = expiry_date
            df_copy["Expiry_Month"] = month_label
            df_copy["Rollover_Pct"] = df_copy[rollover_col]
            all_rows.append(df_copy)

            print(f"           {len(df_raw)} symbols processed.")
        except Exception as e:
            print(f"[Backtest] WARNING: Failed for {date_str}: {e}")
            continue

    if not all_rows:
        raise RuntimeError("Backtest produced no results. Check data availability.")

    combined_df = pd.concat(all_rows, ignore_index=True)
    print(f"\n[Backtest] Completed. {len(monthly_results)} months processed, "
          f"{len(combined_df)} total signal rows.")

    return combined_df, monthly_results


def compute_signal_accuracy(
    combined_df: pd.DataFrame,
    monthly_results: List[Tuple[datetime, pd.DataFrame, str]],
) -> Dict:
    """
    Compute signal accuracy by comparing each month's signals against
    the actual next-month spot price change.

    Signal correctness definitions (contrarian interpretation):
        - Long Buildup  -> correct if next month spot went UP   (MoM% > 0)
        - Short Buildup -> correct if next month spot went DOWN (MoM% < 0)
        - Short Covering -> correct if next month spot went DOWN
        - Long Unwinding -> correct if next month spot went UP

    Returns a dict with keys:
        - 'scored_df': DataFrame of all scored signals
        - 'overall': {'total', 'correct', 'hit_rate'}
        - 'per_signal': {signal_name: {'total', 'correct', 'hit_rate'}}
        - 'high_conviction': {'all': {...}, 'high_only': {...}}
        - 'per_sector': {sector: {'total', 'correct', 'hit_rate'}}
        - 'monthly': {month_label: {'total', 'correct', 'hit_rate'}}
        - 'unscored_months': list of month labels that couldn't be scored
    """
    # Sort monthly results by date
    sorted_months = sorted(monthly_results, key=lambda x: x[0])
    expiry_dates = [m[0] for m in sorted_months]

    # Build a lookup: for each expiry date, the next month's metrics
    # so we can see the actual spot price at the next expiry
    next_month_metrics = {}
    for i, (expiry_date, _, _) in enumerate(sorted_months):
        if i + 1 < len(sorted_months):
            next_date = sorted_months[i + 1][0]
            next_df = sorted_months[i + 1][1]
            # Build symbol -> next month's spot price lookup
            next_spots = {}
            for _, row in next_df.iterrows():
                next_spots[row["Symbol"]] = row["Spot"]
            next_month_metrics[expiry_date] = {
                "next_date": next_date,
                "spots": next_spots,
            }

    # Score each signal
    scored_rows = []
    unscored_months = []

    for expiry_date, df_raw, rollover_col in sorted_months:
        month_label = expiry_date.strftime("%b %Y")

        if expiry_date not in next_month_metrics:
            # Last month -- can't score (no next month data)
            unscored_months.append(month_label)
            continue

        next_info = next_month_metrics[expiry_date]

        for _, row in df_raw.iterrows():
            symbol = row["Symbol"]
            signal = row["Signal"]
            high_conviction = row["High Conviction"]
            current_spot = row["Spot"]
            sector = row["Sector"]

            if symbol not in next_info["spots"]:
                continue  # Symbol not in next month's F&O list

            next_spot = next_info["spots"][symbol]
            actual_change_pct = ((next_spot - current_spot) / current_spot * 100.0
                                 if current_spot > 0 else 0.0)
            price_went_up = actual_change_pct > 0

            # Determine correctness based on signal type
            if signal == "Long Buildup":
                correct = price_went_up
            elif signal == "Short Buildup":
                correct = not price_went_up
            elif signal == "Short Covering":
                correct = not price_went_up
            elif signal == "Long Unwinding":
                correct = price_went_up
            else:
                correct = False

            scored_rows.append({
                "Expiry_Date": expiry_date,
                "Expiry_Month": month_label,
                "Symbol": symbol,
                "Sector": sector,
                "Signal": signal,
                "High Conviction": high_conviction,
                "Spot_At_Signal": current_spot,
                "Spot_Next_Month": next_spot,
                "Actual_Change_Pct": round(actual_change_pct, 2),
                "Correct": correct,
            })

    if not scored_rows:
        return {
            "scored_df": pd.DataFrame(),
            "overall": {"total": 0, "correct": 0, "hit_rate": 0.0},
            "per_signal": {},
            "high_conviction": {"all": {}, "high_only": {}},
            "per_sector": {},
            "monthly": {},
            "unscored_months": unscored_months,
        }

    scored_df = pd.DataFrame(scored_rows)

    # --- Overall accuracy ---
    overall = _calc_hit_rate(scored_df)

    # --- Per-signal accuracy ---
    per_signal = {}
    for signal_name in ["Long Buildup", "Short Buildup", "Short Covering", "Long Unwinding"]:
        subset = scored_df[scored_df["Signal"] == signal_name]
        if len(subset) > 0:
            per_signal[signal_name] = _calc_hit_rate(subset)

    # --- High Conviction comparison ---
    high_only = scored_df[scored_df["High Conviction"] == True]
    high_conviction = {
        "all": overall,
        "high_only": _calc_hit_rate(high_only) if len(high_only) > 0 else {
            "total": 0, "correct": 0, "hit_rate": 0.0
        },
    }

    # --- Per-sector accuracy ---
    per_sector = {}
    for sector in sorted(scored_df["Sector"].unique()):
        subset = scored_df[scored_df["Sector"] == sector]
        if len(subset) >= 5:  # Only report sectors with meaningful sample size
            per_sector[sector] = _calc_hit_rate(subset)

    # --- Monthly accuracy ---
    monthly = {}
    for month_label in scored_df["Expiry_Month"].unique():
        subset = scored_df[scored_df["Expiry_Month"] == month_label]
        monthly[month_label] = _calc_hit_rate(subset)

    return {
        "scored_df": scored_df,
        "overall": overall,
        "per_signal": per_signal,
        "high_conviction": high_conviction,
        "per_sector": per_sector,
        "monthly": monthly,
        "unscored_months": unscored_months,
    }


def compute_top_picks_accuracy(
    combined_df: pd.DataFrame,
    monthly_results: List[Tuple[datetime, pd.DataFrame, str]],
) -> Dict:
    """
    Track the accuracy of Top 15 Bullish and Top 15 Bearish picks
    (Long Buildup + High Conviction, Short Buildup + High Conviction)
    from each month.

    Returns dict with 'bullish' and 'bearish' keys, each containing
    scored DataFrames and hit rates.
    """
    sorted_months = sorted(monthly_results, key=lambda x: x[0])

    # Build next-month spot lookup (same as compute_signal_accuracy)
    next_month_spots = {}
    for i, (expiry_date, _, _) in enumerate(sorted_months):
        if i + 1 < len(sorted_months):
            next_df = sorted_months[i + 1][1]
            spots = {row["Symbol"]: row["Spot"] for _, row in next_df.iterrows()}
            next_month_spots[expiry_date] = spots

    bullish_rows = []
    bearish_rows = []

    for expiry_date, df_raw, rollover_col in sorted_months:
        if expiry_date not in next_month_spots:
            continue  # Last month, can't score

        next_spots = next_month_spots[expiry_date]
        month_label = expiry_date.strftime("%b %Y")

        # Top 15 Bullish: Long Buildup + High Conviction, sorted by MoM desc
        bullish = df_raw[
            (df_raw["Signal"] == "Long Buildup") & (df_raw["High Conviction"] == True)
        ].sort_values("M-o-M % Change", ascending=False).head(15)

        for _, row in bullish.iterrows():
            symbol = row["Symbol"]
            if symbol not in next_spots:
                continue
            current_spot = row["Spot"]
            next_spot = next_spots[symbol]
            change = (next_spot - current_spot) / current_spot * 100 if current_spot > 0 else 0
            bullish_rows.append({
                "Expiry_Month": month_label,
                "Symbol": symbol,
                "Sector": row["Sector"],
                "MoM_At_Signal": round(row["M-o-M % Change"], 2),
                "Rollover_Pct": round(row[rollover_col], 2),
                "Spot_At_Signal": current_spot,
                "Spot_Next_Month": next_spot,
                "Actual_Change_Pct": round(change, 2),
                "Correct": change > 0,
            })

        # Top 15 Bearish: Short Buildup + High Conviction, sorted by MoM asc
        bearish = df_raw[
            (df_raw["Signal"] == "Short Buildup") & (df_raw["High Conviction"] == True)
        ].sort_values("M-o-M % Change", ascending=True).head(15)

        for _, row in bearish.iterrows():
            symbol = row["Symbol"]
            if symbol not in next_spots:
                continue
            current_spot = row["Spot"]
            next_spot = next_spots[symbol]
            change = (next_spot - current_spot) / current_spot * 100 if current_spot > 0 else 0
            bearish_rows.append({
                "Expiry_Month": month_label,
                "Symbol": symbol,
                "Sector": row["Sector"],
                "MoM_At_Signal": round(row["M-o-M % Change"], 2),
                "Rollover_Pct": round(row[rollover_col], 2),
                "Spot_At_Signal": current_spot,
                "Spot_Next_Month": next_spot,
                "Actual_Change_Pct": round(change, 2),
                "Correct": change < 0,  # Bearish is correct if price went down
            })

    bullish_df = pd.DataFrame(bullish_rows) if bullish_rows else pd.DataFrame()
    bearish_df = pd.DataFrame(bearish_rows) if bearish_rows else pd.DataFrame()

    return {
        "bullish": {
            "df": bullish_df,
            "hit_rate": _calc_hit_rate(bullish_df) if len(bullish_df) > 0 else {
                "total": 0, "correct": 0, "hit_rate": 0.0
            },
        },
        "bearish": {
            "df": bearish_df,
            "hit_rate": _calc_hit_rate(bearish_df) if len(bearish_df) > 0 else {
                "total": 0, "correct": 0, "hit_rate": 0.0
            },
        },
    }


def _calc_hit_rate(df: pd.DataFrame) -> Dict:
    """Calculate hit rate stats from a DataFrame with a 'Correct' column."""
    if len(df) == 0:
        return {"total": 0, "correct": 0, "hit_rate": 0.0}
    total = len(df)
    correct = int(df["Correct"].sum())
    return {
        "total": total,
        "correct": correct,
        "hit_rate": round(correct / total * 100, 2),
    }
