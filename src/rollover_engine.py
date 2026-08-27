import json
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple
import pandas as pd

from src.data_fetcher import get_fno_bhavcopy_path, get_recent_expiry_dates

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SECTORS_PATH = PROJECT_ROOT / "config" / "sectors.json"

def load_sectors_map() -> Dict[str, str]:
    if SECTORS_PATH.is_file():
        with open(SECTORS_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def compute_single_expiry_metrics(date: datetime) -> Dict[str, Dict[str, float]]:
    """
    Compute Spot, Near_Cls, Future (Next_Cls), Basis, Rollover %, and Cost % for all F&O stocks on a given expiry date.
    Returns dictionary: symbol -> { 'spot', 'near_cls', 'future', 'basis', 'rollover_pct', 'cost_pct' }
    """
    bhav_path = get_fno_bhavcopy_path(date)
    if not bhav_path or not bhav_path.is_file():
        return {}
        
    df = pd.read_csv(bhav_path)
    df_stf = df[df["FinInstrmTp"] == "STF"]
    
    results = {}
    for symbol, group in df_stf.groupby("TckrSymb"):
        group_sorted = group.sort_values("XpryDt")
        
        near_row = group_sorted.iloc[0]
        spot = float(near_row["UndrlygPric"])
        near_cls = float(near_row["ClsPric"])
        
        if len(group_sorted) < 2:
            # Stock has only near-month contract (e.g. being delisted from F&O)
            results[str(symbol)] = {
                "spot": spot,
                "near_cls": near_cls,
                "future": float('nan'),
                "basis": float('nan'),
                "rollover_pct": 0.0,
                "cost_pct": float('nan')
            }
            continue
            
        next_row = group_sorted.iloc[1]
        far_row = group_sorted.iloc[2] if len(group_sorted) >= 3 else None
        
        future_cls = float(next_row["ClsPric"])
        basis = future_cls - spot
        
        oi_near = float(near_row["OpnIntrst"])
        oi_next = float(next_row["OpnIntrst"])
        oi_far = float(far_row["OpnIntrst"]) if far_row is not None else 0.0
        
        total_oi = oi_near + oi_next + oi_far
        rollover_pct = ((oi_next + oi_far) / total_oi * 100.0) if total_oi > 0 else 0.0
        
        cost_pct = ((future_cls - near_cls) / near_cls * 100.0) if near_cls > 0 else 0.0
        
        results[str(symbol)] = {
            "spot": spot,
            "near_cls": near_cls,
            "future": future_cls,
            "basis": basis,
            "rollover_pct": rollover_pct,
            "cost_pct": cost_pct
        }
        
    return results

def generate_rollover_dataframe(target_date: datetime) -> Tuple[pd.DataFrame, str]:
    """
    Generates the complete Rollover Analysis DataFrame for target_date.
    Returns (raw_numeric_df, rollover_col_name).
    """
    sectors_map = load_sectors_map()
    
    # Get current expiry metrics
    current_metrics = compute_single_expiry_metrics(target_date)
    if not current_metrics:
        raise RuntimeError(f"Could not compute rollover metrics for {target_date.strftime('%Y-%m-%d')}. Bhavcopy not available.")
        
    # Get previous expiry date for M-o-M % change
    recent_2 = get_recent_expiry_dates(target_date, count=2)
    prev_metrics = {}
    if len(recent_2) == 2 and recent_2[0] < target_date:
        prev_metrics = compute_single_expiry_metrics(recent_2[0])
        
    # Get preceding 6 monthly expiries (excluding current month) for 6-month historical averages
    recent_7_dates = get_recent_expiry_dates(target_date, count=7)
    last_6_dates = [d for d in recent_7_dates if d < target_date][-6:]
    history_metrics = [compute_single_expiry_metrics(d) for d in last_6_dates]
    
    # Construct rollover column name (e.g. "JULY Roll Over")
    month_name = target_date.strftime("%B").upper()
    rollover_col_name = f"{month_name} Roll Over"
    
    rows = []
    for symbol, curr in current_metrics.items():
        sector = sectors_map.get(symbol, "OTHERS")
        spot = curr["spot"]
        future = curr["future"]
        basis = curr["basis"]
        rollover_pct = curr["rollover_pct"]
        cost_pct = curr["cost_pct"]
        
        # Calculate MoM % change
        mom_change_pct = 0.0
        if symbol in prev_metrics and prev_metrics[symbol]["spot"] > 0:
            spot_prev = prev_metrics[symbol]["spot"]
            mom_change_pct = (spot - spot_prev) / spot_prev * 100.0
            
        # Calculate 6-month averages
        hist_rollovers = [m[symbol]["rollover_pct"] for m in history_metrics if symbol in m]
        hist_costs = [m[symbol]["cost_pct"] for m in history_metrics if symbol in m and not pd.isna(m[symbol]["cost_pct"])]
        
        avg_6m_rollover = (sum(hist_rollovers) / len(hist_rollovers)) if hist_rollovers else rollover_pct
        avg_6m_cost = (sum(hist_costs) / len(hist_costs)) if hist_costs else (cost_pct if not pd.isna(cost_pct) else 0.0)
        
        # --- Classify signal using corrected 4-quadrant model ---
        # Cost_Trend = direction of cost change vs its own 6-month average
        effective_cost = cost_pct if not pd.isna(cost_pct) else 0.0
        cost_trend = effective_cost - avg_6m_cost
        
        mom_positive = mom_change_pct > 0
        cost_trend_positive = cost_trend > 0
        
        if mom_positive and cost_trend_positive:
            signal = "Long Buildup"
        elif (not mom_positive) and cost_trend_positive:
            signal = "Short Buildup"
        elif mom_positive and (not cost_trend_positive):
            signal = "Short Covering"
        else:
            signal = "Long Unwinding"
        
        # High conviction: this month's rollover is above its own 6-month average
        # (relative to the stock's own history, not a fixed threshold)
        high_conviction = rollover_pct > avg_6m_rollover
        
        rows.append({
            "Sector": sector,
            "Symbol": symbol,
            "Spot": spot,
            "M-o-M % Change": mom_change_pct,
            "Future": future,
            "Basis": basis,
            rollover_col_name: rollover_pct,
            "6 mth avg": avg_6m_rollover,
            "Cost": cost_pct,
            "6 mth Cost": avg_6m_cost,
            "Signal": signal,
            "High Conviction": high_conviction
        })
        
    df_raw = pd.DataFrame(rows)
    df_raw = df_raw.sort_values(by=["Sector", "Symbol"], ascending=[True, True]).reset_index(drop=True)
    return df_raw, rollover_col_name

def format_dataframe_for_csv(df_raw: pd.DataFrame, rollover_col_name: str) -> pd.DataFrame:
    """
    Format numeric values into strings matching the screenshot formatting:
    - M-o-M % Change, [Month] Roll Over, 6 mth avg, Cost, 6 mth Cost formatted as '{:.2f}%'
    - Spot, Future, Basis formatted rounded to 2 decimal places (or original precision)
    - NaN values are preserved as 'nan' for display
    """
    df_csv = df_raw.copy()
    
    pct_cols = ["M-o-M % Change", rollover_col_name, "6 mth avg", "Cost", "6 mth Cost"]
    for col in pct_cols:
        df_csv[col] = df_csv[col].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else "nan")
        
    price_cols = ["Spot", "Future", "Basis"]
    for col in price_cols:
        df_csv[col] = df_csv[col].apply(lambda x: round(x, 2) if pd.notna(x) else "nan")
        
    return df_csv

