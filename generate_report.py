import argparse
from datetime import datetime
from pathlib import Path
from src.data_fetcher import get_recent_expiry_dates
from src.rollover_engine import generate_rollover_dataframe
from src.exporter import export_reports

def main():
    parser = argparse.ArgumentParser(
        description="Generate automated NSE F&O Rollover Analysis CSV and Excel reports."
    )
    parser.add_argument(
        "--date",
        type=str,
        help="Target expiry date in YYYY-MM-DD format (e.g. 2026-07-28). If omitted, defaults to the most recent monthly expiry day.",
        default=None
    )
    args = parser.parse_args()
    
    if args.date:
        try:
            target_date = datetime.strptime(args.date, "%Y-%m-%d")
        except ValueError:
            print("Error: Invalid date format. Please use YYYY-MM-DD (e.g., 2026-07-28).")
            return
    else:
        today = datetime.now()
        recent = get_recent_expiry_dates(today, count=1)
        if not recent:
            print("Error: Could not determine recent monthly expiry date.")
            return
        target_date = recent[0]
        print(f"[Info] No date specified. Using latest monthly expiry date: {target_date.strftime('%Y-%m-%d')}")
        
    print(f"\n=======================================================")
    print(f" NSE F&O ROLLOVER ANALYSIS GENERATOR")
    print(f" Target Expiry Date: {target_date.strftime('%Y-%m-%d')} ({target_date.strftime('%B')} Expiry)")
    print(f"=======================================================\n")
    
    try:
        print("[Step 1/3] Fetching Bhavcopy archives & calculating rollover metrics...")
        df_raw, rollover_col = generate_rollover_dataframe(target_date)
        print(f"           Computed rollover stats for {len(df_raw)} F&O symbols.")
        
        print("[Step 2/3] Formatting and exporting reports...")
        csv_path, xlsx_path = export_reports(df_raw, rollover_col, target_date)
        
        print("[Step 3/3] Done!")
        print(f"\nSuccessfully generated reports:")
        print(f"  --> CSV:   {csv_path}")
        print(f"  --> Excel: {xlsx_path}\n")
    except Exception as e:
        print(f"\n[Error] Failed to generate rollover report: {e}")

if __name__ == "__main__":
    main()
