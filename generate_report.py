import argparse
from datetime import datetime
from pathlib import Path
from src.data_fetcher import get_recent_expiry_dates
from src.rollover_engine import generate_rollover_dataframe
from src.exporter import export_reports


def run_single_report(target_date: datetime):
    """Generate a single-month rollover report (original behaviour)."""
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


def run_backtest_mode(num_months: int, generate_individual: bool):
    """Run batch backtest across multiple months with signal accuracy tracking."""
    from src.backtest_engine import run_backtest, compute_signal_accuracy, compute_top_picks_accuracy
    from src.backtest_exporter import export_backtest_report, print_backtest_summary

    print(f"\n=======================================================")
    print(f" NSE F&O ROLLOVER BACKTEST")
    print(f" Months: {num_months}  |  Individual reports: {'Yes' if generate_individual else 'No'}")
    print(f"=======================================================")

    # Step 1: Run batch analysis
    combined_df, monthly_results = run_backtest(num_months)

    # Step 2: Optionally export individual per-month reports
    if generate_individual:
        print(f"\n[Backtest] Exporting individual monthly reports...")
        for expiry_date, df_raw, rollover_col in monthly_results:
            try:
                csv_path, xlsx_path = export_reports(df_raw, rollover_col, expiry_date)
                print(f"  --> {expiry_date.strftime('%b %Y')}: {xlsx_path.name}")
            except Exception as e:
                print(f"  [Warning] Failed to export {expiry_date.strftime('%b %Y')}: {e}")

    # Step 3: Compute accuracy
    print(f"\n[Backtest] Computing signal accuracy...")
    accuracy = compute_signal_accuracy(combined_df, monthly_results)
    top_picks = compute_top_picks_accuracy(combined_df, monthly_results)

    # Step 4: Export backtest summary workbook
    backtest_path = export_backtest_report(accuracy, top_picks, num_months)
    print(f"\n[Backtest] Backtest report saved: {backtest_path}")

    # Step 5: Print console summary
    print_backtest_summary(accuracy, top_picks)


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
    parser.add_argument(
        "--backtest",
        type=int,
        metavar="N",
        help="Run backtest for the last N monthly expiries (e.g. --backtest 6). Generates a backtest summary with signal accuracy tracking.",
        default=None
    )
    parser.add_argument(
        "--no-individual",
        action="store_true",
        help="During backtest, skip generating individual per-month CSV/XLSX reports (only produce the backtest summary workbook).",
    )
    args = parser.parse_args()

    # --- Backtest mode ---
    if args.backtest:
        if args.backtest < 2:
            print("Error: --backtest requires at least 2 months (need next-month data to score accuracy).")
            return
        run_backtest_mode(args.backtest, generate_individual=not args.no_individual)
        return

    # --- Single report mode (original behaviour) ---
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

    run_single_report(target_date)


if __name__ == "__main__":
    main()

