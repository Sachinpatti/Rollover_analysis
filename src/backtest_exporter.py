"""
Backtest report exporter — produces a multi-sheet Excel workbook
with signal accuracy analysis and a console summary dashboard.
"""

from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Styling constants
# ---------------------------------------------------------------------------

THIN_BORDER = Border(
    left=Side(style="thin", color="D3D3D3"),
    right=Side(style="thin", color="D3D3D3"),
    top=Side(style="thin", color="D3D3D3"),
    bottom=Side(style="thin", color="D3D3D3"),
)

HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
DATA_FONT = Font(name="Calibri", size=11)
CORRECT_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
WRONG_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
SECTION_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
SECTION_FONT = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
METRIC_LABEL_FONT = Font(name="Calibri", size=11, bold=True)
GOOD_RATE_FONT = Font(name="Calibri", size=11, bold=True, color="006100")
BAD_RATE_FONT = Font(name="Calibri", size=11, bold=True, color="9C0006")
NEUTRAL_RATE_FONT = Font(name="Calibri", size=11, bold=True, color="BF8F00")


def _auto_width(ws):
    """Auto-adjust column widths."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)


def _rate_font(hit_rate: float) -> Font:
    """Return green/yellow/red font based on hit rate."""
    if hit_rate >= 55:
        return GOOD_RATE_FONT
    elif hit_rate >= 45:
        return NEUTRAL_RATE_FONT
    else:
        return BAD_RATE_FONT


def _write_accuracy_summary_sheet(ws, accuracy: Dict, top_picks: Dict):
    """Write the Accuracy Summary sheet with all breakdowns."""

    current_row = 1

    # ---- Section: Overall ----
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
    cell = ws.cell(row=current_row, column=1, value="SIGNAL ACCURACY SUMMARY")
    cell.font = SECTION_FONT
    cell.fill = SECTION_FILL
    cell.alignment = Alignment(horizontal="center")
    for ci in range(1, 5):
        ws.cell(row=current_row, column=ci).border = THIN_BORDER
    current_row += 2

    # Overall hit rate
    overall = accuracy["overall"]
    ws.cell(row=current_row, column=1, value="Overall Hit Rate").font = METRIC_LABEL_FONT
    rate_cell = ws.cell(row=current_row, column=2,
                        value=f"{overall['hit_rate']:.1f}%  ({overall['correct']}/{overall['total']})")
    rate_cell.font = _rate_font(overall["hit_rate"])
    current_row += 1

    # High Conviction hit rate
    hc = accuracy["high_conviction"]["high_only"]
    ws.cell(row=current_row, column=1, value="High Conviction Hit Rate").font = METRIC_LABEL_FONT
    rate_cell = ws.cell(row=current_row, column=2,
                        value=f"{hc['hit_rate']:.1f}%  ({hc['correct']}/{hc['total']})")
    rate_cell.font = _rate_font(hc["hit_rate"])
    current_row += 1

    if accuracy.get("unscored_months"):
        ws.cell(row=current_row, column=1,
                value=f"Unscored months (no next-month data): {', '.join(accuracy['unscored_months'])}"
                ).font = Font(name="Calibri", size=10, italic=True, color="808080")
    current_row += 2

    # ---- Section: Per-Signal Breakdown ----
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
    cell = ws.cell(row=current_row, column=1, value="PER-SIGNAL BREAKDOWN")
    cell.font = SECTION_FONT
    cell.fill = SECTION_FILL
    cell.alignment = Alignment(horizontal="center")
    for ci in range(1, 5):
        ws.cell(row=current_row, column=ci).border = THIN_BORDER
    current_row += 1

    # Headers
    for ci, h in enumerate(["Signal", "Hit Rate", "Correct", "Total"], start=1):
        cell = ws.cell(row=current_row, column=ci, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center")
    current_row += 1

    for signal_name, stats in accuracy.get("per_signal", {}).items():
        ws.cell(row=current_row, column=1, value=signal_name).font = DATA_FONT
        rate_cell = ws.cell(row=current_row, column=2, value=f"{stats['hit_rate']:.1f}%")
        rate_cell.font = _rate_font(stats["hit_rate"])
        ws.cell(row=current_row, column=3, value=stats["correct"]).font = DATA_FONT
        ws.cell(row=current_row, column=4, value=stats["total"]).font = DATA_FONT
        for ci in range(1, 5):
            ws.cell(row=current_row, column=ci).border = THIN_BORDER
        current_row += 1

    current_row += 1

    # ---- Section: Top Picks Scorecard ----
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
    cell = ws.cell(row=current_row, column=1, value="TOP PICKS ACCURACY")
    cell.font = SECTION_FONT
    cell.fill = SECTION_FILL
    cell.alignment = Alignment(horizontal="center")
    for ci in range(1, 5):
        ws.cell(row=current_row, column=ci).border = THIN_BORDER
    current_row += 1

    bull_hr = top_picks["bullish"]["hit_rate"]
    bear_hr = top_picks["bearish"]["hit_rate"]

    ws.cell(row=current_row, column=1, value="Top 15 Bullish").font = METRIC_LABEL_FONT
    rate_cell = ws.cell(row=current_row, column=2,
                        value=f"{bull_hr['hit_rate']:.1f}%  ({bull_hr['correct']}/{bull_hr['total']})")
    rate_cell.font = _rate_font(bull_hr["hit_rate"])
    current_row += 1

    ws.cell(row=current_row, column=1, value="Top 15 Bearish").font = METRIC_LABEL_FONT
    rate_cell = ws.cell(row=current_row, column=2,
                        value=f"{bear_hr['hit_rate']:.1f}%  ({bear_hr['correct']}/{bear_hr['total']})")
    rate_cell.font = _rate_font(bear_hr["hit_rate"])
    current_row += 2

    # ---- Section: Monthly Breakdown ----
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
    cell = ws.cell(row=current_row, column=1, value="MONTHLY BREAKDOWN")
    cell.font = SECTION_FONT
    cell.fill = SECTION_FILL
    cell.alignment = Alignment(horizontal="center")
    for ci in range(1, 5):
        ws.cell(row=current_row, column=ci).border = THIN_BORDER
    current_row += 1

    for ci, h in enumerate(["Month", "Hit Rate", "Correct", "Total"], start=1):
        cell = ws.cell(row=current_row, column=ci, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center")
    current_row += 1

    for month_label, stats in accuracy.get("monthly", {}).items():
        ws.cell(row=current_row, column=1, value=month_label).font = DATA_FONT
        rate_cell = ws.cell(row=current_row, column=2, value=f"{stats['hit_rate']:.1f}%")
        rate_cell.font = _rate_font(stats["hit_rate"])
        ws.cell(row=current_row, column=3, value=stats["correct"]).font = DATA_FONT
        ws.cell(row=current_row, column=4, value=stats["total"]).font = DATA_FONT
        for ci in range(1, 5):
            ws.cell(row=current_row, column=ci).border = THIN_BORDER
        current_row += 1

    current_row += 1

    # ---- Section: Per-Sector Breakdown ----
    if accuracy.get("per_sector"):
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
        cell = ws.cell(row=current_row, column=1, value="PER-SECTOR BREAKDOWN (5+ signals)")
        cell.font = SECTION_FONT
        cell.fill = SECTION_FILL
        cell.alignment = Alignment(horizontal="center")
        for ci in range(1, 5):
            ws.cell(row=current_row, column=ci).border = THIN_BORDER
        current_row += 1

        for ci, h in enumerate(["Sector", "Hit Rate", "Correct", "Total"], start=1):
            cell = ws.cell(row=current_row, column=ci, value=h)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center")
        current_row += 1

        # Sort sectors by hit rate descending
        sorted_sectors = sorted(accuracy["per_sector"].items(),
                                key=lambda x: x[1]["hit_rate"], reverse=True)
        for sector, stats in sorted_sectors:
            ws.cell(row=current_row, column=1, value=sector).font = DATA_FONT
            rate_cell = ws.cell(row=current_row, column=2, value=f"{stats['hit_rate']:.1f}%")
            rate_cell.font = _rate_font(stats["hit_rate"])
            ws.cell(row=current_row, column=3, value=stats["correct"]).font = DATA_FONT
            ws.cell(row=current_row, column=4, value=stats["total"]).font = DATA_FONT
            for ci in range(1, 5):
                ws.cell(row=current_row, column=ci).border = THIN_BORDER
            current_row += 1

    _auto_width(ws)
    ws.freeze_panes = "A2"


def _write_monthly_signals_sheet(ws, scored_df: pd.DataFrame):
    """Write the detailed Monthly Signals sheet with per-row outcome."""
    if scored_df.empty:
        ws.cell(row=1, column=1, value="No scored signals available.").font = DATA_FONT
        return

    headers = [
        "Month", "Symbol", "Sector", "Signal", "High Conviction",
        "Spot (at signal)", "Spot (next month)", "Actual Change %", "Outcome"
    ]

    # Header row
    for ci, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center")

    # Data rows
    for ri, (_, row) in enumerate(scored_df.iterrows(), start=2):
        values = [
            row["Expiry_Month"],
            row["Symbol"],
            row["Sector"],
            row["Signal"],
            "Yes" if row["High Conviction"] else "No",
            round(row["Spot_At_Signal"], 2),
            round(row["Spot_Next_Month"], 2),
            f"{row['Actual_Change_Pct']:+.2f}%",
            "\u2713" if row["Correct"] else "\u2717",
        ]
        for ci, val in enumerate(values, start=1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = DATA_FONT
            cell.border = THIN_BORDER

            # Color the outcome column
            if ci == len(headers):  # Outcome column
                cell.fill = CORRECT_FILL if row["Correct"] else WRONG_FILL
                cell.alignment = Alignment(horizontal="center")
            elif ci == 8:  # Actual Change % column
                cell.alignment = Alignment(horizontal="right")

    _auto_width(ws)
    ws.freeze_panes = "A2"


def _write_top_picks_scorecard_sheet(ws, top_picks: Dict):
    """Write the Top Picks Scorecard sheet."""
    current_row = 1

    for label, key, is_bullish in [
        ("TOP BULLISH PICKS SCORECARD", "bullish", True),
        ("TOP BEARISH PICKS SCORECARD", "bearish", False),
    ]:
        picks = top_picks[key]
        df = picks["df"]
        hr = picks["hit_rate"]

        fill = PatternFill(
            start_color="006100" if is_bullish else "9C0006",
            end_color="006100" if is_bullish else "9C0006",
            fill_type="solid"
        )

        headers = [
            "Month", "Symbol", "Sector", "MoM % (at signal)",
            "Rollover %", "Spot (signal)", "Spot (next)", "Actual Change %", "Outcome"
        ]

        # Section title
        ws.merge_cells(start_row=current_row, start_column=1,
                       end_row=current_row, end_column=len(headers))
        title_text = f"{label}  —  Hit Rate: {hr['hit_rate']:.1f}% ({hr['correct']}/{hr['total']})"
        cell = ws.cell(row=current_row, column=1, value=title_text)
        cell.font = SECTION_FONT
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
        for ci in range(1, len(headers) + 1):
            ws.cell(row=current_row, column=ci).border = THIN_BORDER
        current_row += 1

        # Column headers
        for ci, h in enumerate(headers, start=1):
            cell = ws.cell(row=current_row, column=ci, value=h)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center")
        current_row += 1

        if df.empty:
            ws.cell(row=current_row, column=1, value="No picks to score.").font = DATA_FONT
            current_row += 2
            continue

        for _, row in df.iterrows():
            values = [
                row["Expiry_Month"],
                row["Symbol"],
                row["Sector"],
                f"{row['MoM_At_Signal']:+.2f}%",
                f"{row['Rollover_Pct']:.2f}%",
                round(row["Spot_At_Signal"], 2),
                round(row["Spot_Next_Month"], 2),
                f"{row['Actual_Change_Pct']:+.2f}%",
                "\u2713" if row["Correct"] else "\u2717",
            ]
            for ci, val in enumerate(values, start=1):
                cell = ws.cell(row=current_row, column=ci, value=val)
                cell.font = DATA_FONT
                cell.border = THIN_BORDER
                if ci == len(headers):
                    cell.fill = CORRECT_FILL if row["Correct"] else WRONG_FILL
                    cell.alignment = Alignment(horizontal="center")
            current_row += 1

        current_row += 2  # Spacer between bullish/bearish

    _auto_width(ws)
    ws.freeze_panes = "A2"


def export_backtest_report(
    accuracy: Dict,
    top_picks: Dict,
    num_months: int,
    output_dir: Path = OUTPUT_DIR,
) -> Path:
    """
    Export the full backtest report as a multi-sheet Excel workbook.
    Returns the path to the generated file.
    """
    date_str = datetime.now().strftime("%Y-%m-%d")
    xlsx_path = output_dir / f"backtest_report_{num_months}m_{date_str}.xlsx"

    wb = openpyxl.Workbook()

    # Sheet 1: Accuracy Summary
    ws_summary = wb.active
    ws_summary.title = "Accuracy Summary"
    _write_accuracy_summary_sheet(ws_summary, accuracy, top_picks)

    # Sheet 2: Monthly Signals (detailed)
    ws_signals = wb.create_sheet("Monthly Signals")
    _write_monthly_signals_sheet(ws_signals, accuracy.get("scored_df", pd.DataFrame()))

    # Sheet 3: Top Picks Scorecard
    ws_picks = wb.create_sheet("Top Picks Scorecard")
    _write_top_picks_scorecard_sheet(ws_picks, top_picks)

    wb.save(xlsx_path)
    return xlsx_path


def print_backtest_summary(accuracy: Dict, top_picks: Dict):
    """Print a console summary of backtest results."""
    overall = accuracy["overall"]

    print(f"\n{'=' * 65}")
    print(f"  BACKTEST ACCURACY SUMMARY")
    print(f"{'=' * 65}")

    print(f"\n  Overall Hit Rate:          {overall['hit_rate']:.1f}%  "
          f"({overall['correct']}/{overall['total']} signals)")

    hc = accuracy["high_conviction"]["high_only"]
    print(f"  High Conviction Hit Rate:  {hc['hit_rate']:.1f}%  "
          f"({hc['correct']}/{hc['total']} signals)")

    if accuracy.get("unscored_months"):
        print(f"  Unscored (no future data): {', '.join(accuracy['unscored_months'])}")

    # Per-signal
    print(f"\n  {'Signal':<20s} {'Hit Rate':>10s}  {'Correct':>8s}  {'Total':>6s}")
    print(f"  {'-' * 50}")
    for signal_name, stats in accuracy.get("per_signal", {}).items():
        print(f"  {signal_name:<20s} {stats['hit_rate']:>9.1f}%  "
              f"{stats['correct']:>8d}  {stats['total']:>6d}")

    # Top Picks
    bull_hr = top_picks["bullish"]["hit_rate"]
    bear_hr = top_picks["bearish"]["hit_rate"]
    print(f"\n  Top 15 Bullish Picks:  {bull_hr['hit_rate']:.1f}%  "
          f"({bull_hr['correct']}/{bull_hr['total']})")
    print(f"  Top 15 Bearish Picks:  {bear_hr['hit_rate']:.1f}%  "
          f"({bear_hr['correct']}/{bear_hr['total']})")

    # Monthly
    print(f"\n  {'Month':<12s} {'Hit Rate':>10s}  {'Correct':>8s}  {'Total':>6s}")
    print(f"  {'-' * 42}")
    for month_label, stats in accuracy.get("monthly", {}).items():
        print(f"  {month_label:<12s} {stats['hit_rate']:>9.1f}%  "
              f"{stats['correct']:>8d}  {stats['total']:>6d}")

    # Top sectors
    per_sector = accuracy.get("per_sector", {})
    if per_sector:
        sorted_sectors = sorted(per_sector.items(), key=lambda x: x[1]["hit_rate"], reverse=True)
        top_3 = sorted_sectors[:3]
        bottom_3 = sorted_sectors[-3:]
        best_str = ', '.join(f"{s} ({r['hit_rate']:.0f}%)" for s, r in top_3)
        worst_str = ', '.join(f"{s} ({r['hit_rate']:.0f}%)" for s, r in bottom_3)
        print(f"\n  Best sectors:  {best_str}")
        print(f"  Worst sectors: {worst_str}")

    print(f"\n{'=' * 65}\n")
