from datetime import datetime
from pathlib import Path
from typing import Tuple
import math
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from src.rollover_engine import format_dataframe_for_csv

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Styling helpers
# ---------------------------------------------------------------------------

THIN_BORDER = Border(
    left=Side(style="thin", color="D3D3D3"),
    right=Side(style="thin", color="D3D3D3"),
    top=Side(style="thin", color="D3D3D3"),
    bottom=Side(style="thin", color="D3D3D3"),
)

BULLISH_HEADER_FILL = PatternFill(start_color="006100", end_color="006100", fill_type="solid")
BEARISH_HEADER_FILL = PatternFill(start_color="9C0006", end_color="9C0006", fill_type="solid")
BULLISH_ROW_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
BEARISH_ROW_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
SECTION_FONT = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
THEME_FONT = Font(name="Calibri", size=11, bold=True, italic=True, color="4472C4")
HEADER_FONT_WHITE = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
DATA_FONT = Font(name="Calibri", size=11)
MAIN_HEADER_FILL = PatternFill(start_color="006400", end_color="006400", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
RED_FONT = Font(name="Calibri", size=11, color="FF0000")


def _style_main_sheet(ws, headers, rollover_col_name):
    """Style the main Rollover Analysis sheet with green headers and yellow sector highlighting."""
    pct_cols = {"M-o-M % Change", rollover_col_name, "6 mth avg", "Cost", "6 mth Cost"}
    price_cols = {"Spot", "Future", "Basis"}

    # Style header row — dark green with white text
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = MAIN_HEADER_FILL
        cell.font = HEADER_FONT_WHITE
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    # Determine sector groups for yellow highlighting
    sector_col_idx = headers.index("Sector") + 1 if "Sector" in headers else None
    rollover_col_idx = headers.index(rollover_col_name) + 1 if rollover_col_name in headers else None
    avg_col_idx = headers.index("6 mth avg") + 1 if "6 mth avg" in headers else None

    # Build sector order and assign alternating yellow fill
    sector_groups = {}
    if sector_col_idx:
        for row_idx in range(2, ws.max_row + 1):
            sector = ws.cell(row=row_idx, column=sector_col_idx).value
            if sector and sector not in sector_groups:
                sector_groups[sector] = len(sector_groups)

    for row_idx in range(2, ws.max_row + 1):
        # Determine if this row's sector should be yellow-highlighted
        apply_yellow = False
        if sector_col_idx:
            sector = ws.cell(row=row_idx, column=sector_col_idx).value
            if sector in sector_groups:
                apply_yellow = (sector_groups[sector] % 2 == 0)

        # Check if rollover is significantly below 6-month average (red text)
        apply_red = False
        if rollover_col_idx and avg_col_idx:
            roll_val = ws.cell(row=row_idx, column=rollover_col_idx).value
            avg_val = ws.cell(row=row_idx, column=avg_col_idx).value
            if isinstance(roll_val, (int, float)) and isinstance(avg_val, (int, float)):
                # Red if rollover is more than 5 percentage points below average
                if (avg_val - roll_val) > 0.05:
                    apply_red = True

        for col_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = THIN_BORDER

            # Apply yellow fill for alternating sector groups
            if apply_yellow:
                cell.fill = YELLOW_FILL

            # Apply red font for stocks with low rollover vs average
            if apply_red:
                cell.font = RED_FONT
            else:
                cell.font = DATA_FONT

            if col_name in pct_cols:
                cell.number_format = "0.00%"
                cell.alignment = Alignment(horizontal="right")
            elif col_name in price_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if cell.number_format == "0.00%" and isinstance(cell.value, (int, float)):
                val_str = f"{cell.value * 100:.2f}%"
            elif cell.number_format == "#,##0.00" and isinstance(cell.value, (int, float)):
                val_str = f"{cell.value:,.2f}"
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    ws.freeze_panes = "A2"


def _write_top_picks_sheet(ws, df_raw, rollover_col_name):
    """
    Write the Top Picks sheet with ONLY:
    - Top 15 Bullish (Long Buildup + High Conviction), sorted by M-o-M % desc
    - Top 15 Bearish (Short Buildup + High Conviction), sorted by M-o-M % asc
    Each row shows: Symbol | Sector | M-o-M % Change | Current Roll Over %
    Sector themes (3+ appearances) are called out below each list.
    """
    pick_headers = ["Symbol", "Sector", "M-o-M % Change", rollover_col_name]

    # --- Filter bullish and bearish candidates ---
    bullish = df_raw[
        (df_raw["Signal"] == "Long Buildup") & (df_raw["High Conviction"] == True)
    ].sort_values("M-o-M % Change", ascending=False).head(15)

    bearish = df_raw[
        (df_raw["Signal"] == "Short Buildup") & (df_raw["High Conviction"] == True)
    ].sort_values("M-o-M % Change", ascending=True).head(15)

    # --- Detect sector themes (3+ appearances in either list) ---
    def _sector_themes(df_subset):
        counts = df_subset["Sector"].value_counts()
        return counts[counts >= 3].to_dict()

    bullish_themes = _sector_themes(bullish)
    bearish_themes = _sector_themes(bearish)

    current_row = 1

    # ========================= BULLISH SECTION =========================
    # Section title
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=len(pick_headers))
    title_cell = ws.cell(row=current_row, column=1,
                         value=f"TOP BULLISH — Long Buildup + High Conviction ({len(bullish)} stocks)")
    title_cell.font = SECTION_FONT
    title_cell.fill = BULLISH_HEADER_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    for ci in range(1, len(pick_headers) + 1):
        ws.cell(row=current_row, column=ci).border = THIN_BORDER
    current_row += 1

    # Column headers
    for ci, h in enumerate(pick_headers, start=1):
        cell = ws.cell(row=current_row, column=ci, value=h)
        cell.font = Font(name="Calibri", size=11, bold=True, color="006100")
        cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER
    current_row += 1

    # Data rows
    for _, row in bullish.iterrows():
        for ci, col in enumerate(pick_headers, start=1):
            cell = ws.cell(row=current_row, column=ci)
            val = row[col]
            if col in {"M-o-M % Change", rollover_col_name}:
                cell.value = val / 100.0
                cell.number_format = "0.00%"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.value = val
                cell.alignment = Alignment(horizontal="left")
            cell.fill = BULLISH_ROW_FILL
            cell.font = DATA_FONT
            cell.border = THIN_BORDER
        current_row += 1

    # Sector themes
    if bullish_themes:
        current_row += 1
        for ci in range(1, len(pick_headers) + 1):
            ws.cell(row=current_row, column=ci).border = THIN_BORDER
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=len(pick_headers))
        theme_parts = [f"{sector} ({count}x)" for sector, count in bullish_themes.items()]
        theme_cell = ws.cell(row=current_row, column=1,
                             value="Sector themes: " + ", ".join(theme_parts))
        theme_cell.font = THEME_FONT
        theme_cell.alignment = Alignment(horizontal="left")
        current_row += 1

    # Spacer
    current_row += 2

    # ========================= BEARISH SECTION =========================
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=len(pick_headers))
    title_cell = ws.cell(row=current_row, column=1,
                         value=f"TOP BEARISH — Short Buildup + High Conviction ({len(bearish)} stocks)")
    title_cell.font = SECTION_FONT
    title_cell.fill = BEARISH_HEADER_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    for ci in range(1, len(pick_headers) + 1):
        ws.cell(row=current_row, column=ci).border = THIN_BORDER
    current_row += 1

    # Column headers
    for ci, h in enumerate(pick_headers, start=1):
        cell = ws.cell(row=current_row, column=ci, value=h)
        cell.font = Font(name="Calibri", size=11, bold=True, color="9C0006")
        cell.fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER
    current_row += 1

    # Data rows
    for _, row in bearish.iterrows():
        for ci, col in enumerate(pick_headers, start=1):
            cell = ws.cell(row=current_row, column=ci)
            val = row[col]
            if col in {"M-o-M % Change", rollover_col_name}:
                cell.value = val / 100.0
                cell.number_format = "0.00%"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.value = val
                cell.alignment = Alignment(horizontal="left")
            cell.fill = BEARISH_ROW_FILL
            cell.font = DATA_FONT
            cell.border = THIN_BORDER
        current_row += 1

    # Sector themes
    if bearish_themes:
        current_row += 1
        for ci in range(1, len(pick_headers) + 1):
            ws.cell(row=current_row, column=ci).border = THIN_BORDER
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=len(pick_headers))
        theme_parts = [f"{sector} ({count}x)" for sector, count in bearish_themes.items()]
        theme_cell = ws.cell(row=current_row, column=1,
                             value="Sector themes: " + ", ".join(theme_parts))
        theme_cell.font = THEME_FONT
        theme_cell.alignment = Alignment(horizontal="left")

    # Auto-adjust column widths
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if cell.number_format == "0.00%" and isinstance(cell.value, (int, float)):
                val_str = f"{cell.value * 100:.2f}%"
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    return bullish, bearish, bullish_themes, bearish_themes


def export_reports(
    df_raw: pd.DataFrame,
    rollover_col_name: str,
    target_date: datetime,
    output_dir: Path = OUTPUT_DIR
) -> Tuple[Path, Path]:
    """
    Exports both CSV and formatted Excel (.xlsx) reports for target_date.
    The Excel file contains:
      - 'Rollover Analysis' sheet: all stocks, clean base data (no signal columns)
      - 'Top Picks' sheet: ONLY top bullish + top bearish ranked lists
    Returns tuple of (csv_filepath, xlsx_filepath).
    """
    date_str = target_date.strftime("%Y-%m-%d")
    csv_path = output_dir / f"rollover_report_{date_str}.csv"
    xlsx_path = output_dir / f"rollover_report_{date_str}.xlsx"

    # Columns for the main sheet (exclude internal helper columns)
    base_cols = [c for c in df_raw.columns if c not in ("Signal", "High Conviction")]

    # 1. Export CSV (base data only, no signal columns)
    df_csv = format_dataframe_for_csv(df_raw[base_cols], rollover_col_name)
    df_csv.to_csv(csv_path, index=False, encoding="utf-8")

    # 2. Export Excel
    wb = openpyxl.Workbook()
    pct_cols = {"M-o-M % Change", rollover_col_name, "6 mth avg", "Cost", "6 mth Cost"}

    # --- Sheet 1: Rollover Analysis (clean base data) ---
    ws_main = wb.active
    ws_main.title = "Rollover Analysis"
    ws_main.append(base_cols)
    for _, row in df_raw.iterrows():
        row_vals = []
        for col in base_cols:
            val = row[col]
            if col in pct_cols:
                if isinstance(val, float) and math.isnan(val):
                    row_vals.append(None)
                else:
                    row_vals.append(val / 100.0)
            else:
                if isinstance(val, float) and math.isnan(val):
                    row_vals.append(None)
                else:
                    row_vals.append(val)
        ws_main.append(row_vals)
    _style_main_sheet(ws_main, base_cols, rollover_col_name)

    # --- Sheet 2: Top Picks (only bullish + bearish ranked lists) ---
    ws_top = wb.create_sheet("Top Picks")
    bullish, bearish, b_themes, s_themes = _write_top_picks_sheet(
        ws_top, df_raw, rollover_col_name
    )

    wb.save(xlsx_path)

    # Print summary to console
    print(f"\n{'='*60}")
    print(f"  TOP BULLISH — Long Buildup + High Conviction ({len(bullish)})")
    print(f"{'='*60}")
    for _, r in bullish.iterrows():
        print(f"  {r['Symbol']:<14s} {r['Sector']:<28s} MoM: {r['M-o-M % Change']:+.2f}%   Rollover: {r[rollover_col_name]:.2f}%")
    if b_themes:
        print(f"\n  Sector themes: {', '.join(f'{s} ({c}x)' for s, c in b_themes.items())}")

    print(f"\n{'='*60}")
    print(f"  TOP BEARISH — Short Buildup + High Conviction ({len(bearish)})")
    print(f"{'='*60}")
    for _, r in bearish.iterrows():
        print(f"  {r['Symbol']:<14s} {r['Sector']:<28s} MoM: {r['M-o-M % Change']:+.2f}%   Rollover: {r[rollover_col_name]:.2f}%")
    if s_themes:
        print(f"\n  Sector themes: {', '.join(f'{s} ({c}x)' for s, c in s_themes.items())}")
    print()

    return csv_path, xlsx_path
