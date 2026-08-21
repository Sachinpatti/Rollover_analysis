# NSE F&O Rollover Analysis Automation

An automated Python pipeline to generate comprehensive **F&O Rollover Analysis Reports** (both CSV and formatted Excel `.xlsx` spreadsheets) using official **NSE India Bhavcopy archives** and your local `rollover-env` Conda environment.

---

## Features

- **Official NSE Data Source**: Automatically downloads and caches official NSE F&O UDIFF Bhavcopy reports (`BhavCopy_NSE_FO_0_0_0_{YYYYMMDD}_F_0000.csv.zip`).
- **Exact Formula Implementation**:
  - **Spot**: Underlying stock closing price (`UndrlygPric`).
  - **M-o-M % Change**: Month-over-Month percentage change in Spot price compared to the previous month's expiry.
  - **Future**: Next month contract closing price (the contract being rolled into).
  - **Basis**: `Future - Spot`.
  - **Rollover %**: `(OI_Next + OI_Far) / (OI_Near + OI_Next + OI_Far) * 100`.
  - **6 mth avg**: 6-month historical rolling average of Rollover % across the preceding 6 completed months.
  - **Cost (%)**: Rollover cost of carry: `Basis / Spot * 100` (`(Future - Spot) / Spot * 100`).
  - **6 mth Cost**: 6-month historical rolling average of Rollover Cost % across the preceding 6 completed months.
- **Sector Grouping**: Comes with `config/sectors.json` mapping 210+ NSE F&O stocks to standard sectors (`AUTOMOBILE`, `BANKING`, `IT`, `PHARMA`, `METALS`, etc.).
- **Dual Export**:
  - **CSV Report**: Perfectly formatted percentage and price strings (`rollover_report_<DATE>.csv`).
  - **Excel Report**: Professionally styled `.xlsx` spreadsheet with true numeric percentage formatting, yellow headers, and auto-adjusted column widths (`rollover_report_<DATE>.xlsx`).

---

## Usage

Run the report generator using your `rollover-env` conda environment:

### Generate Report for the Latest Monthly Expiry
```bash
conda run -n rollover-env python generate_report.py
```

### Generate Report for a Specific Expiry Date
```bash
conda run -n rollover-env python generate_report.py --date 2026-07-28
```

---

## Output Files
All generated reports are saved in the `output/` directory:
- `output/rollover_report_2026-07-28.csv`
- `output/rollover_report_2026-07-28.xlsx`

Downloaded Bhavcopy archives are cached locally in `data/archives/` so that historical data is never downloaded twice.
