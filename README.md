# NSE F&O Rollover Analysis Automation

An automated Python pipeline that generates NSE F&O rollover reports in CSV and formatted Excel formats using official NSE Bhavcopy archives.

## Requirements

- Windows
- Python 3.10 or newer
- Internet access for downloading NSE Bhavcopy data
- Required Python packages:
  - `pandas`
  - `openpyxl`
  - `nse`
  - `requests`

Python package versions are listed in [`requirements.txt`](requirements.txt).

## Setup

From a command prompt in the project directory:

```bat
python -m venv rollover_env
rollover_env\Scripts\activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Alternatively, use the bundled Windows runner:

```bat
run_report.bat
```

The runner creates `rollover_env`, activates it, installs requirements, updates the repository with `git pull`, and generates the latest report.

## Features

- **Official NSE data source**: Downloads NSE F&O UDIFF Bhavcopy reports and caches them in `data/archives/`.
- **Spot**: Underlying stock price (`UndrlygPric`) from the near-expiry row.
- **M-o-M % Change**: Spot percentage change from the previous monthly expiry.
- **Future**: Next-expiry contract closing price.
- **Basis**: `Future - Spot`.
- **Rollover %**: `(OI_Next + OI_Far) / (OI_Near + OI_Next + OI_Far) * 100`.
- **6 mth avg**: Average rollover percentage over up to six preceding monthly expiries.
- **Cost**: `(Next-expiry Close - Near-expiry Close) / Near-expiry Close * 100`.
- **6 mth Cost**: Average cost percentage over up to six preceding monthly expiries.
- **Signal**: Long Buildup, Short Buildup, Short Covering, or Long Unwinding, based on month-over-month spot direction and cost trend.
- **High Conviction**: True when current rollover is above that symbol's historical average.
- **Sector grouping**: Uses [`config/sectors.json`](config/sectors.json) to map F&O symbols to sectors.
- **CSV and Excel exports**:
  - CSV: `output/rollover_report_<DATE>.csv`
  - Excel: `output/rollover_report_<DATE>.xlsx`
- **Excel views**:
  - `Rollover Analysis`: formatted base data with frozen headers and sector highlighting.
  - `Top Picks`: ranked high-conviction bullish and bearish symbols.
- **Backtesting**: Scores signals against the following month's spot-price direction.

## Usage

Activate `rollover_env`, then run any of these commands:

### Latest monthly expiry

```bat
python generate_report.py
```

### Specific expiry date

```bat
python generate_report.py --date 2026-07-28
```

### Backtest the latest N expiries

```bat
python generate_report.py --backtest 6
```

This creates `output/backtest_report_<N>m_<DATE>.xlsx`. By default, it also exports each month's individual CSV and XLSX reports.

To produce only the backtest workbook:

```bat
python generate_report.py --backtest 6 --no-individual
```

## Output Files

All reports are written to [`output/`](output/). Downloaded Bhavcopy archives are cached in [`data/archives/`](data/archives/), so existing files are reused.

Example files:

- [`output/rollover_report_2026-07-28.csv`](output/rollover_report_2026-07-28.csv)
- [`output/rollover_report_2026-07-28.xlsx`](output/rollover_report_2026-07-28.xlsx)

## Troubleshooting

- **`No module named nse`**: Activate the environment and run `python -m pip install -r requirements.txt`.
- **NSE download fails**: Check internet access, then retry. Holidays and weekends are handled by trying the target date and up to two preceding days.
- **Bhavcopy unavailable**: Confirm that the requested date has an NSE F&O archive and that the exchange has published it.
- **No report produced**: The cached archive may be incomplete or stale. Move or delete only the specific dated file from `data/archives/`, then rerun the command.

## Disclaimer

This tool is for analysis and educational purposes only. Rollover signals are not financial advice, and backtest results do not guarantee future performance.
