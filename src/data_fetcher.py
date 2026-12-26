import os
import calendar
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Optional
import pandas as pd
from nse import NSE

PROJECT_ROOT = Path(__file__).resolve().parent.parent
ARCHIVE_DIR = PROJECT_ROOT / "data" / "archives"
ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

def get_last_tuesday(year: int, month: int) -> datetime:
    """
    Calculate the last Tuesday of a given month (NSE monthly F&O expiry day in 2026).
    """
    cal = calendar.monthcalendar(year, month)
    # Tuesday is index 1 in monthcalendar (0=Monday, 1=Tuesday, ...)
    last_week = cal[-1]
    if last_week[1] != 0:
        day = last_week[1]
    else:
        day = cal[-2][1]
    return datetime(year, month, day)

def get_fno_bhavcopy_path(date: datetime, archive_dir: Path = ARCHIVE_DIR) -> Optional[Path]:
    """
    Retrieve the F&O Bhavcopy path for a given date.
    Checks local archive cache first before downloading via `nse.NSE`.
    If the date is a holiday and fails, checks/tries the previous trading day.
    """
    dt_str = date.strftime("%Y%m%d")
    # New UDIFF format filename
    expected_filename = f"BhavCopy_NSE_FO_0_0_0_{dt_str}_F_0000.csv"
    local_path = archive_dir / expected_filename
    
    if local_path.is_file():
        return local_path

    # Try downloading using nse library
    nse = NSE(download_folder=str(archive_dir))
    fno_bhavcopy = getattr(nse, "fno_bhavcopy", None)
    if fno_bhavcopy is None:
        fno_bhavcopy = getattr(nse, "fnoBhavcopy", None)
    
    # Try the target date and up to 2 preceding days in case of holiday
    for offset in range(3):
        try_date = date - timedelta(days=offset)
        try_str = try_date.strftime("%Y%m%d")
        try_filename = f"BhavCopy_NSE_FO_0_0_0_{try_str}_F_0000.csv"
        try_path = archive_dir / try_filename
        
        if try_path.is_file():
            return try_path
            
        try:
            print(f"[Fetcher] Downloading NSE F&O Bhavcopy for {try_date.strftime('%Y-%m-%d')}...")
            if fno_bhavcopy is None:
                raise AttributeError("The installed nse package does not provide an F&O Bhavcopy downloader.")
            downloaded_path = fno_bhavcopy(try_date, folder=archive_dir)
            if downloaded_path and Path(downloaded_path).is_file():
                return Path(downloaded_path)
        except Exception as e:
            # Could be a weekend or holiday
            continue

    print(f"[Warning] Could not fetch Bhavcopy for {date.strftime('%Y-%m-%d')} or preceding trading days.")
    return None

def get_recent_expiry_dates(reference_date: datetime, count: int = 7) -> List[datetime]:
    """
    Get a list of recent monthly expiry dates ending at or before reference_date.
    Returns `count` expiry dates sorted in chronological order.
    """
    expiry_dates = []
    year = reference_date.year
    month = reference_date.month
    
    while len(expiry_dates) < count:
        expiry = get_last_tuesday(year, month)
        if expiry <= reference_date:
            expiry_dates.append(expiry)
        
        # Move to previous month
        month -= 1
        if month == 0:
            month = 12
            year -= 1
            
    expiry_dates.sort()
    return expiry_dates
