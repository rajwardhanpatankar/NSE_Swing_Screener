"""
NSE Nifty 200 - 20 Day Delivery & Volume Screener

What it does:
1. Reads the target-day NSE Full Bhavcopy + Security Deliverable CSV.
2. Downloads the previous 20 valid NSE daily bhavcopy reports.
3. Requires 20 valid historical observations per stock (no missing-as-zero).
4. Restricts the analysis to the Nifty 200 constituent list.
5. Calculates 20-day average delivery quantity and traded quantity.
6. Calculates delivery and volume expansion ratios.
7. Exports a multi-sheet Excel workbook.

Important:
- Nifty 200 membership is downloaded as the current constituent list.
  It is not a point-in-time historical constituent list for the target date.
- NSE archive access can occasionally block automated requests. If it does,
  the script reports which dates could not be downloaded.
"""

import re
import sys
import time
from datetime import datetime, timedelta
from io import BytesIO
from pathlib import Path

import pandas as pd
import requests


# ============================================================
# 1. USER SETTINGS
# ============================================================

FOLDER = Path(r"C:\NSE_Swing_Screener")

# Your existing NSE CSV file
TARGET_FILE = FOLDER / "sec_bhavdata_full_04122026.csv"

# Target report date (DD-MM-YYYY)
TARGET_DATE = datetime.strptime("04-12-2026", "%d-%m-%Y")

# Number of previous valid trading-session reports to collect
PREVIOUS_SESSIONS = 20

# Initial screening thresholds
MIN_DELIVERY_PERCENT = 50.0
MIN_VALUE_CRORE = 10.0
MIN_DELIVERY_RATIO = 1.5
MIN_VOLUME_RATIO = 1.5

# Nifty 200 constituents CSV
NIFTY200_URL = (
    "https://www.niftyindices.com/IndexConstituent/ind_nifty200list.csv"
)
NIFTY200_LOCAL_FILE = FOLDER / "nifty200_symbols.csv"

# Output workbook
OUTPUT_FILE = FOLDER / "NSE_Nifty200_20D_Delivery_Volume_Analysis.xlsx"

# NSE daily archive URL pattern
NSE_BHAVCOPY_URL = (
    "https://nsearchives.nseindia.com/products/content/"
    "sec_bhavdata_full_{}.csv"
)

FOLDER.mkdir(parents=True, exist_ok=True)


# ============================================================
# 2. HTTP SESSION
# ============================================================

session = requests.Session()
session.headers.update({
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/csv,application/octet-stream,*/*",
    "Referer": "https://www.nseindia.com/",
    "Origin": "https://www.nseindia.com",
})


# ============================================================
# 3. HELPER FUNCTIONS
# ============================================================

REQUIRED_BHAVCOPY_COLUMNS = {
    "SYMBOL",
    "SERIES",
    "DELIV_QTY",
    "DELIV_PER",
    "TTL_TRD_QNTY",
    "TURNOVER_LACS",
}


def normalize_columns(df):
    """Trim column names and remove accidental surrounding spaces."""
    df.columns = [str(col).strip().upper() for col in df.columns]
    return df


def read_csv_bytes(content):
    """Read a CSV response and reject HTML/error pages."""
    if not content:
        raise ValueError("Empty response")

    preview = content[:500].lower()
    if b"<html" in preview or b"<!doctype html" in preview:
        raise ValueError("Received an HTML page instead of a CSV report")

    df = pd.read_csv(BytesIO(content))
    df = normalize_columns(df)

    missing = REQUIRED_BHAVCOPY_COLUMNS - set(df.columns)
    if missing:
        raise ValueError(
            "CSV is missing required columns: " + ", ".join(sorted(missing))
        )

    return df


def clean_bhavcopy(df, report_date):
    """Normalize the fields used in the analysis."""
    df = df.copy()
    df = normalize_columns(df)

    df["SYMBOL"] = df["SYMBOL"].astype(str).str.strip().str.upper()
    df["SERIES"] = df["SERIES"].astype(str).str.strip().str.upper()

    numeric_columns = [
        "DELIV_QTY",
        "DELIV_PER",
        "TTL_TRD_QNTY",
        "TURNOVER_LACS",
    ]

    for col in numeric_columns:
        df[col] = pd.to_numeric(
            df[col].astype(str).str.replace(",", "", regex=False).str.strip(),
            errors="coerce",
        )

    df["REPORT_DATE"] = pd.Timestamp(report_date).normalize()

    # Only EQ series are included in this screener.
    df = df[df["SERIES"] == "EQ"].copy()

    # Exclude rows without a usable symbol.
    df = df[df["SYMBOL"].notna() & (df["SYMBOL"] != "")]

    return df


def load_nifty200_symbols():
    """
    Download the Nifty 200 constituents CSV.
    If download fails, use a local file named nifty200_symbols.csv.

    The CSV is expected to contain a column named 'Symbol' or 'SYMBOL'.
    """
    print("\nLoading Nifty 200 constituent list...")

    try:
        response = session.get(NIFTY200_URL, timeout=30)
        response.raise_for_status()

        content = response.content
        if b"<html" in content[:500].lower():
            raise ValueError("Nifty Indices returned an HTML page")

        constituents = pd.read_csv(BytesIO(content))
        constituents = normalize_columns(constituents)

        symbol_column = None
        for candidate in ["SYMBOL", "SYMBOLS"]:
            if candidate in constituents.columns:
                symbol_column = candidate
                break

        if symbol_column is None:
            raise ValueError(
                "Could not find a SYMBOL column in the Nifty 200 CSV"
            )

        symbols = set(
            constituents[symbol_column]
            .dropna()
            .astype(str)
            .str.strip()
            .str.upper()
        )

        if len(symbols) < 150:
            raise ValueError(
                f"Constituent file returned only {len(symbols)} symbols"
            )

        print(f"Nifty 200 constituents loaded: {len(symbols)}")
        return symbols

    except Exception as download_error:
        print("Online Nifty 200 list download failed:", download_error)

        if not NIFTY200_LOCAL_FILE.exists():
            raise RuntimeError(
                "\nUnable to download the Nifty 200 list.\n"
                "Please download the Nifty 200 constituent CSV from "
                "Nifty Indices and save it as:\n"
                f"{NIFTY200_LOCAL_FILE}\n"
                "Then run this script again."
            )

        constituents = pd.read_csv(NIFTY200_LOCAL_FILE)
        constituents = normalize_columns(constituents)

        if "SYMBOL" not in constituents.columns:
            raise ValueError(
                "Local nifty200_symbols.csv must contain a SYMBOL column"
            )

        symbols = set(
            constituents["SYMBOL"]
            .dropna()
            .astype(str)
            .str.strip()
            .str.upper()
        )

        if len(symbols) < 150:
            raise ValueError(
                f"Local Nifty 200 file returned only {len(symbols)} symbols"
            )

        print(f"Local Nifty 200 constituents loaded: {len(symbols)}")
        return symbols


def download_historical_reports():
    """Download the previous 20 valid daily bhavcopy reports."""
    historical_frames = []
    downloaded_dates = []
    failed_dates = []

    check_date = TARGET_DATE - timedelta(days=1)

    print("\nDownloading previous NSE trading-session reports...")

    # Search back up to 90 calendar days to allow for weekends/holidays.
    while (
        len(downloaded_dates) < PREVIOUS_SESSIONS
        and (TARGET_DATE - check_date).days <= 90
    ):
        # Skip Saturday and Sunday.
        if check_date.weekday() < 5:
            date_string = check_date.strftime("%d%m%Y")
            url = NSE_BHAVCOPY_URL.format(date_string)

            try:
                response = session.get(url, timeout=30)

                if response.status_code == 200:
                    df = read_csv_bytes(response.content)
                    df = clean_bhavcopy(df, check_date)

                    if df.empty:
                        raise ValueError("Report contained no EQ rows")

                    historical_frames.append(df)
                    downloaded_dates.append(pd.Timestamp(check_date).normalize())

                    print(
                        f"Downloaded: {check_date.strftime('%d-%b-%Y')} "
                        f"({len(df)} EQ rows)"
                    )
                else:
                    failed_dates.append(
                        (check_date.strftime("%d-%b-%Y"),
                         f"HTTP {response.status_code}")
                    )
                    print(
                        f"Unavailable: {check_date.strftime('%d-%b-%Y')} "
                        f"(HTTP {response.status_code})"
                    )

            except Exception as error:
                failed_dates.append(
                    (check_date.strftime("%d-%b-%Y"), str(error))
                )
                print(
                    f"Skipped: {check_date.strftime('%d-%b-%Y')} "
                    f"({error})"
                )

            # Small pause between archive requests.
            time.sleep(0.4)

        check_date -= timedelta(days=1)

    if len(downloaded_dates) != PREVIOUS_SESSIONS:
        details = "\n".join(
            f"{date}: {reason}" for date, reason in failed_dates[-15:]
        )
        raise RuntimeError(
            f"\nOnly {len(downloaded_dates)} of "
            f"{PREVIOUS_SESSIONS} historical reports were downloaded.\n"
            "No analysis workbook was generated because the history is "
            "incomplete.\n\nRecent unavailable dates:\n" + details
        )

    # Sort dates oldest to newest for a consistent workbook.
    order = sorted(range(len(downloaded_dates)),
                   key=lambda i: downloaded_dates[i])

    historical_frames = [historical_frames[i] for i in order]
    downloaded_dates = sorted(downloaded_dates)

    return historical_frames, downloaded_dates, failed_dates


# ============================================================
# 4. LOAD TARGET-DAY REPORT
# ============================================================

print("NSE Nifty 200 Delivery & Volume Screener")
print("----------------------------------------")

if not TARGET_FILE.exists():
    raise FileNotFoundError(
        f"Target NSE CSV not found:\n{TARGET_FILE}"
    )

target_raw = pd.read_csv(TARGET_FILE)
target_raw = normalize_columns(target_raw)

missing_target_columns = REQUIRED_BHAVCOPY_COLUMNS - set(target_raw.columns)
if missing_target_columns:
    raise ValueError(
        "Target CSV is missing columns: "
        + ", ".join(sorted(missing_target_columns))
    )

target = clean_bhavcopy(target_raw, TARGET_DATE)

if target.empty:
    raise RuntimeError("Target report contains no EQ-series rows.")

# Avoid duplicate target symbol rows.
target = target.drop_duplicates(subset=["SYMBOL"], keep="last")

print(f"\nTarget report loaded: {len(target)} EQ stocks")
print(f"Target date: {TARGET_DATE.strftime('%d-%b-%Y')}")


# ============================================================
# 5. LOAD NIFTY 200 UNIVERSE
# ============================================================

nifty200_symbols = load_nifty200_symbols()

target_nifty200 = target[
    target["SYMBOL"].isin(nifty200_symbols)
].copy()

print(
    "Target-day stocks matching Nifty 200 list:",
    len(target_nifty200)
)


# ============================================================
# 6. DOWNLOAD PREVIOUS 20 REPORTS
# ============================================================

historical_frames, downloaded_dates, failed_dates = (
    download_historical_reports()
)

history = pd.concat(historical_frames, ignore_index=True)

# Restrict historical records to Nifty 200 constituents.
history = history[
    history["SYMBOL"].isin(nifty200_symbols)
].copy()

# Remove duplicate symbol/date records.
history = history.drop_duplicates(
    subset=["SYMBOL", "REPORT_DATE"],
    keep="last",
)

print("\nHistorical reports collected:", len(downloaded_dates))
print("Historical date range:",
      downloaded_dates[0].strftime("%d-%b-%Y"),
      "to",
      downloaded_dates[-1].strftime("%d-%b-%Y"))


# ============================================================
# 7. BUILD 20-DAY DELIVERY AND VOLUME MATRICES
# ============================================================

# Use pivot tables WITHOUT fill_value=0.
# Missing records remain NaN and will fail the 20-observation test.

delivery_pivot = history.pivot_table(
    index="SYMBOL",
    columns="REPORT_DATE",
    values="DELIV_QTY",
    aggfunc="last",
).reindex(columns=downloaded_dates)

volume_pivot = history.pivot_table(
    index="SYMBOL",
    columns="REPORT_DATE",
    values="TTL_TRD_QNTY",
    aggfunc="last",
).reindex(columns=downloaded_dates)

delivery_count = delivery_pivot.count(axis=1)
volume_count = volume_pivot.count(axis=1)

delivery_average = delivery_pivot.mean(axis=1)
volume_average = volume_pivot.mean(axis=1)

historical_summary = pd.DataFrame({
    "SYMBOL": delivery_pivot.index,
    "AVG_DELIVERY_QTY_20D": delivery_average.values,
    "VALID_DELIVERY_OBS": delivery_count.values,
    "AVG_VOLUME_20D": volume_average.reindex(
        delivery_pivot.index
    ).values,
    "VALID_VOLUME_OBS": volume_count.reindex(
        delivery_pivot.index
    ).values,
})

# Require 20 valid delivery observations AND 20 valid volume observations.
historical_summary["HISTORY_STATUS"] = (
    (historical_summary["VALID_DELIVERY_OBS"] == PREVIOUS_SESSIONS)
    & (historical_summary["VALID_VOLUME_OBS"] == PREVIOUS_SESSIONS)
).map({
    True: "VALID",
    False: "INCOMPLETE",
})


# ============================================================
# 8. CALCULATE DELIVERY AND VOLUME RATIOS
# ============================================================

summary = target_nifty200.merge(
    historical_summary,
    on="SYMBOL",
    how="left",
)

summary["VALUE_CR"] = summary["TURNOVER_LACS"] / 100

summary["DELIVERY_RATIO"] = (
    summary["DELIV_QTY"]
    / summary["AVG_DELIVERY_QTY_20D"].where(
        summary["AVG_DELIVERY_QTY_20D"] > 0
    )
)

summary["VOLUME_RATIO"] = (
    summary["TTL_TRD_QNTY"]
    / summary["AVG_VOLUME_20D"].where(
        summary["AVG_VOLUME_20D"] > 0
    )
)

# Stocks without a complete 20-day history cannot pass.
summary["HISTORY_STATUS"] = (
    summary["HISTORY_STATUS"]
    .fillna("INCOMPLETE")
)

summary["DELIVERY_QTY_STATUS"] = "FAIL"
summary["VOLUME_STATUS"] = "FAIL"

valid_history = summary["HISTORY_STATUS"] == "VALID"

delivery_pass = (
    valid_history
    & summary["DELIVERY_RATIO"].notna()
    & (summary["DELIVERY_RATIO"] > MIN_DELIVERY_RATIO)
)

volume_pass = (
    valid_history
    & summary["VOLUME_RATIO"].notna()
    & (summary["VOLUME_RATIO"] > MIN_VOLUME_RATIO)
)

summary.loc[delivery_pass, "DELIVERY_QTY_STATUS"] = "PASS"
summary.loc[volume_pass, "VOLUME_STATUS"] = "PASS"


# ============================================================
# 9. APPLY INITIAL SCREENING CONDITIONS
# ============================================================

screened = summary[
    (summary["HISTORY_STATUS"] == "VALID")
    & (summary["DELIV_PER"] > MIN_DELIVERY_PERCENT)
    & (summary["VALUE_CR"] >= MIN_VALUE_CRORE)
    & (summary["DELIVERY_QTY_STATUS"] == "PASS")
    & (summary["VOLUME_STATUS"] == "PASS")
].copy()

screened = screened.sort_values(
    ["DELIVERY_RATIO", "VOLUME_RATIO"],
    ascending=[False, False],
)

# Helpful readable columns first.
preferred_columns = [
    "SYMBOL",
    "CLOSE_PRICE",
    "DELIV_PER",
    "DELIV_QTY",
    "AVG_DELIVERY_QTY_20D",
    "DELIVERY_RATIO",
    "DELIVERY_QTY_STATUS",
    "TTL_TRD_QNTY",
    "AVG_VOLUME_20D",
    "VOLUME_RATIO",
    "VOLUME_STATUS",
    "TURNOVER_LACS",
    "VALUE_CR",
    "VALID_DELIVERY_OBS",
    "VALID_VOLUME_OBS",
    "HISTORY_STATUS",
]

preferred_columns = [
    col for col in preferred_columns if col in screened.columns
]
screened = screened[preferred_columns]


# ============================================================
# 10. DATA-QUALITY / INCOMPLETE HISTORY SHEET
# ============================================================

incomplete_history = summary[
    summary["HISTORY_STATUS"] != "VALID"
].copy()

# Add download session information.
downloaded_dates_df = pd.DataFrame({
    "DOWNLOADED_SESSION_DATE": downloaded_dates
})

failed_dates_df = pd.DataFrame(
    failed_dates,
    columns=["DATE", "DOWNLOAD_ISSUE"],
)


# ============================================================
# 11. EXPORT EXCEL WORKBOOK
# ============================================================

daily_columns = [
    "SYMBOL",
    "REPORT_DATE",
    "DELIV_QTY",
    "DELIV_PER",
    "TTL_TRD_QNTY",
    "TURNOVER_LACS",
]

daily_history = pd.concat(
    [history, target_nifty200],
    ignore_index=True,
)

daily_history = daily_history.drop_duplicates(
    subset=["SYMBOL", "REPORT_DATE"],
    keep="last",
)

daily_history = daily_history[
    [col for col in daily_columns if col in daily_history.columns]
].sort_values(["SYMBOL", "REPORT_DATE"])

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    screened.to_excel(
        writer,
        sheet_name="Screened_Stocks",
        index=False,
    )

    summary.to_excel(
        writer,
        sheet_name="All_Nifty200_Stocks",
        index=False,
    )

    daily_history.to_excel(
        writer,
        sheet_name="Daily_History",
        index=False,
    )

    delivery_pivot.to_excel(
        writer,
        sheet_name="Delivery_20D",
    )

    volume_pivot.to_excel(
        writer,
        sheet_name="Volume_20D",
    )

    incomplete_history.to_excel(
        writer,
        sheet_name="Incomplete_History",
        index=False,
    )

    downloaded_dates_df.to_excel(
        writer,
        sheet_name="Downloaded_Dates",
        index=False,
    )

    failed_dates_df.to_excel(
        writer,
        sheet_name="Download_Issues",
        index=False,
    )

    # Improve readability: freeze header row, add filters, set widths.
    for worksheet in writer.book.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter

            for cell in column_cells[:2000]:
                value = cell.value
                if value is not None:
                    max_length = max(max_length, len(str(value)))

            worksheet.column_dimensions[column_letter].width = min(
                max(max_length + 2, 12),
                30,
            )


# ============================================================
# 12. FINAL SUMMARY
# ============================================================

print("\n========================================")
print("NSE SCREENER COMPLETED")
print("========================================")
print("Target date:",
      TARGET_DATE.strftime("%d-%b-%Y"))
print("Historical sessions downloaded:",
      len(downloaded_dates))
print("Nifty 200 target-day stocks:",
      len(target_nifty200))
print("Stocks with complete 20-day history:",
      int((summary["HISTORY_STATUS"] == "VALID").sum()))
print("Stocks with incomplete history:",
      int((summary["HISTORY_STATUS"] == "INCOMPLETE").sum()))
print("Delivery quantity PASS:",
      int((summary["DELIVERY_QTY_STATUS"] == "PASS").sum()))
print("Volume expansion PASS:",
      int((summary["VOLUME_STATUS"] == "PASS").sum()))
print("Final screened stocks:",
      len(screened))
print("\nExcel output:")
print(OUTPUT_FILE)
print("========================================")
