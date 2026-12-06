
import pandas as pd
import requests
from pathlib import Path
from datetime import datetime, timedelta
from io import BytesIO

# --------------------------------
# 1. SETTINGS
# --------------------------------

FOLDER = Path(r"C:\NSE_Swing_Screener")

TARGET_FILE = FOLDER / "sec_bhavdata_full_04122026.csv"

TARGET_DATE = datetime.strptime("04-12-2026", "%d-%m-%Y")

PREVIOUS_SESSIONS = 20

OUTPUT_FILE = FOLDER / "NSE_20_Day_Delivery_Analysis.xlsx"

FOLDER.mkdir(exist_ok=True)

# --------------------------------
# 2. NSE DOWNLOAD SETTINGS
# --------------------------------

BASE_URL = (
    "https://nsearchives.nseindia.com/"
    "products/content/sec_bhavdata_full_{}.csv"
)

session = requests.Session()

session.headers.update({
    "User-Agent": "Mozilla/5.0",
    "Accept": "text/csv,*/*",
    "Referer": "https://www.nseindia.com/"
})

# --------------------------------
# 3. CLEAN DATA
# --------------------------------

def clean_data(df, report_date):

    df.columns = df.columns.str.strip()

    df["SYMBOL"] = df["SYMBOL"].astype(str).str.strip()
    df["SERIES"] = df["SERIES"].astype(str).str.strip()

    numeric_columns = [
        "DELIV_QTY",
        "DELIV_PER",
        "TTL_TRD_QNTY",
        "TURNOVER_LACS"
    ]

    for col in numeric_columns:
        df[col] = pd.to_numeric(
            df[col].astype(str).str.replace(",", ""),
            errors="coerce"
        )

    df["REPORT_DATE"] = report_date

    return df


# --------------------------------
# 4. LOAD TARGET DAY REPORT
# --------------------------------

if not TARGET_FILE.exists():
    raise FileNotFoundError(
        f"Target report not found: {TARGET_FILE}"
    )

target = pd.read_csv(TARGET_FILE)
target = clean_data(target, TARGET_DATE)

target = target[target["SERIES"] == "EQ"].copy()

print("Target report loaded:", len(target), "stocks")


# --------------------------------
# 5. DOWNLOAD PREVIOUS 20 SESSIONS
# --------------------------------

historical_data = []

current_date = TARGET_DATE - timedelta(days=1)

downloaded_dates = []

while len(downloaded_dates) < PREVIOUS_SESSIONS:

    # Skip Saturday and Sunday
    if current_date.weekday() < 5:

        date_string = current_date.strftime("%d%m%Y")

        url = BASE_URL.format(date_string)

        try:
            response = session.get(url, timeout=20)

            if response.status_code == 200:

                df = pd.read_csv(BytesIO(response.content))

                df.columns = df.columns.str.strip()

                required_columns = {
                    "SYMBOL", "SERIES", "DELIV_QTY"
                }

                if required_columns.issubset(df.columns):

                    df = clean_data(df, current_date)

                    df = df[df["SERIES"] == "EQ"].copy()

                    historical_data.append(df)

                    downloaded_dates.append(current_date)

                    print(
                        "Downloaded:",
                        current_date.strftime("%d-%b-%Y")
                    )

        except Exception as error:
            print(
                "Could not download:",
                current_date.strftime("%d-%b-%Y"),
                error
            )

    current_date -= timedelta(days=1)

    # Safety limit: search back up to 60 calendar days
    if (TARGET_DATE - current_date).days > 60:
        break


if len(downloaded_dates) < PREVIOUS_SESSIONS:
    raise RuntimeError(
        f"Only {len(downloaded_dates)} previous reports found. "
        "Check NSE availability or download missing reports manually."
    )


# --------------------------------
# 6. COMBINE HISTORICAL DATA
# --------------------------------

history = pd.concat(historical_data, ignore_index=True)

# Remove duplicate stock/date records
history = history.drop_duplicates(
    subset=["SYMBOL", "REPORT_DATE"],
    keep="last"
)

# Sort historical records
history = history.sort_values(
    ["SYMBOL", "REPORT_DATE"]
)

# Create delivery quantity matrix
# IMPORTANT: Do not replace missing values with zero

delivery_pivot = history.pivot_table(
    index="SYMBOL",
    columns="REPORT_DATE",
    values="DELIV_QTY",
    aggfunc="sum"
)

# Ensure exactly the 20 downloaded dates are represented
delivery_pivot = delivery_pivot.reindex(
    columns=sorted(downloaded_dates)
)

# Count actual valid observations for each stock
valid_observations = delivery_pivot.count(axis=1)

# Calculate average only from available observations
delivery_average = delivery_pivot.mean(axis=1)

average_df = pd.DataFrame({
    "SYMBOL": delivery_average.index,
    "AVG_DELIVERY_QTY_20D": delivery_average.values,
    "VALID_20D_OBS": valid_observations.values
})

# --------------------------------
# 7. CALCULATE DELIVERY RATIO
# --------------------------------

summary = target.merge(
    average_df,
    on="SYMBOL",
    how="left"
)

# Calculate delivery ratio only when all 20 observations exist
summary["DELIVERY_RATIO"] = (
    summary["DELIV_QTY"] /
    summary["AVG_DELIVERY_QTY_20D"].replace(0, pd.NA)
)

# Convert traded value from lakh to crore
summary["VALUE_CR"] = (
    summary["TURNOVER_LACS"] / 100
)

# Validate historical observations
summary["HISTORY_STATUS"] = (
    summary["VALID_20D_OBS"]
    .fillna(0)
    .eq(20)
    .map({
        True: "VALID",
        False: "INCOMPLETE"
    })
)

# Apply delivery quantity condition
summary["DELIVERY_QTY_STATUS"] = "FAIL"

valid_mask = (
    (summary["HISTORY_STATUS"] == "VALID") &
    summary["AVG_DELIVERY_QTY_20D"].notna() &
    (summary["AVG_DELIVERY_QTY_20D"] > 0) &
    (summary["DELIVERY_RATIO"] > 1.5)
)

summary.loc[
    valid_mask,
    "DELIVERY_QTY_STATUS"
] = "PASS"

# --------------------------------
# 7A. DATA QUALITY SUMMARY
# --------------------------------

print("\n--- Historical Data Validation ---")

print(
    "Stocks with 20 valid observations:",
    (summary["HISTORY_STATUS"] == "VALID").sum()
)

print(
    "Stocks with incomplete observations:",
    (summary["HISTORY_STATUS"] == "INCOMPLETE").sum()
)

print(
    "Stocks passing delivery ratio:",
    (summary["DELIVERY_QTY_STATUS"] == "PASS").sum()
)


# --------------------------------
# 8. APPLY INITIAL FILTERS
# --------------------------------

screened = summary[
    (summary["HISTORY_STATUS"] == "VALID") &
    (summary["DELIV_PER"] > 50) &
    (summary["VALUE_CR"] >= 10) &
    (summary["DELIVERY_QTY_STATUS"] == "PASS")
].copy()

screened = screened.sort_values(
    "DELIVERY_RATIO",
    ascending=False
)
