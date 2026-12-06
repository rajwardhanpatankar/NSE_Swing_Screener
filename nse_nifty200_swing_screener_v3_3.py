"""
NSE Nifty 200 Swing Screener - Version 3.3
-------------------------------------------
V3.2 improvements:
- Retains all V3.1 calculations, validation and original swing scoring.
- Adds a two-stage process: delivery/volume screen, then bullish confirmation.
- Adds individual confirmation checks and rejection reasons.
- Creates a ranked paper-trading watchlist with breakout readiness labels.
- Adds a paper-trading rules sheet; no automatic buy/sell signals.

Key V3 correction:
- Every NSE archive CSV is checked against its internal DATE1 field.
- A file is accepted only when DATE1 matches the requested date.
- Duplicate/stale dates are rejected and logged.
- The screener collects 20 DISTINCT, VALID trading sessions.
- Per-stock history is validated using unique dates; incomplete histories are
  never silently treated as zero.

Requirements:
    python -m pip install pandas requests openpyxl yfinance

Run:
    python nse_nifty200_swing_screener_v3_3.py

No manual NSE Bhavcopy CSV is required. The script downloads and validates
    the latest available NSE Full Bhavcopy automatically.
"""

from __future__ import annotations

import io
import re
import time
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests

# ----------------------------- USER SETTINGS -----------------------------

BASE_DIR = Path(__file__).resolve().parent
NIFTY200_URL = "https://www.niftyindices.com/IndexConstituent/ind_nifty200list.csv"

HISTORY_SESSIONS_REQUIRED = 20
MAX_CALENDAR_DAYS_TO_SEARCH = 90
MIN_SYMBOL_COVERAGE = 150       # reject incomplete/stale archive downloads
MIN_TURNOVER_CR = 10.0

DELIVERY_PERCENT_MIN = 50.0
DELIVERY_RATIO_MIN = 1.5
VOLUME_RATIO_MIN = 1.5

OUTPUT_FILE = BASE_DIR / "NSE_Nifty200_Swing_Analysis_v3_3.xlsx"
MAX_CALENDAR_DAYS_TO_FIND_LATEST = 30

# ----------------------------- HTTP HELPERS ------------------------------

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/csv,application/json,text/plain,*/*",
    "Referer": "https://www.nseindia.com/",
}


def make_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(HEADERS)
    try:
        session.get("https://www.nseindia.com/", timeout=20)
    except requests.RequestException:
        pass
    return session


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip().upper() for c in df.columns]
    return df


def parse_nse_date(value):
    """Parse NSE date values such as 04-Jun-2026 or 04-06-2026."""
    return pd.to_datetime(value, dayfirst=True, errors="coerce").normalize()


def read_bhavcopy_csv(content: bytes) -> pd.DataFrame:
    # utf-8-sig handles a possible BOM in NSE CSV downloads.
    return normalize_columns(pd.read_csv(io.BytesIO(content), encoding="utf-8-sig"))


def get_internal_dates(df: pd.DataFrame) -> list[pd.Timestamp]:
    if "DATE1" not in df.columns:
        return []
    parsed = pd.to_datetime(df["DATE1"].astype(str).str.strip(),
                            dayfirst=True, errors="coerce").dropna()
    return sorted(pd.Timestamp(x).normalize() for x in parsed.unique())


def fetch_nse_bhavcopy(
    session: requests.Session, requested_date: datetime
) -> tuple[pd.DataFrame | None, dict]:
    """
    Download one archive date and validate the actual DATE1 inside the CSV.
    Returns (dataframe, diagnostic). Invalid/stale files return None.
    """
    date_text = requested_date.strftime("%d%m%Y")
    url = (
        "https://nsearchives.nseindia.com/products/content/"
        f"sec_bhavdata_full_{date_text}.csv"
    )
    diagnostic = {
        "REQUESTED_DATE": requested_date.date().isoformat(),
        "ACTUAL_DATE": "",
        "STATUS": "REJECTED",
        "REASON": "",
        "SYMBOL_COUNT": 0,
    }

    try:
        response = session.get(url, timeout=30)
        if response.status_code != 200:
            diagnostic["REASON"] = f"HTTP {response.status_code}"
            return None, diagnostic
        if not response.content or len(response.content) < 100:
            diagnostic["REASON"] = "Empty or unusually small response"
            return None, diagnostic

        try:
            df = read_bhavcopy_csv(response.content)
        except Exception as exc:
            diagnostic["REASON"] = f"CSV parse error: {exc}"
            return None, diagnostic

        actual_dates = get_internal_dates(df)
        diagnostic["ACTUAL_DATE"] = ";".join(d.date().isoformat() for d in actual_dates)

        if not actual_dates:
            diagnostic["REASON"] = "DATE1 missing or invalid"
            return None, diagnostic
        if len(actual_dates) != 1:
            diagnostic["REASON"] = "CSV contains multiple DATE1 values"
            return None, diagnostic

        actual_date = actual_dates[0]
        requested = pd.Timestamp(requested_date.date())
        if actual_date != requested:
            diagnostic["REASON"] = (
                f"DATE1 mismatch: requested {requested.date()}, "
                f"CSV contains {actual_date.date()}"
            )
            return None, diagnostic

        required = {
            "SYMBOL", "SERIES", "TTL_TRD_QNTY",
            "TURNOVER_LACS", "DELIV_QTY", "DELIV_PER"
        }
        missing = required.difference(df.columns)
        if missing:
            diagnostic["REASON"] = "Missing columns: " + ", ".join(sorted(missing))
            return None, diagnostic

        df["SYMBOL"] = df["SYMBOL"].astype(str).str.strip().str.upper()
        df["SERIES"] = df["SERIES"].astype(str).str.strip().str.upper()
        df = df[df["SERIES"] == "EQ"].copy()
        diagnostic["SYMBOL_COUNT"] = int(df["SYMBOL"].nunique())

        if diagnostic["SYMBOL_COUNT"] < MIN_SYMBOL_COVERAGE:
            diagnostic["REASON"] = (
                f"Insufficient EQ symbol coverage: {diagnostic['SYMBOL_COUNT']}"
            )
            return None, diagnostic

        # The verified internal date, never the requested URL date, is stored.
        df["TRADE_DATE"] = actual_date
        diagnostic["STATUS"] = "ACCEPTED"
        diagnostic["REASON"] = "DATE1 verified; valid EQ bhavcopy"
        return df, diagnostic

    except requests.RequestException as exc:
        diagnostic["REASON"] = f"Request error: {exc}"
        return None, diagnostic




def find_latest_available_bhavcopy(
    session: requests.Session,
    nifty200_symbols: list[str],
) -> tuple[pd.DataFrame, pd.Timestamp, pd.DataFrame]:
    """
    Find and download the latest available NSE Full Bhavcopy automatically.

    Searches backwards from the current India date. A candidate is
    accepted only if the archive download passes the internal DATE1 check,
    contains the price fields required by the screener, and has sufficient
    coverage of the current Nifty 200 universe. It never silently falls back
    to an older local CSV.
    """
    today = datetime.now(ZoneInfo("Asia/Kolkata")).date()
    diagnostics = []

    print("Searching NSE archive for the latest available trading-day Bhavcopy...")
    for days_back in range(MAX_CALENDAR_DAYS_TO_FIND_LATEST + 1):
        candidate_date = datetime.combine(
            today - timedelta(days=days_back), datetime.min.time()
        )

        # NSE cash market is closed on weekends; skip those dates.
        if candidate_date.weekday() >= 5:
            continue

        df, diag = fetch_nse_bhavcopy(session, candidate_date)
        diag["DOWNLOAD_ROLE"] = "LATEST_TARGET"
        diagnostics.append(diag)

        if df is None:
            print(
                f"  {candidate_date.date()}: not available/valid "
                f"({diag.get('REASON', 'unknown reason')})"
            )
            continue

        required_price_fields = {"PREV_CLOSE", "CLOSE_PRICE"}
        missing = required_price_fields.difference(df.columns)
        if missing:
            diagnostics[-1]["STATUS"] = "REJECTED"
            diagnostics[-1]["REASON"] = (
                "Missing target price columns: " + ", ".join(sorted(missing))
            )
            continue

        target = df[df["SYMBOL"].isin(nifty200_symbols)].copy()
        target_count = int(target["SYMBOL"].nunique())
        diagnostics[-1]["NIFTY200_SYMBOL_COUNT"] = target_count

        if target_count < MIN_SYMBOL_COVERAGE:
            diagnostics[-1]["STATUS"] = "REJECTED"
            diagnostics[-1]["REASON"] = (
                f"Insufficient Nifty 200 target coverage: {target_count}"
            )
            continue

        target_date = pd.Timestamp(target["TRADE_DATE"].iloc[0]).normalize()
        diagnostics[-1]["STATUS"] = "ACCEPTED"
        diagnostics[-1]["REASON"] = (
            "Latest available archive; DATE1 verified; required price fields "
            "present; sufficient Nifty 200 coverage"
        )
        print(
            f"Selected latest available NSE Bhavcopy: {target_date.date()} "
            f"({target_count} Nifty 200 symbols)"
        )
        return target, target_date, pd.DataFrame(diagnostics)

    diagnostics_path = BASE_DIR / "NSE_Latest_Bhavcopy_Search_Diagnostics.csv"
    pd.DataFrame(diagnostics).to_csv(diagnostics_path, index=False)
    raise RuntimeError(
        "Could not find a valid NSE Full Bhavcopy within "
        f"{MAX_CALENDAR_DAYS_TO_FIND_LATEST} calendar days. "
        f"Review {diagnostics_path.name} for each attempted date. "
        "Check internet access or NSE archive availability. "
        "The script will not use a stale local CSV."
    )


# -------------------------- UNIVERSE AND HISTORY -------------------------

def get_nifty200_symbols(session: requests.Session) -> tuple[list[str], pd.DataFrame]:
    response = session.get(NIFTY200_URL, timeout=30)
    response.raise_for_status()
    constituents = pd.read_csv(io.BytesIO(response.content))
    constituents.columns = [str(c).strip().upper() for c in constituents.columns]
    if "SYMBOL" not in constituents.columns:
        raise ValueError("Nifty 200 constituents CSV does not contain SYMBOL")
    symbols = sorted(
        constituents["SYMBOL"].dropna().astype(str).str.strip().str.upper().unique()
    )
    return symbols, constituents


def collect_delivery_history(
    session: requests.Session,
    target_date: pd.Timestamp,
    nifty200_symbols: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame, list[pd.Timestamp]]:
    records = []
    diagnostics = []
    accepted_dates: set[pd.Timestamp] = set()
    cursor = target_date.to_pydatetime() - timedelta(days=1)
    calendar_days_checked = 0

    while (
        len(accepted_dates) < HISTORY_SESSIONS_REQUIRED
        and calendar_days_checked < MAX_CALENDAR_DAYS_TO_SEARCH
    ):
        if cursor.weekday() < 5:
            df, diag = fetch_nse_bhavcopy(session, cursor)
            diag["DOWNLOAD_ROLE"] = "HISTORICAL"
            diagnostics.append(diag)

            if df is not None:
                # Keep only the current Nifty 200 universe in stored history.
                df = df[df["SYMBOL"].isin(nifty200_symbols)].copy()
                actual_date = pd.Timestamp(df["TRADE_DATE"].iloc[0]).normalize() if not df.empty else pd.NaT

                if df.empty:
                    diagnostics[-1]["STATUS"] = "REJECTED"
                    diagnostics[-1]["REASON"] = "No Nifty 200 symbols found in this verified archive"
                elif actual_date in accepted_dates:
                    diagnostics[-1]["STATUS"] = "REJECTED"
                    diagnostics[-1]["REASON"] = "Duplicate actual trading date"
                else:
                    accepted_dates.add(actual_date)
                    keep = [
                        "TRADE_DATE", "SYMBOL", "SERIES", "TTL_TRD_QNTY",
                        "TURNOVER_LACS", "DELIV_QTY", "DELIV_PER"
                    ]
                    records.append(df[keep].copy())
                    diagnostics[-1]["STATUS"] = "ACCEPTED"
                    diagnostics[-1]["REASON"] = "Unique verified trading date"

        cursor -= timedelta(days=1)
        calendar_days_checked += 1
        time.sleep(0.15)

    dates = sorted(accepted_dates, reverse=True)
    if len(dates) < HISTORY_SESSIONS_REQUIRED:
        raise RuntimeError(
            f"Only {len(dates)} distinct verified historical sessions found "
            f"within {MAX_CALENDAR_DAYS_TO_SEARCH} calendar days; "
            f"{HISTORY_SESSIONS_REQUIRED} required. See download diagnostics."
        )

    history = pd.concat(records, ignore_index=True) if records else pd.DataFrame()
    history["TRADE_DATE"] = pd.to_datetime(history["TRADE_DATE"]).dt.normalize()

    # Keep exactly the latest 20 unique verified sessions.
    selected_dates = set(dates[:HISTORY_SESSIONS_REQUIRED])
    history = history[history["TRADE_DATE"].isin(selected_dates)].copy()

    # No duplicate symbol/date records are permitted.
    duplicates = history.duplicated(["SYMBOL", "TRADE_DATE"], keep=False)
    if duplicates.any():
        dup_sample = history.loc[duplicates, ["SYMBOL", "TRADE_DATE"]].head(10)
        raise RuntimeError(
            "Duplicate symbol/date rows found in verified history:\n"
            + dup_sample.to_string(index=False)
        )

    return history, pd.DataFrame(diagnostics), dates[:HISTORY_SESSIONS_REQUIRED]


# ------------------------------ INDICATORS -------------------------------

def get_technical_data(symbols: list[str], target_date: pd.Timestamp):
    try:
        import yfinance as yf
    except ImportError as exc:
        raise ImportError(
            "yfinance is required. Install it with: "
            "python -m pip install yfinance"
        ) from exc

    start = (target_date - pd.Timedelta(days=180)).date().isoformat()
    end = (target_date + pd.Timedelta(days=1)).date().isoformat()
    output = []
    ohlc_records = []
    issues = []

    for i, symbol in enumerate(symbols, start=1):
        ticker = f"{symbol}.NS"
        try:
            hist = yf.download(
                ticker, start=start, end=end, interval="1d",
                auto_adjust=False, progress=False, threads=False
            )
            if hist is None or hist.empty:
                issues.append({"SYMBOL": symbol, "ISSUE": "No Yahoo Finance OHLC data"})
                continue

            if isinstance(hist.columns, pd.MultiIndex):
                hist.columns = hist.columns.get_level_values(0)
            hist = hist.reset_index()
            hist.columns = [str(c).strip().upper() for c in hist.columns]
            date_col = "DATE" if "DATE" in hist.columns else hist.columns[0]
            hist["TRADE_DATE"] = pd.to_datetime(hist[date_col]).dt.tz_localize(None).dt.normalize()

            for col in ["OPEN", "HIGH", "LOW", "CLOSE", "VOLUME"]:
                if col not in hist.columns:
                    hist[col] = pd.NA
                hist[col] = pd.to_numeric(hist[col], errors="coerce")

            hist = hist[hist["TRADE_DATE"] <= target_date].dropna(subset=["CLOSE"])
            hist = hist.sort_values("TRADE_DATE").drop_duplicates("TRADE_DATE")
            if hist.empty:
                issues.append({"SYMBOL": symbol, "ISSUE": "No OHLC rows on/before target date"})
                continue

            close = hist["CLOSE"]
            hist["EMA20"] = close.ewm(span=20, adjust=False).mean()
            hist["EMA50"] = close.ewm(span=50, adjust=False).mean()

            delta = close.diff()
            gain = delta.clip(lower=0)
            loss = -delta.clip(upper=0)
            avg_gain = gain.ewm(alpha=1/14, min_periods=14, adjust=False).mean()
            avg_loss = loss.ewm(alpha=1/14, min_periods=14, adjust=False).mean()
            rs = avg_gain / avg_loss.replace(0, pd.NA)
            hist["RSI14"] = 100 - (100 / (1 + rs))
            hist.loc[(avg_loss == 0) & (avg_gain > 0), "RSI14"] = 100

            latest = hist.iloc[-1]
            previous = hist.iloc[:-1].tail(20)
            resistance = previous["HIGH"].max() if not previous.empty else pd.NA
            close_price = latest["CLOSE"]
            if pd.notna(resistance) and close_price > resistance:
                breakout = "BREAKOUT"
            elif pd.notna(resistance) and resistance > 0 and close_price >= resistance * 0.98:
                breakout = "NEAR RESISTANCE"
            else:
                breakout = "NO BREAKOUT"

            output.append({
                "SYMBOL": symbol,
                "TECHNICAL_STATUS": "VALID" if len(hist) >= 50 else "LIMITED HISTORY",
                "YF_CLOSE": close_price,
                "EMA20": latest["EMA20"],
                "EMA50": latest["EMA50"],
                "RSI14": latest["RSI14"],
                "RESISTANCE_20D": resistance,
                "BREAKOUT_STATUS": breakout,
                "OHLC_ROWS": len(hist),
            })

            for _, row in hist.iterrows():
                ohlc_records.append({
                    "SYMBOL": symbol,
                    "TRADE_DATE": row["TRADE_DATE"],
                    "OPEN": row["OPEN"],
                    "HIGH": row["HIGH"],
                    "LOW": row["LOW"],
                    "CLOSE": row["CLOSE"],
                    "VOLUME": row["VOLUME"],
                })

        except Exception as exc:
            issues.append({"SYMBOL": symbol, "ISSUE": str(exc)})

        if i % 20 == 0:
            print(f"Technical data: {i}/{len(symbols)} symbols processed")

    return pd.DataFrame(output), pd.DataFrame(ohlc_records), pd.DataFrame(issues)


# ------------------------------- SCORING ---------------------------------

def safe_num(value):
    return pd.to_numeric(value, errors="coerce")


def build_analysis(
    target: pd.DataFrame,
    history: pd.DataFrame,
    symbols: list[str],
    technical: pd.DataFrame,
    target_date: pd.Timestamp,
):
    numeric_cols = ["TTL_TRD_QNTY", "TURNOVER_LACS", "DELIV_QTY", "DELIV_PER"]
    for col in numeric_cols:
        target[col] = safe_num(target[col])
        history[col] = safe_num(history[col])

    target = target[target["SYMBOL"].isin(symbols)].copy()
    target = target.drop_duplicates("SYMBOL", keep="last")

    # Pivot actual verified history; only unique, valid dates count.
    history = history[history["SYMBOL"].isin(symbols)].copy()
    unique_dates = sorted(history["TRADE_DATE"].dropna().unique())
    if len(unique_dates) != HISTORY_SESSIONS_REQUIRED:
        raise RuntimeError(
            f"History integrity failure: expected {HISTORY_SESSIONS_REQUIRED} "
            f"unique dates, found {len(unique_dates)}"
        )

    counts = history.groupby("SYMBOL")["TRADE_DATE"].nunique()
    duplicate_count = history.duplicated(["SYMBOL", "TRADE_DATE"]).sum()
    if duplicate_count:
        raise RuntimeError("History integrity failure: duplicate symbol/date rows exist")

    avg = history.groupby("SYMBOL").agg(
        AVG_DELIVERY_QTY_20D=("DELIV_QTY", "mean"),
        AVG_VOLUME_20D=("TTL_TRD_QNTY", "mean"),
        DELIVERY_OBSERVATIONS=("DELIV_QTY", "count"),
        VOLUME_OBSERVATIONS=("TTL_TRD_QNTY", "count"),
        UNIQUE_HISTORY_DATES=("TRADE_DATE", "nunique"),
    ).reset_index()

    all_stocks = target.merge(avg, on="SYMBOL", how="left")
    all_stocks["DELIVERY_HISTORY_STATUS"] = all_stocks.apply(
        lambda row: (
            "VALID"
            if (
                row.get("UNIQUE_HISTORY_DATES") == HISTORY_SESSIONS_REQUIRED
                and row.get("DELIVERY_OBSERVATIONS") == HISTORY_SESSIONS_REQUIRED
                and row.get("VOLUME_OBSERVATIONS") == HISTORY_SESSIONS_REQUIRED
            )
            else "INCOMPLETE"
        ),
        axis=1,
    )
    all_stocks["DELIVERY_RATIO"] = (
        all_stocks["DELIV_QTY"] / all_stocks["AVG_DELIVERY_QTY_20D"]
    )
    all_stocks["VOLUME_RATIO"] = (
        all_stocks["TTL_TRD_QNTY"] / all_stocks["AVG_VOLUME_20D"]
    )
    all_stocks["VALUE_CR"] = all_stocks["TURNOVER_LACS"] / 100.0
    all_stocks["DELIVERY_VALUE_CR"] = (
        all_stocks["VALUE_CR"] * all_stocks["DELIV_PER"] / 100.0
    )

    all_stocks = all_stocks.merge(technical, on="SYMBOL", how="left")

    # Target-day price change, based on NSE Full Bhavcopy PREV_CLOSE and CLOSE_PRICE.
    if "PREV_CLOSE" in all_stocks.columns and "CLOSE_PRICE" in all_stocks.columns:
        all_stocks["PRICE_CHANGE_PCT"] = (
            (safe_num(all_stocks["CLOSE_PRICE"]) - safe_num(all_stocks["PREV_CLOSE"]))
            / safe_num(all_stocks["PREV_CLOSE"])
        ) * 100.0
    else:
        all_stocks["PRICE_CHANGE_PCT"] = pd.NA

    # Descriptive trend label; this is informational and does not alter the score.
    def trend_status(row):
        close = row.get("YF_CLOSE")
        ema20 = row.get("EMA20")
        ema50 = row.get("EMA50")
        if pd.isna(close) or pd.isna(ema20) or pd.isna(ema50):
            return "DATA UNAVAILABLE"
        if close > ema20 > ema50:
            return "BULLISH (CLOSE > EMA20 > EMA50)"
        if close < ema20 < ema50:
            return "BEARISH (CLOSE < EMA20 < EMA50)"
        return "MIXED"

    all_stocks["TECHNICAL_TREND"] = all_stocks.apply(trend_status, axis=1)

    # Score is a screening aid, not a buy/sell signal.
    def score_row(row):
        score = 0
        if pd.notna(row.get("YF_CLOSE")) and pd.notna(row.get("EMA20")) and pd.notna(row.get("EMA50")):
            if row["YF_CLOSE"] > row["EMA20"] > row["EMA50"]:
                score += 30
            elif row["YF_CLOSE"] > row["EMA20"]:
                score += 15

        rsi = row.get("RSI14")
        if pd.notna(rsi):
            if 50 <= rsi <= 70:
                score += 15
            elif 45 <= rsi < 50:
                score += 8

        breakout = row.get("BREAKOUT_STATUS")
        if breakout == "BREAKOUT":
            score += 25
        elif breakout == "NEAR RESISTANCE":
            score += 12

        vr = row.get("VOLUME_RATIO")
        if pd.notna(vr):
            if vr >= 1.5:
                score += 15
            elif vr >= 1.2:
                score += 8

        dp = row.get("DELIV_PER")
        dr = row.get("DELIVERY_RATIO")
        if pd.notna(dp) and pd.notna(dr):
            if dp > 50 and dr >= 1.5:
                score += 15
            elif dp > 45 and dr >= 1.2:
                score += 7

        # Do not award delivery/volume points when history is incomplete.
        if row.get("DELIVERY_HISTORY_STATUS") != "VALID":
            score -= 15
        return max(0, min(100, score))

    all_stocks["SWING_SCORE"] = all_stocks.apply(score_row, axis=1)
    all_stocks["RANKING_CATEGORY"] = pd.cut(
        all_stocks["SWING_SCORE"],
        bins=[-1, 29, 49, 69, 84, 100],
        labels=["LOW PRIORITY", "WATCH", "GOOD SETUP", "STRONG SETUP", "TOP SETUP"]
    ).astype(str)

    all_stocks["DELIVERY_VOLUME_FILTER"] = (
        (all_stocks["DELIVERY_HISTORY_STATUS"] == "VALID")
        & (all_stocks["DELIV_PER"] > DELIVERY_PERCENT_MIN)
        & (all_stocks["DELIVERY_RATIO"] >= DELIVERY_RATIO_MIN)
        & (all_stocks["VOLUME_RATIO"] >= VOLUME_RATIO_MIN)
        & (all_stocks["VALUE_CR"] >= MIN_TURNOVER_CR)
    )

    # ----------------------- V3.2 STAGE 2 CONFIRMATION -----------------------
    # Stage 1 is the existing V3.1 delivery/volume filter.
    # Stage 2 confirms bullish trend, RSI and participation. Breakout status is
    # reported separately as entry readiness; it is not silently assumed.
    all_stocks["TREND_PASS"] = (
        (all_stocks["YF_CLOSE"] > all_stocks["EMA20"])
        & (all_stocks["EMA20"] > all_stocks["EMA50"])
    ).fillna(False)

    all_stocks["RSI_PASS"] = (
        all_stocks["RSI14"].between(50, 70, inclusive="both")
    ).fillna(False)

    all_stocks["VOLUME_PASS"] = (
        all_stocks["VOLUME_RATIO"] >= VOLUME_RATIO_MIN
    ).fillna(False)

    all_stocks["DELIVERY_PERCENT_PASS"] = (
        all_stocks["DELIV_PER"] > DELIVERY_PERCENT_MIN
    ).fillna(False)

    all_stocks["DELIVERY_RATIO_PASS"] = (
        all_stocks["DELIVERY_RATIO"] >= DELIVERY_RATIO_MIN
    ).fillna(False)

    all_stocks["HISTORY_PASS"] = (
        (all_stocks["DELIVERY_HISTORY_STATUS"] == "VALID")
        & (all_stocks["TECHNICAL_STATUS"] == "VALID")
    ).fillna(False)

    confirmation_columns = [
        "TREND_PASS",
        "RSI_PASS",
        "VOLUME_PASS",
        "DELIVERY_PERCENT_PASS",
        "DELIVERY_RATIO_PASS",
        "HISTORY_PASS",
    ]

    all_stocks["BULLISH_CONFIRMATION"] = (
        all_stocks["DELIVERY_VOLUME_FILTER"]
        & all_stocks[confirmation_columns].all(axis=1)
    )

    def failed_checks(row):
        checks = {
            "Stage 1 delivery/volume filter": bool(row.get("DELIVERY_VOLUME_FILTER", False)),
            "Bullish EMA trend": bool(row.get("TREND_PASS", False)),
            "RSI 50-70": bool(row.get("RSI_PASS", False)),
            "Volume ratio >= 1.5x": bool(row.get("VOLUME_PASS", False)),
            "Delivery percentage > 50%": bool(row.get("DELIVERY_PERCENT_PASS", False)),
            "Delivery ratio >= 1.5x": bool(row.get("DELIVERY_RATIO_PASS", False)),
            "Valid 20-day and technical history": bool(row.get("HISTORY_PASS", False)),
        }
        return "; ".join(name for name, passed in checks.items() if not passed) or "None"

    all_stocks["FAILED_CONFIRMATION_CHECKS"] = all_stocks.apply(failed_checks, axis=1)

    def entry_readiness(row):
        if not bool(row.get("BULLISH_CONFIRMATION", False)):
            return "NOT CONFIRMED"
        breakout = row.get("BREAKOUT_STATUS")
        if breakout == "BREAKOUT":
            return "BREAKOUT - PAPER ENTRY REVIEW"
        if breakout == "NEAR RESISTANCE":
            return "NEAR RESISTANCE - WAIT"
        return "BULLISH - WAIT FOR BREAKOUT"

    all_stocks["PAPER_ENTRY_READINESS"] = all_stocks.apply(entry_readiness, axis=1)

    # Planned levels are shown only for confirmed breakouts that have not
    # become extended. Entry range is resistance to 1% above resistance.
    # Stop is 2% below the range floor; target is 4% above the range midpoint.
    # These are planning levels for paper trading, not live trading signals.
    def planned_trade_levels(row):
        blank = {"ENTRY_RANGE": "WAIT", "STOP_LOSS": pd.NA, "TARGET": pd.NA}
        if not bool(row.get("BULLISH_CONFIRMATION", False)):
            blank["ENTRY_RANGE"] = "NOT CONFIRMED"
            return pd.Series(blank)

        if row.get("BREAKOUT_STATUS") != "BREAKOUT":
            blank["ENTRY_RANGE"] = "WAIT FOR BREAKOUT"
            return pd.Series(blank)

        resistance = pd.to_numeric(pd.Series([row.get("RESISTANCE_20D")]), errors="coerce").iloc[0]
        close = pd.to_numeric(pd.Series([row.get("CLOSE_PRICE")]), errors="coerce").iloc[0]
        if pd.isna(resistance) or pd.isna(close) or resistance <= 0:
            blank["ENTRY_RANGE"] = "LEVEL DATA UNAVAILABLE"
            return pd.Series(blank)

        entry_low = float(resistance)
        entry_high = float(resistance * 1.01)
        if close > entry_high:
            blank["ENTRY_RANGE"] = "WAIT FOR RETEST - PRICE EXTENDED"
            return pd.Series(blank)

        entry_mid = (entry_low + entry_high) / 2.0
        return pd.Series({
            "ENTRY_RANGE": f"{entry_low:.2f} - {entry_high:.2f}",
            "STOP_LOSS": round(entry_mid * 0.98, 2),
            "TARGET": round(entry_mid * 1.04, 2),
        })

    planned_levels = all_stocks.apply(planned_trade_levels, axis=1)
    for level_column in ["ENTRY_RANGE", "STOP_LOSS", "TARGET"]:
        all_stocks[level_column] = planned_levels[level_column]

    all_stocks["SWING_RANK"] = (
        all_stocks["SWING_SCORE"].rank(method="min", ascending=False).astype("Int64")
    )
    all_stocks = all_stocks.sort_values(
        ["SWING_SCORE", "DELIVERY_VOLUME_FILTER", "VALUE_CR"],
        ascending=[False, False, False]
    )

    pass_df = all_stocks[all_stocks["DELIVERY_VOLUME_FILTER"]].copy()

    # Stage 2 is deliberately restricted to Stage 1 passers.
    bullish_df = all_stocks[all_stocks["BULLISH_CONFIRMATION"]].copy()

    # Prioritize actual breakout, then near resistance, then bullish setups
    # still waiting for a breakout. Original SWING_SCORE remains unchanged.
    readiness_order = {
        "BREAKOUT - PAPER ENTRY REVIEW": 0,
        "NEAR RESISTANCE - WAIT": 1,
        "BULLISH - WAIT FOR BREAKOUT": 2,
    }
    bullish_df["_READINESS_ORDER"] = bullish_df["PAPER_ENTRY_READINESS"].map(readiness_order)
    bullish_df = bullish_df.sort_values(
        ["_READINESS_ORDER", "SWING_SCORE", "DELIVERY_RATIO", "VOLUME_RATIO"],
        ascending=[True, False, False, False]
    ).drop(columns=["_READINESS_ORDER"])

    rejected_stage2_df = pass_df[~pass_df["BULLISH_CONFIRMATION"]].copy()

    # Top 10 is a cap, not a target. It may contain fewer than 10 stocks.
    paper_watchlist = bullish_df.head(10).copy()
    return all_stocks, pass_df, bullish_df, rejected_stage2_df, paper_watchlist


def build_top20_entry_plan(all_stocks: pd.DataFrame, target_date: pd.Timestamp) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Create planned entry/SL/target levels for the 20 highest-ranked stocks.

    Levels are calculated for planning even when a breakout is not confirmed.
    ENTRY_PLAN_STATUS clearly distinguishes wait/watch/retest conditions so
    the presence of levels is never interpreted as an automatic buy signal.
    """
    top20 = all_stocks.sort_values(
        ["SWING_RANK", "SYMBOL"], ascending=[True, True], kind="stable"
    ).head(20).copy()
    top20["DATA_DATE"] = pd.Timestamp(target_date).strftime("%d-%b-%Y")

    def make_plan(row):
        resistance = pd.to_numeric(pd.Series([row.get("RESISTANCE_20D")]), errors="coerce").iloc[0]
        close = pd.to_numeric(pd.Series([row.get("CLOSE_PRICE")]), errors="coerce").iloc[0]
        empty = {
            "ENTRY_RANGE": "LEVEL DATA UNAVAILABLE",
            "STOP_LOSS": pd.NA,
            "TARGET": pd.NA,
            "ENTRY_PLAN_STATUS": "WAIT - resistance/close data unavailable",
            "REFERENCE_ENTRY_MID": pd.NA,
        }
        if pd.isna(resistance) or pd.isna(close) or resistance <= 0:
            return pd.Series(empty)

        entry_low = float(resistance)
        entry_high = float(resistance * 1.01)
        entry_mid = (entry_low + entry_high) / 2.0
        if close < entry_low:
            status = "WAIT - breakout above entry range"
        elif close <= entry_high:
            status = "WATCH - price inside entry range; confirm close/volume"
        else:
            status = "WAIT - price above range; look for retest"

        return pd.Series({
            "ENTRY_RANGE": f"{entry_low:.2f} - {entry_high:.2f}",
            "STOP_LOSS": round(entry_mid * 0.98, 2),
            "TARGET": round(entry_mid * 1.04, 2),
            "ENTRY_PLAN_STATUS": status,
            "REFERENCE_ENTRY_MID": round(entry_mid, 2),
        })

    plan_columns = top20.apply(make_plan, axis=1)
    for column in plan_columns.columns:
        top20[column] = plan_columns[column]

    preferred_columns = [
        "SWING_RANK", "SYMBOL", "DATA_DATE", "CLOSE_PRICE", "RESISTANCE_20D",
        "BREAKOUT_STATUS", "ENTRY_RANGE", "STOP_LOSS", "TARGET",
        "ENTRY_PLAN_STATUS", "REFERENCE_ENTRY_MID", "SWING_SCORE", "RSI14",
        "EMA20", "EMA50", "VOLUME_RATIO", "DELIVERY_RATIO", "DELIV_PER",
    ]
    ordered = [c for c in preferred_columns if c in top20.columns]
    remaining = [c for c in top20.columns if c not in ordered]
    top20 = top20[ordered + remaining]

    # Reflect the same top-20 plan columns in the main ranking sheet.
    updated_all = all_stocks.copy()
    for column in ["ENTRY_PLAN_STATUS", "REFERENCE_ENTRY_MID"]:
        if column not in updated_all.columns:
            updated_all[column] = pd.NA
    for column in ["ENTRY_RANGE", "STOP_LOSS", "TARGET", "ENTRY_PLAN_STATUS", "REFERENCE_ENTRY_MID"]:
        updated_all.loc[top20.index, column] = top20[column]
    return updated_all, top20


# --------------------------------- MAIN -----------------------------------

def main():
    print("=" * 70)
    print("NSE NIFTY 200 SWING SCREENER - VERSION 3.3")
    print("=" * 70)

    session = make_session()
    symbols, constituents = get_nifty200_symbols(session)
    print(f"Current Nifty 200 constituents loaded: {len(symbols)}")

    target, target_date, target_download_diagnostics = (
        find_latest_available_bhavcopy(session, symbols)
    )
    print(f"Verified target date from internal DATE1: {target_date.date()}")

    history, historical_download_diagnostics, selected_dates = collect_delivery_history(
        session, target_date, symbols
    )
    download_diagnostics = pd.concat(
        [target_download_diagnostics, historical_download_diagnostics],
        ignore_index=True,
        sort=False,
    )
    print(f"Verified unique historical sessions: {len(selected_dates)}")
    print("Historical dates (newest first):")
    for d in selected_dates:
        print("  ", pd.Timestamp(d).date())

    # Final hard validation: each selected date is unique and represented.
    if len(set(selected_dates)) != HISTORY_SESSIONS_REQUIRED:
        raise RuntimeError("Final date validation failed: dates are not unique")

    technical, ohlc_history, technical_issues = get_technical_data(
        symbols, target_date
    )
    (
        all_stocks,
        pass_df,
        bullish_df,
        rejected_stage2_df,
        paper_watchlist,
    ) = build_analysis(
        target, history, symbols, technical, target_date
    )

    # Add planned Entry/SL/Target levels for the 20 highest-ranked stocks.
    # These are conditional planning levels; status tells the user whether to
    # wait for breakout, watch the range, or wait for a retest.
    all_stocks, top20_entry_plan = build_top20_entry_plan(all_stocks, target_date)

    # Keep downstream ranking-based sheets consistent with the updated plan.
    pass_df = all_stocks[all_stocks["DELIVERY_VOLUME_FILTER"]].copy()
    bullish_df = all_stocks[all_stocks["BULLISH_CONFIRMATION"]].copy()
    readiness_order = {
        "BREAKOUT - PAPER ENTRY REVIEW": 0,
        "NEAR RESISTANCE - WAIT": 1,
        "BULLISH - WAIT FOR BREAKOUT": 2,
    }
    bullish_df["_READINESS_ORDER"] = bullish_df["PAPER_ENTRY_READINESS"].map(readiness_order)
    bullish_df = bullish_df.sort_values(
        ["_READINESS_ORDER", "SWING_SCORE", "DELIVERY_RATIO", "VOLUME_RATIO"],
        ascending=[True, False, False, False]
    ).drop(columns=["_READINESS_ORDER"])
    rejected_stage2_df = pass_df[~pass_df["BULLISH_CONFIRMATION"]].copy()
    paper_watchlist = bullish_df.head(10).copy()

    # Defensive final universe filter: every delivery-history output sheet
    # must contain Nifty 200 symbols only.
    history = history[history["SYMBOL"].isin(symbols)].copy()
    ohlc_history = ohlc_history[ohlc_history["SYMBOL"].isin(symbols)].copy()
    if history["SYMBOL"].nunique() > len(symbols):
        raise RuntimeError("Unexpected non-Nifty 200 symbol found in delivery history")

    # Detailed history matrices.
    daily_history = history.copy()
    delivery_matrix = daily_history.pivot(
        index="SYMBOL", columns="TRADE_DATE", values="DELIV_QTY"
    )
    volume_matrix = daily_history.pivot(
        index="SYMBOL", columns="TRADE_DATE", values="TTL_TRD_QNTY"
    )
    delivery_matrix.columns = [pd.Timestamp(c).strftime("%d-%b-%Y") for c in delivery_matrix.columns]
    volume_matrix.columns = [pd.Timestamp(c).strftime("%d-%b-%Y") for c in volume_matrix.columns]

    date_audit = pd.DataFrame({
        "SESSION_NUMBER_NEWEST_FIRST": range(1, len(selected_dates) + 1),
        "VERIFIED_TRADE_DATE": [pd.Timestamp(d).date().isoformat() for d in selected_dates],
        "UNIQUE_SYMBOLS_IN_HISTORY": [
            int(history.loc[history["TRADE_DATE"] == d, "SYMBOL"].nunique())
            for d in selected_dates
        ],
    })

    methodology = pd.DataFrame([
        {"FIELD": "PRICE_CHANGE_PCT", "DEFINITION": "((CLOSE_PRICE - PREV_CLOSE) / PREV_CLOSE) * 100; target-day NSE bhavcopy"},
        {"FIELD": "TECHNICAL_TREND", "DEFINITION": "Bullish when YF_CLOSE > EMA20 > EMA50; bearish when YF_CLOSE < EMA20 < EMA50; otherwise mixed"},
        {"FIELD": "HISTORY_UNIVERSE", "DEFINITION": "Daily delivery history and its pivot sheets are restricted to current Nifty 200 constituents"},
        {"FIELD": "SCORING", "DEFINITION": "V3 scoring weights and thresholds are unchanged; new descriptive fields do not affect score"},
        {"FIELD": "IMPORTANT", "DEFINITION": "A high score is a screening result, not an automatic buy signal. Validate chart structure, risk/reward and market conditions."},
    ])

    methodology = pd.DataFrame([
        {"STAGE": "Stage 1", "RULE": "V3.1 delivery/volume filter", "CRITERIA": "20 valid history sessions; delivery % > 50%; delivery ratio >= 1.5x; volume ratio >= 1.5x; traded value >= ₹10 crore"},
        {"STAGE": "Stage 2", "RULE": "Bullish confirmation", "CRITERIA": "Stage 1 pass AND Close > EMA20 > EMA50; RSI14 between 50 and 70; volume ratio >= 1.5x; delivery % > 50%; delivery ratio >= 1.5x; valid technical and delivery history"},
        {"STAGE": "Entry readiness", "RULE": "Breakout classification", "CRITERIA": "BREAKOUT = review paper entry; NEAR RESISTANCE = wait; NO BREAKOUT = wait for breakout. Stage 2 pass is not an entry signal."},
        {"STAGE": "Top 20 entry plan", "RULE": "Planned levels", "CRITERIA": "For the top 20 by SWING_RANK: entry range = 20-session resistance to 1% above resistance; stop-loss = 2% below entry-range midpoint; target = 4% above midpoint. Status distinguishes wait for breakout, watch range, and wait for retest. Levels are planning references, not buy signals."},
        {"STAGE": "Ranking", "RULE": "Original swing score", "CRITERIA": "V3.1 scoring weights are unchanged. Stage 2 watchlist prioritizes breakout readiness, then score and participation ratios."},
        {"STAGE": "Data download", "RULE": "Automatic latest Bhavcopy", "CRITERIA": "Searches backwards from the computer local date, downloads the latest valid NSE Full Bhavcopy, verifies internal DATE1, required price fields and Nifty 200 coverage. No manually downloaded target CSV is required."},
        {"STAGE": "Limitations", "RULE": "Universe", "CRITERIA": "Uses current Nifty 200 constituents, not historical point-in-time membership."},
        {"STAGE": "Warning", "RULE": "Decision support", "CRITERIA": "This workbook is for screening and paper trading. Confirm chart levels, liquidity, risk/reward and market conditions before any decision."},
    ])

    paper_rules = pd.DataFrame([
        {"PARAMETER": "Data input", "VALUE": "Automatic NSE Full Bhavcopy download; no manual sec_bhavdata_full_DDMMYYYY.csv required"},
        {"PARAMETER": "Mode", "VALUE": "Paper trading only for the first month"},
        {"PARAMETER": "Notional capital", "VALUE": "₹20,000"},
        {"PARAMETER": "Target", "VALUE": "4%"},
        {"PARAMETER": "Stop-loss", "VALUE": "2%"},
        {"PARAMETER": "Maximum holding period", "VALUE": "7 trading sessions"},
        {"PARAMETER": "Candidates", "VALUE": "Top 20 ranked stocks receive planned Entry/SL/Target levels; Top10_Paper_Watchlist remains limited to up to 10 Stage 2-confirmed stocks."},
        {"PARAMETER": "Entry rule", "VALUE": "Only confirmed breakouts receive planned levels. Entry range = prior 20-session resistance to 1% above it. If the close is above this range, wait for a retest; if no breakout, wait."},
        {"PARAMETER": "Stop-loss calculation", "VALUE": "2% below the midpoint of the planned entry range."},
        {"PARAMETER": "Target calculation", "VALUE": "4% above the midpoint of the planned entry range. Recalculate from actual paper fill if entry differs."},
        {"PARAMETER": "Position sizing", "VALUE": "At ₹20,000 total capital, a 2% stop corresponds to ₹400 gross risk only if the entire amount is deployed; account for gaps, slippage and costs."},
    ])

    # Workbook output.
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        all_stocks.to_excel(writer, sheet_name="Swing_Ranking", index=False)
        top20_entry_plan.to_excel(writer, sheet_name="Top20_Entry_Plan", index=False)
        pass_df.to_excel(writer, sheet_name="Delivery_Volume_Pass", index=False)
        bullish_df.to_excel(writer, sheet_name="Stage2_Bullish_Confirmed", index=False)
        rejected_stage2_df.to_excel(writer, sheet_name="Stage2_Rejected", index=False)
        paper_watchlist.to_excel(writer, sheet_name="Top10_Paper_Watchlist", index=False)
        all_stocks.to_excel(writer, sheet_name="All_Nifty200_Stocks", index=False)
        daily_history.to_excel(writer, sheet_name="Daily_Delivery_History", index=False)
        ohlc_history.to_excel(writer, sheet_name="Daily_OHLC_History", index=False)
        delivery_matrix.to_excel(writer, sheet_name="Delivery_20D")
        volume_matrix.to_excel(writer, sheet_name="Volume_20D")
        date_audit.to_excel(writer, sheet_name="Verified_Date_Audit", index=False)
        download_diagnostics.to_excel(writer, sheet_name="NSE_Download_Diagnostics", index=False)
        technical_issues.to_excel(writer, sheet_name="Technical_Data_Issues", index=False)
        constituents.to_excel(writer, sheet_name="Nifty200_Constituents", index=False)
        methodology.to_excel(writer, sheet_name="Field_Guide", index=False)
        paper_rules.to_excel(writer, sheet_name="Paper_Trading_Rules", index=False)

        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for column_cells in ws.columns:
                max_len = max(
                    (len(str(cell.value)) for cell in column_cells if cell.value is not None),
                    default=10
                )
                ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_len + 2, 12), 32)

    print("\nCompleted successfully.")
    print(f"Output workbook: {OUTPUT_FILE}")
    print(f"Ranked stocks: {len(all_stocks)}")
    print(f"Stage 1 delivery/volume filter pass: {len(pass_df)}")
    print(f"Stage 2 bullish confirmation pass: {len(bullish_df)}")
    print(f"Top 20 entry plan rows: {len(top20_entry_plan)}")
    print(f"Top 10 paper watchlist rows: {len(paper_watchlist)}")
    print("\nImportant: ranking is a screening aid, not an automatic buy signal.")


if __name__ == "__main__":
    main()
