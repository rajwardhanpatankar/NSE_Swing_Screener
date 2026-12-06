"""
NSE Nifty 200 Swing Screener - Version 2
Adds EMA20, EMA50, RSI14, recent resistance, breakout status and a
transparent swing-trading score to the delivery/volume analysis.

Input:
  - Place the target NSE Full Bhavcopy CSV in this folder.
  - The script automatically selects the newest sec_bhavdata_full*.csv file.

Install once:
  python -m pip install pandas requests openpyxl yfinance

Run:
  python nse_nifty200_swing_screener_v2.py

Notes:
  - Delivery/volume history comes from NSE Full Bhavcopy archives.
  - Technical OHLC history comes from Yahoo Finance via yfinance.
  - Current Nifty 200 constituents are used (not historical point-in-time membership).
  - A high score is a screening result, not a buy/sell recommendation.
"""

from __future__ import annotations

import io
import time
import warnings
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
import yfinance as yf

warnings.filterwarnings("ignore", category=FutureWarning)

BASE_DIR = Path(__file__).resolve().parent
NIFTY200_URL = "https://www.niftyindices.com/IndexConstituent/ind_nifty200list.csv"
NSE_ARCHIVE_URL = "https://nsearchives.nseindia.com/products/content/sec_bhavdata_full_{date}.csv"

DELIVERY_LOOKBACK_SESSIONS = 20
TECHNICAL_LOOKBACK_DAYS = 180
RESISTANCE_LOOKBACK = 20
MIN_TURNOVER_CRORE = 10.0

OUTPUT_FILE = BASE_DIR / "NSE_Nifty200_Swing_Analysis_v2.xlsx"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36"
)


def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip().upper() for c in df.columns]
    return df


def normalize_symbols(values) -> set[str]:
    return {
        str(v).strip().upper()
        for v in values
        if pd.notna(v) and str(v).strip()
    }


def parse_nse_date(series: pd.Series) -> pd.Series:
    # NSE Full Bhavcopy commonly uses values such as 04-Dec-2026.
    return pd.to_datetime(series.astype(str).str.strip(), dayfirst=True, errors="coerce")


def read_target_bhavcopy() -> tuple[pd.DataFrame, pd.Timestamp, Path]:
    candidates = [
        p for p in BASE_DIR.glob("sec_bhavdata_full*.csv")
        if p.is_file() and OUTPUT_FILE.name not in p.name
    ]
    if not candidates:
        raise FileNotFoundError(
            "No sec_bhavdata_full*.csv found. Download the NSE Full Bhavcopy "
            "CSV, place it in this folder, and run again."
        )

    target_path = max(candidates, key=lambda p: p.stat().st_mtime)
    df = clean_columns(pd.read_csv(target_path))
    required = {
        "SYMBOL", "SERIES", "DATE1", "OPEN_PRICE", "HIGH_PRICE",
        "LOW_PRICE", "CLOSE_PRICE", "PREV_CLOSE", "TTL_TRD_QNTY",
        "TURNOVER_LACS", "DELIV_QTY", "DELIV_PER"
    }
    missing = required - set(df.columns)
    if missing:
        raise ValueError(
            f"Input file is missing columns: {', '.join(sorted(missing))}. "
            "Please use NSE 'Full Bhavcopy' (not price/volume or market activity report)."
        )

    df["TRADE_DATE"] = parse_nse_date(df["DATE1"])
    dates = df["TRADE_DATE"].dropna().dt.normalize().unique()
    if len(dates) != 1:
        raise ValueError(
            f"Expected one trading date in the target CSV, found {len(dates)}. "
            "Keep only one day's Full Bhavcopy in the input file."
        )
    target_date = pd.Timestamp(dates[0]).normalize()

    numeric_cols = [
        "OPEN_PRICE", "HIGH_PRICE", "LOW_PRICE", "CLOSE_PRICE", "PREV_CLOSE",
        "TTL_TRD_QNTY", "TURNOVER_LACS", "DELIV_QTY", "DELIV_PER"
    ]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df["SYMBOL"] = df["SYMBOL"].astype(str).str.strip().str.upper()
    df["SERIES"] = df["SERIES"].astype(str).str.strip().str.upper()
    df = df[(df["SERIES"] == "EQ") & df["SYMBOL"].ne("")].copy()
    return df, target_date, target_path


def get_nifty200_symbols(session: requests.Session) -> set[str]:
    response = session.get(NIFTY200_URL, timeout=30)
    response.raise_for_status()
    constituents = pd.read_csv(io.BytesIO(response.content))
    constituents = clean_columns(constituents)
    if "SYMBOL" not in constituents.columns:
        raise ValueError("Could not find SYMBOL column in Nifty 200 constituents file.")
    symbols = normalize_symbols(constituents["SYMBOL"])
    if not symbols:
        raise ValueError("Nifty 200 constituents download returned no symbols.")
    return symbols


def fetch_nse_bhavcopy(session: requests.Session, date: pd.Timestamp) -> pd.DataFrame | None:
    date_text = date.strftime("%d%m%Y")
    url = NSE_ARCHIVE_URL.format(date=date_text)
    try:
        response = session.get(url, timeout=20)
        if response.status_code != 200 or not response.text.strip():
            return None
        if "SYMBOL" not in response.text[:1000].upper():
            return None
        df = clean_columns(pd.read_csv(io.StringIO(response.text)))
        required = {"SYMBOL", "SERIES", "DELIV_QTY", "DELIV_PER", "TTL_TRD_QNTY", "TURNOVER_LACS"}
        if not required.issubset(df.columns):
            return None
        df["SYMBOL"] = df["SYMBOL"].astype(str).str.strip().str.upper()
        df["SERIES"] = df["SERIES"].astype(str).str.strip().str.upper()
        for col in ["DELIV_QTY", "DELIV_PER", "TTL_TRD_QNTY", "TURNOVER_LACS"]:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        df = df[df["SERIES"] == "EQ"].copy()
        df["TRADE_DATE"] = date.normalize()
        return df
    except Exception:
        return None


def collect_delivery_history(
    session: requests.Session,
    target_date: pd.Timestamp,
    symbols: set[str],
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    history_rows = []
    downloaded_dates = []
    issues = []

    # Search backwards through calendar days until 20 valid NSE sessions are found.
    day = target_date - pd.Timedelta(days=1)
    calendar_days_checked = 0
    while len(downloaded_dates) < DELIVERY_LOOKBACK_SESSIONS and calendar_days_checked < 75:
        frame = fetch_nse_bhavcopy(session, day)
        if frame is not None and not frame.empty:
            frame = frame[frame["SYMBOL"].isin(symbols)].copy()
            if frame["SYMBOL"].nunique() >= 150:
                history_rows.append(frame)
                downloaded_dates.append(day.normalize())
            else:
                issues.append({"DATE": day.date(), "ISSUE": "Downloaded file had fewer than 150 Nifty 200 symbols"})
        else:
            # Weekends and holidays are expected; keep a compact diagnostic log.
            if day.weekday() < 5:
                issues.append({"DATE": day.date(), "ISSUE": "Archive unavailable or download failed"})
        day -= pd.Timedelta(days=1)
        calendar_days_checked += 1
        time.sleep(0.15)

    if len(downloaded_dates) < DELIVERY_LOOKBACK_SESSIONS:
        raise RuntimeError(
            f"Only {len(downloaded_dates)} valid historical NSE sessions downloaded; "
            f"{DELIVERY_LOOKBACK_SESSIONS} are required. Check internet/NSE archive access "
            "and try again later."
        )

    history = pd.concat(history_rows, ignore_index=True)
    history = history[history["SYMBOL"].isin(symbols)].copy()
    history = history.sort_values(["SYMBOL", "TRADE_DATE"])
    history = history.drop_duplicates(["SYMBOL", "TRADE_DATE"], keep="last")

    downloaded = pd.DataFrame({"DATE": sorted(downloaded_dates)})
    issue_df = pd.DataFrame(issues, columns=["DATE", "ISSUE"])
    return history, downloaded, issue_df


def calculate_delivery_metrics(
    target: pd.DataFrame,
    history: pd.DataFrame,
    symbols: set[str],
) -> pd.DataFrame:
    hist = history.copy()
    for col in ["DELIV_QTY", "TTL_TRD_QNTY"]:
        hist[col] = pd.to_numeric(hist[col], errors="coerce")

    avg = hist.groupby("SYMBOL").agg(
        AVG_DELIVERY_QTY_20D=("DELIV_QTY", "mean"),
        AVG_VOLUME_20D=("TTL_TRD_QNTY", "mean"),
        VALID_DELIVERY_DAYS=("DELIV_QTY", "count"),
        VALID_VOLUME_DAYS=("TTL_TRD_QNTY", "count"),
    ).reset_index()

    current = target[target["SYMBOL"].isin(symbols)].copy()
    current["VALUE_CR"] = current["TURNOVER_LACS"] / 100.0
    result = current.merge(avg, on="SYMBOL", how="left")
    result["DELIVERY_RATIO"] = result["DELIV_QTY"] / result["AVG_DELIVERY_QTY_20D"]
    result["VOLUME_RATIO"] = result["TTL_TRD_QNTY"] / result["AVG_VOLUME_20D"]
    result["DELIVERY_HISTORY_STATUS"] = result.apply(
        lambda r: "VALID" if r["VALID_DELIVERY_DAYS"] == DELIVERY_LOOKBACK_SESSIONS
        and r["VALID_VOLUME_DAYS"] == DELIVERY_LOOKBACK_SESSIONS else "INCOMPLETE",
        axis=1,
    )
    return result


def download_technical_history(
    symbols: set[str],
    target_date: pd.Timestamp,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    start = (target_date - pd.Timedelta(days=TECHNICAL_LOOKBACK_DAYS)).strftime("%Y-%m-%d")
    end = (target_date + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
    all_frames = []
    failures = []

    for symbol in sorted(symbols):
        ticker = f"{symbol}.NS"
        try:
            data = yf.download(
                ticker,
                start=start,
                end=end,
                interval="1d",
                auto_adjust=False,
                progress=False,
                threads=False,
                timeout=20,
            )
            if data is None or data.empty:
                failures.append({"SYMBOL": symbol, "ISSUE": "No Yahoo Finance OHLC data"})
                continue

            # yfinance may return MultiIndex columns even for a single ticker.
            if isinstance(data.columns, pd.MultiIndex):
                data.columns = data.columns.get_level_values(0)

            needed = {"Open", "High", "Low", "Close", "Volume"}
            if not needed.issubset(set(data.columns)):
                failures.append({"SYMBOL": symbol, "ISSUE": "OHLC columns missing"})
                continue

            frame = data[["Open", "High", "Low", "Close", "Volume"]].copy()
            frame = frame.rename(columns={
                "Open": "OPEN", "High": "HIGH", "Low": "LOW",
                "Close": "CLOSE", "Volume": "YF_VOLUME"
            })
            frame.index = pd.to_datetime(frame.index).tz_localize(None).normalize()
            frame["SYMBOL"] = symbol
            frame = frame[frame.index <= target_date]
            if not frame.empty:
                all_frames.append(frame.reset_index(names="TRADE_DATE"))
            else:
                failures.append({"SYMBOL": symbol, "ISSUE": "No OHLC row on or before target date"})
        except Exception as exc:
            failures.append({"SYMBOL": symbol, "ISSUE": str(exc)[:180]})
        time.sleep(0.05)

    if all_frames:
        technical = pd.concat(all_frames, ignore_index=True)
    else:
        technical = pd.DataFrame(
            columns=["TRADE_DATE", "OPEN", "HIGH", "LOW", "CLOSE", "YF_VOLUME", "SYMBOL"]
        )
    return technical, pd.DataFrame(failures, columns=["SYMBOL", "ISSUE"])


def rsi_wilder(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    gain = delta.clip(lower=0)
    loss = -delta.clip(upper=0)
    avg_gain = gain.ewm(alpha=1 / period, min_periods=period, adjust=False).mean()
    avg_loss = loss.ewm(alpha=1 / period, min_periods=period, adjust=False).mean()
    rs = avg_gain / avg_loss.replace(0, pd.NA)
    rsi = 100 - (100 / (1 + rs))
    rsi = rsi.mask((avg_loss == 0) & (avg_gain > 0), 100)
    rsi = rsi.mask((avg_gain == 0) & (avg_loss > 0), 0)
    return rsi


def build_technical_indicators(technical: pd.DataFrame, target_date: pd.Timestamp) -> pd.DataFrame:
    output = []
    if technical.empty:
        return pd.DataFrame(columns=[
            "SYMBOL", "TECH_DATE", "TECH_CLOSE", "EMA20", "EMA50", "RSI14",
            "RECENT_RESISTANCE_20D", "BREAKOUT_STATUS", "PRICE_VS_EMA20_PCT",
            "PRICE_VS_EMA50_PCT", "TECH_DATA_STATUS"
        ])

    for symbol, group in technical.groupby("SYMBOL"):
        g = group.sort_values("TRADE_DATE").copy()
        g["EMA20"] = g["CLOSE"].ewm(span=20, adjust=False, min_periods=20).mean()
        g["EMA50"] = g["CLOSE"].ewm(span=50, adjust=False, min_periods=50).mean()
        g["RSI14"] = rsi_wilder(g["CLOSE"], 14)

        # Resistance is the highest high in the previous 20 completed sessions,
        # excluding the target session itself to avoid look-ahead bias.
        prior = g[g["TRADE_DATE"] < target_date].tail(RESISTANCE_LOOKBACK)
        current = g[g["TRADE_DATE"] == target_date]
        if current.empty:
            output.append({
                "SYMBOL": symbol, "TECH_DATE": pd.NaT, "TECH_CLOSE": pd.NA,
                "EMA20": pd.NA, "EMA50": pd.NA, "RSI14": pd.NA,
                "RECENT_RESISTANCE_20D": prior["HIGH"].max() if len(prior) else pd.NA,
                "BREAKOUT_STATUS": "NO TARGET-DATE DATA",
                "PRICE_VS_EMA20_PCT": pd.NA, "PRICE_VS_EMA50_PCT": pd.NA,
                "TECH_DATA_STATUS": "NO TARGET-DATE DATA"
            })
            continue

        row = current.iloc[-1]
        resistance = prior["HIGH"].max() if len(prior) >= RESISTANCE_LOOKBACK else pd.NA
        close = row["CLOSE"]
        ema20, ema50, rsi = row["EMA20"], row["EMA50"], row["RSI14"]

        if pd.isna(resistance):
            breakout = "INSUFFICIENT HISTORY"
        elif close > resistance:
            breakout = "BREAKOUT"
        elif close >= resistance * 0.98:
            breakout = "NEAR RESISTANCE"
        else:
            breakout = "NO BREAKOUT"

        output.append({
            "SYMBOL": symbol,
            "TECH_DATE": row["TRADE_DATE"],
            "TECH_CLOSE": close,
            "EMA20": ema20,
            "EMA50": ema50,
            "RSI14": rsi,
            "RECENT_RESISTANCE_20D": resistance,
            "BREAKOUT_STATUS": breakout,
            "PRICE_VS_EMA20_PCT": ((close / ema20) - 1) * 100 if pd.notna(ema20) and ema20 else pd.NA,
            "PRICE_VS_EMA50_PCT": ((close / ema50) - 1) * 100 if pd.notna(ema50) and ema50 else pd.NA,
            "TECH_DATA_STATUS": "VALID" if pd.notna(ema50) and pd.notna(rsi) else "INSUFFICIENT HISTORY"
        })

    return pd.DataFrame(output)


def add_ranking(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()

    # Transparent 100-point heuristic. Missing data earns no points.
    out["SCORE_TREND"] = 0
    out["SCORE_RSI"] = 0
    out["SCORE_BREAKOUT"] = 0
    out["SCORE_VOLUME"] = 0
    out["SCORE_DELIVERY"] = 0

    trend_ok = (out["TECH_CLOSE"] > out["EMA20"]) & (out["EMA20"] > out["EMA50"])
    out.loc[trend_ok.fillna(False), "SCORE_TREND"] = 30

    rsi_ok = out["RSI14"].between(50, 70, inclusive="both")
    out.loc[rsi_ok.fillna(False), "SCORE_RSI"] = 15
    # A milder partial score for positive momentum that is not yet overbought.
    rsi_partial = out["RSI14"].between(45, 50, inclusive="left")
    out.loc[rsi_partial.fillna(False), "SCORE_RSI"] = 8

    out.loc[out["BREAKOUT_STATUS"].eq("BREAKOUT"), "SCORE_BREAKOUT"] = 25
    out.loc[out["BREAKOUT_STATUS"].eq("NEAR RESISTANCE"), "SCORE_BREAKOUT"] = 12

    out.loc[out["VOLUME_RATIO"] >= 1.5, "SCORE_VOLUME"] = 15
    out.loc[(out["VOLUME_RATIO"] >= 1.2) & (out["VOLUME_RATIO"] < 1.5), "SCORE_VOLUME"] = 8

    delivery_ok = (out["DELIV_PER"] > 50) & (out["DELIVERY_RATIO"] >= 1.5)
    out.loc[delivery_ok.fillna(False), "SCORE_DELIVERY"] = 15
    delivery_partial = (out["DELIV_PER"] > 50) | (out["DELIVERY_RATIO"] >= 1.5)
    out.loc[delivery_partial.fillna(False) & ~delivery_ok.fillna(False), "SCORE_DELIVERY"] = 7

    score_cols = [
        "SCORE_TREND", "SCORE_RSI", "SCORE_BREAKOUT",
        "SCORE_VOLUME", "SCORE_DELIVERY"
    ]
    out["SWING_SCORE"] = out[score_cols].sum(axis=1)
    out["SWING_RANK"] = out["SWING_SCORE"].rank(method="min", ascending=False).astype("Int64")

    out["RANKING_CATEGORY"] = pd.cut(
        out["SWING_SCORE"],
        bins=[-1, 29, 49, 69, 84, 100],
        labels=["LOW PRIORITY", "WATCH", "GOOD SETUP", "STRONG SETUP", "TOP SETUP"],
    ).astype("string")

    # Preserve the earlier liquidity/activity filters as a separate flag.
    out["DELIVERY_VOLUME_FILTER_PASS"] = (
        (out["DELIV_PER"] > 50)
        & (out["VALUE_CR"] >= MIN_TURNOVER_CRORE)
        & (out["DELIVERY_RATIO"] > 1.5)
        & (out["VOLUME_RATIO"] > 1.5)
    )
    out["FINAL_WATCHLIST_STATUS"] = out.apply(
        lambda r: "TOP FILTER + TECHNICAL" if bool(r["DELIVERY_VOLUME_FILTER_PASS"]) and r["SWING_SCORE"] >= 50
        else ("TECHNICAL WATCH" if r["SWING_SCORE"] >= 50 else "REVIEW / WAIT"),
        axis=1,
    )
    return out.sort_values(
        ["SWING_SCORE", "DELIVERY_VOLUME_FILTER_PASS", "VALUE_CR"],
        ascending=[False, False, False],
        na_position="last",
    )


def main() -> None:
    print("=" * 72)
    print("NSE NIFTY 200 SWING SCREENER - VERSION 2")
    print("=" * 72)

    target, target_date, input_path = read_target_bhavcopy()
    print(f"Target bhavcopy : {input_path.name}")
    print(f"Target date     : {target_date.date()}")

    session = requests.Session()
    session.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "text/csv,application/json,text/plain,*/*",
        "Referer": "https://www.nseindia.com/",
    })

    print("\nDownloading current Nifty 200 constituents...")
    symbols = get_nifty200_symbols(session)
    print(f"Nifty 200 symbols loaded: {len(symbols)}")

    target_nifty = target[target["SYMBOL"].isin(symbols)].copy()
    print("\nDownloading previous 20 valid NSE delivery/volume sessions...")
    delivery_history, downloaded_dates, download_issues = collect_delivery_history(
        session, target_date, symbols
    )
    print(f"Historical sessions downloaded: {len(downloaded_dates)}")

    print("\nCalculating delivery and volume metrics...")
    combined = calculate_delivery_metrics(target_nifty, delivery_history, symbols)

    print("\nDownloading daily OHLC history for EMA/RSI/resistance...")
    technical_history, technical_failures = download_technical_history(symbols, target_date)
    print(f"Symbols with OHLC rows: {technical_history['SYMBOL'].nunique() if not technical_history.empty else 0}")

    indicators = build_technical_indicators(technical_history, target_date)
    combined = combined.merge(indicators, on="SYMBOL", how="left")
    ranked = add_ranking(combined)

    # Keep the same core sheets from the first version, and add technical detail.
    history_export = delivery_history.copy()
    if not history_export.empty:
        history_export["VALUE_CR"] = history_export["TURNOVER_LACS"] / 100.0

    all_nifty = ranked.copy()
    screened = ranked[ranked["DELIVERY_VOLUME_FILTER_PASS"]].copy()

    technical_export = technical_history.copy()
    if not technical_export.empty:
        technical_export = technical_export.sort_values(["SYMBOL", "TRADE_DATE"])

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        ranked.to_excel(writer, sheet_name="Swing_Ranking", index=False)
        screened.to_excel(writer, sheet_name="Delivery_Volume_Pass", index=False)
        all_nifty.to_excel(writer, sheet_name="All_Nifty200_Stocks", index=False)
        history_export.to_excel(writer, sheet_name="Daily_Delivery_History", index=False)
        technical_export.to_excel(writer, sheet_name="Daily_OHLC_History", index=False)
        downloaded_dates.to_excel(writer, sheet_name="Downloaded_Dates", index=False)
        download_issues.to_excel(writer, sheet_name="NSE_Download_Issues", index=False)
        technical_failures.to_excel(writer, sheet_name="Technical_Data_Issues", index=False)

        # Make sheets readable and freeze the header row.
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)
            for column_cells in ws.columns:
                max_len = min(max(len(str(c.value)) if c.value is not None else 0 for c in column_cells) + 2, 32)
                ws.column_dimensions[column_cells[0].column_letter].width = max(11, max_len)

    print("\nCompleted successfully.")
    print(f"Excel output: {OUTPUT_FILE}")
    print("\nTop 10 ranked symbols:")
    display_cols = [
        "SWING_RANK", "SYMBOL", "CLOSE_PRICE", "DELIV_PER",
        "DELIVERY_RATIO", "VOLUME_RATIO", "EMA20", "EMA50",
        "RSI14", "RECENT_RESISTANCE_20D", "BREAKOUT_STATUS",
        "SWING_SCORE", "RANKING_CATEGORY"
    ]
    available = [c for c in display_cols if c in ranked.columns]
    print(ranked[available].head(10).to_string(index=False))


if __name__ == "__main__":
    main()
