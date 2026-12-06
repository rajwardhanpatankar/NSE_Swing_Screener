# NSE Nifty 200 Swing Screener — Version 3.3

**Release date:** 06 December 2026  
**Script:** `nse_nifty200_swing_screener_v3_3.py`  
**Output workbook:** `NSE_Nifty200_Swing_Analysis_v3_3.xlsx`

---

## 1. Version 3.3 summary

Version 3.3 removes the need to manually download and place the latest NSE Full Bhavcopy CSV in the project folder.

When the script runs, it:

1. Downloads the current Nifty 200 constituent list.
2. Searches the NSE archive backwards from the current India date to find the latest available valid Full Bhavcopy.
3. Validates the actual date inside the downloaded file using `DATE1`.
4. Downloads the previous 20 distinct, verified trading sessions for delivery and volume history.
5. Downloads daily OHLC history from Yahoo Finance for technical indicators.
6. Calculates delivery/volume metrics, technical indicators, swing score, ranking and screening stages.
7. Creates entry range, stop-loss and target planning levels for the 20 highest-ranked stocks.
8. Exports the Excel workbook with analysis, audit and methodology sheets.

**Manual `sec_bhavdata_full_DDMMYYYY.csv` input is not required in V3.3.**

## 2. Requirements

- Windows 10/11
- Python 3.10 or later recommended
- Internet connection
- Access to the NSE archive, Nifty Indices constituent CSV and Yahoo Finance data

Install the required packages:

```bash
python -m pip install --upgrade pandas requests openpyxl yfinance
```

## 3. Folder setup and execution

For example, keep the script in:

```text
C:\NSE_Swing_Screener\
    nse_nifty200_swing_screener_v3_3.py
```

Open the VS Code terminal in that folder and run:

```bash
python nse_nifty200_swing_screener_v3_3.py
```

The script downloads the data itself. No daily manual Bhavcopy download is needed.

Expected output:

```text
NSE_Nifty200_Swing_Analysis_v3_3.xlsx
```

## 4. Automatic NSE data download and validation

### 4.1 Latest available target-day Bhavcopy

The script uses the India timezone (`Asia/Kolkata`) to get the current date. It searches backwards for up to **30 calendar days**, skipping Saturdays and Sundays.

For each attempted date, it requests the NSE archive file using this naming pattern:

```text
https://nsearchives.nseindia.com/products/content/sec_bhavdata_full_DDMMYYYY.csv
```

A target-day file is accepted only when:

- The HTTP response is successful.
- The CSV can be parsed.
- It contains exactly one valid internal `DATE1`.
- The internal `DATE1` matches the requested archive date.
- Required delivery/volume fields are present.
- Required price fields `PREV_CLOSE` and `CLOSE_PRICE` are present.
- At least 150 current Nifty 200 symbols are present in the target data.

The script does not use a local old CSV as a fallback. If no valid target file is found within the 30-day search window, it stops and writes:

```text
NSE_Latest_Bhavcopy_Search_Diagnostics.csv
```

This diagnostic CSV records the dates attempted and the reasons files were rejected.

### 4.2 Previous 20 historical sessions

After selecting the target date, the script searches backwards from the previous calendar day for the prior **20 distinct valid NSE trading sessions**.

- It searches up to 90 calendar days.
- Weekends are skipped.
- Every downloaded archive is checked against its internal `DATE1`.
- Duplicate dates and invalid downloads are rejected.
- Only current Nifty 200 constituent symbols are retained in the stored history.
- Each stock's 20-session history is checked; incomplete observations are not silently treated as zero.

The target day is separate from the previous 20-session history used for average delivery and volume calculations.

### 4.3 Technical OHLC data

For each current Nifty 200 symbol, the script downloads daily OHLCV data from Yahoo Finance (`SYMBOL.NS`) for the period beginning 180 calendar days before the target date and ending on the target date.

It calculates:

- EMA20
- EMA50
- RSI14
- 20-session resistance, based on the highest `HIGH` in the 20 sessions before the target session
- Breakout status

The technical data is sourced from Yahoo Finance, not from the NSE delivery Bhavcopy. Missing or failed Yahoo Finance downloads are recorded in `Technical_Data_Issues`.

## 5. Screening methodology

### Stage 1 — Delivery and volume filter

A stock passes Stage 1 when all the following conditions are met:

| Metric | Condition |
|---|---:|
| Valid delivery/volume history | 20 distinct sessions |
| Delivery percentage | Greater than 50% |
| Delivery ratio | At least 1.5x |
| Volume ratio | At least 1.5x |
| Daily traded value | At least ₹10 crore |

Definitions:

- **Delivery ratio** = latest target-day delivery quantity ÷ average delivery quantity over the previous 20 sessions.
- **Volume ratio** = latest target-day traded quantity ÷ average traded quantity over the previous 20 sessions.
- **Traded value (₹ crore)** = `TURNOVER_LACS / 100`.

### Stage 2 — Bullish confirmation

A stock passes Stage 2 only if it passes Stage 1 and all these checks:

- Latest technical close > EMA20 > EMA50.
- RSI14 is between 50 and 70, inclusive.
- Volume ratio is at least 1.5x.
- Delivery percentage is greater than 50%.
- Delivery ratio is at least 1.5x.
- Delivery history and technical history are valid.

Breakout readiness is displayed separately. A Stage 2 pass is not, by itself, an entry signal.

### Swing score and ranking

The existing 0–100 scoring model is retained:

| Component | Maximum points |
|---|---:|
| Trend / EMA structure | 30 |
| RSI14 | 15 |
| Breakout proximity/status | 25 |
| Volume ratio | 15 |
| Delivery participation | 15 |
| **Total** | **100** |

The score is a screening aid, not a prediction or buy/sell signal. Incomplete delivery history receives a 15-point penalty. Stocks are ranked by score, with delivery/volume filter status and traded value used as sort tie-breakers.

## 6. Top 20 entry, stop-loss and target plan

V3.3 creates a dedicated `Top20_Entry_Plan` sheet for the **20 highest-ranked stocks by `SWING_RANK`**.

The planned levels are calculated as follows:

- **Entry range lower bound** = 20-session resistance.
- **Entry range upper bound** = 20-session resistance × 1.01.
- **Reference entry** = midpoint of the entry range.
- **Stop-loss** = reference entry × 0.98 (2% below midpoint).
- **Target** = reference entry × 1.04 (4% above midpoint).

The workbook also includes `ENTRY_PLAN_STATUS`:

| Status | Meaning |
|---|---|
| `WAIT - breakout above entry range` | Target-day close is below the planned entry range. |
| `WATCH - price inside entry range; confirm close/volume` | Target-day close is within the planned range. It still needs confirmation. |
| `WAIT - price above range; look for retest` | Target-day close is above the range; avoid chasing and watch for a retest. |
| `LEVEL DATA UNAVAILABLE` | Resistance or target-day close is unavailable or invalid. |

The Top 20 plan calculates reference levels for ranking purposes even if a stock has not passed Stage 2. Therefore, the presence of Entry Range, SL and Target values **does not mean the stock is a confirmed trade**. Check `ENTRY_PLAN_STATUS`, Stage 2 confirmation, chart structure, liquidity and market conditions before considering even a paper entry.

The main `Swing_Ranking` sheet also contains the Top 20 plan columns for those ranked stocks.

## 7. Paper-trading rules included in the workbook

The workbook's `Paper_Trading_Rules` sheet records the current practice assumptions:

- First month: paper trading only.
- Notional capital: ₹20,000.
- Planned target: 4%.
- Planned stop-loss: 2%.
- Maximum holding period: 7 trading sessions.
- Top 20 ranked stocks: receive planned entry/SL/target levels.
- `Top10_Paper_Watchlist`: up to 10 Stage 2-confirmed stocks, not necessarily 10.

Recalculate stop-loss and target from the actual paper fill if the fill differs from the reference entry. Gaps, slippage, brokerage, taxes and other costs can change realized risk and return. A 2% planned stop does not guarantee a maximum 2% loss.

## 8. Excel workbook sheets

| Sheet | Contents |
|---|---|
| `Swing_Ranking` | All Nifty 200 stocks, score, rank, filters, technical indicators and Top 20 plan columns |
| `Top20_Entry_Plan` | Top 20 ranked stocks with entry range, SL, target, status and reference entry |
| `Delivery_Volume_Pass` | Stage 1 delivery/volume filter passers |
| `Stage2_Bullish_Confirmed` | Stocks passing Stage 1 and Stage 2 |
| `Stage2_Rejected` | Stage 1 passers that failed one or more Stage 2 checks |
| `Top10_Paper_Watchlist` | Up to 10 Stage 2-confirmed stocks, prioritized by breakout readiness and score |
| `All_Nifty200_Stocks` | Full stock analysis |
| `Daily_Delivery_History` | Historical delivery and volume rows |
| `Daily_OHLC_History` | Yahoo Finance daily OHLCV history |
| `Delivery_20D` | Delivery quantity matrix for the selected 20 sessions |
| `Volume_20D` | Traded quantity matrix for the selected 20 sessions |
| `Verified_Date_Audit` | The 20 verified historical session dates and symbol counts |
| `NSE_Download_Diagnostics` | Target-day and historical NSE archive download attempts and validation results |
| `Technical_Data_Issues` | Yahoo Finance download or technical-data issues |
| `Nifty200_Constituents` | Current Nifty 200 constituent list used for the run |
| `Field_Guide` | Screening rules and methodology |
| `Paper_Trading_Rules` | Paper-trading assumptions and planned level formulas |

## 9. Important limitations and safeguards

1. **NSE availability:** NSE archive access may fail, be delayed, or be rate-limited. If a valid target-day file cannot be found, the script stops rather than using stale local data.
2. **Latest published session:** The latest available archive date may be the previous trading day if today's market is still open, the market is closed, or the Bhavcopy has not yet been published.
3. **Historical coverage:** The script requires 20 distinct verified historical sessions within 90 calendar days. If it cannot collect them, it stops.
4. **Current constituents:** The historical calculations are restricted to the current Nifty 200 constituent list. This is not a point-in-time historical constituent universe.
5. **Technical-data provider:** EMA, RSI and resistance depend on Yahoo Finance data. Check `Technical_Data_Issues` and confirm important chart levels independently.
6. **No automatic trading:** The script only screens and creates planning levels. It does not place orders or provide guaranteed entry signals.
7. **Paper-trading first:** Use the planned levels for observation and paper trading before considering any real-money use.

---

## 10. Version 3.3 change log

### Added in V3.3

- Removed the manual target Bhavcopy file requirement.
- Added automatic latest available NSE Full Bhavcopy discovery.
- Added India timezone-aware target-date search.
- Added internal `DATE1` verification for the latest target file.
- Added target-day required price-column validation.
- Added current Nifty 200 target-data coverage validation (minimum 150 symbols).
- Added target-day archive diagnostics to `NSE_Download_Diagnostics` in the workbook.
- Added a standalone `NSE_Latest_Bhavcopy_Search_Diagnostics.csv` when latest-target discovery fails.
- Retained automatic collection of the previous 20 distinct, verified delivery/volume sessions.
- Retained Yahoo Finance technical data and indicators.
- Retained Stage 1 and Stage 2 screening, scoring and ranking.
- Retained the Top 20 entry range, stop-loss, target and entry-plan status.
- Retained the Top 10 Stage 2 paper watchlist.
- Updated output workbook name to `NSE_Nifty200_Swing_Analysis_v3_3.xlsx`.

### Retained from earlier versions

- NSE archive internal-date validation.
- Duplicate/stale date rejection.
- Unique 20-session history validation.
- Per-stock history completeness checks.
- Delivery/volume analysis and technical indicators.
- Swing scoring, ranking and paper-trading methodology.

**End of Version 3.3 notes.**
