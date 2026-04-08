# 📋 Stock Watchlist Automation

Automatically fetch live market data for any list of stocks and generate a formatted Excel report — in seconds.

---

## What It Does

1. Reads your `watchlist.xlsx` (just a list of tickers, sector, notes)
2. Fetches live price, returns, RSI, SMAs, volume from Yahoo Finance
3. Outputs a colour-coded Excel report with signals and summary stats

---

## Output Preview

| Ticker | Price | 1D % | RSI | vs 52W High | Signal |
|--------|-------|------|-----|-------------|--------|
| AAPL | $213.40 | +1.2% | 42 | -8.3% | — |
| NVDA | $178.10 | +3.1% | 73 | -1.8% | 🔴 Overbought |
| TSLA | $245.60 | -2.1% | 27 | -35.1% | 🟢 Oversold ⚠️ -30% from High |

**Colour coding:**
- 🟢 Green — Oversold (RSI < 30), strong buy signals
- 🔴 Red — Overbought (RSI > 70), caution
- 🟡 Yellow — Near 52-week high

---

## Quickstart

```bash
pip install -r requirements.txt

# Create a sample watchlist
python create_sample_watchlist.py

# Run the automation
python watchlist.py
```

Opens `watchlist_report.xlsx` with 3 sheets:
- **Dashboard** — full data table with colour coding
- **Summary** — key stats (gainers, oversold/overbought count, avg RSI)
- **Watchlist Input** — echo of your input file

---

## Custom Watchlist

Edit `watchlist.xlsx` with your own tickers:

| Ticker | Sector | Notes |
|--------|--------|-------|
| AAPL | Tech | Core holding |
| NVDA | Semiconductors | Momentum |
| ... | ... | ... |

Only `Ticker` column is required. `Sector` and `Notes` are optional.

---

## Command Line Options

```bash
python watchlist.py --input my_stocks.xlsx --output my_report.xlsx
```

---

## Metrics Explained

| Column | Description |
|--------|-------------|
| 1D % | Price change vs previous close |
| 1W % | Price change over past 5 trading days |
| 1M % | Price change over past 22 trading days |
| RSI | 14-day Relative Strength Index |
| vs 52W High | % below the 52-week high |
| SMA 50/200 | 50 and 200-day simple moving average |
| Vol Ratio | Today's volume vs 20-day average |
| Signal | Auto-generated alert based on above metrics |

---

## Requirements

- Python 3.8+
- yfinance, pandas, numpy, openpyxl

---

## License

MIT
