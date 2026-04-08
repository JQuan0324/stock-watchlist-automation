"""
watchlist.py — Stock Watchlist Automation v3
"""

import argparse
import yfinance as yf
import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings("ignore")

# ── Colours
C_NAVY    = "1F3864"
C_BLUE    = "2E75B6"
C_WHITE   = "FFFFFF"
C_BUY_BG  = "C6EFCE"
C_BUY_FG  = "276221"
C_SELL_BG = "FFC7CE"
C_SELL_FG = "9C0006"
C_WARN_BG = "FFEB9C"
C_WARN_FG = "9C6500"
C_ALT     = "F2F2F2"
C_SEC_BG  = "D6E4F0"


def tborder():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def mborder():
    s = Side(style="medium", color=C_NAVY)
    return Border(left=s, right=s, top=s, bottom=s)


# ══════════════════════════════════════════
# DATA FETCHING
# ══════════════════════════════════════════

def fetch(ticker):
    try:
        hist = yf.Ticker(ticker).history(period="1y")
        if hist.empty:
            return None

        close  = hist["Close"].squeeze()
        volume = hist["Volume"].squeeze()
        price  = float(close.iloc[-1])

        def pct(a, b): return (a - b) / b if b else 0

        chg_1d = pct(price, float(close.iloc[-2]) if len(close) > 1 else price)
        chg_1w = pct(price, float(close.iloc[-6]  if len(close) >= 6  else close.iloc[0]))
        chg_1m = pct(price, float(close.iloc[-22] if len(close) >= 22 else close.iloc[0]))

        high52 = float(close.max())
        low52  = float(close.min())
        vs_hi  = pct(price, high52)

        # RSI 14
        d = close.diff()
        rsi = float((100 - 100 / (1 + d.clip(lower=0).rolling(14).mean() /
                     (-d.clip(upper=0)).rolling(14).mean().replace(0, np.nan))).iloc[-1])

        # SMAs
        sma20  = float(close.rolling(20).mean().iloc[-1])
        sma50  = float(close.rolling(50).mean().iloc[-1])
        sma200 = float(close.rolling(200).mean().iloc[-1]) if len(close) >= 200 else None
        sma50p = float(close.rolling(50).mean().iloc[-2]) if len(close) >= 51 else sma50
        sma200p= float(close.rolling(200).mean().iloc[-2]) if len(close) >= 201 else (sma200 or sma50)

        if sma200:
            if sma50 > sma200 and sma50p <= sma200p:   sma_cross = "🚀 Golden Cross"
            elif sma50 < sma200 and sma50p >= sma200p: sma_cross = "💀 Death Cross"
            elif sma50 > sma200:                        sma_cross = "📈 Bullish (50>200)"
            else:                                       sma_cross = "📉 Bearish (50<200)"
        else:
            sma_cross = "N/A"

        # MACD 12/26/9
        ema12 = close.ewm(span=12, adjust=False).mean()
        ema26 = close.ewm(span=26, adjust=False).mean()
        macd  = ema12 - ema26
        msig  = macd.ewm(span=9, adjust=False).mean()
        mhist = macd - msig
        mv, msv, mhv = float(macd.iloc[-1]), float(msig.iloc[-1]), float(mhist.iloc[-1])
        mhp = float(mhist.iloc[-2]) if len(mhist) > 1 else mhv

        if mv > msv and mhp < 0 and mhv > 0:   macd_txt = "🟢 Bullish Cross"
        elif mv < msv and mhp > 0 and mhv < 0: macd_txt = "🔴 Bearish Cross"
        elif mv > msv:                           macd_txt = "↑ Above Signal"
        else:                                    macd_txt = "↓ Below Signal"

        # Bollinger 20/2
        bm = close.rolling(20).mean()
        bs = close.rolling(20).std()
        bu, bl = float((bm + 2*bs).iloc[-1]), float((bm - 2*bs).iloc[-1])
        bw = (bu - bl) / float(bm.iloc[-1])

        if price >= bu:           bb_txt = "🔴 Above Upper"
        elif price <= bl:         bb_txt = "🟢 Below Lower"
        elif (price-bl)/(bu-bl) > 0.8: bb_txt = "⚠️ Near Upper"
        elif (price-bl)/(bu-bl) < 0.2: bb_txt = "📌 Near Lower"
        else:                     bb_txt = f"Mid ({(price-bl)/(bu-bl):.0%})"

        # Volume
        avg_vol   = float(volume.rolling(20).mean().iloc[-1])
        vol_ratio = float(volume.iloc[-1]) / avg_vol if avg_vol else 1.0

        # Composite signal
        sigs = []
        if rsi < 30:   sigs.append("🟢 Oversold")
        elif rsi > 70: sigs.append("🔴 Overbought")
        if sma200 and price > sma200 and price > sma50: sigs.append("📈 Above SMA50/200")
        elif sma200 and price < sma200:                 sigs.append("📉 Below SMA200")
        if vs_hi > -0.03:   sigs.append("🚀 Near 52W High")
        if vs_hi < -0.30:   sigs.append("⚠️ -30% from High")
        if vol_ratio > 2:   sigs.append("📊 High Volume")
        if "Cross" in macd_txt: sigs.append(macd_txt)

        return {
            "price": price, "1d": chg_1d, "1w": chg_1w, "1m": chg_1m,
            "high52": high52, "low52": low52, "vs_hi": vs_hi,
            "rsi": round(rsi, 1),
            "sma20": round(sma20, 2), "sma50": round(sma50, 2),
            "sma200": round(sma200, 2) if sma200 else "N/A",
            "sma_cross": sma_cross,
            "macd": round(mv, 3), "macd_sig": round(msv, 3),
            "macd_hist": round(mhv, 3), "macd_txt": macd_txt,
            "bb_upper": round(bu, 2), "bb_lower": round(bl, 2),
            "bb_width": round(bw, 4), "bb_txt": bb_txt,
            "vol_ratio": round(vol_ratio, 2),
            "signal": " | ".join(sigs) if sigs else "—",
        }
    except Exception:
        return None


def load_watchlist(path):
    try:
        df = pd.read_excel(path)
        df.columns = [c.strip() for c in df.columns]
        if "Ticker" not in df.columns:
            raise ValueError("Need 'Ticker' column.")
        df["Ticker"] = df["Ticker"].str.upper().str.strip()
        return df
    except FileNotFoundError:
        return pd.DataFrame({
            "Ticker": ["AAPL","MSFT","GOOGL","NVDA","TSLA","SPY"],
            "Sector": ["Tech","Tech","Tech","Semiconductors","EV","ETF"],
            "Notes":  ["Core","Core","Watch","Momentum","Volatile","Benchmark"],
        })


# ══════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════

def title_row(ws, text, n_cols, row=1, height=28, bg=C_NAVY):
    last_col = get_column_letter(n_cols)
    ws.merge_cells(f"A{row}:{last_col}{row}")
    c = ws[f"A{row}"]
    c.value = text
    c.font = Font(name="Arial", bold=True, size=13, color=C_WHITE)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = height


def header_row(ws, headers, row=2, height=24):
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = Font(name="Arial", bold=True, size=9, color=C_WHITE)
        c.fill = PatternFill("solid", fgColor=C_BLUE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = tborder()
    ws.row_dimensions[row].height = height


def sec_header(ws, row, text, n_cols):
    last = get_column_letter(n_cols)
    ws.merge_cells(f"A{row}:{last}{row}")
    c = ws[f"A{row}"]
    c.value = text
    c.font = Font(name="Arial", bold=True, size=10, color=C_NAVY)
    c.fill = PatternFill("solid", fgColor=C_SEC_BG)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = tborder()
    ws.row_dimensions[row].height = 20


# ══════════════════════════════════════════
# REPORT BUILDER
# ══════════════════════════════════════════

def build_report(watchlist, output_path):
    wb = Workbook()

    tickers = watchlist["Ticker"].tolist()
    print(f"Fetching data for {len(tickers)} tickers...")

    rows = []
    for i, ticker in enumerate(tickers):
        print(f"  [{i+1}/{len(tickers)}] {ticker}...", end=" ", flush=True)
        sec  = watchlist.iloc[i].get("Sector","") if "Sector" in watchlist.columns else ""
        note = watchlist.iloc[i].get("Notes","")  if "Notes"  in watchlist.columns else ""
        d    = fetch(ticker)
        print("✓" if d else "✗")
        rows.append((ticker, sec, note, d))

    # ─────────────────────────────────────
    # SHEET 1: Dashboard
    # ─────────────────────────────────────
    ws = wb.active
    ws.title = "Dashboard"

    HEADERS = [
        "Ticker", "Sector", "Notes",
        "Price ($)", "1D %", "1W %", "1M %",
        "RSI (14)", "vs 52W High",
        "SMA 50", "SMA 200", "SMA Cross",
        "MACD", "MACD Sig", "MACD Hist", "MACD Signal",
        "BB Signal", "BB Width",
        "Vol Ratio", "Composite Signal", "Updated"
    ]
    N = len(HEADERS)  # 21 columns

    title_row(ws, f"📊 Stock Watchlist Report  —  {datetime.now().strftime('%d %b %Y, %H:%M')}", N)
    header_row(ws, HEADERS)

    for ri, (ticker, sec, note, d) in enumerate(rows, 3):
        bg = C_ALT if ri % 2 == 0 else C_WHITE

        def put(col, val, fmt=None, bold=False, fg=None, fill=None):
            c = ws.cell(row=ri, column=col, value=val)
            c.font = Font(name="Arial", size=9, bold=bold, color=fg or "000000")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = tborder()
            c.fill = PatternFill("solid", fgColor=fill or bg)
            if fmt: c.number_format = fmt
            return c

        put(1, ticker, bold=True).alignment = Alignment(horizontal="left", vertical="center")
        put(2, sec)
        put(3, note).alignment = Alignment(horizontal="left", vertical="center")

        if d is None:
            for col in range(4, N+1):
                c = ws.cell(row=ri, column=col, value="N/A")
                c.font = Font(name="Arial", size=9, color="999999")
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = tborder()
                c.fill = PatternFill("solid", fgColor=bg)
            ws.row_dimensions[ri].height = 18
            continue

        put(4, d["price"], fmt='$#,##0.00')

        for col, key in [(5,"1d"),(6,"1w"),(7,"1m")]:
            v = d[key]
            fg = C_BUY_FG if v > 0.01 else (C_SELL_FG if v < -0.01 else "000000")
            bold = abs(v) > 0.01
            put(col, v, fmt='0.00%', bold=bold, fg=fg)

        # RSI
        rsi = d["rsi"]
        if rsi < 30:   put(8, rsi, fill=C_BUY_BG, fg=C_BUY_FG,  bold=True)
        elif rsi > 70: put(8, rsi, fill=C_SELL_BG, fg=C_SELL_FG, bold=True)
        else:          put(8, rsi)

        # vs 52W High
        vs = d["vs_hi"]
        if vs > -0.05:   put(9, vs, fmt='0.0%', fill=C_WARN_BG)
        elif vs < -0.30: put(9, vs, fmt='0.0%', fill=C_SELL_BG, fg=C_SELL_FG)
        else:            put(9, vs, fmt='0.0%')

        put(10, d["sma50"],  fmt='$#,##0.00')
        put(11, d["sma200"] if d["sma200"] != "N/A" else "N/A",
            fmt='$#,##0.00' if d["sma200"] != "N/A" else None)

        # SMA Cross
        sc = d["sma_cross"]
        if "Golden" in sc:  put(12, sc, fill=C_BUY_BG,  fg=C_BUY_FG,  bold=True)
        elif "Death" in sc: put(12, sc, fill=C_SELL_BG, fg=C_SELL_FG, bold=True)
        elif "Bullish" in sc: put(12, sc, fill="E2EFDA")
        elif "Bearish" in sc: put(12, sc, fill="FCE4D6")
        else:               put(12, sc)
        ws.cell(row=ri, column=12).alignment = Alignment(horizontal="left", vertical="center")

        put(13, d["macd"],      fmt='0.000')
        put(14, d["macd_sig"],  fmt='0.000')
        mh = d["macd_hist"]
        fg = C_BUY_FG if mh > 0 else (C_SELL_FG if mh < 0 else "000000")
        put(15, mh, fmt='0.000', fg=fg, bold=(mh != 0))

        mt = d["macd_txt"]
        if "Bullish" in mt:  put(16, mt, fill=C_BUY_BG,  fg=C_BUY_FG)
        elif "Bearish" in mt: put(16, mt, fill=C_SELL_BG, fg=C_SELL_FG)
        else:                put(16, mt)
        ws.cell(row=ri, column=16).alignment = Alignment(horizontal="left", vertical="center")

        bt = d["bb_txt"]
        if "Below Lower" in bt:  put(17, bt, fill=C_BUY_BG,  fg=C_BUY_FG)
        elif "Above Upper" in bt: put(17, bt, fill=C_SELL_BG, fg=C_SELL_FG)
        elif "Near Upper" in bt:  put(17, bt, fill=C_WARN_BG, fg=C_WARN_FG)
        else:                    put(17, bt)
        ws.cell(row=ri, column=17).alignment = Alignment(horizontal="left", vertical="center")

        put(18, d["bb_width"], fmt='0.0%')
        put(19, d["vol_ratio"], fmt='0.00x')

        sig = d["signal"]
        if "Oversold" in sig or "Golden" in sig:   put(20, sig, fill=C_BUY_BG)
        elif "Overbought" in sig or "Death" in sig: put(20, sig, fill=C_SELL_BG)
        elif "Near 52W High" in sig:                put(20, sig, fill=C_WARN_BG)
        else:                                       put(20, sig)
        ws.cell(row=ri, column=20).alignment = Alignment(horizontal="left", vertical="center")

        put(21, datetime.now().strftime("%H:%M"))
        ws.row_dimensions[ri].height = 18

    col_widths = [8, 14, 20, 10, 8, 8, 8, 8, 12, 10, 10, 20, 8, 8, 10, 18, 18, 9, 9, 32, 8]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"

    # ─────────────────────────────────────
    # SHEET 2: Deep Dive
    # ─────────────────────────────────────
    wd = wb.create_sheet("🔍 Deep Dive")
    title_row(wd, "🔍 Stock Deep Dive — Enter a ticker to view full analysis", 5)

    wd.row_dimensions[2].height = 8

    wd["A3"].value = "Enter Ticker:"
    wd["A3"].font = Font(name="Arial", bold=True, size=11)
    wd["A3"].alignment = Alignment(horizontal="right", vertical="center")
    wd.row_dimensions[3].height = 26

    inp = wd["B3"]
    inp.value = tickers[0] if tickers else "AAPL"
    inp.font = Font(name="Arial", bold=True, size=14, color=C_NAVY)
    inp.fill = PatternFill("solid", fgColor="FFFF00")
    inp.alignment = Alignment(horizontal="center", vertical="center")
    inp.border = mborder()

    wd.merge_cells("C3:E3")
    hint = wd["C3"]
    hint.value = "← Type any ticker from your watchlist here"
    hint.font = Font(name="Arial", size=9, color="888888", italic=True)
    hint.alignment = Alignment(vertical="center")

    # col map in Dashboard (1-based):
    # 1=Ticker 2=Sector 3=Notes 4=Price 5=1D 6=1W 7=1M
    # 8=RSI 9=vs52H 10=SMA50 11=SMA200 12=SMAcross
    # 13=MACD 14=MACDsig 15=MACDhist 16=MACDtxt
    # 17=BBsig 18=BBwidth 19=VolRatio 20=Signal 21=Updated

    def vl(n):
        return f'=IFERROR(VLOOKUP($B$3,Dashboard!$A:$U,{n},0),"— not found —")'

    sections = [
        ("📌 Market Data", [
            ("Sector",           vl(2),  None),
            ("Notes",            vl(3),  None),
            ("Current Price",    vl(4),  '$#,##0.00'),
            ("1-Day Change",     vl(5),  '0.00%'),
            ("1-Week Change",    vl(6),  '0.00%'),
            ("1-Month Change",   vl(7),  '0.00%'),
            ("vs 52-Week High",  vl(9),  '0.0%'),
        ]),
        ("📊 Momentum & Trend", [
            ("RSI (14)",         vl(8),  '0.0'),
            ("SMA 50",           vl(10), '$#,##0.00'),
            ("SMA 200",          vl(11), '$#,##0.00'),
            ("SMA Cross Signal", vl(12), None),
        ]),
        ("⚡ MACD (12/26/9)", [
            ("MACD Line",        vl(13), '0.000'),
            ("Signal Line",      vl(14), '0.000'),
            ("Histogram",        vl(15), '0.000'),
            ("MACD Signal",      vl(16), None),
        ]),
        ("📐 Bollinger Bands (20, 2)", [
            ("BB Signal",        vl(17), None),
            ("BB Width",         vl(18), '0.0%'),
        ]),
        ("📦 Volume", [
            ("Volume Ratio (vs 20d avg)", vl(19), '0.00x'),
        ]),
        ("🎯 Composite Signal", [
            ("Signal Summary",   vl(20), None),
        ]),
        ("ℹ️ Meta", [
            ("Last Updated",     vl(21), None),
        ]),
    ]

    row = 5
    for sec_title, fields in sections:
        sec_header(wd, row, sec_title, 5)
        row += 1
        for label, formula, fmt in fields:
            bg = "EBF3FB" if row % 2 == 0 else C_WHITE
            lc = wd.cell(row=row, column=1, value=label)
            lc.font = Font(name="Arial", bold=True, size=10)
            lc.fill = PatternFill("solid", fgColor=bg)
            lc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            lc.border = tborder()

            wd.merge_cells(f"B{row}:E{row}")
            vc = wd.cell(row=row, column=2, value=formula)
            vc.font = Font(name="Arial", size=10)
            vc.fill = PatternFill("solid", fgColor=bg)
            vc.alignment = Alignment(horizontal="center", vertical="center")
            vc.border = tborder()
            if fmt: vc.number_format = fmt
            wd.row_dimensions[row].height = 18
            row += 1
        row += 1

    wd.column_dimensions["A"].width = 28
    wd.column_dimensions["B"].width = 24
    wd.column_dimensions["C"].width = 12
    wd.column_dimensions["D"].width = 12
    wd.column_dimensions["E"].width = 12

    # ─────────────────────────────────────
    # SHEET 3: Summary
    # ─────────────────────────────────────
    ws2 = wb.create_sheet("Summary")
    title_row(ws2, "📋 Watchlist Summary Statistics", 2)
    header_row(ws2, ["Metric", "Value"])

    all_d = [d for _, _, _, d in rows if d]
    stats = [
        ("Total Tickers",            len(tickers)),
        ("Data Retrieved",           len(all_d)),
        ("Gainers Today",            f"{sum(1 for d in all_d if d['1d'] > 0)} / {len(all_d)}"),
        ("Avg 1-Day Return",         f"{np.mean([d['1d'] for d in all_d]):+.2%}" if all_d else "—"),
        ("Oversold (RSI < 30)",      sum(1 for d in all_d if d["rsi"] < 30)),
        ("Overbought (RSI > 70)",    sum(1 for d in all_d if d["rsi"] > 70)),
        ("Avg RSI",                  round(np.mean([d["rsi"] for d in all_d]), 1) if all_d else "—"),
        ("Near 52W High (< 5%)",     sum(1 for d in all_d if d["vs_hi"] > -0.05)),
        ("Golden Cross",             sum(1 for d in all_d if "Golden" in d["sma_cross"])),
        ("Death Cross",              sum(1 for d in all_d if "Death"  in d["sma_cross"])),
        ("MACD Bullish Cross",       sum(1 for d in all_d if "Bullish" in d["macd_txt"])),
        ("MACD Bearish Cross",       sum(1 for d in all_d if "Bearish" in d["macd_txt"])),
        ("BB Below Lower Band",      sum(1 for d in all_d if "Below Lower" in d["bb_txt"])),
        ("BB Above Upper Band",      sum(1 for d in all_d if "Above Upper" in d["bb_txt"])),
        ("High Volume (>2x avg)",    sum(1 for d in all_d if d["vol_ratio"] > 2)),
        ("Report Generated",         datetime.now().strftime("%d %b %Y %H:%M")),
    ]

    for ri, (metric, value) in enumerate(stats, 3):
        bg = C_ALT if ri % 2 == 0 else C_WHITE
        for ci, val in enumerate([metric, value], 1):
            c = ws2.cell(row=ri, column=ci, value=val)
            c.font = Font(name="Arial", size=10)
            c.border = tborder()
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.fill = PatternFill("solid", fgColor=bg)
        ws2.row_dimensions[ri].height = 18

    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 20

    # ─────────────────────────────────────
    # SHEET 4: Watchlist Input
    # ─────────────────────────────────────
    ws3 = wb.create_sheet("Watchlist Input")
    title_row(ws3, "📝 Watchlist Input — Edit this sheet and re-run to update report", len(watchlist.columns))
    header_row(ws3, list(watchlist.columns))

    for ri, row_data in enumerate(watchlist.itertuples(index=False), 3):
        bg = C_ALT if ri % 2 == 0 else C_WHITE
        for ci, val in enumerate(row_data, 1):
            c = ws3.cell(row=ri, column=ci, value=val)
            c.font = Font(name="Arial", size=10)
            c.border = tborder()
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.fill = PatternFill("solid", fgColor=bg)
        ws3.row_dimensions[ri].height = 18

    for col in ws3.columns:
        ws3.column_dimensions[get_column_letter(col[0].column)].width = 20

    wb.save(output_path)
    print(f"\n✅ Report saved → {output_path}")
    return len(all_d)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input",  default="watchlist.xlsx")
    parser.add_argument("--output", default="watchlist_report.xlsx")
    args = parser.parse_args()

    print("=" * 50)
    print("  Stock Watchlist Automation v3")
    print("=" * 50)

    wl = load_watchlist(args.input)
    print(f"Loaded {len(wl)} tickers.\n")
    n = build_report(wl, args.output)
    print(f"\nDone. {n} tickers processed.")


if __name__ == "__main__":
    main()
