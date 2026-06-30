"""
get_liquid_tickers.py
---------------------
Reads the latest option_spreads_*.xlsx and identifies the most liquid
tickers — those with the tightest bid-ask spreads, highest option volume,
and highest open interest (easy to enter AND exit positions).

Scoring (per ticker, ATM strikes only):
  - Spread %   : lower  is better   (40% weight)
  - Option Vol : higher is better   (30% weight)
  - Open Int   : higher is better   (30% weight)

Outputs a ranked Excel with a Liquidity Score (0–100, 100 = most liquid).

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" get_liquid_tickers.py
"""

import os
import glob
import datetime
import json
import requests
import urllib3
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from concurrent.futures import ThreadPoolExecutor, as_completed

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

YF_UA           = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
YF_HEADERS_HTML = {"User-Agent": YF_UA, "Accept": "text/html,application/xhtml+xml"}
YF_HEADERS      = {"User-Agent": YF_UA, "Accept": "application/json"}
MAX_WORKERS_TECH = 20

# ─── CONFIG ──────────────────────────────────────────────────────────────────
SCRIPT_DIR  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Output Excel")  # output folder
os.makedirs(SCRIPT_DIR, exist_ok=True)  # ensure output folder exists
MAX_SPREAD_PCT   = 10.0    # hard filter: exclude options with spread > 10 %
MIN_OPTION_VOL   = 50      # hard filter: need at least 50 contracts avg volume
MIN_OI           = 100     # hard filter: need at least 100 open interest

W_SPREAD = 0.40            # weight for spread % score
W_VOL    = 0.30            # weight for option volume score
W_OI     = 0.30            # weight for open interest score

# Colors
CLR_HEADER  = "1F4E79"
CLR_TITLE   = "2E75B6"
CLR_ALT     = "DEEAF1"
CLR_TOP10   = "E2EFDA"   # green highlight for top 10

thin   = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


# ─── LOAD DATA ───────────────────────────────────────────────────────────────
def load_spreads() -> pd.DataFrame:
    tickers_dir = os.path.dirname(SCRIPT_DIR)   # Tickers/ root
    pattern_out = os.path.join(SCRIPT_DIR, "option_spreads_*.xlsx")
    pattern_root = os.path.join(tickers_dir, "option_spreads_*.xlsx")
    files = sorted(glob.glob(pattern_out) + glob.glob(pattern_root))
    if not files:
        raise FileNotFoundError("No option_spreads_*.xlsx found.")
    src = files[-1]
    print(f"Loading: {os.path.basename(src)}")
    # Row 1 = title, row 2 = headers
    df = pd.read_excel(src, skiprows=1)
    df.columns = [c.strip() for c in df.columns]
    print(f"  {len(df):,} rows, {df['Ticker'].nunique():,} unique tickers")
    return df


# ─── AGGREGATE PER TICKER ────────────────────────────────────────────────────
def aggregate(df: pd.DataFrame) -> pd.DataFrame:
    """Summarize each ticker across its ATM calls + puts."""

    # Normalize column names from Excel headers
    col_map = {}
    for c in df.columns:
        cl = c.lower().replace(" ", "_").replace("%", "pct").replace("$", "usd")
        col_map[c] = cl
    df = df.rename(columns=col_map)

    # Find the right column names
    def find(candidates):
        for k in candidates:
            for c in df.columns:
                if k in c:
                    return c
        return None

    c_ticker  = find(["ticker"])
    c_company = find(["company"])
    c_price   = find(["current_price", "price"])
    c_spread_pct = find(["spread_pct", "spread_%", "spread_p"])
    c_vol     = find(["volume"])
    c_oi      = find(["open_int", "oi"])
    c_expiry  = find(["expiry"])
    c_dte     = find(["dte"])
    c_iv      = find(["iv"])

    print(f"  Columns used: spread={c_spread_pct}, vol={c_vol}, oi={c_oi}")

    # Convert to numeric
    for col in [c_spread_pct, c_vol, c_oi]:
        if col:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # Hard filters
    mask = pd.Series([True] * len(df))
    if c_spread_pct:
        mask &= df[c_spread_pct].fillna(999) <= MAX_SPREAD_PCT
    if c_vol:
        mask &= df[c_vol].fillna(0) >= MIN_OPTION_VOL
    if c_oi:
        mask &= df[c_oi].fillna(0) >= MIN_OI

    df_f = df[mask].copy()
    print(f"  After hard filters: {len(df_f):,} rows, {df_f[c_ticker].nunique():,} tickers")

    if df_f.empty:
        return pd.DataFrame()

    # Aggregate per ticker
    agg_dict = {c_ticker: "first"}
    if c_company: agg_dict[c_company] = "first"
    if c_price:   agg_dict[c_price]   = "first"
    if c_expiry:  agg_dict[c_expiry]  = "first"
    if c_dte:     agg_dict[c_dte]     = "first"

    grp = df_f.groupby(c_ticker, sort=False)

    rows = []
    for tkr, g in grp:
        row = {
            "Ticker"       : tkr,
            "Company_Name" : g[c_company].iloc[0] if c_company else "",
            "Current_Price": g[c_price].iloc[0] if c_price else None,
            "Expiry"       : g[c_expiry].iloc[0] if c_expiry else None,
            "DTE"          : g[c_dte].iloc[0] if c_dte else None,
            "Avg_Spread_%" : g[c_spread_pct].mean() if c_spread_pct else None,
            "Min_Spread_%" : g[c_spread_pct].min()  if c_spread_pct else None,
            "Avg_Vol"      : g[c_vol].mean()  if c_vol else None,
            "Max_Vol"      : g[c_vol].max()   if c_vol else None,
            "Avg_OI"       : g[c_oi].mean()   if c_oi else None,
            "Max_OI"       : g[c_oi].max()    if c_oi else None,
            "Avg_IV_%"     : g[c_iv].mean()   if c_iv else None,
            "Num_Strikes"  : len(g),
        }
        rows.append(row)

    return pd.DataFrame(rows)


# ─── SCORE ───────────────────────────────────────────────────────────────────
def score(df: pd.DataFrame) -> pd.DataFrame:
    """
    Percentile-rank each metric, then compute weighted composite 0–100.
    Higher score = more liquid.
    """
    def pct_rank(series: pd.Series, ascending=True) -> pd.Series:
        """Rank series as 0–100 percentile. ascending=True means lower val → lower rank."""
        r = series.rank(pct=True, na_option="bottom")
        return (r * 100) if ascending else ((1 - r + 1 / len(series)) * 100)

    df = df.copy()

    # Spread: lower = better → invert rank
    s_spread = pct_rank(df["Avg_Spread_%"], ascending=True)
    s_spread = 100 - s_spread   # invert: tight spread → high score

    s_vol = pct_rank(df["Avg_Vol"], ascending=True)   # high vol → high score
    s_oi  = pct_rank(df["Avg_OI"],  ascending=True)   # high OI  → high score

    df["Liquidity_Score"] = (
        W_SPREAD * s_spread +
        W_VOL    * s_vol    +
        W_OI     * s_oi
    ).round(1)

    df = df.sort_values("Liquidity_Score", ascending=False).reset_index(drop=True)
    df.insert(0, "Rank", range(1, len(df) + 1))
    return df


# ─── YAHOO FINANCE SESSION ────────────────────────────────────────────────────
def init_session():
    s = requests.Session()
    s.verify = False
    s.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    crumb = s.get("https://query2.finance.yahoo.com/v1/test/getcrumb",
                  headers=YF_HEADERS_HTML, timeout=15).text.strip()
    return s, crumb


def fetch_ohlcv(ticker, session, crumb):
    """Fetch 1-year daily OHLCV from Yahoo Finance. Returns dict or None."""
    url = f"https://query2.finance.yahoo.com/v8/finance/chart/{ticker}"
    try:
        r = session.get(url, params={"interval": "1d", "range": "1y", "crumb": crumb},
                        headers=YF_HEADERS, timeout=15)
        if r.status_code != 200:
            return None
        d = r.json()
        res = (d.get("chart") or {}).get("result")
        if not res:
            return None
        res0 = res[0]
        quote = (res0.get("indicators", {}).get("quote") or [{}])[0]
        closes = quote.get("close", [])
        highs  = quote.get("high",  [])
        lows   = quote.get("low",   [])
        if len([c for c in closes if c is not None]) < 20:
            return None
        return {"closes": closes, "highs": highs, "lows": lows}
    except Exception:
        return None


def _get_signal(rsi, price, ma20, ma50, trend):
    if rsi is None:
        return "N/A"
    above_ma20 = (price > ma20) if ma20 else False
    above_ma50 = (price > ma50) if ma50 else False
    if rsi < 30 and trend != "Down":
        return "BUY DIP"
    elif rsi <= 65 and above_ma20 and above_ma50 and trend == "Up":
        return "BUY"
    elif rsi <= 70 and above_ma50 and trend in ("Up", "Sideways"):
        return "WATCH"
    elif rsi > 75 or (trend == "Down" and not above_ma50):
        return "AVOID"
    else:
        return "NEUTRAL"


def compute_technicals(data):
    """Compute MA, RSI, ATR, trend from OHLCV dict."""
    closes_raw = data.get("closes", [])
    highs_raw  = data.get("highs",  [])
    lows_raw   = data.get("lows",   [])
    closes = [c for c in closes_raw if c is not None]
    highs  = [h for h in highs_raw  if h is not None]
    lows   = [l for l in lows_raw   if l is not None]
    n = len(closes)
    if n < 14:
        return {}

    price = closes[-1]

    # Moving averages
    ma20  = float(np.mean(closes[-20:]))  if n >= 20  else None
    ma50  = float(np.mean(closes[-50:]))  if n >= 50  else None
    ma200 = float(np.mean(closes[-200:])) if n >= 200 else None
    vs_ma20 = round((price / ma20  - 1) * 100, 1) if ma20  else None
    vs_ma50 = round((price / ma50  - 1) * 100, 1) if ma50  else None

    # 3-month trend: ~63 trading days
    lb = min(63, n - 1)
    p3m = closes[-(lb + 1)]
    chg3m = round((price / p3m - 1) * 100, 1) if p3m else 0
    trend = "Up" if chg3m > 5 else ("Down" if chg3m < -5 else "Sideways")

    # RSI(14) — Wilder smoothing approximation
    changes = np.diff(closes[-15:]) if n >= 15 else np.diff(closes)
    gains  = np.where(changes > 0, changes, 0.0)
    losses = np.where(changes < 0, -changes, 0.0)
    ag = float(np.mean(gains))  if len(gains)  > 0 else 0.0
    al = float(np.mean(losses)) if len(losses) > 0 else 0.0
    rsi = round(100 - (100 / (1 + ag / al)), 1) if al > 0 else 100.0

    # ATR(14)
    n_atr = min(14, n - 1)
    trs = []
    for i in range(1, n_atr + 1):
        idx = -(n_atr - i + 1)
        h  = highs[idx]  if idx < 0 and abs(idx) <= len(highs)  and highs[idx]  is not None else closes[idx]
        l  = lows[idx]   if idx < 0 and abs(idx) <= len(lows)   and lows[idx]   is not None else closes[idx]
        pc = closes[idx - 1]
        trs.append(max(h - l, abs(h - pc), abs(l - pc)))
    atr     = float(np.mean(trs)) if trs else None
    atr_pct = round(atr / price * 100, 2) if (atr and price) else None

    # 52-week position
    hi52 = max(closes)
    lo52 = min(closes)
    pos52 = round((price - lo52) / (hi52 - lo52) * 100, 1) if hi52 != lo52 else 50.0

    signal = _get_signal(rsi, price, ma20, ma50, trend)

    return {
        "MA20":      round(ma20,  2) if ma20  else None,
        "MA50":      round(ma50,  2) if ma50  else None,
        "MA200":     round(ma200, 2) if ma200 else None,
        "Vs_MA20%":  vs_ma20,
        "Vs_MA50%":  vs_ma50,
        "3M_Trend":  trend,
        "3M_Chg%":   chg3m,
        "RSI_14":    rsi,
        "ATR%":      atr_pct,
        "52W_Pos%":  pos52,
        "Signal":    signal,
    }


def enrich_with_technicals(df):
    """Fetch 1yr daily prices for all tickers and add technical columns to df."""
    print("\nFetching price history for technical indicators…")
    session, crumb = init_session()
    tickers = df["Ticker"].tolist()

    results = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS_TECH) as pool:
        futs = {pool.submit(fetch_ohlcv, t, session, crumb): t for t in tickers}
        done = 0
        for fut in as_completed(futs):
            t    = futs[fut]
            data = fut.result()
            if data:
                results[t] = compute_technicals(data)
            done += 1
            if done % 50 == 0 or done == len(tickers):
                print(f"  {done}/{len(tickers)}  —  {len(results)} with data")

    tech_cols = ["MA20", "MA50", "MA200", "Vs_MA20%", "Vs_MA50%",
                 "3M_Trend", "3M_Chg%", "RSI_14", "ATR%", "52W_Pos%", "Signal"]
    for col in tech_cols:
        df[col] = df["Ticker"].map(lambda t, c=col: results.get(t, {}).get(c))
    return df


# ─── WRITE EXCEL ─────────────────────────────────────────────────────────────
COLUMNS = [
    ("Rank",           6),
    ("Ticker",        10),
    ("Company Name",  38),
    ("Price",         10),
    ("Expiry",        12),
    ("DTE",            6),
    ("Liq Score",     10),
    ("Avg Sprd %",    11),
    ("Min Sprd %",    11),
    ("Avg Vol",       10),
    ("Max Vol",       10),
    ("Avg OI",        10),
    ("Max OI",        10),
    ("Avg IV %",      10),
    ("Strikes",        8),
]

COL_KEYS = [
    "Rank", "Ticker", "Company_Name", "Current_Price", "Expiry", "DTE",
    "Liquidity_Score", "Avg_Spread_%", "Min_Spread_%",
    "Avg_Vol", "Max_Vol", "Avg_OI", "Max_OI", "Avg_IV_%", "Num_Strikes",
]

# Technical indicator columns (appended after liquidity cols)
TECH_COLUMNS = [
    ("Signal",    10),
    ("3M Trend",   9),
    ("3M Chg%",    9),
    ("RSI 14",     8),
    ("ATR%",       8),
    ("vs MA20%",   9),
    ("vs MA50%",   9),
    ("MA20",      10),
    ("MA50",      10),
    ("MA200",     10),
    ("52W Pos%",   9),
]
TECH_KEYS = [
    "Signal", "3M_Trend", "3M_Chg%", "RSI_14", "ATR%",
    "Vs_MA20%", "Vs_MA50%", "MA20", "MA50", "MA200", "52W_Pos%",
]
ALL_COLUMNS = COLUMNS + TECH_COLUMNS
ALL_KEYS    = COL_KEYS + TECH_KEYS


def write_excel(df: pd.DataFrame, out_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Liquid Tickers"

    today_str = datetime.date.today().isoformat()
    title = (
        f"Highly Liquid Optionable Tickers  |  "
        f"Spread ≤{MAX_SPREAD_PCT}%  Vol ≥{MIN_OPTION_VOL}  OI ≥{MIN_OI}  "
        f"|  {today_str}"
    )

    # Title row
    tc = ws.cell(row=1, column=1, value=title)
    tc.font      = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc.fill      = PatternFill("solid", fgColor=CLR_TITLE)
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ALL_COLUMNS))
    ws.row_dimensions[1].height = 22

    # Header row — liquidity cols in dark navy, tech cols in teal
    hdr_fill      = PatternFill("solid", fgColor=CLR_HEADER)
    hdr_fill_tech = PatternFill("solid", fgColor="0D6E6E")   # teal for tech section
    hdr_font      = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    for ci, (col_name, col_w) in enumerate(ALL_COLUMNS, start=1):
        c = ws.cell(row=2, column=ci, value=col_name)
        c.fill = hdr_fill_tech if ci > len(COLUMNS) else hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER
        ws.column_dimensions[get_column_letter(ci)].width = col_w
    ws.row_dimensions[2].height = 18
    ws.freeze_panes = "C3"   # freeze rank+ticker

    # ── Fill / font palettes ──────────────────────────────────────────────────
    fill_top10  = PatternFill("solid", fgColor=CLR_TOP10)
    fill_alt    = PatternFill("solid", fgColor=CLR_ALT)
    fill_white  = PatternFill("solid", fgColor="FFFFFF")
    data_font   = Font(name="Calibri", size=10)
    bold_font   = Font(name="Calibri", size=10, bold=True)

    # Liquidity cell fills
    liq_hi   = PatternFill("solid", fgColor="C6EFCE")
    liq_mid  = PatternFill("solid", fgColor="FFEB9C")
    liq_lo   = PatternFill("solid", fgColor="FFC7CE")
    sprd_ok  = PatternFill("solid", fgColor="C6EFCE")
    sprd_mid = PatternFill("solid", fgColor="FFEB9C")
    sprd_bad = PatternFill("solid", fgColor="FFC7CE")
    pr_low   = PatternFill("solid", fgColor="FCE4D6")
    iv_hi    = PatternFill("solid", fgColor="FFC7CE")
    iv_mid   = PatternFill("solid", fgColor="FFEB9C")
    iv_ok    = PatternFill("solid", fgColor="C6EFCE")
    liq_fnt_hi  = Font(name="Calibri", size=10, bold=True,  color="276221")
    liq_fnt_mid = Font(name="Calibri", size=10, bold=False, color="9C5700")
    liq_fnt_lo  = Font(name="Calibri", size=10, bold=False, color="9C0006")

    # Technical cell fills
    sig_buy     = PatternFill("solid", fgColor="00B050")  # dark green
    sig_buydip  = PatternFill("solid", fgColor="92D050")  # light green
    sig_watch   = PatternFill("solid", fgColor="FFEB9C")  # yellow
    sig_neutral = PatternFill("solid", fgColor="FFFFFF")
    sig_avoid   = PatternFill("solid", fgColor="FFC7CE")  # red
    sig_na      = PatternFill("solid", fgColor="D9D9D9")  # grey
    SIG_FILLS   = {"BUY": sig_buy, "BUY DIP": sig_buydip, "WATCH": sig_watch,
                   "NEUTRAL": sig_neutral, "AVOID": sig_avoid}
    SIG_FONTS   = {"BUY":     Font(name="Calibri", size=10, bold=True,  color="FFFFFF"),
                   "BUY DIP": Font(name="Calibri", size=10, bold=True,  color="276221"),
                   "WATCH":   Font(name="Calibri", size=10, bold=False, color="9C5700"),
                   "NEUTRAL": Font(name="Calibri", size=10, bold=False, color="444444"),
                   "AVOID":   Font(name="Calibri", size=10, bold=True,  color="9C0006")}
    trend_fills = {"Up":       PatternFill("solid", fgColor="C6EFCE"),
                   "Down":     PatternFill("solid", fgColor="FFC7CE"),
                   "Sideways": PatternFill("solid", fgColor="FFEB9C")}
    trend_fonts = {"Up":       Font(name="Calibri", size=10, bold=True,  color="276221"),
                   "Down":     Font(name="Calibri", size=10, bold=True,  color="9C0006"),
                   "Sideways": Font(name="Calibri", size=10, bold=False, color="9C5700")}
    pos_hi   = PatternFill("solid", fgColor="FFEB9C")   # near 52W high → caution
    pos_lo   = PatternFill("solid", fgColor="FFEB9C")   # near 52W low
    pos_mid  = PatternFill("solid", fgColor="C6EFCE")   # healthy mid-range

    for ri, (_, row) in enumerate(df.iterrows()):
        er       = ri + 3
        rank     = ri + 1
        row_fill = fill_top10 if rank <= 10 else (fill_alt if rank % 2 == 0 else fill_white)
        font     = bold_font  if rank <= 10 else data_font

        # ── Liquidity columns ─────────────────────────────────────────────────
        for ci, key in enumerate(COL_KEYS, start=1):
            val = row.get(key)
            c   = ws.cell(row=er, column=ci, value=val)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center" if ci in (1, 4, 6, 7) else "left")

            if key == "Liquidity_Score" and val is not None:
                v = float(val)
                c.fill = liq_hi if v >= 70 else (liq_mid if v >= 40 else liq_lo)
                c.font = liq_fnt_hi if v >= 70 else (liq_fnt_mid if v >= 40 else liq_fnt_lo)
                c.number_format = '0.0'
            elif key == "Current_Price" and val is not None:
                try:   c.fill = pr_low if float(val) < 120 else row_fill
                except: c.fill = row_fill
                c.font = font; c.number_format = '"$"#,##0.00'
            elif key in ("Avg_Spread_%", "Min_Spread_%") and val is not None:
                try:
                    sv = float(val)
                    c.fill = sprd_ok if sv <= 3 else (sprd_mid if sv <= 6 else sprd_bad)
                except: c.fill = row_fill
                c.font = font; c.number_format = '0.00"%"'
            elif key == "Avg_IV_%" and val is not None:
                try:
                    iv = float(val)
                    c.fill = iv_ok if iv < 40 else (iv_mid if iv <= 80 else iv_hi)
                except: c.fill = row_fill
                c.font = font; c.number_format = '0.00"%"'
            else:
                c.fill = row_fill; c.font = font
                if key in ("Avg_Vol", "Max_Vol", "Avg_OI", "Max_OI") and val is not None:
                    c.number_format = '#,##0'

        # ── Technical columns ─────────────────────────────────────────────────
        base_ci = len(COL_KEYS) + 1
        for ti, key in enumerate(TECH_KEYS):
            ci  = base_ci + ti
            val = row.get(key)
            c   = ws.cell(row=er, column=ci, value=val)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")

            if key == "Signal":
                sig = str(val) if val else "N/A"
                c.fill = SIG_FILLS.get(sig, sig_na)
                c.font = SIG_FONTS.get(sig, Font(name="Calibri", size=10))

            elif key == "3M_Trend":
                t = str(val) if val else ""
                c.fill = trend_fills.get(t, fill_white)
                c.font = trend_fonts.get(t, data_font)

            elif key == "3M_Chg%" and val is not None:
                try:
                    v = float(val)
                    c.fill = liq_hi if v > 5 else (liq_lo if v < -5 else liq_mid)
                    c.font = liq_fnt_hi if v > 5 else (liq_fnt_lo if v < -5 else liq_fnt_mid)
                except: c.fill = row_fill; c.font = data_font
                c.number_format = '+0.0%;-0.0%;0.0%'

            elif key == "RSI_14" and val is not None:
                try:
                    v = float(val)
                    if v < 30:   c.fill = liq_mid; c.font = Font(name="Calibri", size=10, bold=True, color="9C5700")
                    elif v > 70: c.fill = liq_lo;  c.font = Font(name="Calibri", size=10, bold=True, color="9C0006")
                    else:        c.fill = liq_hi;  c.font = liq_fnt_hi
                except: c.fill = row_fill; c.font = data_font
                c.number_format = '0.0'

            elif key in ("Vs_MA20%", "Vs_MA50%") and val is not None:
                try:
                    v = float(val)
                    c.fill = liq_hi if v > 0 else liq_lo
                    c.font = liq_fnt_hi if v > 0 else liq_fnt_lo
                except: c.fill = row_fill; c.font = data_font
                c.number_format = '+0.0%;-0.0%;0.0%'

            elif key == "52W_Pos%" and val is not None:
                try:
                    v = float(val)
                    c.fill = pos_hi if v > 80 else (pos_lo if v < 20 else pos_mid)
                    c.font = data_font
                except: c.fill = row_fill; c.font = data_font
                c.number_format = '0.0'

            elif key in ("MA20", "MA50", "MA200") and val is not None:
                c.fill = row_fill; c.font = data_font
                c.number_format = '"$"#,##0.00'

            elif key == "ATR%" and val is not None:
                c.fill = row_fill; c.font = data_font
                c.number_format = '0.00'

            else:
                c.fill = fill_white if val is None else row_fill
                c.font = data_font

        ws.row_dimensions[er].height = 15

    # ── Legend ────────────────────────────────────────────────────────────────
    legend_row = len(df) + 4
    legends = [
        ("Liq ≥70 / Sprd ≤3% / RSI ok / Above MA / Trend Up", "C6EFCE", "276221"),
        ("Liq 40-69 / Sprd 3-6% / Sideways / RSI caution",     "FFEB9C", "9C5700"),
        ("Liq <40 / Sprd >6% / RSI >70 / Below MA / Trend Dn", "FFC7CE", "9C0006"),
        ("Price < $120 (salmon)",                               "FCE4D6", "B71C1C"),
        ("Signal: BUY",      "00B050", "FFFFFF"),
        ("Signal: BUY DIP",  "92D050", "276221"),
        ("Signal: WATCH",    "FFEB9C", "9C5700"),
        ("Signal: AVOID",    "FFC7CE", "9C0006"),
        ("52W Pos >80% or <20% (yellow = extremes)",           "FFEB9C", "9C5700"),
    ]
    lbl = ws.cell(row=legend_row, column=1, value="Colour Key:")
    lbl.font = Font(bold=True, name="Calibri", size=9, color="1F4E79")
    for i, (text, bg, fg) in enumerate(legends):
        lc = ws.cell(row=legend_row, column=i + 2, value=text)
        lc.fill = PatternFill("solid", fgColor=bg)
        lc.font = Font(name="Calibri", size=8, color=fg)
        lc.alignment = Alignment(horizontal="center")

    wb.save(out_path)
    print(f"\nSaved → {out_path}")
    print(f"Tickers : {len(df):,}")


# ─── MAIN ────────────────────────────────────────────────────────────────────
def main():
    df_raw  = load_spreads()
    df_agg  = aggregate(df_raw)
    if df_agg.empty:
        print("No tickers passed the hard filters. Try relaxing thresholds.")
        return
    df_scored = score(df_agg)
    df_scored = enrich_with_technicals(df_scored)

    print(f"\nTop 20 most liquid tickers:")
    print(df_scored[["Rank", "Ticker", "Liquidity_Score",
                      "Avg_Spread_%", "Avg_Vol", "Avg_OI", "Signal", "3M_Trend", "RSI_14"]].head(20).to_string(index=False))

    ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    out_path = os.path.join(SCRIPT_DIR, f"liquid_tickers_{ts}.xlsx")
    write_excel(df_scored, out_path)


if __name__ == "__main__":
    main()


