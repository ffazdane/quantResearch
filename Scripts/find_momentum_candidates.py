"""
find_momentum_candidates.py
----------------------------
Reads the High Vol Optionable ticker list, fetches 2yr daily OHLCV + volume
for every ticker, then profiles each one against the AAOI / SNDK / MU archetype:

  "Stage-2 Breakout with Structural Tailwind"
  ─────────────────────────────────────────────
  • Strong multi-month momentum  (3M ≥ +30 %, 6M ≥ +50 %)
  • Price in a healthy uptrend   (above MA50 & MA200)
  • Not overextended yet         (RSI < 72, vs MA200 < +150 %)
  • Volume expanding on the way up (recent avg vol > 6M avg vol)
  • ATR% ≥ 3 % daily             (enough volatility for options interest)
  • 52W position 40–90 %         (mid-range → still has room to run)
  • Price ≥ $10                  (enough premium for meaningful calls)

Outputs an Excel workbook with two sheets:
  • "Archetype Profile"  — AAOI, SNDK, MU analysis (reference / benchmark)
  • "Candidates"         — all optionable tickers, scored 0–100, sorted by score
                           Green rows = Score ≥ 70 (strong match)
                           Yellow rows = Score 50–69 (watch list)

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" find_momentum_candidates.py
"""

import os
import glob
import copy
import json
import datetime
import requests
import urllib3
import numpy as np
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─── PATHS ───────────────────────────────────────────────────────────────────
HERE         = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT = os.path.dirname(HERE)
OUTPUT_DIR   = os.path.join(TICKERS_ROOT, "Output Excel")
os.makedirs(OUTPUT_DIR, exist_ok=True)

SEARCH_DIRS  = [OUTPUT_DIR, TICKERS_ROOT, HERE]

# ─── ARCHETYPE REFERENCE TICKERS ─────────────────────────────────────────────
# These are the exemplars; the script will profile them and score all candidates
# against the same criteria.
ARCHETYPES = ["AAOI", "SNDK", "MU", "NVDA", "AVGO"]

# ─── YAHOO FINANCE AUTH ───────────────────────────────────────────────────────
YF_UA           = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
YF_HEADERS_HTML = {"User-Agent": YF_UA, "Accept": "text/html,application/xhtml+xml"}
YF_HEADERS      = {"User-Agent": YF_UA, "Accept": "application/json"}
MAX_WORKERS     = 30

# ─── STYLES ───────────────────────────────────────────────────────────────────
CLR_HEADER  = "1F4E79"
CLR_TITLE   = "2E75B6"
CLR_ALT     = "DEEAF1"
thin        = Side(style="thin", color="CCCCCC")
BORDER      = Border(left=thin, right=thin, top=thin, bottom=thin)


# ─── SOURCE DATA ──────────────────────────────────────────────────────────────
def latest(pattern):
    files = []
    for d in SEARCH_DIRS:
        files.extend(glob.glob(os.path.join(d, pattern)))
    return sorted(files, key=lambda f: os.path.basename(f))[-1] if files else None


def load_optionable_tickers() -> list[str]:
    """Load tickers from the latest High Vol Optionable Excel."""
    f = latest("high_vol_optionable_*.xlsx")
    if not f:
        print("[WARN] high_vol_optionable_*.xlsx not found — using liquid_tickers fallback")
        f = latest("liquid_tickers_*.xlsx")
    if not f:
        raise FileNotFoundError("No optionable ticker source file found.")
    print(f"Loading tickers from: {os.path.basename(f)}")
    df = pd.read_excel(f, header=1)    # row 0 = title, row 1 = headers
    df.columns = [str(c).strip() for c in df.columns]
    # look for a "Ticker" or "Symbol" column
    sym_col = next((c for c in df.columns if c.lower() in ("ticker", "symbol")), df.columns[0])
    tickers = df[sym_col].dropna().str.strip().str.upper().unique().tolist()
    tickers = [t for t in tickers if 1 <= len(t) <= 10 and t.isalpha()]
    print(f"  {len(tickers):,} tickers loaded")
    return sorted(tickers)


# ─── YAHOO FINANCE SESSION + FETCH ───────────────────────────────────────────
def init_session():
    s = requests.Session()
    s.verify = False
    s.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    crumb = s.get("https://query2.finance.yahoo.com/v1/test/getcrumb",
                  headers=YF_HEADERS_HTML, timeout=15).text.strip()
    return s, crumb


def fetch_ohlcv(ticker: str, session, crumb) -> dict | None:
    """Fetch 2yr daily OHLCV+volume. Returns dict or None."""
    url = f"https://query2.finance.yahoo.com/v8/finance/chart/{ticker}"
    try:
        r = session.get(url, params={"interval": "1d", "range": "2y", "crumb": crumb},
                        headers=YF_HEADERS, timeout=15)
        if r.status_code != 200:
            return None
        d   = r.json()
        res = (d.get("chart") or {}).get("result")
        if not res:
            return None
        res0  = res[0]
        meta  = res0.get("meta", {})
        quote = (res0.get("indicators", {}).get("quote") or [{}])[0]
        closes  = quote.get("close",  [])
        highs   = quote.get("high",   [])
        lows    = quote.get("low",    [])
        volumes = quote.get("volume", [])
        closes  = [c for c in closes  if c is not None]
        highs   = [h for h in highs   if h is not None]
        lows    = [l for l in lows    if l is not None]
        volumes = [v for v in volumes if v is not None]
        if len(closes) < 60:
            return None
        return {
            "closes": closes, "highs": highs,
            "lows": lows, "volumes": volumes,
            "company": meta.get("shortName") or meta.get("longName") or "",
            "sector": meta.get("sector", ""),
            "industry": meta.get("industry", ""),
            "mkt_cap": meta.get("marketCap"),
        }
    except Exception:
        return None


def parallel_fetch(tickers: list[str]) -> dict:
    print(f"\nFetching 2yr price history for {len(tickers):,} tickers…")
    session, crumb = init_session()
    results = {}
    done = 0
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futs = {pool.submit(fetch_ohlcv, t, session, crumb): t for t in tickers}
        for fut in as_completed(futs):
            t = futs[fut]
            data = fut.result()
            if data:
                results[t] = data
            done += 1
            if done % 100 == 0 or done == len(tickers):
                print(f"  {done}/{len(tickers)}  —  {len(results)} with data")
    return results


# ─── FEATURE COMPUTATION ─────────────────────────────────────────────────────
def compute_features(ticker: str, data: dict) -> dict:
    closes  = data["closes"]
    highs   = data["highs"]
    lows    = data["lows"]
    volumes = data["volumes"]
    n       = len(closes)
    price   = closes[-1]

    # Helper: safe trailing return
    def ret(days):
        if n > days:
            return round((closes[-1] / closes[-(days+1)] - 1) * 100, 1)
        return None

    # Momentum
    r1m  = ret(21)
    r3m  = ret(63)
    r6m  = ret(126)
    r1y  = ret(252) if n >= 252 else ret(n - 1)

    # Moving averages
    ma20  = float(np.mean(closes[-20:]))  if n >= 20  else None
    ma50  = float(np.mean(closes[-50:]))  if n >= 50  else None
    ma200 = float(np.mean(closes[-200:])) if n >= 200 else None

    vs_ma50  = round((price / ma50  - 1) * 100, 1) if ma50  else None
    vs_ma200 = round((price / ma200 - 1) * 100, 1) if ma200 else None

    # Trend: price > MA50 > MA200
    in_stage2 = bool(ma50 and ma200 and price > ma50 > ma200)

    # RSI(14)
    changes = np.diff(closes[-15:]) if n >= 15 else np.diff(closes)
    gains   = np.where(changes > 0, changes, 0.0)
    losses  = np.where(changes < 0, -changes, 0.0)
    ag = float(np.mean(gains))  if len(gains)  > 0 else 0.0
    al = float(np.mean(losses)) if len(losses) > 0 else 0.0
    rsi = round(100 - (100 / (1 + ag / al)), 1) if al > 0 else 100.0

    # ATR(14)
    n_atr = min(14, n - 1)
    trs = []
    for i in range(1, n_atr + 1):
        idx = -(n_atr - i + 1)
        h  = highs[idx]  if abs(idx) <= len(highs)  and highs[idx]  else price
        l  = lows[idx]   if abs(idx) <= len(lows)   and lows[idx]   else price
        pc = closes[idx - 1]
        trs.append(max(h - l, abs(h - pc), abs(l - pc)))
    atr_pct = round(float(np.mean(trs)) / price * 100, 2) if (trs and price) else None

    # 52-week position
    hi52 = max(closes[-252:]) if n >= 252 else max(closes)
    lo52 = min(closes[-252:]) if n >= 252 else min(closes)
    pos52 = round((price - lo52) / (hi52 - lo52) * 100, 1) if hi52 != lo52 else 50.0

    # Volume trend: recent 20d avg vs 6M avg
    vol_recent = float(np.mean(volumes[-20:])) if len(volumes) >= 20 else None
    vol_6m     = float(np.mean(volumes[-126:])) if len(volumes) >= 126 else None
    vol_trend  = round(vol_recent / vol_6m, 2) if (vol_recent and vol_6m and vol_6m > 0) else None

    # Max drawdown from 2yr peak
    peak = max(closes)
    dd   = round((closes[-1] / peak - 1) * 100, 1)

    # Annualised volatility (30d)
    rets_30 = np.diff(np.log(closes[-31:])) if n >= 31 else []
    ann_vol = round(float(np.std(rets_30) * np.sqrt(252) * 100), 1) if len(rets_30) >= 10 else None

    return {
        "Ticker"     : ticker,
        "Company"    : data.get("company", ""),
        "Sector"     : data.get("sector", ""),
        "Industry"   : data.get("industry", ""),
        "Price"      : round(price, 2),
        "Mkt_Cap_B"  : round(data["mkt_cap"] / 1e9, 1) if data.get("mkt_cap") else None,
        "1M_%"       : r1m,
        "3M_%"       : r3m,
        "6M_%"       : r6m,
        "1Y_%"       : r1y,
        "MA50"       : round(ma50,  2) if ma50  else None,
        "MA200"      : round(ma200, 2) if ma200 else None,
        "vs_MA50%"   : vs_ma50,
        "vs_MA200%"  : vs_ma200,
        "Stage2"     : "Yes" if in_stage2 else "No",
        "RSI_14"     : rsi,
        "ATR%"       : atr_pct,
        "52W_Pos%"   : pos52,
        "Vol_Trend"  : vol_trend,
        "Ann_Vol%"   : ann_vol,
        "DD_2yr%"    : dd,
    }


# ─── LEVERAGED / INVERSE ETF FILTER ─────────────────────────────────────────
_LEVERED_KW = [
    "2x", "3x", "1.5x", "-1x", "-2x", "-3x",
    "ultrashort", "ultralong", "ultra short", "ultra long",
    "ultra pro", "ultrapro",
    "daily bull", "daily bear",
    "2x shares", "3x shares",
    "leveraged", "inverse",
    "bear 3x", "bull 3x", "bear 2x", "bull 2x",
    "short s&p", "short dow", "short nasdaq", "short russell",
    "short 20+", "short 7-10", "short tlt",
]

def is_leveraged(company: str) -> bool:
    """Return True if company name indicates a leveraged/inverse product."""
    low = company.lower()
    return any(kw in low for kw in _LEVERED_KW)


# ─── SCORING ─────────────────────────────────────────────────────────────────
def score_candidate(f: dict) -> dict:
    """
    Score 0–100 against the AAOI/SNDK/MU archetype.
    Criteria                                            Max pts
    ─────────────────────────────────────────────────────────────
    6M return ≥ 50 %                                      20
    3M return ≥ 20 %                                       15
    1M return ≥  5 %                                        5
    Price > MA50 > MA200  (Stage 2)                        15
    vs MA200 0–150 %  (not too overextended)               10
    RSI 35–68  (healthy momentum, not overbought)          10
    ATR% ≥ 3 %  (volatile enough)                          10
    52W Pos 40–90 %  (room to run)                         10
    Volume trend ≥ 1.1 × 6M avg                            5
    """
    pts = 0

    r6m   = f.get("6M_%")
    r3m   = f.get("3M_%")
    r1m   = f.get("1M_%")
    s2    = f.get("Stage2") == "Yes"
    vmx   = f.get("vs_MA200%")
    rsi   = f.get("RSI_14")
    atr   = f.get("ATR%")
    pos52 = f.get("52W_Pos%")
    vt    = f.get("Vol_Trend")
    price = f.get("Price", 0)

    if price and price < 5:
        return dict(f, Score=0, Grade="SKIP")

    if is_leveraged(f.get("Company", "")):
        return dict(f, Score=0, Grade="SKIP")

    # 6M momentum
    if r6m is not None:
        if r6m >= 100: pts += 20
        elif r6m >= 50: pts += 20
        elif r6m >= 30: pts += 14
        elif r6m >= 15: pts += 8
        elif r6m >= 5:  pts += 3

    # 3M momentum
    if r3m is not None:
        if r3m >= 40: pts += 15
        elif r3m >= 20: pts += 15
        elif r3m >= 10: pts += 9
        elif r3m >= 5:  pts += 4

    # 1M momentum (confirmation of recent strength)
    if r1m is not None:
        if r1m >= 10: pts += 5
        elif r1m >= 5: pts += 5
        elif r1m >= 0: pts += 2

    # Stage 2 uptrend
    if s2:
        pts += 15

    # vs MA200: sweet spot is 10–150 % above (meaningful uptrend, not parabolic)
    if vmx is not None:
        if 10 <= vmx <= 150:   pts += 10
        elif 0 < vmx < 10:     pts += 5
        elif 150 < vmx <= 250: pts += 5

    # RSI: healthy range
    if rsi is not None:
        if 40 <= rsi <= 65:     pts += 10
        elif 30 <= rsi < 40:    pts += 7
        elif 65 < rsi <= 72:    pts += 6

    # ATR% volatility
    if atr is not None:
        if atr >= 5:    pts += 10
        elif atr >= 3:  pts += 10
        elif atr >= 2:  pts += 5

    # 52W position
    if pos52 is not None:
        if 40 <= pos52 <= 85:  pts += 10
        elif 85 < pos52 <= 95: pts += 6
        elif 20 <= pos52 < 40: pts += 5

    # Volume trend
    if vt is not None:
        if vt >= 1.3:   pts += 5
        elif vt >= 1.1: pts += 5
        elif vt >= 0.9: pts += 2

    pts = min(pts, 100)

    if pts >= 70:   grade = "STRONG"
    elif pts >= 55: grade = "WATCH"
    elif pts >= 40: grade = "MONITOR"
    else:           grade = "PASS"

    return dict(f, Score=pts, Grade=grade)


# ─── EXCEL OUTPUT ─────────────────────────────────────────────────────────────
CAND_COLS = [
    ("Rank",         5),  ("Ticker",      9),  ("Company",       35),
    ("Sector",      18),  ("Price",        9),  ("Mkt Cap $B",   10),
    ("Score",        7),  ("Grade",       10),  ("1M %",          8),
    ("3M %",         8),  ("6M %",         8),  ("1Y %",          8),
    ("Stage2",       8),  ("vs MA50%",     9),  ("vs MA200%",    10),
    ("RSI",          7),  ("ATR%",         7),  ("52W Pos%",      9),
    ("Vol Trend",    9),  ("Ann Vol%",     9),  ("DD 2yr%",       9),
]
CAND_KEYS = [
    "Rank", "Ticker", "Company", "Sector", "Price", "Mkt_Cap_B",
    "Score", "Grade", "1M_%", "3M_%", "6M_%", "1Y_%",
    "Stage2", "vs_MA50%", "vs_MA200%", "RSI_14", "ATR%", "52W_Pos%",
    "Vol_Trend", "Ann_Vol%", "DD_2yr%",
]

ARCH_COLS = [
    ("Ticker",    9), ("Company",  35), ("Sector",  20), ("Price",   9),
    ("1M %",      8), ("3M %",      8), ("6M %",     8), ("1Y %",    8),
    ("Stage2",    8), ("vs MA50%",  9), ("vs MA200%",10),("RSI",     7),
    ("ATR%",      7), ("52W Pos%",  9), ("Vol Trend",9), ("Ann Vol%",9),
    ("Score",     7), ("Grade",    10),
]
ARCH_KEYS = [
    "Ticker", "Company", "Sector", "Price",
    "1M_%", "3M_%", "6M_%", "1Y_%",
    "Stage2", "vs_MA50%", "vs_MA200%", "RSI_14", "ATR%", "52W_Pos%",
    "Vol_Trend", "Ann_Vol%", "Score", "Grade",
]


def _pf(hex_bg):  return PatternFill("solid", fgColor=hex_bg)
def _ft(bold=False, color="000000", size=10):
    return Font(name="Calibri", size=size, bold=bold, color=color)

def _style_value(ws, er, ci, val, key, row_fill, base_font):
    c = ws.cell(row=er, column=ci, value=val)
    c.border    = BORDER
    c.alignment = Alignment(horizontal="center")
    c.fill      = row_fill
    c.font      = base_font

    g_fill   = _pf("C6EFCE"); g_font  = _ft(color="276221")
    y_fill   = _pf("FFEB9C"); y_font  = _ft(color="9C5700")
    r_fill   = _pf("FFC7CE"); r_font  = _ft(color="9C0006")
    gr_fill  = _pf("D9D9D9"); gr_font = _ft(color="666666")

    if val is None:
        c.fill = gr_fill; c.font = gr_font; return c

    if key == "Grade":
        fills = {"STRONG": g_fill, "WATCH": y_fill, "MONITOR": y_fill, "PASS": gr_fill, "SKIP": r_fill}
        fonts = {"STRONG": _ft(True,"276221"), "WATCH": _ft(True,"9C5700"),
                 "MONITOR": _ft(False,"9C5700"), "PASS": gr_font, "SKIP": _ft(True,"9C0006")}
        c.fill = fills.get(str(val), row_fill); c.font = fonts.get(str(val), base_font)

    elif key == "Score":
        try:
            v = float(val)
            if v >= 70:   c.fill = g_fill; c.font = _ft(True,"276221")
            elif v >= 55: c.fill = y_fill; c.font = _ft(True,"9C5700")
            elif v >= 40: c.fill = y_fill; c.font = base_font
            else:         c.fill = gr_fill; c.font = gr_font
        except: pass
        c.number_format = "0"

    elif key in ("1M_%","3M_%","6M_%","1Y_%","vs_MA50%","vs_MA200%"):
        c.number_format = '+0.0%;-0.0%;0.0%'
        try:
            v = float(val)
            threshold = {"1M_%":5, "3M_%":15, "6M_%":30}.get(key, 20)
            if v > threshold:    c.fill = g_fill; c.font = g_font
            elif v > 0:          c.fill = _pf("E2EFDA"); c.font = _ft(color="276221")
            elif v > -threshold: c.fill = y_fill; c.font = y_font
            else:                c.fill = r_fill; c.font = r_font
        except: pass

    elif key == "Stage2":
        if str(val) == "Yes":
            c.fill = g_fill; c.font = _ft(True,"276221")
        else:
            c.fill = gr_fill; c.font = gr_font

    elif key == "RSI_14":
        c.number_format = "0.0"
        try:
            v = float(val)
            if 40 <= v <= 65:      c.fill = g_fill; c.font = g_font
            elif v < 30 or v > 72: c.fill = r_fill; c.font = r_font
            else:                   c.fill = y_fill; c.font = y_font
        except: pass

    elif key == "ATR%":
        c.number_format = "0.0"
        try:
            v = float(val)
            if v >= 3: c.fill = g_fill; c.font = g_font
            elif v >= 2: c.fill = y_fill; c.font = y_font
        except: pass

    elif key == "52W_Pos%":
        c.number_format = "0"
        try:
            v = float(val)
            if 40 <= v <= 85:  c.fill = g_fill; c.font = g_font
            elif v > 90:        c.fill = r_fill; c.font = r_font
            else:               c.fill = y_fill; c.font = y_font
        except: pass

    elif key == "Vol_Trend":
        c.number_format = "0.00"
        try:
            v = float(val)
            if v >= 1.1: c.fill = g_fill; c.font = g_font
            elif v < 0.8: c.fill = r_fill; c.font = r_font
        except: pass

    elif key == "Price":
        c.number_format = '"$"#,##0.00'

    elif key == "Mkt_Cap_B":
        c.number_format = '"$"#,##0.0"B"'

    elif key in ("Ann_Vol%", "DD_2yr%"):
        c.number_format = "0.0"

    return c


def write_excel(arch_records: list[dict], cand_records: list[dict], out_path: str):
    wb = Workbook()
    wb.remove(wb.active)

    today = datetime.date.today().isoformat()

    # ── Sheet 1: Archetype Profile ────────────────────────────────────────────
    ws_a = wb.create_sheet("Archetype Profile")
    title = f"Archetype Profile — AAOI / SNDK / MU Price-Behavior Benchmark  |  {today}"
    tc = ws_a.cell(row=1, column=1, value=title)
    tc.font = _ft(True, "FFFFFF", 12); tc.fill = _pf(CLR_HEADER)
    tc.alignment = Alignment(horizontal="left")
    ws_a.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ARCH_COLS))
    ws_a.row_dimensions[1].height = 22

    # Criteria explanation row
    criteria = (
        "Scoring criteria: 6M ≥50% (+20 pts) | 3M ≥20% (+15) | Stage2 (+15) | "
        "vs MA200 10–150% (+10) | RSI 40–65 (+10) | ATR%≥3 (+10) | 52W 40–90% (+10) | Vol trend (+5) | 1M ≥5% (+5)"
    )
    cr = ws_a.cell(row=2, column=1, value=criteria)
    cr.font = _ft(False, "FFFFFF", 9); cr.fill = _pf(CLR_TITLE)
    cr.alignment = Alignment(horizontal="left")
    ws_a.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(ARCH_COLS))

    hdr_fill = _pf(CLR_HEADER); hdr_font = _ft(True, "FFFFFF")
    for ci, (col_name, col_w) in enumerate(ARCH_COLS, start=1):
        c = ws_a.cell(row=3, column=ci, value=col_name)
        c.fill = hdr_fill; c.font = hdr_font
        c.alignment = Alignment(horizontal="center"); c.border = BORDER
        ws_a.column_dimensions[get_column_letter(ci)].width = col_w
    ws_a.freeze_panes = "A4"

    fills_row = [_pf("FFFFFF"), _pf(CLR_ALT)]
    for ri, rec in enumerate(arch_records):
        er      = ri + 4
        rf      = fills_row[ri % 2]
        bf      = _ft()
        for ci, key in enumerate(ARCH_KEYS, start=1):
            val = rec.get(key)
            _style_value(ws_a, er, ci, val, key, rf, bf)

    # ── Sheet 2: Candidates ───────────────────────────────────────────────────
    ws_c = wb.create_sheet("Candidates")
    title2 = (
        f"Momentum Candidates — AAOI/SNDK/MU Archetype Screen  |  {today}  |  "
        f"STRONG ≥70 pts  WATCH 55–69  MONITOR 40–54"
    )
    tc2 = ws_c.cell(row=1, column=1, value=title2)
    tc2.font = _ft(True, "FFFFFF", 12); tc2.fill = _pf(CLR_HEADER)
    tc2.alignment = Alignment(horizontal="left")
    ws_c.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(CAND_COLS))
    ws_c.row_dimensions[1].height = 22

    for ci, (col_name, col_w) in enumerate(CAND_COLS, start=1):
        c = ws_c.cell(row=2, column=ci, value=col_name)
        c.fill = hdr_fill; c.font = hdr_font
        c.alignment = Alignment(horizontal="center"); c.border = BORDER
        ws_c.column_dimensions[get_column_letter(ci)].width = col_w
    ws_c.row_dimensions[2].height = 18
    ws_c.freeze_panes = "C3"

    GRADE_FILLS = {
        "STRONG":  _pf("C6EFCE"),
        "WATCH":   _pf("FFEB9C"),
        "MONITOR": _pf("DEEAF1"),
        "PASS":    _pf("F2F2F2"),
        "SKIP":    _pf("F2F2F2"),
    }

    for ri, rec in enumerate(cand_records):
        er    = ri + 3
        grade = rec.get("Grade", "PASS")
        rf    = GRADE_FILLS.get(grade, _pf("FFFFFF"))
        bf    = _ft(bold=(grade == "STRONG"))
        for ci, key in enumerate(CAND_KEYS, start=1):
            val = rec.get(key)
            _style_value(ws_c, er, ci, val, key, rf, bf)
        ws_c.row_dimensions[er].height = 14

    # Legend
    lr = len(cand_records) + 4
    lbl = ws_c.cell(row=lr, column=1, value="Legend:")
    lbl.font = _ft(True, CLR_HEADER)
    legends = [
        ("STRONG (≥70 pts) — matches AAOI/SNDK/MU archetype",    "C6EFCE", "276221"),
        ("WATCH  (55–69) — developing momentum, monitor closely", "FFEB9C", "9C5700"),
        ("MONITOR (40–54) — early signals, check back in 4-6 wk", "DEEAF1", "2E75B6"),
        ("6M%/3M%/1M%: green = above threshold, red = negative",  "FFFFFF", "000000"),
        ("RSI green=40–65, yellow=65–72, red=<30 or >72",         "FFFFFF", "000000"),
        ("52W Pos%: green=40–85% of range (room to run)",         "FFFFFF", "000000"),
    ]
    for i, (txt, bg, fg) in enumerate(legends):
        lc = ws_c.cell(row=lr, column=i + 2, value=txt)
        lc.fill = _pf(bg); lc.font = _ft(False, fg, 8)
        lc.alignment = Alignment(horizontal="left")

    wb.save(out_path)
    print(f"\nSaved → {out_path}")


# ─── MAIN ─────────────────────────────────────────────────────────────────────
def main():
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")

    # 1. Load universe
    tickers = load_optionable_tickers()

    # Ensure archetypes are always included
    for t in ARCHETYPES:
        if t not in tickers:
            tickers.append(t)

    # 2. Fetch price history in parallel
    raw = parallel_fetch(tickers)

    # 3. Compute features + score
    all_feats = []
    for t in tickers:
        if t not in raw:
            continue
        feats  = compute_features(t, raw[t])
        scored = score_candidate(feats)
        all_feats.append(scored)

    # 4. Separate archetypes + sort candidates
    arch_recs = [r for r in all_feats if r["Ticker"] in ARCHETYPES]
    arch_recs.sort(key=lambda r: r["Ticker"])

    cand_recs = [r for r in all_feats if r["Grade"] != "SKIP"]
    cand_recs.sort(key=lambda r: r["Score"], reverse=True)
    for i, r in enumerate(cand_recs, 1):
        r["Rank"] = i

    strong = [r for r in cand_recs if r["Grade"] == "STRONG"]
    watch  = [r for r in cand_recs if r["Grade"] == "WATCH"]
    print(f"\n{'='*60}")
    print(f"  STRONG matches (Score ≥ 70):  {len(strong)}")
    print(f"  WATCH  (55–69):               {len(watch)}")
    print(f"  Total scored:                 {len(cand_recs)}")
    print(f"{'='*60}")
    print("\nTop 20 Candidates:")
    hdr = f"{'Rank':>4}  {'Ticker':<8}  {'Score':>5}  {'Grade':<8}  "
    hdr += f"{'6M%':>7}  {'3M%':>7}  {'1M%':>7}  {'Stage2':<7}  {'RSI':>6}  {'ATR%':>6}"
    print(hdr)
    print("-" * len(hdr))
    for r in cand_recs[:20]:
        print(f"{r.get('Rank',0):>4}  {r['Ticker']:<8}  {r.get('Score',0):>5}  "
              f"{r.get('Grade','?'):<8}  {r.get('6M_%',0) or 0:>7.1f}  "
              f"{r.get('3M_%',0) or 0:>7.1f}  {r.get('1M_%',0) or 0:>7.1f}  "
              f"{r.get('Stage2','?'):<7}  {r.get('RSI_14',0) or 0:>6.1f}  "
              f"{r.get('ATR%',0) or 0:>6.1f}")

    out_path = os.path.join(OUTPUT_DIR, f"momentum_candidates_{ts}.xlsx")
    write_excel(arch_recs, cand_recs, out_path)


if __name__ == "__main__":
    main()
