"""
calendar_portfolio.py
---------------------
Builds a 20-25 ticker CALL CALENDAR SPREAD portfolio (20/40 DTE, ~25 delta)
designed to profit across BEAR / SIDEWAYS / BULL market conditions.

Logic:
  1. Loads cluster assignments (8 non-correlated segments) from latest
     correlation_clusters_*.xlsx
  2. Takes top-N candidates per cluster by Liquidity Score
  3. Fetches Yahoo Finance option chains at ~20 DTE and ~40 DTE monthly expiries
  4. Uses Black-Scholes delta to locate the 25-delta OTM call strike
  5. Computes calendar spread metrics: net debit, theta capture, IV ratio,
     break-even range, risk/reward
  6. Scores each ticker for calendar suitability; selects best 2-3 per cluster
  7. Tags each pick with its Market Condition Fit (Bear / Sideways / Bull)
  8. Writes a detailed Excel trade blotter + cluster map sheet

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" calendar_portfolio.py
"""

import os, glob, time, datetime, requests, urllib3
import numpy as np
import pandas as pd
from scipy.stats import norm
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─── CONFIG ──────────────────────────────────────────────────────────────────
SCRIPT_DIR  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Output Excel")  # output folder
os.makedirs(SCRIPT_DIR, exist_ok=True)  # ensure output folder exists
TARGET_DTE_SHORT = 20          # short leg target DTE
TARGET_DTE_LONG  = 40          # long leg target DTE
TARGET_DELTA     = 0.25        # ~25 delta OTM call
RISK_FREE        = 0.05        # risk-free rate
CANDS_PER_CLUSTER = 6          # candidates to evaluate per cluster
PICKS_PER_CLUSTER = 3          # max picks per cluster in final portfolio
MAX_WORKERS      = 15

# Market condition per cluster (based on cluster theme from prior analysis)
CLUSTER_CONDITION = {
    1: "Bull",      # Semis / High-beta / Crypto-adjacent
    2: "Bull",      # Data infrastructure / Power
    3: "Sideways",  # Established semis / Hardware
    4: "Bear",      # Gold / Industrials / Defense
    5: "Sideways",  # Mega-cap / Financials
    6: "Sideways",  # Enterprise SaaS / Security
    7: "Bear",      # Energy / Oil
    8: "Bear",      # Defensives / Consumer staples
}

# Excel palette
CLR_HEADER  = "1F4E79"
CLR_TITLE   = "2E75B6"
CLR_BULL    = "E2EFDA"   # green  – bull picks
CLR_BEAR    = "FCE4D6"   # salmon – bear picks
CLR_SIDE    = "FFF2CC"   # yellow – sideways picks
CLR_TOP     = "D6E4F0"   # blue   – overall header
CLUSTER_FILLS = [
    "D6E4F0","FCE4D6","E2EFDA","FFF2CC","EAD1DC",
    "D9EAD3","CFE2F3","F4CCCC","D9D2E9","FFF3E0",
]
thin   = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

YF_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
         "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
YF_HEADERS_HTML = {"User-Agent": YF_UA,
                   "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"}
YF_HEADERS      = {"User-Agent": YF_UA, "Accept": "application/json"}


# ─── AUTH ────────────────────────────────────────────────────────────────────
def init_session():
    s = requests.Session()
    s.verify = False
    s.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    crumb = s.get("https://query2.finance.yahoo.com/v1/test/getcrumb",
                  headers=YF_HEADERS_HTML, timeout=15).text.strip()
    print(f"Crumb: {crumb!r}")
    return s, crumb


# ─── BLACK-SCHOLES HELPERS ───────────────────────────────────────────────────
def bs_call_delta(S, K, T, sigma, r=RISK_FREE):
    """Call delta via Black-Scholes. Returns None on bad inputs."""
    try:
        if T <= 0 or sigma <= 0 or S <= 0 or K <= 0:
            return None
        d1 = (np.log(S / K) + (r + 0.5 * sigma**2) * T) / (sigma * np.sqrt(T))
        return float(norm.cdf(d1))
    except Exception:
        return None


def bs_call_price(S, K, T, sigma, r=RISK_FREE):
    """Black-Scholes call price."""
    try:
        if T <= 0 or sigma <= 0:
            return max(0.0, S - K)
        d1 = (np.log(S / K) + (r + 0.5 * sigma**2) * T) / (sigma * np.sqrt(T))
        d2 = d1 - sigma * np.sqrt(T)
        return float(S * norm.cdf(d1) - K * np.exp(-r * T) * norm.cdf(d2))
    except Exception:
        return None


def approx_25delta_strike(S, T, sigma):
    """Fast approximation: 25-delta call strike ≈ S * exp(0.674 * σ * √T)."""
    try:
        return S * np.exp(0.674 * sigma * np.sqrt(T))
    except Exception:
        return S * 1.05   # fallback: 5% OTM


# ─── OPTION FETCH ────────────────────────────────────────────────────────────
def is_monthly(dt: datetime.date) -> bool:
    """3rd Thursday or Friday of month."""
    return dt.weekday() in (3, 4) and 15 <= dt.day <= 21


def find_expiry(exp_list, target_dte: int, today: datetime.date,
                prefer_monthly=True):
    """
    From a list of unix timestamps, pick expiry closest to target_dte.
    If prefer_monthly=True, filter to monthly expirations first;
    fall back to all if none within 15 DTE of target.
    """
    candidates = []
    for ts in exp_list:
        dt  = datetime.date.fromtimestamp(ts)
        dte = (dt - today).days
        if dte < 5:
            continue
        is_m = is_monthly(dt)
        candidates.append((abs(dte - target_dte), dte, dt, ts, is_m))

    if prefer_monthly:
        monthly = [c for c in candidates if c[4]]
        # Only use monthly filter if a monthly option is within 15 DTE of target
        close_monthly = [c for c in monthly if c[0] <= 15]
        pool = close_monthly if close_monthly else (monthly if monthly else candidates)
    else:
        pool = candidates

    if not pool:
        return None, 0, 0
    pool.sort()
    _, dte, dt, ts, _ = pool[0]
    return dt, dte, ts


def fetch_option_chain(ticker: str, session: requests.Session, crumb: str,
                       today: datetime.date):
    """
    Returns dict with keys:
      price, short_exp, short_dte, short_calls,
      long_exp,  long_dte,  long_calls
    or None on failure.
    """
    url = f"https://query2.finance.yahoo.com/v7/finance/options/{ticker}"
    try:
        r1 = session.get(url, params={"crumb": crumb}, headers=YF_HEADERS, timeout=15)
        if r1.status_code != 200:
            return None
        d1   = r1.json()
        res1 = (d1.get("optionChain") or {}).get("result")
        if not res1:
            return None
        res0  = res1[0]
        exps  = res0.get("expirationDates") or []
        quote = res0.get("quote") or {}
        price = quote.get("regularMarketPrice")
        if not price:
            return None

        # Short leg: any expiry closest to 20 DTE (weekly OK — more theta decay)
        # Long leg:  prefer standard monthly closest to 40 DTE
        short_dt, short_dte, short_ts = find_expiry(exps, TARGET_DTE_SHORT, today,
                                                     prefer_monthly=False)
        long_dt,  long_dte,  long_ts  = find_expiry(exps, TARGET_DTE_LONG,  today,
                                                     prefer_monthly=True)
        if not short_ts or not long_ts or short_ts == long_ts:
            return None

        def fetch_chain_at(ts):
            r = session.get(url, params={"date": ts, "crumb": crumb},
                            headers=YF_HEADERS, timeout=15)
            if r.status_code != 200:
                return []
            d = r.json()
            res = (d.get("optionChain") or {}).get("result")
            if not res:
                return []
            opts = (res[0].get("options") or [{}])[0]
            return opts.get("calls") or []

        short_calls = fetch_chain_at(short_ts)
        long_calls  = fetch_chain_at(long_ts)

        return {
            "ticker"    : ticker,
            "price"     : price,
            "short_exp" : short_dt,
            "short_dte" : short_dte,
            "short_calls": short_calls,
            "long_exp"  : long_dt,
            "long_dte"  : long_dte,
            "long_calls" : long_calls,
        }
    except Exception:
        return None


# ─── FIND 25-DELTA STRIKE IN A CHAIN ─────────────────────────────────────────
def parse_calls(raw_calls: list) -> pd.DataFrame:
    rows = []
    for o in raw_calls:
        bid = o.get("bid")
        ask = o.get("ask")
        iv  = o.get("impliedVolatility")
        k   = o.get("strike")
        if None in (bid, ask, iv, k):
            continue
        mid = (float(bid) + float(ask)) / 2
        rows.append({
            "Strike"  : float(k),
            "Bid"     : float(bid),
            "Ask"     : float(ask),
            "Mid"     : mid,
            "IV"      : float(iv),
            "Volume"  : o.get("volume") or 0,
            "OI"      : o.get("openInterest") or 0,
        })
    return pd.DataFrame(rows).sort_values("Strike").reset_index(drop=True)


def find_25d_row(df: pd.DataFrame, S: float, T_years: float) -> pd.Series | None:
    """Return the row in df whose strike is closest to 25-delta."""
    if df.empty:
        return None
    best_row, best_diff = None, 99.0
    for _, row in df.iterrows():
        delta = bs_call_delta(S, row["Strike"], T_years, row["IV"])
        if delta is None:
            continue
        diff = abs(delta - TARGET_DELTA)
        if diff < best_diff:
            best_diff = diff
            best_row  = row.copy()
            best_row["Delta"] = round(delta, 3)
    return best_row


# ─── CALENDAR METRICS ────────────────────────────────────────────────────────
def calendar_metrics(chain_data: dict) -> dict | None:
    """
    Given fetched chain data, compute calendar spread metrics at ~25-delta strike.
    Returns dict of trade metrics or None.
    """
    S        = chain_data["price"]
    short_df = parse_calls(chain_data["short_calls"])
    long_df  = parse_calls(chain_data["long_calls"])
    if short_df.empty or long_df.empty:
        return None

    T_short = chain_data["short_dte"] / 365.0
    T_long  = chain_data["long_dte"]  / 365.0

    # Find 25-delta rows
    short_row = find_25d_row(short_df, S, T_short)
    long_row  = find_25d_row(long_df,  S, T_long)
    if short_row is None or long_row is None:
        return None

    # Use short-leg 25-delta strike as the anchor
    target_k = short_row["Strike"]

    # Get long-leg row at the same or nearest strike
    long_row_matched = long_df.iloc[(long_df["Strike"] - target_k).abs().argsort()[:1]].iloc[0]

    # Spread metrics
    net_debit = float(long_row_matched["Ask"]) - float(short_row["Bid"])
    if net_debit <= 0:
        return None

    # Max theoretical profit ≈ short mid premium (if short expires worthless at that strike)
    max_profit_est = float(short_row["Mid"])
    rr = max_profit_est / net_debit  # risk/reward ratio

    # IV ratio: short IV / long IV (>1 = selling richer IV = good for calendars)
    iv_short = float(short_row["IV"]) * 100
    iv_long  = float(long_row_matched["IV"]) * 100
    iv_ratio = iv_short / iv_long if iv_long > 0 else 1.0

    # Approximate break-even range (price must stay near target_k ± some buffer)
    # At 25 delta, 1-sigma move = IV * S * sqrt(T_short)
    one_sigma = iv_short / 100 * S * np.sqrt(T_short)
    be_low    = round(target_k - one_sigma * 0.5, 2)
    be_high   = round(target_k + one_sigma * 0.5, 2)
    be_range_pct = round((be_high - be_low) / S * 100, 1)

    # Liquidity score at the specific strike
    liq_score = min(
        float(short_row.get("OI", 0)),
        float(long_row_matched.get("OI", 0)),
    )

    # Bid-ask spread % at 25-delta strike
    spread_pct_short = ((float(short_row["Ask"]) - float(short_row["Bid"])) /
                        float(short_row["Mid"]) * 100) if float(short_row["Mid"]) > 0 else 999
    spread_pct_long  = ((float(long_row_matched["Ask"]) - float(long_row_matched["Bid"])) /
                        float(long_row_matched["Mid"]) * 100) if float(long_row_matched["Mid"]) > 0 else 999

    return {
        "ticker"          : chain_data["ticker"],
        "Price"           : round(S, 2),
        "Short_Exp"       : chain_data["short_exp"].isoformat(),
        "Short_DTE"       : chain_data["short_dte"],
        "Long_Exp"        : chain_data["long_exp"].isoformat(),
        "Long_DTE"        : chain_data["long_dte"],
        "Strike"          : target_k,
        "Delta_Short"     : round(float(short_row.get("Delta", 0.25)), 3),
        "Short_Bid"       : round(float(short_row["Bid"]), 2),
        "Short_Ask"       : round(float(short_row["Ask"]), 2),
        "Short_Mid"       : round(float(short_row["Mid"]), 2),
        "Long_Bid"        : round(float(long_row_matched["Bid"]), 2),
        "Long_Ask"        : round(float(long_row_matched["Ask"]), 2),
        "Long_Mid"        : round(float(long_row_matched["Mid"]), 2),
        "Net_Debit"       : round(net_debit, 2),
        "Max_Profit_Est"  : round(max_profit_est, 2),
        "Risk_Reward"     : round(rr, 2),
        "IV_Short_%"      : round(iv_short, 1),
        "IV_Long_%"       : round(iv_long, 1),
        "IV_Ratio"        : round(iv_ratio, 3),
        "BE_Low"          : be_low,
        "BE_High"         : be_high,
        "BE_Range_%"      : be_range_pct,
        "Strike_OI"       : int(liq_score),
        "Spread_Pct_Short": round(spread_pct_short, 1),
        "Spread_Pct_Long" : round(spread_pct_long, 1),
    }


# ─── SCORING ─────────────────────────────────────────────────────────────────
def score_calendar(m: dict, liq_score: float) -> float:
    """
    Score a calendar trade 0–100.
    Higher = better candidate for the portfolio.
    """
    # IV Ratio: closeness to 1 or above (ideal ≥ 1.0)
    iv_r_score = min(m["IV_Ratio"] * 50, 50)  # cap at 50 pts

    # Risk/Reward: higher is better, scale 0–30
    rr_score = min(m["Risk_Reward"] * 15, 30)

    # Break-even width: wider = more forgiving, scale 0–20
    be_score = min(m["BE_Range_%"] * 1.0, 20)

    # Spread quality: tighter = better, 0–10
    avg_spread = (m["Spread_Pct_Short"] + m["Spread_Pct_Long"]) / 2
    spread_score = max(0, 10 - avg_spread * 0.5)

    # Liquidity bonus from our prior scoring (0–10 extra)
    liq_bonus = min(liq_score / 10, 10)

    return round(iv_r_score + rr_score + be_score + spread_score + liq_bonus, 1)


# ─── EXCEL OUTPUT ─────────────────────────────────────────────────────────────
TRADE_COLS = [
    ("Cluster",       8),  ("Market Fit",    10), ("Ticker",        9),
    ("Company",      30),  ("Price",         10), ("Strike",        9),
    ("Delta",         7),  ("Short Exp",     12), ("Short DTE",     9),
    ("Long Exp",     12),  ("Long DTE",       9), ("Short Bid",     10),
    ("Short Ask",    10),  ("Long Bid",      10), ("Long Ask",      10),
    ("Net Debit",    11),  ("Max Profit",    11), ("R/R",            7),
    ("IV Short%",    10),  ("IV Long%",      10), ("IV Ratio",       9),
    ("BE Low",        9),  ("BE High",        9), ("BE Range%",     10),
    ("Strike OI",    10),  ("Sprd% Short",   11), ("Sprd% Long",    11),
    ("Cal Score",    10),  ("Liq Score",     10),
]
TRADE_KEYS = [
    "Cluster", "Market_Fit", "ticker", "Company_Name", "Price", "Strike",
    "Delta_Short", "Short_Exp", "Short_DTE", "Long_Exp", "Long_DTE",
    "Short_Bid", "Short_Ask", "Long_Bid", "Long_Ask",
    "Net_Debit", "Max_Profit_Est", "Risk_Reward",
    "IV_Short_%", "IV_Long_%", "IV_Ratio",
    "BE_Low", "BE_High", "BE_Range_%",
    "Strike_OI", "Spread_Pct_Short", "Spread_Pct_Long",
    "Cal_Score", "Liq_Score",
]

CONDITION_FILL = {
    "Bull"    : PatternFill("solid", fgColor=CLR_BULL),
    "Bear"    : PatternFill("solid", fgColor=CLR_BEAR),
    "Sideways": PatternFill("solid", fgColor=CLR_SIDE),
}

MONEY = '"$"#,##0.00'
NUM   = "#,##0"
PCT   = '0.0"%"'
DEC2  = "0.00"
DEC3  = "0.000"

COL_FMTS = {
    "Price": MONEY, "Strike": MONEY, "Delta_Short": DEC3,
    "Short_Bid": MONEY, "Short_Ask": MONEY, "Long_Bid": MONEY, "Long_Ask": MONEY,
    "Net_Debit": MONEY, "Max_Profit_Est": MONEY,
    "Risk_Reward": DEC2, "IV_Short_%": '0.0"%"', "IV_Long_%": '0.0"%"',
    "IV_Ratio": DEC3, "BE_Low": MONEY, "BE_High": MONEY,
    "BE_Range_%": PCT, "Strike_OI": NUM,
    "Spread_Pct_Short": PCT, "Spread_Pct_Long": PCT,
    "Cal_Score": "0.0", "Liq_Score": "0.0",
}


def write_excel(portfolio: list, all_metrics: dict, cluster_map: dict, ts: str,
                df_all_tickers=None):
    wb = Workbook()
    today_str = datetime.date.today().isoformat()

    # ── Sheet 1: Portfolio Trade Blotter ────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Portfolio"

    tc = ws1.cell(row=1, column=1,
                  value=f"Call Calendar Portfolio  |  {TARGET_DTE_SHORT}/{TARGET_DTE_LONG} DTE  "
                        f"|  ~{int(TARGET_DELTA*100)}Δ OTM Strike  |  {today_str}")
    tc.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc.fill = PatternFill("solid", fgColor=CLR_TITLE)
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(TRADE_COLS))
    ws1.row_dimensions[1].height = 22

    # Legend row
    for ci, label, clr in [(1, "■ Bull", CLR_BULL), (2, "■ Sideways", CLR_SIDE), (3, "■ Bear", CLR_BEAR)]:
        c = ws1.cell(row=2, column=ci, value=label)
        c.font = Font(bold=True, name="Calibri", size=9,
                      color="2E7D32" if clr == CLR_BULL else ("B71C1C" if clr == CLR_BEAR else "E65100"))
        c.fill = PatternFill("solid", fgColor=clr)
        c.alignment = Alignment(horizontal="center")
    ws1.merge_cells(start_row=2, start_column=1, end_row=2, end_column=3)
    for ci in range(4, len(TRADE_COLS) + 1):
        ws1.cell(row=2, column=ci).fill = PatternFill("solid", fgColor=CLR_HEADER)
    ws1.row_dimensions[2].height = 14

    # Header row 3
    hdr_fill = PatternFill("solid", fgColor=CLR_HEADER)
    hdr_font = Font(bold=True, color="FFFFFF", name="Calibri", size=9)
    for ci, (col_name, col_w) in enumerate(TRADE_COLS, start=1):
        c = ws1.cell(row=3, column=ci, value=col_name)
        c.fill = hdr_fill; c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
        ws1.column_dimensions[get_column_letter(ci)].width = col_w
    ws1.row_dimensions[3].height = 28
    ws1.freeze_panes = "A4"

    dfont = Font(name="Calibri", size=10)
    bfont = Font(name="Calibri", size=10, bold=True)

    for ri, row in enumerate(portfolio):
        er   = ri + 4
        cond = row.get("Market_Fit", "Sideways")
        fill = CONDITION_FILL.get(cond, CONDITION_FILL["Sideways"])
        font = bfont if ri < 5 else dfont

        for ci, key in enumerate(TRADE_KEYS, start=1):
            val = row.get(key)
            c   = ws1.cell(row=er, column=ci, value=val)
            c.fill = fill; c.font = font; c.border = BORDER
            fmt = COL_FMTS.get(key)
            if fmt and val is not None:
                c.number_format = fmt
            c.alignment = Alignment(
                horizontal="right" if fmt else ("center" if key in
                    ("Cluster","Short_DTE","Long_DTE","Delta_Short") else "left"),
                vertical="center"
            )
        ws1.row_dimensions[er].height = 15

    # ── Sheet 2: All Evaluated Candidates ───────────────────────────────────
    ws2 = wb.create_sheet("All Candidates")
    tc2 = ws2.cell(row=1, column=1, value=f"All Evaluated Calendar Candidates  |  {today_str}")
    tc2.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc2.fill = PatternFill("solid", fgColor=CLR_TITLE)
    tc2.alignment = Alignment(horizontal="left")
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(TRADE_COLS))
    ws2.row_dimensions[1].height = 22

    for ci, (col_name, col_w) in enumerate(TRADE_COLS, start=1):
        c = ws2.cell(row=2, column=ci, value=col_name)
        c.fill = hdr_fill; c.font = hdr_font
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border = BORDER
        ws2.column_dimensions[get_column_letter(ci)].width = col_w
    ws2.row_dimensions[2].height = 28
    ws2.freeze_panes = "A3"

    all_rows = sorted(all_metrics, key=lambda r: -r.get("Cal_Score", 0))
    for ri, row in enumerate(all_rows):
        er   = ri + 3
        cond = row.get("Market_Fit", "Sideways")
        fill = CONDITION_FILL.get(cond, CONDITION_FILL["Sideways"])
        for ci, key in enumerate(TRADE_KEYS, start=1):
            val = row.get(key)
            c   = ws2.cell(row=er, column=ci, value=val)
            c.fill = fill; c.font = dfont; c.border = BORDER
            fmt = COL_FMTS.get(key)
            if fmt and val is not None:
                c.number_format = fmt
            c.alignment = Alignment(horizontal="right" if fmt else "left", vertical="center")
        ws2.row_dimensions[er].height = 14

    # ── Sheet 3: Cluster Overview ────────────────────────────────────────────
    ws3 = wb.create_sheet("Cluster Map")
    ws3.cell(row=1, column=1,
             value=f"Cluster Composition & Market-Condition Coverage  |  {today_str}"
    ).font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    ws3.cell(row=1, column=1).fill = PatternFill("solid", fgColor=CLR_TITLE)
    ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
    ws3.row_dimensions[1].height = 22

    hdrs3 = ["Cluster", "Market Fit", "# Selected", "Selected Tickers", "All Cluster Members", "Rationale"]
    widths3 = [8, 11, 11, 30, 80, 60]
    for ci, (h, w) in enumerate(zip(hdrs3, widths3), 1):
        c = ws3.cell(row=2, column=ci, value=h)
        c.font = hdr_font; c.fill = hdr_fill; c.alignment = Alignment(horizontal="center"); c.border = BORDER
        ws3.column_dimensions[get_column_letter(ci)].width = w
    ws3.row_dimensions[2].height = 18
    ws3.freeze_panes = "A3"

    rationale = {
        1: "High-beta semis/crypto — Bull momentum; calendars benefit from IV expansion on rallies",
        2: "Data infra/power — Bull cycle; high IV = rich short premium",
        3: "Established semis — Range-bound; ideal calendar theta harvest",
        4: "Gold/industrials/defense — Bear/inflation hedge; low equity correlation",
        5: "Mega-cap/financials — Balanced; liquid, tight spreads, predictable ranges",
        6: "Enterprise SaaS — Earnings-cycle IV; sideways between earnings = calendar sweet spot",
        7: "Energy/oil — Bear/defensive; moves independently of tech",
        8: "Consumer staples/defensives — Bear protection; low vol = stable strike exposure",
    }

    cl_fills = {i+1: PatternFill("solid", fgColor=CLUSTER_FILLS[i % len(CLUSTER_FILLS)])
                for i in range(10)}

    selected_by_cluster = {}
    for row in portfolio:
        cl = row.get("Cluster")
        selected_by_cluster.setdefault(cl, []).append(row["ticker"])

    for ri, (cl_id, members) in enumerate(sorted(cluster_map.items()), 3):
        sel  = selected_by_cluster.get(cl_id, [])
        cond = CLUSTER_CONDITION.get(cl_id, "Sideways")
        fill = cl_fills.get(cl_id, PatternFill("solid", fgColor="FFFFFF"))
        vals = [cl_id, cond, len(sel),
                "  ".join(sorted(sel)),
                "  ".join(sorted(members)),
                rationale.get(cl_id, "")]
        for ci, val in enumerate(vals, 1):
            c = ws3.cell(row=ri, column=ci, value=val)
            c.fill = fill; c.font = dfont; c.border = BORDER
            c.alignment = Alignment(horizontal="left" if ci > 3 else "center",
                                    wrap_text=True, vertical="top")
        ws3.row_dimensions[ri].height = 40

    # ── Sheet 4: Full Liquid Tickers (pre-price-filter) ───────────────────────
    if df_all_tickers is not None and not df_all_tickers.empty:
        ws4 = wb.create_sheet("All Liquid Tickers")
        today_str2 = datetime.date.today().isoformat()
        tc4 = ws4.cell(row=1, column=1,
                       value=f"All Liquid Tickers — Full Universe (Pre-$120 Filter)  |  {today_str2}")
        tc4.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
        tc4.fill = PatternFill("solid", fgColor=CLR_HEADER)
        tc4.alignment = Alignment(horizontal="left", vertical="center")
        ws4.merge_cells(start_row=1, start_column=1,
                        end_row=1, end_column=len(df_all_tickers.columns))
        ws4.row_dimensions[1].height = 22

        for ci, col in enumerate(df_all_tickers.columns, 1):
            c = ws4.cell(row=2, column=ci, value=col)
            c.fill = hdr_fill; c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = BORDER
            ws4.column_dimensions[get_column_letter(ci)].width = max(10, len(str(col)) + 2)
        ws4.row_dimensions[2].height = 18
        ws4.freeze_panes = "A3"

        price_col4 = next((c for c in df_all_tickers.columns
                           if "price" in c.lower() or "Price" in c), None)
        fill_below = PatternFill("solid", fgColor="FCE4D6")   # salmon = below $120
        fill_alt4  = PatternFill("solid", fgColor="DEEAF1")
        fill_wht4  = PatternFill("solid", fgColor="FFFFFF")
        fill_top4  = PatternFill("solid", fgColor="E2EFDA")

        for ri, (_, row4) in enumerate(df_all_tickers.iterrows()):
            er = ri + 3
            pr_val = row4.get(price_col4) if price_col4 else None
            try:
                below = float(pr_val) < 120
            except (TypeError, ValueError):
                below = False
            fill4 = fill_top4 if ri < 10 else (fill_below if below else
                                               (fill_alt4 if ri % 2 == 0 else fill_wht4))
            for ci, val in enumerate(row4, 1):
                c = ws4.cell(row=er, column=ci, value=val)
                c.fill = fill4; c.font = dfont; c.border = BORDER
                cn = df_all_tickers.columns[ci - 1].lower()
                if "price" in cn and val is not None:
                    c.number_format = '"$"#,##0.00'
                elif any(k in cn for k in ("sprd", "spread", "iv")) and val is not None:
                    c.number_format = '0.00"%"'
                elif any(k in cn for k in ("vol", "_oi", "open")) and val is not None:
                    c.number_format = "#,##0"
                elif any(k in cn for k in ("score", "liq")) and val is not None:
                    c.number_format = "0.0"
            ws4.row_dimensions[er].height = 15

        # Legend
        note_r = len(df_all_tickers) + 4
        nc4 = ws4.cell(row=note_r, column=1,
                       value="Salmon rows = price below $120 (excluded from portfolio pipeline)")
        nc4.font = Font(italic=True, name="Calibri", size=9, color="B71C1C")
        ws4.merge_cells(start_row=note_r, start_column=1,
                        end_row=note_r, end_column=6)

    out_path = os.path.join(SCRIPT_DIR, f"calendar_portfolio_{ts}.xlsx")
    wb.save(out_path)
    print(f"\nExcel saved → {out_path}")
    return out_path


# ─── MAIN ────────────────────────────────────────────────────────────────────
def main():
    t0    = time.time()
    today = datetime.date.today()

    # ── Load cluster assignments ─────────────────────────────────────────────
    # Prefer _clusters_tmp.xlsx (a copy safe from file-lock) else latest regular file
    tmp_cl = os.path.join(SCRIPT_DIR, "_clusters_tmp.xlsx")
    clust_files = sorted(glob.glob(os.path.join(SCRIPT_DIR, "correlation_clusters_*.xlsx")))
    if os.path.exists(tmp_cl):
        clust_file = tmp_cl
    elif clust_files:
        clust_file = clust_files[-1]
    else:
        print("ERROR: No correlation_clusters_*.xlsx found. Run correlation_clusters.py first.")
        return
    print(f"Loading clusters from: {os.path.basename(clust_file)}")
    # openpyxl read_only=True avoids PermissionError when file is open in Excel
    import openpyxl
    wb_clust = openpyxl.load_workbook(clust_file, read_only=True, data_only=True)
    sheet_names = wb_clust.sheetnames
    print(f"  Sheets: {sheet_names}")
    # Find clusters sheet
    cl_sheet = next((s for s in sheet_names if "cluster" in s.lower()), sheet_names[0])
    ws_cl = wb_clust[cl_sheet]
    rows_cl = list(ws_cl.values)
    wb_clust.close()
    # Skip title row (row 0) and use row 1 as header
    header_cl = [str(c).strip() if c else "" for c in rows_cl[1]]
    df_clusters = pd.DataFrame(rows_cl[2:], columns=header_cl).dropna(how="all")

    # Load liquid tickers info
    tmp_liq = os.path.join(SCRIPT_DIR, "_liq_tmp.xlsx")
    liq_files = sorted(glob.glob(os.path.join(SCRIPT_DIR, "liquid_above120_*.xlsx")))
    liq_src   = tmp_liq if os.path.exists(tmp_liq) else liq_files[-1]
    wb_liq = openpyxl.load_workbook(liq_src, read_only=True, data_only=True)
    ws_liq = wb_liq.active
    rows_liq = list(ws_liq.values)
    wb_liq.close()
    header_liq = [str(c).strip() if c else "" for c in rows_liq[1]]
    df_liq = pd.DataFrame(rows_liq[2:], columns=header_liq).dropna(how="all")
    liq_col    = next((c for c in df_liq.columns if "liq" in c.lower() or "score" in c.lower()), None)
    ticker_col = next(c for c in df_liq.columns if "ticker" in c.lower())
    name_col   = next((c for c in df_liq.columns if "company" in c.lower()), None)

    liq_map  = dict(zip(df_liq[ticker_col].str.strip().str.upper(),
                        df_liq[liq_col])) if liq_col else {}
    name_map = dict(zip(df_liq[ticker_col].str.strip().str.upper(),
                        df_liq[name_col])) if name_col else {}

    # Parse cluster assignments
    cl_col  = next((c for c in df_clusters.columns if "cluster" in c.lower()), None)
    tk_col  = next((c for c in df_clusters.columns if "ticker" in c.lower()), None)
    if not cl_col or not tk_col:
        print(f"ERROR: Expected Cluster/Ticker columns. Found: {list(df_clusters.columns)}")
        return

    df_clusters[tk_col] = df_clusters[tk_col].str.strip().str.upper()
    cluster_map = {}
    for _, row in df_clusters.iterrows():
        cl = int(row[cl_col])
        cluster_map.setdefault(cl, []).append(row[tk_col])

    print(f"Clusters found: {len(cluster_map)}  |  Total tickers: "
          f"{sum(len(v) for v in cluster_map.values())}")

    # ── Select candidates per cluster (top N by liq score) ──────────────────
    candidates = []   # list of (cluster_id, ticker)
    for cl_id, members in sorted(cluster_map.items()):
        ranked = sorted(members, key=lambda t: -liq_map.get(t, 0))
        for t in ranked[:CANDS_PER_CLUSTER]:
            candidates.append((cl_id, t))
    print(f"Candidates to evaluate: {len(candidates)}")

    # ── Auth ──────────────────────────────────────────────────────────────────
    session, crumb = init_session()

    # ── Fetch option chains in parallel ──────────────────────────────────────
    print(f"\nFetching option chains ({TARGET_DTE_SHORT}/{TARGET_DTE_LONG} DTE) …")
    chain_results = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_option_chain, t, session, crumb, today): (cl, t)
                   for cl, t in candidates}
        done = 0
        for fut in as_completed(futures):
            cl, t = futures[fut]
            res   = fut.result()
            done += 1
            if res:
                chain_results[(cl, t)] = res
            if done % 10 == 0 or done == len(candidates):
                print(f"  {done}/{len(candidates)}  —  {len(chain_results)} chains retrieved")

    # ── Compute calendar metrics ──────────────────────────────────────────────
    print("\nComputing calendar spread metrics…")
    all_metrics_by_cluster: dict[int, list] = {}

    for (cl, t), chain_data in chain_results.items():
        m = calendar_metrics(chain_data)
        if m is None:
            continue
        m["Cluster"]      = cl
        m["Market_Fit"]   = CLUSTER_CONDITION.get(cl, "Sideways")
        m["Company_Name"] = name_map.get(t, "")
        m["Liq_Score"]    = round(liq_map.get(t, 0.0), 1)
        m["Cal_Score"]    = score_calendar(m, m["Liq_Score"])
        all_metrics_by_cluster.setdefault(cl, []).append(m)

    # ── Select best per cluster ───────────────────────────────────────────────
    portfolio = []
    for cl_id in sorted(all_metrics_by_cluster):
        ranked = sorted(all_metrics_by_cluster[cl_id],
                        key=lambda r: -r["Cal_Score"])
        picks  = ranked[:PICKS_PER_CLUSTER]
        portfolio.extend(picks)
        cond   = CLUSTER_CONDITION.get(cl_id, "?")
        print(f"  Cluster {cl_id:2d} ({cond:8s}): "
              + "  ".join(f"{r['ticker']}({r['Cal_Score']})" for r in picks))

    print(f"\nPortfolio size: {len(portfolio)} tickers")
    all_metrics_flat = [m for rows in all_metrics_by_cluster.values() for m in rows]

    # ── Print summary table ───────────────────────────────────────────────────
    print("\n{'='*90}")
    print(f"{'Cluster':>8} {'Fit':>9} {'Ticker':>7} {'Price':>8} {'Strike':>8} "
          f"{'Delta':>6} {'Debit':>7} {'MaxP':>7} {'R/R':>5} "
          f"{'IVs%':>6} {'IVl%':>6} {'IVr':>5} {'BE%':>6} {'Score':>6}")
    print("-" * 90)
    portfolio_sorted = sorted(portfolio, key=lambda r: (r["Cluster"], -r["Cal_Score"]))
    for r in portfolio_sorted:
        print(f"{r['Cluster']:>8} {r['Market_Fit']:>9} {r['ticker']:>7} "
              f"${r['Price']:>7.2f} ${r['Strike']:>7.2f} "
              f"{r['Delta_Short']:>6.3f} ${r['Net_Debit']:>5.2f} ${r['Max_Profit_Est']:>5.2f} "
              f"{r['Risk_Reward']:>5.2f} "
              f"{r['IV_Short_%']:>6.1f} {r['IV_Long_%']:>6.1f} {r['IV_Ratio']:>5.3f} "
              f"{r['BE_Range_%']:>6.1f} {r['Cal_Score']:>6.1f}")

    # ── Load full pre-filter ticker list ────────────────────────────────────
    df_all_tickers = None
    liq_all_files = sorted(
        glob.glob(os.path.join(SCRIPT_DIR, "liquid_tickers_*.xlsx")) +
        glob.glob(os.path.join(os.path.dirname(SCRIPT_DIR), "liquid_tickers_*.xlsx"))
    )
    if liq_all_files:
        try:
            df_all_tickers = pd.read_excel(liq_all_files[-1], skiprows=1)
            df_all_tickers.columns = [c.strip() for c in df_all_tickers.columns]
            sc = next((c for c in df_all_tickers.columns
                       if "score" in c.lower() or "liq" in c.lower()), None)
            if sc:
                df_all_tickers[sc] = pd.to_numeric(df_all_tickers[sc], errors="coerce")
                df_all_tickers = df_all_tickers.sort_values(sc, ascending=False).reset_index(drop=True)
                if "Rank" in df_all_tickers.columns:
                    df_all_tickers["Rank"] = range(1, len(df_all_tickers) + 1)
            print(f"Pre-filter universe: {len(df_all_tickers)} tickers "
                  f"(from {os.path.basename(liq_all_files[-1])})")
        except Exception as e:
            print(f"  [warn] Could not load pre-filter list: {e}")
            df_all_tickers = None
    else:
        print("  [info] No liquid_tickers_*.xlsx found — skipping pre-filter sheet")

    # ── Write Excel ───────────────────────────────────────────────────────────
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    write_excel(portfolio_sorted, all_metrics_flat, cluster_map, ts, df_all_tickers)
    print(f"\nDone in {time.time() - t0:.1f}s")


if __name__ == "__main__":
    main()


