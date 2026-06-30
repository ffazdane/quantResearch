"""
ml_option_spreads.py  —  20-Day-Apart Option Spread Calculator
───────────────────────────────────────────────────────────────
For each scored ticker, fetches live option chains and computes
both CALL and PUT calendar spreads where the two legs are ~20 days apart:

  Short leg  ≈  20 DTE  (front month / weekly)
  Long  leg  ≈  40 DTE  (back month)

Metrics computed (per side, per ticker)
────────────────────────────────────────
  Strike        25-delta anchor strike
  Short_Exp     Front expiry date
  Long_Exp      Back expiry date
  Short_DTE     Days to front expiry
  Long_DTE      Days to back expiry
  Net_Debit     Cost to enter (long - short mid)
  Max_Profit    Short leg mid premium (theoretical max)
  Risk_Reward   Max_Profit / Net_Debit
  IV_Short_%    Implied vol of short leg (annualised %)
  IV_Long_%     Implied vol of long leg
  IV_Ratio      IV_Short / IV_Long  (>1 = selling richer vol → ideal)
  BE_Low        Approximate lower breakeven price
  BE_High       Approximate upper breakeven price
  BE_Range_%    Breakeven width as % of stock price
  Spread_Pct    Bid-ask spread % (liquidity quality)

Usage
─────
  from ml_option_spreads import fetch_spreads_for_ranked
  spread_df = fetch_spreads_for_ranked(ranked_df, max_tickers=200)

Run (standalone test)
─────────────────────
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_option_spreads.py
"""

import os
import sys
import datetime
import requests
import urllib3
import numpy  as np
import pandas as pd
from scipy.stats import norm
from concurrent.futures import ThreadPoolExecutor, as_completed

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

HERE         = os.path.dirname(os.path.abspath(__file__))

# ─── CONFIG ───────────────────────────────────────────────────────────────────
TARGET_DTE_SHORT = 20
TARGET_DTE_LONG  = 40
TARGET_DELTA     = 0.25
RISK_FREE        = 0.05
MAX_WORKERS      = 15

YF_UA           = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
YF_HEADERS_HTML = {"User-Agent": YF_UA, "Accept": "text/html,application/xhtml+xml"}
YF_HEADERS      = {"User-Agent": YF_UA, "Accept": "application/json"}


# ─── BLACK-SCHOLES ────────────────────────────────────────────────────────────

def _bs_delta(S, K, T, sigma, is_call: bool = True) -> float | None:
    try:
        if T <= 0 or sigma <= 0 or S <= 0 or K <= 0:
            return None
        d1 = (np.log(S / K) + (RISK_FREE + 0.5 * sigma**2) * T) / (sigma * np.sqrt(T))
        return float(norm.cdf(d1)) if is_call else float(norm.cdf(d1) - 1)
    except Exception:
        return None


# ─── EXPIRY UTILITIES ────────────────────────────────────────────────────────

def _is_monthly(dt: datetime.date) -> bool:
    """3rd Thursday or Friday of month (standard monthly)."""
    return dt.weekday() in (3, 4) and 15 <= dt.day <= 21


def _find_expiry(exp_list: list, target_dte: int, today: datetime.date,
                 prefer_monthly: bool = False):
    """Pick expiry closest to target_dte. Returns (date, dte, ts)."""
    candidates = []
    for ts in exp_list:
        dt  = datetime.date.fromtimestamp(ts)
        dte = (dt - today).days
        if dte < 5:
            continue
        candidates.append((abs(dte - target_dte), dte, dt, ts, _is_monthly(dt)))

    if prefer_monthly:
        monthly = [c for c in candidates if c[4]]
        close_m = [c for c in monthly if c[0] <= 15]
        pool = close_m if close_m else (monthly if monthly else candidates)
    else:
        pool = candidates

    if not pool:
        return None, 0, 0
    pool.sort()
    _, dte, dt, ts, _ = pool[0]
    return dt, dte, ts


# ─── OPTION CHAIN FETCH ───────────────────────────────────────────────────────

def _init_session():
    s = requests.Session()
    s.verify = False
    s.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    crumb = s.get(
        "https://query2.finance.yahoo.com/v1/test/getcrumb",
        headers=YF_HEADERS_HTML, timeout=15,
    ).text.strip()
    return s, crumb


def _fetch_chain_at_ts(session, ticker, ts, crumb, option_type="calls"):
    url = f"https://query2.finance.yahoo.com/v7/finance/options/{ticker}"
    try:
        r = session.get(url, params={"date": ts, "crumb": crumb},
                        headers=YF_HEADERS, timeout=15)
        if r.status_code != 200:
            return []
        d   = r.json()
        res = (d.get("optionChain") or {}).get("result")
        if not res:
            return []
        opts = (res[0].get("options") or [{}])[0]
        return opts.get(option_type) or []
    except Exception:
        return []


def _fetch_raw(session, ticker: str, crumb: str, today: datetime.date) -> dict | None:
    """Fetch expirations + both-leg chains for calls AND puts."""
    url = f"https://query2.finance.yahoo.com/v7/finance/options/{ticker}"
    try:
        r = session.get(url, params={"crumb": crumb}, headers=YF_HEADERS, timeout=15)
        if r.status_code != 200:
            return None
        d   = r.json()
        res = (d.get("optionChain") or {}).get("result")
        if not res:
            return None
        res0  = res[0]
        exps  = res0.get("expirationDates") or []
        quote = res0.get("quote") or {}
        price = quote.get("regularMarketPrice")
        if not price:
            return None

        # Short leg: any expiry closest to 20 DTE
        short_dt, short_dte, short_ts = _find_expiry(exps, TARGET_DTE_SHORT, today,
                                                      prefer_monthly=False)
        # Long leg: prefer monthly at 40 DTE
        long_dt, long_dte, long_ts    = _find_expiry(exps, TARGET_DTE_LONG, today,
                                                      prefer_monthly=True)
        if not short_ts or not long_ts or short_ts == long_ts:
            return None

        return {
            "ticker":    ticker,
            "price":     float(price),
            "short_dt":  short_dt,
            "short_dte": short_dte,
            "short_ts":  short_ts,
            "long_dt":   long_dt,
            "long_dte":  long_dte,
            "long_ts":   long_ts,
            "exps":      exps,
        }
    except Exception:
        return None


# ─── CHAIN PARSING ────────────────────────────────────────────────────────────

def _parse_chain(raw: list) -> pd.DataFrame:
    rows = []
    for o in raw:
        bid, ask, iv, k = (o.get(x) for x in ("bid", "ask", "impliedVolatility", "strike"))
        if None in (bid, ask, iv, k):
            continue
        mid = (float(bid) + float(ask)) / 2
        rows.append({
            "strike": float(k),
            "bid":    float(bid),
            "ask":    float(ask),
            "mid":    mid,
            "iv":     float(iv),
            "oi":     int(o.get("openInterest") or 0),
            "vol":    int(o.get("volume")       or 0),
        })
    return pd.DataFrame(rows).sort_values("strike").reset_index(drop=True)


def _find_target_row(df: pd.DataFrame, S: float, T_years: float,
                     is_call: bool = True) -> pd.Series | None:
    """Find the row closest to TARGET_DELTA (25Δ for calls, -25Δ for puts)."""
    if df.empty:
        return None
    best, best_diff = None, 99.0
    for _, row in df.iterrows():
        delta = _bs_delta(S, row["strike"], T_years, row["iv"], is_call=is_call)
        if delta is None:
            continue
        # For puts delta is negative; compare absolute distance from ±0.25
        diff = abs(abs(delta) - TARGET_DELTA)
        if diff < best_diff:
            best_diff = diff
            best       = row.copy()
            best["delta"] = round(delta, 3)
    return best


# ─── SPREAD METRICS ───────────────────────────────────────────────────────────

def _spread_metrics(
    ticker: str,
    price: float,
    short_dt: datetime.date,
    short_dte: int,
    short_df: pd.DataFrame,
    long_dt: datetime.date,
    long_dte: int,
    long_df: pd.DataFrame,
    is_call: bool,
) -> dict | None:
    """Compute calendar spread metrics for one side (call or put)."""
    if short_df.empty or long_df.empty:
        return None

    T_short = short_dte / 365.0
    T_long  = long_dte  / 365.0
    side    = "Call" if is_call else "Put"

    short_row = _find_target_row(short_df, price, T_short, is_call=is_call)
    long_row  = _find_target_row(long_df,  price, T_long,  is_call=is_call)

    if short_row is None or long_row is None:
        return None

    # Anchor strike from the short leg; match long leg to same/nearest strike
    anchor_k = short_row["strike"]
    matched  = long_df.iloc[(long_df["strike"] - anchor_k).abs().argsort()[:1]].iloc[0]

    net_debit = float(matched["ask"]) - float(short_row["bid"])
    if net_debit <= 0:
        return None

    max_profit   = float(short_row["mid"])
    risk_reward  = round(max_profit / net_debit, 2)

    iv_short_pct = float(short_row["iv"]) * 100
    iv_long_pct  = float(matched["iv"])   * 100
    iv_ratio     = round(iv_short_pct / iv_long_pct, 3) if iv_long_pct > 0 else 1.0

    # Approximate 1-sigma breakeven range
    one_sigma = iv_short_pct / 100 * price * np.sqrt(T_short)
    be_low    = round(anchor_k - one_sigma * 0.5, 2)
    be_high   = round(anchor_k + one_sigma * 0.5, 2)
    be_range  = round((be_high - be_low) / price * 100, 1)

    spread_pct_s = round(
        (float(short_row["ask"]) - float(short_row["bid"])) / float(short_row["mid"]) * 100, 1
    ) if float(short_row["mid"]) > 0 else 999.0

    spread_pct_l = round(
        (float(matched["ask"]) - float(matched["bid"])) / float(matched["mid"]) * 100, 1
    ) if float(matched["mid"]) > 0 else 999.0

    prefix = f"{side}_Cal_"
    return {
        f"{prefix}Strike":       anchor_k,
        f"{prefix}Short_Exp":    short_dt.isoformat(),
        f"{prefix}Short_DTE":    short_dte,
        f"{prefix}Long_Exp":     long_dt.isoformat(),
        f"{prefix}Long_DTE":     long_dte,
        f"{prefix}Short_Bid":    round(float(short_row["bid"]), 2),
        f"{prefix}Short_Ask":    round(float(short_row["ask"]), 2),
        f"{prefix}Short_Mid":    round(float(short_row["mid"]), 2),
        f"{prefix}Long_Bid":     round(float(matched["bid"]),   2),
        f"{prefix}Long_Ask":     round(float(matched["ask"]),   2),
        f"{prefix}Long_Mid":     round(float(matched["mid"]),   2),
        f"{prefix}Net_Debit":    round(net_debit,   2),
        f"{prefix}Max_Profit":   round(max_profit,  2),
        f"{prefix}Risk_Reward":  risk_reward,
        f"{prefix}IV_Short_%":   round(iv_short_pct, 1),
        f"{prefix}IV_Long_%":    round(iv_long_pct,  1),
        f"{prefix}IV_Ratio":     iv_ratio,
        f"{prefix}BE_Low":       be_low,
        f"{prefix}BE_High":      be_high,
        f"{prefix}BE_Range_%":   be_range,
        f"{prefix}Spread_Pct":   max(spread_pct_s, spread_pct_l),
        f"{prefix}Strike_OI":    int(min(short_row.get("oi", 0), matched.get("oi", 0))),
    }


# ─── PER-TICKER FETCH + COMPUTE ───────────────────────────────────────────────

def _compute_ticker(ticker: str, session, crumb: str,
                    today: datetime.date) -> dict | None:
    """Fetch chains and compute both call and put spreads for one ticker."""
    raw = _fetch_raw(session, ticker, crumb, today)
    if raw is None:
        return None

    price    = raw["price"]
    short_dt = raw["short_dt"]
    short_dte= raw["short_dte"]
    short_ts = raw["short_ts"]
    long_dt  = raw["long_dt"]
    long_dte = raw["long_dte"]
    long_ts  = raw["long_ts"]

    # Fetch chains for both expiries, both sides
    sc_raw = _fetch_chain_at_ts(session, ticker, short_ts, crumb, "calls")
    lc_raw = _fetch_chain_at_ts(session, ticker, long_ts,  crumb, "calls")
    sp_raw = _fetch_chain_at_ts(session, ticker, short_ts, crumb, "puts")
    lp_raw = _fetch_chain_at_ts(session, ticker, long_ts,  crumb, "puts")

    short_call_df = _parse_chain(sc_raw)
    long_call_df  = _parse_chain(lc_raw)
    short_put_df  = _parse_chain(sp_raw)
    long_put_df   = _parse_chain(lp_raw)

    call_m = _spread_metrics(ticker, price, short_dt, short_dte,
                              short_call_df, long_dt, long_dte, long_call_df,
                              is_call=True)

    put_m  = _spread_metrics(ticker, price, short_dt, short_dte,
                              short_put_df,  long_dt, long_dte, long_put_df,
                              is_call=False)

    result = {"ticker": ticker}
    if call_m:
        result.update(call_m)
    if put_m:
        result.update(put_m)

    return result if (call_m or put_m) else None


# ─── PUBLIC API ──────────────────────────────────────────────────────────────

def fetch_spreads_for_ranked(
    ranked_df: pd.DataFrame,
    max_tickers: int = 300,
) -> pd.DataFrame:
    """
    Compute 20-day-apart call and put calendar spread metrics for the top-ranked
    non-Reject tickers.

    Parameters
    ──────────
    ranked_df   output of ml_scanner.scan()["ranked"]  (or the full recs df)
    max_tickers cap: only fetch top N tickers to keep runtime manageable

    Returns
    ───────
    DataFrame indexed by ticker with all Call_Cal_* and Put_Cal_* columns.
    Rows for tickers where chain fetch failed are simply absent.
    """
    today   = datetime.date.today()
    # Only score tickers that are Watch or better (not pure Reject)
    eligible = ranked_df[ranked_df.get("classification", "Watch") != "Reject"].copy()
    tickers  = eligible["ticker"].dropna().unique().tolist()[:max_tickers]

    print(f"  Fetching option spreads for {len(tickers)} tickers (20/40 DTE call+put) …")
    session, crumb = _init_session()

    results = {}
    done    = 0
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futs = {pool.submit(_compute_ticker, t, session, crumb, today): t
                for t in tickers}
        for fut in as_completed(futs):
            t   = futs[fut]
            res = fut.result()
            if res:
                results[t] = res
            done += 1
            if done % 50 == 0 or done == len(tickers):
                print(f"    {done}/{len(tickers)}  done  ({len(results)} with spread data)")

    if not results:
        return pd.DataFrame()

    df = pd.DataFrame(list(results.values())).set_index("ticker")
    return df


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    # Quick test on a handful of well-known optionable tickers
    test_tickers = ["AAPL", "NVDA", "MSFT", "CRWD", "DDOG"]

    today   = datetime.date.today()
    session, crumb = _init_session()

    print(f"\n20-Day-Apart Option Spread Test — {today}")
    print("=" * 60)
    for t in test_tickers:
        res = _compute_ticker(t, session, crumb, today)
        if res is None:
            print(f"  {t}  : no data")
            continue
        c_debit = res.get("Call_Cal_Net_Debit", "—")
        p_debit = res.get("Put_Cal_Net_Debit",  "—")
        c_rr    = res.get("Call_Cal_Risk_Reward","—")
        p_rr    = res.get("Put_Cal_Risk_Reward", "—")
        c_iv    = res.get("Call_Cal_IV_Ratio",   "—")
        c_exp   = res.get("Call_Cal_Short_Exp",  "—")
        print(f"  {t:<6} Call: debit=${c_debit}  R/R={c_rr}  IV_ratio={c_iv}  "
              f"({c_exp} / {res.get('Call_Cal_Long_Exp','—')})")
        print(f"         Put:  debit=${p_debit}  R/R={p_rr}")
