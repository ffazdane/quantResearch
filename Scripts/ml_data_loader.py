"""
ml_data_loader.py  —  Historical Data Loader
─────────────────────────────────────────────
Downloads 2-year daily OHLCV for every ticker in the existing optionable
universe plus benchmark ETFs (SPY, QQQ, IWM, sector ETFs).

Caches each ticker as a Parquet file under  Tickers/ML_Data/cache/
Supports incremental refresh: only re-fetches tickers whose cache is stale.

Usage
─────
  python ml_data_loader.py              # load / refresh all tickers
  python ml_data_loader.py --force      # force re-download everything
  python ml_data_loader.py --tickers AAPL,MSFT,NVDA   # specific tickers only

Run
───
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_data_loader.py
"""

import os
import sys
import glob
import argparse
import datetime
import requests
import urllib3
import numpy  as np
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─── PATHS ───────────────────────────────────────────────────────────────────
HERE         = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT = os.path.dirname(HERE)
OUTPUT_DIR   = os.path.join(TICKERS_ROOT, "Output Excel")
ML_DATA_DIR  = os.path.join(TICKERS_ROOT, "ML_Data")
CACHE_DIR    = os.path.join(ML_DATA_DIR, "cache")

os.makedirs(CACHE_DIR, exist_ok=True)

SEARCH_DIRS = [OUTPUT_DIR, TICKERS_ROOT, HERE]

# ─── BENCHMARKS (always included) ────────────────────────────────────────────
BENCHMARKS  = ["SPY", "QQQ", "IWM", "XLK", "XLE", "XLF", "XLV", "XLI"]

# ─── YAHOO FINANCE AUTH ───────────────────────────────────────────────────────
YF_UA           = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
YF_HEADERS_HTML = {"User-Agent": YF_UA, "Accept": "text/html,application/xhtml+xml"}
YF_HEADERS      = {"User-Agent": YF_UA, "Accept": "application/json"}

MAX_WORKERS  = 20
MIN_BARS     = 60       # minimum bars required to keep a ticker
STALE_DAYS   = 2        # re-fetch if last cached date is older than this many calendar days
                        # (2 = weekends don't trigger a re-download)

# ─── LEVERAGED ETF DETECTION ─────────────────────────────────────────────────
# Keywords matched against the Yahoo Finance company/shortName field (case-insensitive)
_LEVERAGED_KEYWORDS = [
    "2x", "3x", "1.5x", "0.5x", "4x",
    "ultrashort", "ultra short", "ultra pro",
    "ultrapro", "ultralong", "ultra long",
    "daily bull", "daily bear",
    "leveraged", "inverse",
    "direxion daily",
    "proshares ultra",
    "proshares short",
    "proshares ultrapro",
    "-2x", "-3x", "2x shares", "3x shares",
    "bull 3x", "bear 3x", "bull 2x", "bear 2x",
]

def _is_leveraged_etf(company_name: str) -> bool:
    """Return True if the company name suggests a leveraged or inverse ETF."""
    name_lower = (company_name or "").lower()
    return any(kw in name_lower for kw in _LEVERAGED_KEYWORDS)


# ─── TICKER UNIVERSE ─────────────────────────────────────────────────────────
def latest(pattern: str) -> str | None:
    files = []
    for d in SEARCH_DIRS:
        files.extend(glob.glob(os.path.join(d, pattern)))
    return sorted(files, key=lambda f: os.path.basename(f))[-1] if files else None


def load_ticker_universe() -> list[str]:
    """Load tickers from the newest high_vol_optionable or liquid_tickers Excel."""
    f = latest("high_vol_optionable_*.xlsx")
    if not f:
        f = latest("liquid_tickers_*.xlsx")
    if not f:
        raise FileNotFoundError(
            "No optionable ticker source found. Run get_high_vol_optionable.py first."
        )
    print(f"  Ticker source : {os.path.basename(f)}")
    df = pd.read_excel(f, header=1)           # row 0 = title, row 1 = column headers
    df.columns = [str(c).strip() for c in df.columns]
    sym_col = next(
        (c for c in df.columns if c.lower() in ("ticker", "symbol")),
        df.columns[0]
    )
    tickers = df[sym_col].dropna().str.strip().str.upper().unique().tolist()
    tickers = [t for t in tickers if 1 <= len(t) <= 10 and t.isalpha()]
    full_list = sorted(set(tickers + BENCHMARKS))
    print(f"  Universe      : {len(full_list)} tickers  ({len(tickers)} optionable + {len(BENCHMARKS)} benchmarks)")
    return full_list


# ─── YAHOO FINANCE SESSION ────────────────────────────────────────────────────
def init_session() -> tuple:
    """Return (session, crumb) for Yahoo Finance API calls."""
    s = requests.Session()
    s.verify = False
    s.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    crumb = s.get(
        "https://query2.finance.yahoo.com/v1/test/getcrumb",
        headers=YF_HEADERS_HTML, timeout=15
    ).text.strip()
    return s, crumb


# ─── OHLCV FETCH ─────────────────────────────────────────────────────────────
def fetch_ohlcv(ticker: str, session: requests.Session, crumb: str,
                range_: str = "2y") -> pd.DataFrame | None:
    """
    Download daily OHLCV from Yahoo Finance v8 API.
    Returns a DataFrame with DatetimeIndex and columns:
        open, high, low, close, volume, adj_close, ticker, company, sector
    Returns None on failure or insufficient data.
    """
    url = f"https://query2.finance.yahoo.com/v8/finance/chart/{ticker}"
    try:
        r = session.get(
            url,
            params={"interval": "1d", "range": range_, "crumb": crumb},
            headers=YF_HEADERS,
            timeout=20,
        )
        if r.status_code != 200:
            return None
        d   = r.json()
        res = (d.get("chart") or {}).get("result")
        if not res:
            return None

        res0    = res[0]
        ts      = res0.get("timestamp", [])
        meta    = res0.get("meta", {})
        quote   = (res0.get("indicators", {}).get("quote")    or [{}])[0]
        adjinfo = (res0.get("indicators", {}).get("adjclose") or [{}])[0]
        n = len(ts)
        if n < MIN_BARS:
            return None

        adj_closes = adjinfo.get("adjclose", [None] * n)
        df = pd.DataFrame({
            "date":      pd.to_datetime(ts, unit="s").normalize(),
            "open":      quote.get("open",   [None] * n),
            "high":      quote.get("high",   [None] * n),
            "low":       quote.get("low",    [None] * n),
            "close":     quote.get("close",  [None] * n),
            "volume":    quote.get("volume", [None] * n),
            "adj_close": adj_closes,
        })
        df = df.dropna(subset=["close", "volume"])
        df = df[df["close"] > 0].copy()

        # Scalar metadata stored per row (easier for downstream joins)
        df["ticker"]  = ticker
        df["company"] = meta.get("shortName") or meta.get("longName") or ""
        df["sector"]  = meta.get("sector",   "")
        df["industry"]= meta.get("industry", "")

        df = df.set_index("date").sort_index()
        return df

    except Exception:
        return None


# ─── CACHE HELPERS ────────────────────────────────────────────────────────────
def cache_path(ticker: str) -> str:
    return os.path.join(CACHE_DIR, f"{ticker}.parquet")


def load_cached(ticker: str) -> pd.DataFrame | None:
    p = cache_path(ticker)
    if os.path.exists(p):
        try:
            return pd.read_parquet(p)
        except Exception:
            return None
    return None


def save_cache(ticker: str, df: pd.DataFrame) -> None:
    if df is not None and len(df) > 0:
        df.to_parquet(cache_path(ticker))


def is_stale(ticker: str) -> bool:
    """True if cache is missing or last date > STALE_DAYS ago."""
    cached = load_cached(ticker)
    if cached is None or len(cached) == 0:
        return True
    last_date = cached.index.max().date()
    today     = datetime.date.today()
    # Account for weekends: if today is Mon/Tue after a non-holiday, still stale
    return (today - last_date).days > STALE_DAYS


# ─── INCREMENTAL REFRESH ─────────────────────────────────────────────────────
def refresh_ticker(ticker: str, session: requests.Session, crumb: str) -> pd.DataFrame | None:
    """
    Merge a quick tail fetch with cached data.
    For missing tickers fetches full 2yr range.
    """
    cached = load_cached(ticker)
    if cached is None or len(cached) == 0:
        df = fetch_ohlcv(ticker, session, crumb, range_="2y")
    else:
        # Only need the last 5 trading days to top-up
        df_new = fetch_ohlcv(ticker, session, crumb, range_="5d")
        if df_new is None:
            return cached           # return what we have
        combined = pd.concat([cached, df_new])
        combined = combined[~combined.index.duplicated(keep="last")].sort_index()
        # Keep only last 2yr to avoid growing indefinitely
        cutoff = pd.Timestamp.today() - pd.DateOffset(years=2)
        df = combined[combined.index >= cutoff].copy()

    save_cache(ticker, df)
    return df


# ─── PUBLIC API ──────────────────────────────────────────────────────────────
def load_all(tickers: list[str], force_refresh: bool = False) -> dict[str, pd.DataFrame]:
    """
    Load OHLCV for every ticker.

    Uses cached Parquet when fresh; fetches from Yahoo when stale.
    Returns {ticker: DataFrame}.
    """
    to_fetch   = [t for t in tickers if force_refresh or is_stale(t)]
    cache_only = [t for t in tickers if t not in to_fetch]

    results: dict[str, pd.DataFrame] = {}

    # Load non-stale tickers from cache immediately
    for t in cache_only:
        df = load_cached(t)
        if df is not None and len(df) >= MIN_BARS:
            company = df["company"].iloc[-1] if "company" in df.columns else ""
            if not _is_leveraged_etf(company):
                results[t] = df

    if to_fetch:
        print(f"  Refreshing  : {len(to_fetch)} tickers  "
              f"({len(cache_only)} served from cache)")
        session, crumb = init_session()
        done = 0
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
            futs = {pool.submit(refresh_ticker, t, session, crumb): t for t in to_fetch}
            for fut in as_completed(futs):
                t  = futs[fut]
                df = fut.result()
                if df is not None and len(df) >= MIN_BARS:
                    company = df["company"].iloc[-1] if "company" in df.columns else ""
                    if _is_leveraged_etf(company):
                        pass   # silently skip leveraged/inverse ETFs
                    else:
                        results[t] = df
                done += 1
                if done % 100 == 0 or done == len(to_fetch):
                    print(f"    {done}/{len(to_fetch)}  fetched  "
                          f"({len(results)} tickers with data)")
    else:
        print(f"  All {len(tickers)} tickers served from cache.")

    return results


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="ML Historical Data Loader")
    parser.add_argument("--force",   action="store_true",
                        help="Force re-download all tickers (ignore cache)")
    parser.add_argument("--tickers", default="",
                        help="Comma-separated list of specific tickers to load")
    args = parser.parse_args()

    print("\n" + "=" * 60)
    print("  ML Data Loader")
    print("=" * 60)

    if args.tickers:
        tickers = [t.strip().upper() for t in args.tickers.split(",") if t.strip()]
        print(f"  Loading specified tickers: {tickers}")
    else:
        tickers = load_ticker_universe()

    data = load_all(tickers, force_refresh=args.force)

    print(f"\n  Done. {len(data)} tickers with data.")
    print(f"  Cache location: {CACHE_DIR}")

    # Quick summary
    rows = sum(len(df) for df in data.values())
    print(f"  Total rows    : {rows:,}  (~{rows//max(len(data),1)} avg bars/ticker)")
