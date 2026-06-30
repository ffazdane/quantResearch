"""
get_option_spreads.py
---------------------
For each high-volume optionable ticker (from high_vol_optionable_*.xlsx):
  1. Fetches available option expiration dates from Yahoo Finance
  2. Selects the standard monthly expiry (3rd Friday) closest to ~20 DTE
  3. Downloads the full option chain at that expiry
  4. Filters to ATM ± 5 strikes for both calls and puts
  5. Reports bid, ask, spread ($), spread (%), mid, volume, OI, IV
  6. Writes results to Excel

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" get_option_spreads.py
"""

import os
import glob
import time
import datetime
import requests
import urllib3
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─── CONFIG ──────────────────────────────────────────────────────────────────
SCRIPT_DIR  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Output Excel")  # output folder
os.makedirs(SCRIPT_DIR, exist_ok=True)  # ensure output folder exists
TARGET_DTE        = 20      # target days-to-expiry for monthly selection
STRIKES_EACH_SIDE = 5       # ATM ± this many strikes
MAX_WORKERS       = 20      # parallel threads
TODAY             = datetime.date.today()

# Excel color palette
CLR_HEADER  = "1F4E79"
CLR_SECTION = "2E75B6"
CLR_CALL_A  = "E2EFDA"   # light green  – calls, even ticker group
CLR_CALL_B  = "C6DFBA"   # mid green    – calls, odd ticker group
CLR_PUT_A   = "FCE4D6"   # light salmon – puts,  even ticker group
CLR_PUT_B   = "F5C6B8"   # mid salmon   – puts,  odd ticker group

thin   = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

YF_HEADERS_HTML = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

YF_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
}


def init_yf_session() -> tuple:
    """Return (session, crumb) authenticated against Yahoo Finance."""
    session        = requests.Session()
    session.verify = False
    # fc.yahoo.com sets the required A3 cookie (even on 404 response)
    session.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    # Fetch crumb
    r = session.get(
        "https://query2.finance.yahoo.com/v1/test/getcrumb",
        headers=YF_HEADERS_HTML,
        timeout=15,
    )
    crumb = r.text.strip()
    print(f"Yahoo Finance crumb acquired: {crumb!r}")
    return session, crumb


# ─── HELPERS ─────────────────────────────────────────────────────────────────
def is_monthly_expiry(dt: datetime.date) -> bool:
    """True if dt is the 3rd Thursday or Friday of its month (standard monthly expiry).
    Yahoo Finance stores the last trading day (Thursday) for many equity options."""
    return dt.weekday() in (3, 4) and 15 <= dt.day <= 21


def find_best_monthly(exp_timestamps: list) -> tuple:
    """Return (expiry_date, dte, unix_ts) for monthly expiry closest to TARGET_DTE."""
    candidates = []
    for ts in exp_timestamps:
        dt  = datetime.date.fromtimestamp(ts)
        dte = (dt - TODAY).days
        if dte >= 0 and is_monthly_expiry(dt):
            candidates.append((abs(dte - TARGET_DTE), dte, dt, ts))
    if not candidates:
        return None, 0, 0
    candidates.sort()
    _, dte, dt, ts = candidates[0]
    return dt, dte, ts


def parse_chain(raw_options: list) -> pd.DataFrame:
    """Convert raw Yahoo Finance option list into a tidy DataFrame."""
    rows = []
    for o in raw_options:
        bid = o.get("bid")
        ask = o.get("ask")
        bid = float(bid) if bid is not None else None
        ask = float(ask) if ask is not None else None

        if bid is not None and ask is not None:
            mid       = (bid + ask) / 2
            sprd_usd  = ask - bid
            sprd_pct  = (sprd_usd / mid * 100) if mid > 0 else None
        else:
            mid = ask or bid
            sprd_usd  = None
            sprd_pct  = None

        iv = o.get("impliedVolatility")

        rows.append({
            "Strike"      : o.get("strike"),
            "Last"        : o.get("lastPrice"),
            "Bid"         : bid,
            "Ask"         : ask,
            "Mid"         : mid,
            "Spread_$"    : sprd_usd,
            "Spread_%"    : sprd_pct,
            "Volume"      : o.get("volume"),
            "Open_Int"    : o.get("openInterest"),
            "IV_pct"      : round(iv * 100, 2) if iv is not None else None,
            "In_The_Money": o.get("inTheMoney"),
        })
    return pd.DataFrame(rows) if rows else pd.DataFrame()


def filter_atm_strikes(df: pd.DataFrame, price: float) -> pd.DataFrame:
    """Return rows within ±STRIKES_EACH_SIDE strikes of ATM."""
    if df.empty:
        return df
    strikes = sorted(df["Strike"].dropna().unique())
    if not strikes:
        return df
    atm_idx = min(range(len(strikes)), key=lambda i: abs(strikes[i] - price))
    lo = max(0, atm_idx - STRIKES_EACH_SIDE)
    hi = min(len(strikes) - 1, atm_idx + STRIKES_EACH_SIDE)
    selected = strikes[lo : hi + 1]
    return df[df["Strike"].isin(selected)].reset_index(drop=True)


# ─── FETCH ───────────────────────────────────────────────────────────────────
def fetch_ticker_options(ticker: str, session: requests.Session, crumb: str) -> list:
    """
    Returns a list of row-dicts (calls + puts at best monthly expiry)
    or None if unavailable.
    """
    url = f"https://query2.finance.yahoo.com/v7/finance/options/{ticker}"
    try:
        # Step 1: get expiration dates + current price
        r1 = session.get(url, params={"crumb": crumb}, headers=YF_HEADERS, timeout=15)
        if r1.status_code != 200:
            return None
        d1     = r1.json()
        res1   = (d1.get("optionChain") or {}).get("result")
        if not res1:
            return None
        res0   = res1[0]
        exps   = res0.get("expirationDates") or []
        quote  = res0.get("quote") or {}
        price  = quote.get("regularMarketPrice")
        if not price:
            return None

        # Step 2: find monthly expiry closest to TARGET_DTE
        exp_dt, dte, exp_ts = find_best_monthly(exps)
        if exp_dt is None:
            return None

        # Step 3: fetch option chain at that expiry
        r2 = session.get(url, params={"date": exp_ts, "crumb": crumb},
                         headers=YF_HEADERS, timeout=15)
        if r2.status_code != 200:
            return None
        d2   = r2.json()
        res2 = (d2.get("optionChain") or {}).get("result")
        if not res2:
            return None
        opts = (res2[0].get("options") or [{}])[0]

        calls_df = filter_atm_strikes(parse_chain(opts.get("calls") or []), price)
        puts_df  = filter_atm_strikes(parse_chain(opts.get("puts")  or []), price)

        rows = []
        for _, row in calls_df.iterrows():
            rows.append({
                "Ticker": ticker, "Current_Price": price,
                "Expiry": exp_dt.isoformat(), "DTE": dte,
                "Type": "Call", **row.to_dict(),
            })
        for _, row in puts_df.iterrows():
            rows.append({
                "Ticker": ticker, "Current_Price": price,
                "Expiry": exp_dt.isoformat(), "DTE": dte,
                "Type": "Put", **row.to_dict(),
            })
        return rows if rows else None

    except Exception:
        return None


# ─── WRITE EXCEL ─────────────────────────────────────────────────────────────
COLUMNS = [
    ("Ticker",          10),
    ("Company Name",    36),
    ("Expiry",          12),
    ("DTE",              6),
    ("Current Price",   13),
    ("Type",             6),
    ("Strike",          10),
    ("Bid",             10),
    ("Ask",             10),
    ("Spread $",        10),
    ("Spread %",        10),
    ("Mid",             10),
    ("Last",            10),
    ("Volume",          10),
    ("Open Int",        10),
    ("IV %",            10),
    ("ITM",              6),
]

COL_KEYS = [
    "Ticker", "Company_Name", "Expiry", "DTE", "Current_Price",
    "Type", "Strike", "Bid", "Ask", "Spread_$", "Spread_%",
    "Mid", "Last", "Volume", "Open_Int", "IV_pct", "In_The_Money",
]

MONEY_FMT = '"$"#,##0.00'
PCT_FMT   = '0.00'
NUM_FMT   = '#,##0'


def write_excel(df: pd.DataFrame, out_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Option Spreads"

    today_str  = TODAY.isoformat()
    title_text = (
        f"Option Bid-Ask Spreads  |  Monthly Expiry ≈{TARGET_DTE} DTE  "
        f"|  ATM ±{STRIKES_EACH_SIDE} Strikes  |  As of {today_str}"
    )

    # Row 1: title bar
    tc = ws.cell(row=1, column=1, value=title_text)
    tc.font      = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc.fill      = PatternFill("solid", fgColor=CLR_SECTION)
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLUMNS))
    ws.row_dimensions[1].height = 22

    # Row 2: column headers
    hdr_fill = PatternFill("solid", fgColor=CLR_HEADER)
    hdr_font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    for ci, (col_name, col_w) in enumerate(COLUMNS, start=1):
        c = ws.cell(row=2, column=ci, value=col_name)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER
        ws.column_dimensions[get_column_letter(ci)].width = col_w
    ws.row_dimensions[2].height = 18
    ws.freeze_panes = "A3"

    # Data rows — alternate shading by ticker group
    data_font    = Font(name="Calibri", size=10)
    fill_map     = {
        ("Call", 0): PatternFill("solid", fgColor=CLR_CALL_A),
        ("Call", 1): PatternFill("solid", fgColor=CLR_CALL_B),
        ("Put",  0): PatternFill("solid", fgColor=CLR_PUT_A),
        ("Put",  1): PatternFill("solid", fgColor=CLR_PUT_B),
    }

    prev_ticker  = None
    parity       = 0
    for ri, (_, row) in enumerate(df.iterrows()):
        er  = ri + 3
        tkr = row.get("Ticker", "")
        if tkr != prev_ticker:
            parity      = 1 - parity
            prev_ticker = tkr
        fill = fill_map.get((row.get("Type", "Call"), parity),
                            PatternFill("solid", fgColor="FFFFFF"))

        for ci, key in enumerate(COL_KEYS, start=1):
            val = row.get(key)
            c   = ws.cell(row=er, column=ci, value=val)
            c.fill   = fill
            c.font   = data_font
            c.border = BORDER

            if key in ("Current_Price", "Bid", "Ask", "Mid", "Last", "Strike", "Spread_$"):
                if val is not None:
                    c.number_format = MONEY_FMT
            elif key == "Spread_%":
                if val is not None:
                    c.number_format = '0.00"%"'
            elif key == "IV_pct":
                if val is not None:
                    c.number_format = '0.00"%"'
            elif key in ("Volume", "Open_Int"):
                if val is not None:
                    c.number_format = NUM_FMT
            elif key == "DTE":
                c.alignment = Alignment(horizontal="center")
            elif key == "Type":
                c.alignment = Alignment(horizontal="center")
            elif key == "In_The_Money":
                c.alignment = Alignment(horizontal="center")
                c.value = "Y" if val else ("N" if val is not None else None)

    wb.save(out_path)
    print(f"\nSaved → {out_path}")
    print(f"Rows  : {len(df):,}")


# ─── MAIN ────────────────────────────────────────────────────────────────────
def main():
    t0 = time.time()

    # Load tickers from the latest high_vol_optionable Excel
    pattern  = os.path.join(SCRIPT_DIR, "high_vol_optionable_*.xlsx")
    files    = sorted(glob.glob(pattern))
    if not files:
        print("ERROR: No high_vol_optionable_*.xlsx found in the Tickers folder.")
        return
    src_file = files[-1]
    print(f"Loading tickers from: {os.path.basename(src_file)}")

    # The Excel has a title row (row 1) then a header row (row 2)
    df_tickers = pd.read_excel(src_file, skiprows=1)
    df_tickers.columns = [c.strip() for c in df_tickers.columns]

    ticker_col = next((c for c in df_tickers.columns if "ticker" in c.lower()), df_tickers.columns[0])
    name_col   = next((c for c in df_tickers.columns
                       if "company" in c.lower() or "name" in c.lower()), None)

    tickers  = df_tickers[ticker_col].dropna().str.strip().str.upper().tolist()
    name_map = {}
    if name_col:
        name_map = dict(zip(
            df_tickers[ticker_col].str.strip().str.upper(),
            df_tickers[name_col].fillna(""),
        ))

    print(f"Tickers to process : {len(tickers):,}")
    print(f"Target DTE         : ≈{TARGET_DTE} days (nearest standard monthly expiry)")
    print(f"Today              : {TODAY}\n")

    # Parallel fetch — init session with Yahoo Finance cookies + crumb first
    session, crumb = init_yf_session()

    all_rows = []
    done     = 0
    errors   = 0
    n        = len(tickers)

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_ticker_options, t, session, crumb): t for t in tickers}
        for fut in as_completed(futures):
            result = fut.result()
            done  += 1
            if result:
                tkr = futures[fut]
                for row in result:
                    row["Company_Name"] = name_map.get(tkr, "")
                all_rows.extend(result)
            else:
                errors += 1
            if done % 500 == 0 or done == n:
                pct = done / n * 100
                print(f"  {done:,}/{n:,} ({pct:.0f}%)  —  "
                      f"{len(all_rows):,} option rows  |  {errors} skipped")

    print(f"\nTotal option rows collected : {len(all_rows):,}")
    if not all_rows:
        print("No data collected. Exiting.")
        return

    df = pd.DataFrame(all_rows)
    df["_type_ord"] = df["Type"].map({"Call": 0, "Put": 1})
    df = (df.sort_values(["Ticker", "Expiry", "Strike", "_type_ord"])
            .drop(columns="_type_ord")
            .reset_index(drop=True))

    ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    out_path = os.path.join(SCRIPT_DIR, f"option_spreads_{ts}.xlsx")
    write_excel(df, out_path)

    elapsed = time.time() - t0
    print(f"Done in {elapsed/60:.1f} min.")


if __name__ == "__main__":
    main()


