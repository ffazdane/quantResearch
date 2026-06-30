"""
get_high_vol_optionable.py
--------------------------
1. Downloads the full CBOE equity/index options symbol directory (CSV).
2. Extracts all unique underlying tickers.
3. Fetches 20-day average daily volume directly from Yahoo Finance v8 API
   using parallel requests (no yfinance/curl_cffi dependency; verify=False
   to work through corporate TLS-inspection proxy).
4. Filters to tickers with avg volume >= 500,000 shares/day.
5. Writes results to Excel with navy/blue color scheme.

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" get_high_vol_optionable.py
"""

import os
import time
import requests
import urllib3
import pandas as pd
from io import StringIO
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Corporate SSL inspection proxy: suppress cert-verify warnings
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─── CONFIG ──────────────────────────────────────────────────────────────────
VOLUME_MIN   = 500_000          # minimum average daily volume
OUTPUT_DIR   = os.path.dirname(os.path.abspath(__file__))

# CBOE equity & index options directory CSV
CBOE_URL = "https://www.cboe.com/us/options/symboldir/equity-index-options/download/"

# Excel colors (navy/blue palette)
CLR_HEADER   = "1F4E79"   # navy  – header row
CLR_SECTION  = "2E75B6"   # blue  – sub-header / totals
CLR_ALT      = "DEEAF1"   # light blue – alternating rows
CLR_WHITE    = "FFFFFF"

thin = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


# ─── 1. DOWNLOAD CBOE LIST ───────────────────────────────────────────────────
def fetch_cboe_symbols() -> pd.DataFrame:
    print("Fetching CBOE optionable symbols list…")
    hdrs = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    resp = requests.get(CBOE_URL, headers=hdrs, timeout=60, verify=False)
    resp.raise_for_status()

    raw = resp.text
    lines = raw.splitlines()

    # Skip leading comment / blank lines; find the CSV header row
    header_idx = 0
    for i, line in enumerate(lines):
        stripped = line.strip().strip('"')
        # CBOE CSV header typically starts with the company name column
        if stripped.lower().startswith(("company", "name", "symbol", "underlying")):
            header_idx = i
            break

    csv_clean = "\n".join(lines[header_idx:])
    df = pd.read_csv(StringIO(csv_clean))

    # Strip whitespace from column names
    df.columns = [c.strip().strip('"') for c in df.columns]
    print(f"  Columns: {list(df.columns)}")
    print(f"  Rows   : {len(df):,}")
    return df


def extract_tickers(df: pd.DataFrame) -> list[str]:
    """Return list of unique ticker symbols from the CBOE dataframe."""
    # Try common column name patterns for the ticker / symbol column
    candidates = [c for c in df.columns
                  if any(kw in c.lower() for kw in ("symbol", "ticker", "underlying"))]
    if not candidates:
        # Fallback: assume second column is the symbol (CBOE table: Name | Symbol | …)
        candidates = [df.columns[1]]

    sym_col = candidates[0]
    print(f"  Using symbol column: '{sym_col}'")

    tickers = (df[sym_col]
               .dropna()
               .str.strip()
               .str.upper()
               .unique()
               .tolist())

    # Remove obvious non-equity junk (blank, very long strings)
    tickers = [t for t in tickers if 1 <= len(t) <= 10]
    print(f"  Unique tickers: {len(tickers):,}")
    return sorted(tickers)


# ─── 2. FETCH DATA DIRECTLY FROM YAHOO FINANCE API (PARALLEL) ────────────────
YF_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
}


def _fetch_one(ticker: str, session: requests.Session) -> dict | None:
    """Fetch 1-month daily OHLCV + market cap for a single ticker."""
    url = f"https://query2.finance.yahoo.com/v8/finance/chart/{ticker}"
    params = {"interval": "1d", "range": "1mo"}
    try:
        resp = session.get(url, params=params, headers=YF_HEADERS, timeout=15)
        if resp.status_code != 200:
            return None
        data = resp.json()
        result = data.get("chart", {}).get("result")
        if not result:
            return None
        r          = result[0]
        meta       = r.get("meta", {})
        quote      = (r.get("indicators", {}).get("quote") or [{}])[0]
        adj_close  = (r.get("indicators", {}).get("adjclose") or [{}])[0]

        vols = [v for v in (quote.get("volume") or []) if v is not None]
        if not vols:
            return None

        closes    = [c for c in (adj_close.get("adjclose") or []) if c is not None]
        avg_vol   = sum(vols) / len(vols)
        last_close = closes[-1] if closes else meta.get("regularMarketPrice")
        mkt_cap    = meta.get("marketCap")

        return {
            "Ticker"    : ticker,
            "Avg_Volume": avg_vol,
            "Last_Close": last_close,
            "Market_Cap": mkt_cap,
        }
    except Exception:
        return None


def fetch_all_data(tickers: list[str], max_workers: int = 20) -> pd.DataFrame:
    """Parallel fetch from Yahoo Finance API; returns DataFrame."""
    session = requests.Session()
    session.verify = False   # corporate TLS inspection bypass

    records: list[dict] = []
    done = 0
    n    = len(tickers)
    print(f"\nFetching Yahoo Finance data ({n:,} tickers, {max_workers} workers)…")

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futures = {pool.submit(_fetch_one, t, session): t for t in tickers}
        for fut in as_completed(futures):
            result = fut.result()
            if result:
                records.append(result)
            done += 1
            if done % 500 == 0 or done == n:
                pct = done / n * 100
                print(f"  {done:,}/{n:,}  ({pct:.0f}%)  —  {len(records):,} with data")

    print(f"  Finished. Got data for {len(records):,} tickers.")
    return pd.DataFrame(records)


# ─── 4. WRITE EXCEL ──────────────────────────────────────────────────────────
def write_excel(df: pd.DataFrame, out_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "High Vol Optionable"

    # ── column definitions ──
    columns = [
        ("Ticker",       14),
        ("Company Name", 42),
        ("Last Close",   13),
        ("Avg Vol (20d)", 18),
        ("Market Cap",   18),
    ]

    # ── header row ──
    hdr_fill = PatternFill("solid", fgColor=CLR_HEADER)
    hdr_font = Font(bold=True, color=CLR_WHITE, name="Calibri", size=11)
    for col_idx, (col_name, col_width) in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill   = hdr_fill
        cell.font   = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = col_width

    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"

    # ── data rows ──
    fill_alt   = PatternFill("solid", fgColor=CLR_ALT)
    fill_white = PatternFill("solid", fgColor=CLR_WHITE)
    data_font  = Font(name="Calibri", size=10)

    df_sorted = df.sort_values("Avg_Volume", ascending=False).reset_index(drop=True)

    for row_idx, row in df_sorted.iterrows():
        excel_row = row_idx + 2
        fill = fill_alt if row_idx % 2 == 0 else fill_white

        values = [
            row["Ticker"],
            row.get("Company_Name", ""),
            row["Last_Close"],
            int(row["Avg_Volume"]) if pd.notna(row["Avg_Volume"]) else None,
            row.get("Market_Cap"),
        ]

        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.fill   = fill
            cell.font   = data_font
            cell.border = BORDER

            # formatting by column
            if col_idx == 3 and val is not None:   # Last Close
                cell.number_format = '"$"#,##0.00'
            elif col_idx == 4 and val is not None:  # Avg Volume
                cell.number_format = '#,##0'
            elif col_idx == 5 and val is not None:  # Market Cap
                cell.number_format = '"$"#,##0,,"M"'

    # ── summary info in a title row above header ──
    ws.insert_rows(1)
    today_str = datetime.now().strftime("%Y-%m-%d")
    title_cell = ws.cell(row=1, column=1,
                         value=f"High Volume Optionable Tickers  |  Avg Daily Vol ≥ {VOLUME_MIN:,}  |  As of {today_str}")
    title_cell.font  = Font(bold=True, name="Calibri", size=12, color=CLR_WHITE)
    title_cell.fill  = PatternFill("solid", fgColor=CLR_SECTION)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=1, start_column=1,
                   end_row=1,   end_column=len(columns))
    ws.row_dimensions[1].height = 22

    wb.save(out_path)
    print(f"\nSaved → {out_path}")
    print(f"Rows  : {len(df_sorted):,}")


# ─── MAIN ─────────────────────────────────────────────────────────────────────
def main():
    t0 = time.time()

    # Step 1: CBOE symbol list
    df_cboe  = fetch_cboe_symbols()
    tickers  = extract_tickers(df_cboe)

    # Step 2: parallel volume + market cap fetch from Yahoo Finance
    df_data  = fetch_all_data(tickers, max_workers=20)

    # Step 3: filter by volume
    print(f"\nFiltering: avg_volume >= {VOLUME_MIN:,} …")
    df_filtered = df_data[df_data["Avg_Volume"] >= VOLUME_MIN].copy()
    print(f"  Passed filter: {len(df_filtered):,} tickers")

    if df_filtered.empty:
        print("No tickers passed the volume filter. Exiting.")
        return

    # Step 4: merge company names from CBOE dataframe
    sym_col  = [c for c in df_cboe.columns
                if any(k in c.lower() for k in ("symbol", "ticker", "underlying"))][0]
    name_col = next((c for c in df_cboe.columns
                     if any(k in c.lower() for k in ("name", "company"))), None)
    if name_col:
        name_map = (df_cboe[[sym_col, name_col]]
                    .rename(columns={sym_col: "Ticker", name_col: "Company_Name"})
                    .assign(Ticker=lambda d: d["Ticker"].str.strip().str.upper())
                    .drop_duplicates("Ticker"))
        df_final = df_filtered.merge(name_map, on="Ticker", how="left")
    else:
        df_final = df_filtered.copy()
        df_final["Company_Name"] = ""

    # Step 5: write Excel
    ts       = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = os.path.join(OUTPUT_DIR, f"high_vol_optionable_{ts}.xlsx")
    write_excel(df_final, out_path)

    elapsed = time.time() - t0
    print(f"\nDone in {elapsed/60:.1f} min.")


if __name__ == "__main__":
    main()

