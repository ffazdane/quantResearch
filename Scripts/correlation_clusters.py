"""
correlation_clusters.py
-----------------------
Loads the 102 liquid tickers (>$120) and:
  1. Fetches 6 months of daily adjusted-close prices via Yahoo Finance API
  2. Computes a pairwise return-correlation matrix
  3. Runs hierarchical clustering (Ward linkage) to segment into groups
  4. Saves a 3-sheet Excel:
       • Correlation Matrix  — heat-mapped 102×102 grid
       • Clusters            — every ticker with its cluster, color-coded
       • Cluster Summary     — avg intra-cluster correlation, members, sector-like stats
  5. Saves a dendrogram PNG alongside the Excel

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" correlation_clusters.py
"""

import os, glob, time, datetime, requests, urllib3
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.colors as mcolors
from concurrent.futures import ThreadPoolExecutor, as_completed
from scipy.cluster.hierarchy import linkage, fcluster, dendrogram
from scipy.spatial.distance import squareform
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─── CONFIG ──────────────────────────────────────────────────────────────────
SCRIPT_DIR  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Output Excel")  # output folder
os.makedirs(SCRIPT_DIR, exist_ok=True)  # ensure output folder exists
LOOKBACK    = "6mo"          # history window for correlation
N_CLUSTERS  = 8              # number of segments
MAX_WORKERS = 20

YF_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
         "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
YF_HEADERS_HTML = {"User-Agent": YF_UA,
                   "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"}
YF_HEADERS      = {"User-Agent": YF_UA, "Accept": "application/json"}

# Cluster palette (one background per cluster, up to 10)
CLUSTER_FILLS = [
    "D6E4F0","FCE4D6","E2EFDA","FFF2CC","EAD1DC",
    "D9EAD3","CFE2F3","F4CCCC","D9D2E9","FFF3E0",
]
thin   = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


# ─── AUTH ────────────────────────────────────────────────────────────────────
def init_session():
    s = requests.Session()
    s.verify = False
    s.get("https://fc.yahoo.com", headers=YF_HEADERS_HTML, timeout=20)
    crumb = s.get("https://query2.finance.yahoo.com/v1/test/getcrumb",
                  headers=YF_HEADERS_HTML, timeout=15).text.strip()
    print(f"Crumb: {crumb!r}")
    return s, crumb


# ─── PRICE FETCH ─────────────────────────────────────────────────────────────
def fetch_closes(ticker: str, session: requests.Session, crumb: str) -> tuple:
    url = f"https://query2.finance.yahoo.com/v8/finance/chart/{ticker}"
    try:
        r = session.get(url,
                        params={"interval": "1d", "range": LOOKBACK, "crumb": crumb},
                        headers=YF_HEADERS, timeout=15)
        if r.status_code != 200:
            return ticker, None
        d = r.json()
        res = (d.get("chart") or {}).get("result")
        if not res:
            return ticker, None
        ts_list  = res[0].get("timestamp") or []
        adj_list = ((res[0].get("indicators") or {})
                    .get("adjclose") or [{}])[0].get("adjclose") or []
        if not ts_list or not adj_list:
            return ticker, None
        idx    = [datetime.date.fromtimestamp(t) for t in ts_list]
        closes = pd.Series(adj_list, index=idx, name=ticker, dtype=float)
        return ticker, closes
    except Exception:
        return ticker, None


# ─── CORRELATION & CLUSTERING ─────────────────────────────────────────────────
def build_corr(prices: pd.DataFrame) -> pd.DataFrame:
    returns = prices.pct_change().dropna(how="all")
    corr    = returns.corr(min_periods=20)
    return corr


def cluster_tickers(corr: pd.DataFrame, n: int):
    """Ward hierarchical clustering on (1-corr) distance matrix."""
    labels    = corr.columns.tolist()
    dist_mat  = (1 - corr.fillna(0)).values.copy()
    np.fill_diagonal(dist_mat, 0)
    dist_mat  = np.clip(dist_mat, 0, None)           # avoid tiny negatives
    condensed = squareform(dist_mat, checks=False)
    Z         = linkage(condensed, method="ward")
    cluster_ids = fcluster(Z, n, criterion="maxclust")
    return labels, Z, cluster_ids


def save_dendrogram(Z, labels, cluster_ids, out_path: str):
    n = len(labels)
    fig_w = max(20, n * 0.22)
    fig, ax = plt.subplots(figsize=(fig_w, 8))
    palette = plt.cm.get_cmap("tab10", max(cluster_ids))
    # color each leaf by cluster
    link_cols = {}
    for i, (la, lb, _, _) in enumerate(Z):
        la, lb = int(la), int(lb)
        cl_a = cluster_ids[la] if la < n else link_cols.get(la - n, 1)
        cl_b = cluster_ids[lb] if lb < n else link_cols.get(lb - n, 1)
        link_cols[i] = cl_a if cl_a == cl_b else 0
    dflt_col = "#999999"
    col_fn   = lambda k: mcolors.to_hex(palette(link_cols.get(k, 0))) \
               if link_cols.get(k, 0) > 0 else dflt_col
    dendrogram(Z, labels=labels, ax=ax,
               leaf_rotation=90, leaf_font_size=7,
               link_color_func=col_fn)
    ax.set_title(f"Ticker Hierarchical Clustering  ({LOOKBACK} returns, Ward linkage)",
                 fontsize=13, fontweight="bold")
    ax.set_ylabel("Distance (1 − correlation)")
    ax.tick_params(axis="x", labelsize=7)
    plt.tight_layout()
    plt.savefig(out_path, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"Dendrogram saved → {out_path}")


# ─── EXCEL ───────────────────────────────────────────────────────────────────
def write_excel(corr: pd.DataFrame, cluster_ids, price_row: pd.Series,
                ticker_info: pd.DataFrame, ts: str):
    labels = corr.columns.tolist()
    n      = len(labels)
    ticker_cluster = dict(zip(labels, cluster_ids))

    wb = Workbook()

    # ── Sheet 1: Correlation Matrix ──────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Correlation Matrix"
    today_str = datetime.date.today().isoformat()

    tc = ws1.cell(row=1, column=1,
                  value=f"Return Correlation Matrix  |  {LOOKBACK}  |  {today_str}")
    tc.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc.fill = PatternFill("solid", fgColor="1F4E79")
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n + 2)
    ws1.row_dimensions[1].height = 20

    # Cluster color strip (row 2, column 1 blank, then tickers)
    cluster_fill = {i + 1: PatternFill("solid", fgColor=CLUSTER_FILLS[i % len(CLUSTER_FILLS)])
                    for i in range(N_CLUSTERS)}

    # Col headers row 2: blank, then each ticker with cluster color
    ws1.cell(row=2, column=1, value="").fill = PatternFill("solid", fgColor="1F4E79")
    ws1.cell(row=2, column=2, value="Cluster").fill = PatternFill("solid", fgColor="1F4E79")
    ws1.cell(row=2, column=2).font = Font(bold=True, color="FFFFFF", name="Calibri", size=8)
    ws1.cell(row=2, column=2).alignment = Alignment(horizontal="center")
    for ci, tkr in enumerate(labels, start=3):
        cl  = ticker_cluster[tkr]
        c   = ws1.cell(row=2, column=ci, value=tkr)
        c.font      = Font(bold=True, name="Calibri", size=8, color="1F4E79")
        c.fill      = cluster_fill[cl]
        c.alignment = Alignment(horizontal="center", textRotation=90)
        c.border    = BORDER
        ws1.column_dimensions[get_column_letter(ci)].width = 4.5
    ws1.row_dimensions[2].height = 55
    ws1.column_dimensions["A"].width = 9
    ws1.column_dimensions["B"].width = 7
    ws1.freeze_panes = "C3"

    # Data rows
    num_fmt = "0.00"
    for ri, row_tkr in enumerate(labels):
        er  = ri + 3
        cl  = ticker_cluster[row_tkr]
        # Col A: ticker label
        ca  = ws1.cell(row=er, column=1, value=row_tkr)
        ca.font      = Font(bold=True, name="Calibri", size=8)
        ca.fill      = cluster_fill[cl]
        ca.alignment = Alignment(horizontal="left", vertical="center")
        ca.border    = BORDER
        # Col B: cluster number
        cb  = ws1.cell(row=er, column=2, value=cl)
        cb.font      = Font(name="Calibri", size=8)
        cb.fill      = cluster_fill[cl]
        cb.alignment = Alignment(horizontal="center")
        cb.border    = BORDER
        ws1.row_dimensions[er].height = 13

        for ci, col_tkr in enumerate(labels, start=3):
            val = corr.loc[row_tkr, col_tkr]
            c   = ws1.cell(row=er, column=ci,
                           value=round(float(val), 3) if pd.notna(val) else None)
            c.number_format = num_fmt
            c.font          = Font(name="Calibri", size=7,
                                   bold=(row_tkr == col_tkr))
            c.alignment     = Alignment(horizontal="center")
            c.border        = BORDER

    # Conditional color scale on correlation data block
    data_range = (f"C3:{get_column_letter(n + 2)}{n + 2}")
    ws1.conditional_formatting.add(
        data_range,
        ColorScaleRule(start_type="num", start_value=-1,  start_color="F8696B",
                       mid_type="num",   mid_value=0,     mid_color="FFFFFF",
                       end_type="num",   end_value=1,     end_color="63BE7B"),
    )

    # ── Sheet 2: Cluster Assignments ─────────────────────────────────────────
    ws2 = wb.create_sheet("Clusters")
    tc2 = ws2.cell(row=1, column=1,
                   value=f"Ticker Cluster Assignments  |  {N_CLUSTERS} Segments  |  {today_str}")
    tc2.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc2.fill = PatternFill("solid", fgColor="2E75B6")
    tc2.alignment = Alignment(horizontal="left", vertical="center")
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
    ws2.row_dimensions[1].height = 22

    hdrs2 = ["Cluster", "Ticker", "Company Name", "Price", "Liq Score", "Avg Intra-Corr"]
    widths2 = [9, 10, 38, 11, 11, 16]
    for ci, (h, w) in enumerate(zip(hdrs2, widths2), 1):
        c = ws2.cell(row=2, column=ci, value=h)
        c.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
        c.fill = PatternFill("solid", fgColor="1F4E79")
        c.alignment = Alignment(horizontal="center")
        c.border = BORDER
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.row_dimensions[2].height = 18
    ws2.freeze_panes = "A3"

    # Pre-compute per-ticker avg intra-cluster correlation
    def avg_intra(tkr, cl):
        peers = [t for t in labels if ticker_cluster[t] == cl and t != tkr]
        if not peers:
            return 1.0
        vals = [corr.loc[tkr, p] for p in peers if pd.notna(corr.loc[tkr, p])]
        return round(float(np.mean(vals)), 3) if vals else None

    # Build info lookup
    info = {}
    if "Ticker" in ticker_info.columns:
        for _, r in ticker_info.iterrows():
            info[str(r.get("Ticker", "")).strip().upper()] = r

    sorted_tickers = sorted(labels, key=lambda t: (ticker_cluster[t], t))
    dfont2 = Font(name="Calibri", size=10)
    prev_cl = None
    for ri, tkr in enumerate(sorted_tickers):
        er  = ri + 3
        cl  = ticker_cluster[tkr]
        fill = cluster_fill[cl]
        if cl != prev_cl:
            prev_cl = cl

        row_info = info.get(tkr, {})
        price_val = price_row.get(tkr)
        liq_val   = row_info.get("Liq Score") if hasattr(row_info, "get") else None
        company   = row_info.get("Company Name") if hasattr(row_info, "get") else ""
        intra     = avg_intra(tkr, cl)

        vals2 = [cl, tkr, company, price_val, liq_val, intra]
        for ci, val in enumerate(vals2, 1):
            c = ws2.cell(row=er, column=ci, value=val)
            c.fill = fill; c.font = dfont2; c.border = BORDER
            if ci == 4 and val is not None:
                c.number_format = '"$"#,##0.00'
            elif ci in (5, 6) and val is not None:
                c.number_format = "0.00"
            c.alignment = Alignment(horizontal="center" if ci in (1, 4, 5, 6) else "left")

    # ── Sheet 3: Cluster Summary ──────────────────────────────────────────────
    ws3 = wb.create_sheet("Cluster Summary")
    tc3 = ws3.cell(row=1, column=1, value=f"Cluster Summary  |  {today_str}")
    tc3.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
    tc3.fill = PatternFill("solid", fgColor="2E75B6")
    tc3.alignment = Alignment(horizontal="left", vertical="center")
    ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
    ws3.row_dimensions[1].height = 22

    hdrs3 = ["Cluster", "# Tickers", "Avg Intra-Corr", "Avg Price",
             "Avg Liq Score", "Tickers"]
    widths3 = [9, 11, 16, 12, 14, 80]
    for ci, (h, w) in enumerate(zip(hdrs3, widths3), 1):
        c = ws3.cell(row=2, column=ci, value=h)
        c.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
        c.fill = PatternFill("solid", fgColor="1F4E79")
        c.alignment = Alignment(horizontal="center")
        c.border = BORDER
        ws3.column_dimensions[get_column_letter(ci)].width = w
    ws3.row_dimensions[2].height = 18
    ws3.freeze_panes = "A3"

    for cl_id in range(1, N_CLUSTERS + 1):
        members = [t for t in labels if ticker_cluster[t] == cl_id]
        if not members:
            continue
        er   = cl_id + 2
        fill = cluster_fill[cl_id]

        # avg intra-cluster corr
        sub_corr = corr.loc[members, members]
        mask_upper = np.triu(np.ones(sub_corr.shape, dtype=bool), k=1)
        intra_vals = sub_corr.values[mask_upper]
        avg_intra_cl = round(float(np.nanmean(intra_vals)), 3) if len(intra_vals) else 1.0

        prices = [price_row.get(t) for t in members if price_row.get(t) is not None]
        avg_p  = round(float(np.mean(prices)), 2) if prices else None

        liqs = [info[t].get("Liq Score") for t in members
                if t in info and hasattr(info[t], "get") and info[t].get("Liq Score") is not None]
        avg_liq = round(float(np.mean(liqs)), 1) if liqs else None

        row_vals = [cl_id, len(members), avg_intra_cl, avg_p, avg_liq, "  ".join(sorted(members))]
        for ci, val in enumerate(row_vals, 1):
            c = ws3.cell(row=er, column=ci, value=val)
            c.fill = fill; c.font = Font(name="Calibri", size=10); c.border = BORDER
            if ci == 4 and val is not None:
                c.number_format = '"$"#,##0.00'
            elif ci in (3, 5) and val is not None:
                c.number_format = "0.00"
            c.alignment = Alignment(horizontal="left" if ci == 6 else "center",
                                    wrap_text=(ci == 6))
        ws3.row_dimensions[er].height = 30

    out_xlsx = os.path.join(SCRIPT_DIR, f"correlation_clusters_{ts}.xlsx")
    wb.save(out_xlsx)
    print(f"Excel saved  → {out_xlsx}")
    return out_xlsx


# ─── MAIN ────────────────────────────────────────────────────────────────────
def main():
    t0 = time.time()

    # Load tickers
    files = sorted(glob.glob(os.path.join(SCRIPT_DIR, "liquid_above120_*.xlsx")))
    if not files:
        print("ERROR: No liquid_above120_*.xlsx found.")
        return
    src = files[-1]
    print(f"Loading tickers from: {os.path.basename(src)}")
    df_info = pd.read_excel(src, skiprows=1)
    df_info.columns = [c.strip() for c in df_info.columns]
    ticker_col = next(c for c in df_info.columns if "ticker" in c.lower())
    tickers = df_info[ticker_col].dropna().str.strip().str.upper().tolist()
    print(f"Tickers: {len(tickers)}")

    # Auth
    session, crumb = init_session()

    # Fetch historical prices
    print(f"\nFetching {LOOKBACK} daily prices for {len(tickers)} tickers…")
    price_map = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_closes, t, session, crumb): t for t in tickers}
        done = 0
        for fut in as_completed(futures):
            tkr, closes = fut.result()
            if closes is not None and not closes.empty:
                price_map[tkr] = closes
            done += 1
            if done % 25 == 0 or done == len(tickers):
                print(f"  {done}/{len(tickers)}  —  {len(price_map)} with data")

    if len(price_map) < 5:
        print("Too few tickers with data. Exiting.")
        return

    prices_df = pd.DataFrame(price_map).sort_index()
    prices_df = prices_df.dropna(axis=1, thresh=int(len(prices_df) * 0.7))
    tickers_ok = list(prices_df.columns)
    print(f"\nUsing {len(tickers_ok)} tickers with sufficient history")

    # Last price per ticker
    price_row = prices_df.iloc[-1]

    # Correlation matrix
    print("Computing correlation matrix…")
    corr = build_corr(prices_df)

    # Hierarchical clustering
    print(f"Clustering into {N_CLUSTERS} segments…")
    labels, Z, cluster_ids = cluster_tickers(corr, N_CLUSTERS)

    # Print cluster membership
    cluster_map = {}
    for tkr, cl in zip(labels, cluster_ids):
        cluster_map.setdefault(cl, []).append(tkr)
    for cl in sorted(cluster_map):
        members = sorted(cluster_map[cl])
        print(f"  Cluster {cl:2d} ({len(members):3d} tickers): {' '.join(members[:15])}"
              + ("…" if len(members) > 15 else ""))

    # Output
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")

    # Dendrogram
    png_path = os.path.join(SCRIPT_DIR, f"dendrogram_{ts}.png")
    save_dendrogram(Z, labels, cluster_ids, png_path)

    # Excel
    write_excel(corr, cluster_ids, price_row, df_info, ts)

    print(f"\nDone in {time.time() - t0:.1f}s")


if __name__ == "__main__":
    main()


