"""
run_ml_engine.py  —  Master Orchestrator
──────────────────────────────────────────
Runs the full ML Opportunity Engine pipeline end-to-end:

  Mode        Steps run
  ──────────  ──────────────────────────────────────────────────────────────
  --full      1 → 2 → 3 → 4 → 5 → 6 → 7   (train + scan + dashboard)
  --train     1 → 2 → 3 → 4               (data + features + labels + models)
  --scan      1 → 5 → 6 → 7               (refresh data + score + output)
  --retrain   1 → 2 → 3 → 4               (force-refresh data then retrain)

Steps
─────
  1  ml_data_loader.py      Download / refresh OHLCV for all tickers
  2  ml_feature_engine.py   Compute feature dataset (all historical rows)
  3  ml_labeling.py         Label outcomes (5D/20D/40D returns, winner flag)
  4  ml_trainer.py          Train XGBoost, RF, LogReg, KMeans, HMM; save models
  5  ml_scanner.py          Score today's tickers with saved models
  6  ml_strategy.py         Generate strategy recommendations per ticker
  7  ml_dashboard.py        Write HTML + Excel ranking outputs

Usage
─────
  python run_ml_engine.py --full         # first run — trains then scans
  python run_ml_engine.py --scan         # daily run — uses existing models
  python run_ml_engine.py --train        # retrain models with latest data
  python run_ml_engine.py --retrain      # force re-download data then retrain
  python run_ml_engine.py --scan --top 20   # only show top 20 in console

Run
───
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" run_ml_engine.py --full
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" run_ml_engine.py --scan
"""

import os
import sys
import time
import glob
import copy
import argparse
import datetime
import json
import numpy as np

HERE         = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT = os.path.dirname(HERE)
OUTPUT_DIR   = os.path.join(TICKERS_ROOT, "Output Excel")
ML_DATA_DIR  = os.path.join(TICKERS_ROOT, "ML_Data")
MODEL_DIR    = os.path.join(ML_DATA_DIR, "models")

# Add Scripts dir to path for module imports
sys.path.insert(0, HERE)

SEP   = "─" * 66
SEP2  = "=" * 66


def _hdr(text: str) -> None:
    print(f"\n{SEP}")
    print(f"  {text}")
    print(SEP)


def _check_models_exist() -> bool:
    """Return True if trained model files exist."""
    return os.path.exists(os.path.join(MODEL_DIR, "rf_model.pkl"))


# ─── PIPELINE 1 OUTPUT LOCATOR ───────────────────────────────────────────────
# Finds the latest file matching a glob pattern across all known output folders.

_P1_SEARCH_DIRS = [
    OUTPUT_DIR,                                          # Tickers/Output Excel/
    HERE,                                                # Tickers/Scripts/
    TICKERS_ROOT,                                        # Tickers/
]

def _latest_p1(pattern: str) -> str | None:
    """Return the most-recently-named Pipeline 1 output file matching pattern."""
    files = []
    for d in _P1_SEARCH_DIRS:
        files.extend(glob.glob(os.path.join(d, pattern)))
    return sorted(files, key=os.path.basename)[-1] if files else None


def _copy_sheet_into(src_wb, src_sheet_name: str,
                     dst_wb, dst_title: str) -> bool:
    """
    Copy one sheet from src_wb (already open) into dst_wb.
    Returns True on success. Values-only copy for speed.
    """
    try:
        from openpyxl.styles import PatternFill, Font, Alignment, Border
        ws_src = (src_wb[src_sheet_name]
                  if src_sheet_name in src_wb.sheetnames
                  else src_wb.active)
        ws_dst = dst_wb.create_sheet(dst_title)
        for col_letter, dim in ws_src.column_dimensions.items():
            ws_dst.column_dimensions[col_letter].width = dim.width
        for row in ws_src.iter_rows():
            for cell in row:
                dst = ws_dst.cell(row=cell.row, column=cell.column)
                dst.value = cell.value
                if cell.has_style:
                    dst.font          = copy.copy(cell.font)
                    dst.fill          = copy.copy(cell.fill)
                    dst.border        = copy.copy(cell.border)
                    dst.alignment     = copy.copy(cell.alignment)
                    dst.number_format = cell.number_format
        for rng in ws_src.merged_cells.ranges:
            ws_dst.merge_cells(str(rng))
        if ws_src.freeze_panes:
            ws_dst.freeze_panes = ws_src.freeze_panes
        return True
    except Exception as e:
        print(f"  [WARN] Could not copy sheet '{src_sheet_name}' → '{dst_title}': {e}")
        return False


def _print_top_picks(recs: list, n: int = 15) -> None:
    print(f"\n{'─'*66}")
    print(f"  {'#':<4} {'Ticker':<8} {'Score':>6}  {'Class':<10} "
          f"{'Setup':<16} {'Strategy':<22} {'Price':>7}  {'50D%':>6}  {'RSI':>5}")
    print(f"{'─'*66}")
    for i, r in enumerate(recs[:n]):
        cls_icon = {"Deploy":"▲","Watch":"◆","Monitor":"●","Reject":"▼"}.get(
            r["classification"], "·"
        )
        print(
            f"  {i+1:<4} {r['ticker']:<8} {r['final_score']:>6.1f}  "
            f"{cls_icon} {r['classification']:<8} "
            f"{r['setup_type']:<16} {r['strategy']:<22} "
            f"${r['price']:>6.2f}  {r['trend_50d_pct']:>+5.1f}%  {r['rsi_14']:>5.1f}"
        )
    print(f"{'─'*66}\n")


def _write_excel(recs: list, scan_result: dict,
                  spread_df: pd.DataFrame = None) -> str:
    """Write a formatted Excel ranking workbook alongside the HTML dashboard."""
    try:
        import openpyxl
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils  import get_column_letter
    except ImportError:
        print("  [SKIP] openpyxl not available — Excel output skipped")
        return ""

    from ml_strategy import recs_to_dataframe

    df = recs_to_dataframe(recs)

    ts_str = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    path   = os.path.join(OUTPUT_DIR, f"ml_opportunities_{ts_str}.xlsx")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Opportunities"

    NAVY   = "1F4E79"
    BLUE   = "2E75B6"
    GREEN  = "E2EFDA"
    YELLOW = "FFF2CC"
    SALMON = "FCE4D6"
    LTBLUE = "DEEAF1"

    thin   = Side(style="thin", color="CCCCCC")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

    CLR_ROW = {
        "Deploy":  GREEN,
        "Watch":   YELLOW,
        "Monitor": LTBLUE,
        "Reject":  SALMON,
    }

    COLS = [
        ("Rank",          6),
        ("Ticker",        9),
        ("Company",       22),
        ("Sector",        16),
        ("Score",         8),
        ("Class",         10),
        ("Setup",         16),
        ("Strategy",      20),
        ("Price",         9),
        ("50D Trend%",    11),
        ("RSI",           7),
        ("RS vs SPY%",    11),
        ("ATR%",          8),
        ("RVol%",         8),
        ("Window",        12),
        ("Invalidation",  28),
        ("Risk",          40),
        # option spread columns (filled from spread_df if available)
        ("Call Strike",   10),
        ("Call Debit",    10),
        ("Call R/R",       8),
        ("Call IV Ratio",  10),
        ("Call BE Range%", 12),
        ("Call Short Exp", 13),
        ("Call Long Exp",  13),
        ("Put Strike",    10),
        ("Put Debit",     10),
        ("Put R/R",        8),
        ("Put IV Ratio",   10),
        ("Put BE Range%",  12),
    ]

    n_cols  = len(COLS)
    last_c  = get_column_letter(n_cols)

    # Title row
    ws.merge_cells(f"A1:{last_c}1")
    ws["A1"] = f"ML Opportunity Engine  —  {scan_result.get('scan_date', datetime.date.today())}  |  Regime: {scan_result.get('regime','Unknown')}"
    ws["A1"].font      = Font(bold=True, color="FFFFFF", size=12)
    ws["A1"].fill      = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # Header row
    for c, (hdr, w) in enumerate(COLS, 1):
        cell = ws.cell(2, c, hdr)
        cell.font      = Font(bold=True, color="FFFFFF", size=10)
        cell.fill      = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = BORDER
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[2].height = 16

    # Build spread lookup dict: {ticker: spread_row}
    spread_lookup = {}
    if spread_df is not None and len(spread_df) > 0:
        for tkr, srow in spread_df.iterrows():
            spread_lookup[str(tkr)] = srow

    # Data rows
    for row_i, r in enumerate(recs, 3):
        row_clr = CLR_ROW.get(r.get("classification", ""), "FFFFFF")
        fill    = PatternFill("solid", fgColor=row_clr)
        sp      = spread_lookup.get(r.get("ticker", ""), {})

        def _sv(key, default="—"):
            v = sp.get(key, default) if hasattr(sp, "get") else default
            return "—" if (v is None or (isinstance(v, float) and np.isnan(v))) else v

        vals = [
            row_i - 2,
            r.get("ticker", ""),
            r.get("company", ""),
            r.get("sector", ""),
            round(r.get("final_score", 0), 1),
            r.get("classification", ""),
            r.get("setup_type", ""),
            r.get("strategy", ""),
            round(r.get("price", 0), 2),
            round(r.get("trend_50d_pct", 0), 1),
            round(r.get("rsi_14", 0), 1),
            round(r.get("rs_vs_spy_20d_pct", 0), 1),
            round(r.get("atr_pct", 0), 2),
            round(r.get("realized_vol_pct", 0), 1),
            r.get("expected_window", ""),
            r.get("invalidation", ""),
            r.get("risk_summary", ""),
            # Call calendar columns
            _sv("Call_Cal_Strike"),
            _sv("Call_Cal_Net_Debit"),
            _sv("Call_Cal_Risk_Reward"),
            _sv("Call_Cal_IV_Ratio"),
            _sv("Call_Cal_BE_Range_%"),
            _sv("Call_Cal_Short_Exp"),
            _sv("Call_Cal_Long_Exp"),
            # Put calendar columns
            _sv("Put_Cal_Strike"),
            _sv("Put_Cal_Net_Debit"),
            _sv("Put_Cal_Risk_Reward"),
            _sv("Put_Cal_IV_Ratio"),
            _sv("Put_Cal_BE_Range_%"),
        ]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(row_i, c, val)
            cell.fill      = fill
            cell.border    = BORDER
            cell.alignment = Alignment(
                horizontal="center" if c not in (3, 4, 16, 17) else "left",
                vertical="center", wrap_text=(c in (16, 17))
            )
            cell.font = Font(size=9)

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{last_c}{2 + len(recs)}"

    # Option spreads detail sheet
    if spread_df is not None and len(spread_df) > 0:
        ws_sp = wb.create_sheet("Option Spreads (20-40 DTE)")
        # Build column list dynamically from the spread DataFrame
        sp_cols = list(spread_df.columns)
        # Header
        ws_sp.merge_cells(f"A1:{get_column_letter(len(sp_cols)+1)}1")
        ws_sp["A1"] = f"20/40 DTE Calendar Spreads — {scan_result.get('scan_date', datetime.date.today())}"
        ws_sp["A1"].font      = Font(bold=True, color="FFFFFF", size=11)
        ws_sp["A1"].fill      = PatternFill("solid", fgColor=NAVY)
        ws_sp["A1"].alignment = Alignment(horizontal="center", vertical="center")
        # Sub-headers (ticker + all spread cols)
        all_hdrs = ["Ticker"] + sp_cols
        for c, h in enumerate(all_hdrs, 1):
            cell = ws_sp.cell(2, c, h)
            cell.font      = Font(bold=True, color="FFFFFF", size=9)
            cell.border    = BORDER
            # Colour call cols blue, put cols salmon, ticker navy
            if "Call_" in h:
                cell.fill = PatternFill("solid", fgColor=BLUE)
            elif "Put_" in h:
                cell.fill = PatternFill("solid", fgColor="C55A11")
            else:
                cell.fill = PatternFill("solid", fgColor=NAVY)
            ws_sp.column_dimensions[get_column_letter(c)].width = max(10, len(h) + 2)
        # Data
        for ri, (tkr, srow) in enumerate(spread_df.iterrows(), 3):
            ws_sp.cell(ri, 1, str(tkr)).font = Font(bold=True, size=9)
            for ci, col in enumerate(sp_cols, 2):
                val = srow.get(col)
                if isinstance(val, float) and np.isnan(val):
                    val = "—"
                cell = ws_sp.cell(ri, ci, val)
                cell.font      = Font(size=9)
                cell.border    = BORDER
                cell.alignment = Alignment(horizontal="center", vertical="center")
                # Stripe
                if ri % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor="F5F8FF")
        ws_sp.freeze_panes = "A3"

    # Setup stats sheet (if available)
    stats = scan_result.get("setup_stats")
    if stats is not None and len(stats) > 0:
        ws2 = wb.create_sheet("Win Rates by Setup")
        ws2["A1"] = "Win Rates by Setup Type"
        ws2["A1"].font = Font(bold=True, color="FFFFFF", size=11)
        ws2["A1"].fill = PatternFill("solid", fgColor=NAVY)
        stat_cols = ["setup_type","n_trades","win_rate","avg_ret_20d","avg_dd_20d","hit_5pct"]
        stat_hdrs = ["Setup Type","# Trades","Win Rate %","Avg 20D Ret%","Avg Max DD%","Hit +5% %"]
        for c, h in enumerate(stat_hdrs, 1):
            cell = ws2.cell(2, c, h)
            cell.font = Font(bold=True, color="FFFFFF", size=10)
            cell.fill = PatternFill("solid", fgColor=BLUE)
        for ri, (_, srow) in enumerate(stats.iterrows(), 3):
            for c, col in enumerate(stat_cols, 1):
                ws2.cell(ri, c, srow.get(col, ""))

    # ── Pipeline 1 sheets (appended at the end) ──────────────────────────────
    print("\n  Merging Pipeline 1 outputs …")
    try:
        from openpyxl import load_workbook as _lw
        P1_SHEETS = [
            # (glob_pattern,              src_sheet_name,    dst_tab_name)
            ("calendar_portfolio_*.xlsx", "All Candidates",  "P1 — Calendar Portfolio"),
            ("calendar_portfolio_*.xlsx", "Cluster Map",     "P1 — Cluster Map"),
            ("correlation_clusters_*.xlsx","Clusters",       "P1 — Clusters"),
            ("liquid_tickers_*.xlsx",     "Liquid Tickers",  "P1 — Liquid Tickers"),
            ("momentum_candidates_*.xlsx","Candidates",      "P1 — Momentum Candidates"),
            ("high_vol_optionable_*.xlsx","High Vol Optionable","P1 — High Vol Optionable"),
        ]
        for pattern, src_sheet, dst_title in P1_SHEETS:
            f = _latest_p1(pattern)
            if not f:
                print(f"  [SKIP] {dst_title:<35} — {pattern} not found")
                continue
            wb_src = _lw(f, data_only=True)
            ok = _copy_sheet_into(wb_src, src_sheet, wb, dst_title)
            wb_src.close()
            if ok:
                print(f"  [OK]   {dst_title:<35} ← {os.path.basename(f)}")
    except Exception as e:
        print(f"  [WARN] Pipeline 1 merge failed: {e}")

    wb.save(path)
    print(f"  Excel → {os.path.basename(path)}")
    return path


# ─── PIPELINE ────────────────────────────────────────────────────────────────

def run_pipeline(mode: str, top: int = 15, force_data: bool = False) -> None:
    t_start = time.time()

    print(f"\n{SEP2}")
    print(f"  ML Opportunity Engine  —  mode: {mode.upper()}")
    print(f"  {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(SEP2)

    do_train = mode in ("full", "train", "retrain")
    do_scan  = mode in ("full", "scan")
    do_fresh = mode == "retrain" or force_data

    # ── STEP 1: Load / refresh data ──────────────────────────────────────────
    _hdr("Step 1 — Historical Data Loader")
    from ml_data_loader import load_ticker_universe, load_all
    tickers = load_ticker_universe()
    data    = load_all(tickers, force_refresh=do_fresh)
    spy_df  = data.get("SPY")
    print(f"  Loaded : {len(data)} tickers  ({sum(len(d) for d in data.values()):,} rows)")

    labeled_df = None

    if do_train:
        # ── STEP 2: Feature engineering ──────────────────────────────────────
        _hdr("Step 2 — Feature Engineering")
        from ml_feature_engine import build_feature_dataset
        features = build_feature_dataset(data)
        print(f"  Feature dataset : {features.shape[0]:,} rows × {features.shape[1]} columns")

        # ── STEP 3: Outcome labeling ──────────────────────────────────────────
        _hdr("Step 3 — Outcome Labeling")
        from ml_labeling import label_all, label_summary
        labeled_df = label_all(data, features)
        label_summary(labeled_df)

        # ── STEP 4: Model training ────────────────────────────────────────────
        _hdr("Step 4 — Model Training")
        from ml_trainer import train, save_models
        results = train(labeled_df, spy_df=spy_df)
        save_models(results)

    if do_scan:
        # Check models exist
        if not _check_models_exist():
            print("\n  ✗  No trained models found.")
            print("     Run:  python run_ml_engine.py --train  first.")
            sys.exit(1)

        # ── STEP 5: Daily scanner ─────────────────────────────────────────────
        _hdr("Step 5 — Daily Opportunity Scanner")
        from ml_trainer  import load_models
        from ml_scanner  import scan
        models    = load_models()
        scan_result = scan(data, models, labeled_df=labeled_df)

        # ── STEP 6: Strategy recommendations ─────────────────────────────────
        _hdr("Step 6 — Strategy Recommendation Engine")
        from ml_strategy import recommend_all
        recs = recommend_all(scan_result["ranked"])

        # ── STEP 6b: Option Spreads (20/40 DTE call + put) ─────────────────
        _hdr("Step 6b — Option Spread Calculator (20/40 DTE)")
        from ml_option_spreads import fetch_spreads_for_ranked
        spread_df = fetch_spreads_for_ranked(scan_result["ranked"], max_tickers=300)
        scan_result["spread_df"] = spread_df
        print(f"  Spread data: {len(spread_df)} tickers with call+put data")

        # ── STEP 7: Dashboard output ──────────────────────────────────────
        _hdr("Step 7 — Dashboard & Ranking Output")
        from ml_dashboard import build_dashboard
        html_path  = build_dashboard(recs, scan_result)
        excel_path = _write_excel(recs, scan_result, spread_df=spread_df)

        # ── Console summary ───────────────────────────────────────────────────
        print(f"\n{SEP2}")
        print(f"  SCAN COMPLETE — {scan_result['scan_date']}")
        print(f"  Market Regime : {scan_result['regime']}")
        print(f"  Universe      : {scan_result['n_tickers']} tickers")
        print(f"  Deploy        : {scan_result['n_deploy']}")
        print(f"  Watch         : {scan_result['n_watch']}")
        print(SEP2)

        _print_top_picks(recs, top)

        print(f"  HTML Dashboard : {os.path.basename(html_path)}")
        if excel_path:
            print(f"  Excel Output   : {os.path.basename(excel_path)}")

    elapsed = time.time() - t_start
    print(f"\n  ✓  Pipeline complete in {elapsed:.1f}s")
    print(SEP2 + "\n")


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="ML Opportunity Engine — master runner",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Modes
─────
  --full      Train models + run daily scan + generate output  (first run)
  --train     Only train / retrain models (no scan output)
  --scan      Only run the scanner using existing models
  --retrain   Force re-download data, then retrain models

Examples
────────
  python run_ml_engine.py --full
  python run_ml_engine.py --scan
  python run_ml_engine.py --scan --top 20
  python run_ml_engine.py --retrain
        """
    )
    grp = parser.add_mutually_exclusive_group(required=True)
    grp.add_argument("--full",    action="store_true", help="Train + scan + output")
    grp.add_argument("--train",   action="store_true", help="Train models only")
    grp.add_argument("--scan",    action="store_true", help="Scan with existing models")
    grp.add_argument("--retrain", action="store_true", help="Force refresh data + retrain")

    parser.add_argument("--top", type=int, default=15,
                        help="Number of top picks to show in console (default: 15)")
    parser.add_argument("--force-data", action="store_true",
                        help="Force re-download all cached data")

    args = parser.parse_args()

    if args.full:
        mode = "full"
    elif args.train:
        mode = "train"
    elif args.scan:
        mode = "scan"
    else:
        mode = "retrain"

    run_pipeline(mode, top=args.top, force_data=args.force_data)
