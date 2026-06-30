"""
assemble_research.py  —  Assembles all pipeline outputs into one Research_*.xlsx

Sheets produced (in order):
  1. High Vol Optionable  ← high_vol_optionable_*.xlsx  / "High Vol Optionable"
  2. Option Spreads       ← option_spreads_*.xlsx        / "Option Spreads"
  3. Liquid Tickers       ← liquid_tickers_*.xlsx        / "Liquid Tickers"  (incl. technical indicators)
  4. Liquid Above $120    ← liquid_above120_*.xlsx       / "Liquid >120"
  5. Correlation Clusters ← correlation_clusters_*.xlsx  / "Clusters"
  6. All Candidates       ← calendar_portfolio_*.xlsx    / "All Candidates"
  7. Cluster Map          ← calendar_portfolio_*.xlsx    / "Cluster Map"
"""

import os
import glob
import copy
import datetime
from openpyxl import load_workbook, Workbook

SCRIPT_DIR   = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Output Excel"
)
TICKERS_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # Tickers/
SCRIPTS_DIR  = os.path.dirname(os.path.abspath(__file__))                   # Scripts/
os.makedirs(SCRIPT_DIR, exist_ok=True)

SEARCH_DIRS = [SCRIPT_DIR, TICKERS_ROOT, SCRIPTS_DIR]


def latest(pattern):
    """Return path of the most-recently-named file matching pattern, searching all known dirs.
    Sorts by basename (timestamp is in the filename), so newer always wins regardless of dir.
    """
    files = []
    for d in SEARCH_DIRS:
        files.extend(glob.glob(os.path.join(d, pattern)))
    if not files:
        return None
    return sorted(files, key=lambda f: os.path.basename(f))[-1]


LARGE_SHEET_THRESHOLD = 500   # rows above this → skip per-cell styling (much faster)


def copy_sheet(src_ws, dst_wb, dst_title):
    """Copy src_ws into dst_wb as a new sheet named dst_title, preserving formatting.
    For sheets with >LARGE_SHEET_THRESHOLD rows only values are copied (no per-cell
    style objects) to keep assembly fast.
    """
    dst_ws = dst_wb.create_sheet(dst_title)

    # Column widths + visibility
    for col_letter, dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col_letter].width  = dim.width
        dst_ws.column_dimensions[col_letter].hidden = dim.hidden

    # Row heights
    for row_idx, dim in src_ws.row_dimensions.items():
        dst_ws.row_dimensions[row_idx].height = dim.height

    # Determine mode — count rows (max_row can be None on empty sheets)
    max_row = src_ws.max_row or 0
    fast_mode = max_row > LARGE_SHEET_THRESHOLD

    for row in src_ws.iter_rows():
        for cell in row:
            dst = dst_ws.cell(row=cell.row, column=cell.column)
            dst.value = cell.value
            if fast_mode:
                # Just preserve number format so numbers/dates display correctly
                if cell.has_style:
                    dst.number_format = cell.number_format
            else:
                if cell.has_style:
                    dst.font          = copy.copy(cell.font)
                    dst.fill          = copy.copy(cell.fill)
                    dst.border        = copy.copy(cell.border)
                    dst.alignment     = copy.copy(cell.alignment)
                    dst.number_format = cell.number_format

    # Merged cell ranges
    for rng in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(rng))

    # Freeze panes
    if src_ws.freeze_panes:
        dst_ws.freeze_panes = src_ws.freeze_panes

    if fast_mode:
        print(f"         (fast mode — {max_row} rows, values only)")

    return dst_ws


def add_sheet(dst_wb, src_file, src_sheet_name, dst_title):
    """Load src_sheet_name from src_file and copy into dst_wb as dst_title."""
    if not src_file:
        print(f"  [SKIP] {dst_title:<30s} — source file not found")
        return
    try:
        wb_src = load_workbook(src_file, data_only=True)
        if src_sheet_name in wb_src.sheetnames:
            ws_src = wb_src[src_sheet_name]
        else:
            ws_src = wb_src.active
            print(f"  [WARN] '{src_sheet_name}' not found in {os.path.basename(src_file)}, "
                  f"using active sheet '{ws_src.title}'")
        copy_sheet(ws_src, dst_wb, dst_title)
        wb_src.close()
        print(f"  [OK]   {dst_title:<30s} ← {os.path.basename(src_file)} / '{ws_src.title}'")
    except Exception as exc:
        print(f"  [ERR]  {dst_title} — {exc}")


def main():
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")

    # Locate latest output files
    f_hvo  = latest("high_vol_optionable_*.xlsx")
    f_sprd = latest("option_spreads_*.xlsx")
    f_liq  = latest("liquid_tickers_*.xlsx")
    f_120  = latest("liquid_above120_*.xlsx")
    f_corr = latest("correlation_clusters_*.xlsx")
    f_cal  = latest("calendar_portfolio_*.xlsx")

    print(f"\nAssembling Research_{ts}.xlsx  …")
    print(f"  Sources dir : {SCRIPT_DIR}")
    for lbl, f in [
        ("high_vol_optionable", f_hvo), ("option_spreads", f_sprd),
        ("liquid_tickers", f_liq),      ("liquid_above120", f_120),
        ("correlation_clusters", f_corr), ("calendar_portfolio", f_cal),
    ]:
        print(f"    {lbl:<25s}: {os.path.basename(f) if f else '*** NOT FOUND ***'}")
    print()

    dst_wb = Workbook()
    dst_wb.remove(dst_wb.active)   # drop the default empty "Sheet"

    add_sheet(dst_wb, f_hvo,  "High Vol Optionable",  "High Vol Optionable")
    add_sheet(dst_wb, f_sprd, "Option Spreads",        "Option Spreads")
    add_sheet(dst_wb, f_liq,  "Liquid Tickers",        "Liquid Tickers")
    add_sheet(dst_wb, f_120,  "Liquid >120",           "Liquid Above $120")
    add_sheet(dst_wb, f_corr, "Clusters",              "Correlation Clusters")
    add_sheet(dst_wb, f_cal,  "All Candidates",        "All Candidates")
    add_sheet(dst_wb, f_cal,  "Cluster Map",           "Cluster Map")

    out_path = os.path.join(SCRIPT_DIR, f"Research_{ts}.xlsx")
    dst_wb.save(out_path)
    print(f"\nSaved → {out_path}")
    print(f"Sheets  : {dst_wb.sheetnames}")


if __name__ == "__main__":
    main()
