"""
run_all.py  —  Master pipeline runner
--------------------------------------
Runs the full ticker research pipeline in sequence:

  1. get_high_vol_optionable.py   — CBOE list + volume filter
  2. get_option_spreads.py        — fetch option chains (~20 DTE monthly)
  3. get_liquid_tickers.py        — score by bid-ask / vol / OI + technical indicators
  4. _filter_above120.py          — filter price > $120
  5. correlation_clusters.py      — correlation matrix + 8-cluster segmentation
  6. calendar_portfolio.py        — 20/40 DTE ~25Δ call calendar portfolio
  7. assemble_research.py         — combine all outputs into one Research_*.xlsx
  8. find_momentum_candidates.py  — AAOI/SNDK/MU archetype screen → momentum_candidates_*.xlsx

Pass --from STEP to skip earlier steps (uses existing output files).
Examples:
  run everything fresh:
    python run_all.py

  skip CBOE/spreads, rebuild from liquidity scoring onward:
    python run_all.py --from 3

  just redo portfolio with existing clusters:
    python run_all.py --from 6

  just reassemble the Research workbook:
    python run_all.py --from 7

  just run the momentum candidate screen:
    python run_all.py --from 8

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" run_all.py
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" run_all.py --from 3
"""

import subprocess, sys, os, time, glob, datetime, shutil, argparse

PYTHON      = sys.executable
HERE        = os.path.dirname(os.path.abspath(__file__))            # Scripts/
TICKERS_DIR = os.path.dirname(HERE)                                 # Tickers/
OUTPUT_DIR  = os.path.join(TICKERS_DIR, "Output Excel")            # Tickers/Output Excel/

STEPS = [
    (1, "get_high_vol_optionable.py",   "CBOE optionable tickers + volume filter"),
    (2, "get_option_spreads.py",         "Option chains — bid/ask spreads (~20 DTE)"),
    (3, "get_liquid_tickers.py",         "Liquidity scoring + technical indicators"),
    (4, "_filter_above120.py",           "Filter price > $120"),
    (5, "correlation_clusters.py",       "Correlation matrix + cluster segmentation"),
    (6, "calendar_portfolio.py",         "20/40 DTE ~25Δ call calendar portfolio"),
    (7, "assemble_research.py",          "Assemble combined Research workbook (all tabs)"),
    (8, "find_momentum_candidates.py",   "Momentum candidate screen — AAOI/SNDK/MU archetype"),
]

SEP = "=" * 70


def run_step(script: str, label: str, step: int) -> bool:
    print(f"\n{SEP}")
    print(f"  STEP {step}: {label}")
    print(f"  Script : {script}")
    print(SEP)
    t0 = time.time()
    result = subprocess.run(
        [PYTHON, os.path.join(HERE, script)],
        cwd=HERE,
    )
    elapsed = time.time() - t0
    if result.returncode != 0:
        print(f"\n  ✗  FAILED (exit {result.returncode}) after {elapsed:.1f}s")
        return False
    print(f"\n  ✓  Done in {elapsed:.1f}s")
    return True


def refresh_cluster_tmp():
    """Re-copy cluster and liq temp files so calendar_portfolio.py picks up latest."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    for pattern, dst in [
        ("correlation_clusters_*.xlsx", "_clusters_tmp.xlsx"),
        ("liquid_above120_*.xlsx",      "_liq_tmp.xlsx"),
    ]:
        files = sorted(glob.glob(os.path.join(OUTPUT_DIR, pattern)))
        if files:
            shutil.copy2(files[-1], os.path.join(OUTPUT_DIR, dst))


def main():
    parser = argparse.ArgumentParser(description="Run full ticker pipeline")
    parser.add_argument("--from", dest="from_step", type=int, default=1,
                        choices=[s[0] for s in STEPS],
                        help="Start from this step number (1-6, default 1)")
    args = parser.parse_args()

    print(f"\n{'='*70}")
    print(f"  TICKER RESEARCH PIPELINE  —  {datetime.date.today()}")
    print(f"  Starting from Step {args.from_step}")
    print(f"  Python : {PYTHON}")
    print(f"  Scripts: {HERE}")
    print(f"  Output : {OUTPUT_DIR}")
    print(f"{'='*70}")

    total_start = time.time()
    failed_at   = None

    for step_num, script, label in STEPS:
        if step_num < args.from_step:
            print(f"  [SKIP] Step {step_num}: {label}")
            continue

        ok = run_step(script, label, step_num)
        if not ok:
            failed_at = step_num
            break

        # After step 5 (clusters), refresh tmp copies for step 6
        if step_num == 5:
            refresh_cluster_tmp()

    total = time.time() - total_start
    print(f"\n{SEP}")
    if failed_at:
        print(f"  PIPELINE FAILED at Step {failed_at} — check output above.")
    else:
        print(f"  ALL STEPS COMPLETE  |  Total time: {total/60:.1f} min")
    print(SEP)


if __name__ == "__main__":
    main()

