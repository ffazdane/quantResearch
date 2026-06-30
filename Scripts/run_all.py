"""
run_all.py  —  Master pipeline runner
--------------------------------------
Runs the full ticker research pipeline in sequence:

  1. get_high_vol_optionable.py   — CBOE list + volume filter
  2. get_option_spreads.py        — fetch option chains (~20 DTE monthly)
  3. get_liquid_tickers.py        — score by bid-ask / vol / OI
  4. _filter_above120.py          — filter price > $120
  5. correlation_clusters.py      — correlation matrix + 8-cluster segmentation
  6. calendar_portfolio.py        — 20/40 DTE ~25Δ call calendar portfolio

Pass --from STEP to skip earlier steps (uses existing output files).
Examples:
  run everything fresh:
    python run_all.py

  skip CBOE/spreads, rebuild from liquidity scoring onward:
    python run_all.py --from 3

  just redo portfolio with existing clusters:
    python run_all.py --from 6

Run:
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" run_all.py
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" run_all.py --from 3
"""

import subprocess, sys, os, time, glob, datetime, shutil, argparse

PYTHON  = sys.executable
HERE    = os.path.dirname(os.path.abspath(__file__))

STEPS = [
    (1, "get_high_vol_optionable.py",  "CBOE optionable tickers + volume filter"),
    (2, "get_option_spreads.py",        "Option chains — bid/ask spreads (~20 DTE)"),
    (3, "get_liquid_tickers.py",        "Liquidity scoring"),
    (4, "_filter_above120.py",          "Filter price > $120"),
    (5, "correlation_clusters.py",      "Correlation matrix + cluster segmentation"),
    (6, "calendar_portfolio.py",        "20/40 DTE ~25Δ call calendar portfolio"),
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
    for pattern, dst in [
        ("correlation_clusters_*.xlsx", "_clusters_tmp.xlsx"),
        ("liquid_above120_*.xlsx",      "_liq_tmp.xlsx"),
    ]:
        files = sorted(glob.glob(os.path.join(HERE, pattern)))
        if files:
            shutil.copy2(files[-1], os.path.join(HERE, dst))


def main():
    parser = argparse.ArgumentParser(description="Run full ticker pipeline")
    parser.add_argument("--from", dest="from_step", type=int, default=1,
                        choices=[s[0] for s in STEPS],
                        help="Start from this step number (1-6, default 1)")
    args = parser.parse_args()

    print(f"\n{'='*70}")
    print(f"  TICKER RESEARCH PIPELINE  —  {datetime.date.today()}")
    print(f"  Starting from Step {args.from_step}")
    print(f"  Python: {PYTHON}")
    print(f"  Folder: {HERE}")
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

