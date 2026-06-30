"""
ml_labeling.py  —  Outcome Labeling Engine
───────────────────────────────────────────
For each (ticker, date) row in the feature dataset, computes forward-
looking performance labels used to train the ML models.

Labels produced
───────────────
  return_5d      5-trading-day forward close return
  return_20d     20-trading-day forward close return
  return_40d     40-trading-day forward close return
  max_dd_20d     Worst close-to-close drawdown over next 20 trading days
  hit_3pct       Price reached +3% (intraday high) within next 20 days
  hit_5pct       Price reached +5% within next 20 days
  hit_8pct       Price reached +8% within next 20 days
  failed_setup   Closed BELOW the 50-SMA at any point in next 20 days
  winner_20d     return_20d >= +3%  AND  max_dd_20d >= -5%  (quality trade)
  best_strategy  Heuristic strategy tag (see _assign_strategy)

Rows within the last 40 bars of each ticker's history receive NaN labels
(the forward window has not yet resolved).

Usage
─────
  from ml_labeling import label_all
  labeled = label_all(data_dict, features_df)

Run (standalone test)
─────────────────────
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_labeling.py
"""

import os
import sys
import numpy  as np
import pandas as pd
from typing import Optional

# ─── FORWARD WINDOW CONFIGURATION ────────────────────────────────────────────
WIN5  = 5
WIN20 = 20
WIN40 = 40

# ─── STRATEGY HEURISTIC ──────────────────────────────────────────────────────

def _assign_strategy(ret20: float, dd20: float, ret40: float) -> str:
    """
    Assign the 'best_strategy' label from realised outcomes.

    BullishCalendar  : moderate-to-strong move, low drawdown  → theta plays work
    BullishDiagonal  : trend with a slight IV crush component
    BullishVertical  : fast directional move, needs spread to cap risk
    IronCondor       : range-bound, low realised move
    Avoid            : sharp adverse move, stop hit
    """
    if np.isnan(ret20):
        return "Unknown"
    if dd20 <= -0.08:
        return "Avoid"
    if abs(ret20) < 0.025 and dd20 >= -0.03:
        return "IronCondor"
    if ret20 >= 0.08 and dd20 >= -0.04:
        return "BullishVertical"
    if ret20 >= 0.04 and dd20 >= -0.05:
        return "BullishCalendar"
    if ret20 >= 0.02 and dd20 >= -0.06:
        return "BullishDiagonal"
    return "Avoid"


# ─── CORE LABELING ───────────────────────────────────────────────────────────

def label_outcomes(
    ohlcv_df: pd.DataFrame,
    feature_df: pd.DataFrame,
) -> pd.DataFrame:
    """
    Add forward-return labels to *feature_df* for a single ticker.

    Parameters
    ──────────
    ohlcv_df    raw OHLCV DataFrame (DatetimeIndex, close/high/low columns)
    feature_df  output of compute_features for this ticker (same DatetimeIndex)

    Returns
    ───────
    feature_df with label columns appended.  Rows within the last 40 bars
    will have NaN in all label columns.
    """
    c     = ohlcv_df["close"].astype(float).values
    h     = ohlcv_df["high"].astype(float).values
    idx   = ohlcv_df.index
    n     = len(c)

    # Align SMA50 to the raw OHLCV index
    sma50_raw = feature_df.get(
        "sma50", pd.Series(np.nan, index=feature_df.index)
    ).reindex(idx, method="nearest").values

    # Pre-allocate output arrays
    ret5  = np.full(n, np.nan)
    ret20 = np.full(n, np.nan)
    ret40 = np.full(n, np.nan)
    dd20  = np.full(n, np.nan)
    h3    = np.full(n, np.nan)
    h5    = np.full(n, np.nan)
    h8    = np.full(n, np.nan)
    fail  = np.full(n, np.nan)

    for i in range(n - WIN40):
        p0 = c[i]
        if p0 == 0 or np.isnan(p0):
            continue

        w5  = c[i + 1 : i + WIN5  + 1]
        w20 = c[i + 1 : i + WIN20 + 1]
        w40 = c[i + 1 : i + WIN40 + 1]
        hh20 = h[i + 1 : i + WIN20 + 1]
        s50  = sma50_raw[i + 1 : i + WIN20 + 1]

        if len(w5)  == WIN5:
            ret5[i]  = w5[-1]  / p0 - 1
        if len(w20) == WIN20:
            ret20[i] = w20[-1] / p0 - 1
            dd20[i]  = np.nanmin(w20) / p0 - 1
        if len(w40) == WIN40:
            ret40[i] = w40[-1] / p0 - 1

        # Hit-target flags using intraday highs for more realistic fills
        if len(hh20) == WIN20:
            max_h = np.nanmax(hh20)
            h3[i] = 1.0 if max_h / p0 - 1 >= 0.03 else 0.0
            h5[i] = 1.0 if max_h / p0 - 1 >= 0.05 else 0.0
            h8[i] = 1.0 if max_h / p0 - 1 >= 0.08 else 0.0

        # Failed setup: closed below 50 SMA at any point in the next 20 days
        if len(w20) == WIN20 and len(s50) == WIN20:
            any_below = any(
                w20[j] < s50[j]
                for j in range(WIN20)
                if not np.isnan(s50[j]) and s50[j] > 0
            )
            fail[i] = 1.0 if any_below else 0.0

    labels = pd.DataFrame({
        "return_5d":    ret5,
        "return_20d":   ret20,
        "return_40d":   ret40,
        "max_dd_20d":   dd20,
        "hit_3pct":     h3,
        "hit_5pct":     h5,
        "hit_8pct":     h8,
        "failed_setup": fail,
    }, index=idx)

    # Winner flag: decent return with controlled drawdown
    win_mask = (labels["return_20d"] >= 0.03) & (labels["max_dd_20d"] >= -0.05)
    labels["winner_20d"] = win_mask.astype(float)
    labels.loc[labels["return_20d"].isna(), "winner_20d"] = np.nan

    # Best strategy heuristic
    labels["best_strategy"] = [
        _assign_strategy(r, d, r4)
        for r, d, r4 in zip(
            labels["return_20d"],
            labels["max_dd_20d"],
            labels["return_40d"],
        )
    ]

    # Merge labels into feature_df — reindex in case indices differ slightly
    out = feature_df.copy()
    for col in labels.columns:
        out[col] = labels[col].reindex(feature_df.index)

    return out


# ─── BATCH LABELING ──────────────────────────────────────────────────────────

def label_all(
    data: dict[str, pd.DataFrame],
    features: pd.DataFrame,
) -> pd.DataFrame:
    """
    Apply label_outcomes to every ticker in *data*.

    Parameters
    ──────────
    data      {ticker: ohlcv_df}
    features  output of build_feature_dataset (all tickers stacked)

    Returns
    ───────
    features DataFrame with label columns added; rows with all-NaN labels
    are dropped so only trainable rows remain.
    """
    SKIP = {"SPY", "QQQ", "IWM", "XLK", "XLE", "XLF", "XLV", "XLI"}
    frames = []

    for ticker, ohlcv in data.items():
        if ticker in SKIP:
            continue
        feat_t = features[features["ticker"] == ticker].copy()
        if len(feat_t) < WIN40 + 10:
            continue
        try:
            labeled = label_outcomes(ohlcv, feat_t)
            frames.append(labeled)
        except Exception as e:
            print(f"  [WARN] Labeling failed for {ticker}: {e}")

    if not frames:
        return pd.DataFrame()

    out = pd.concat(frames).sort_index()

    # Drop rows where the primary label is NaN (future window not yet resolved)
    trainable = out.dropna(subset=["return_20d", "winner_20d"])
    print(f"  Labeled rows  : {len(out):,}  →  {len(trainable):,} trainable (forward window valid)")
    return trainable


# ─── LABEL SUMMARY ────────────────────────────────────────────────────────────

def label_summary(df: pd.DataFrame) -> None:
    """Print a quick distribution summary of the labels."""
    print("\n── Label Summary ─────────────────────────────────────")
    for col in ["return_5d", "return_20d", "return_40d", "max_dd_20d"]:
        if col in df.columns:
            s = df[col].dropna()
            print(f"  {col:<20} mean={s.mean():+.3f}  median={s.median():+.3f}"
                  f"  std={s.std():.3f}  n={len(s):,}")
    if "winner_20d" in df.columns:
        wr = df["winner_20d"].dropna()
        print(f"  {'winner_20d':<20} win_rate={wr.mean():.1%}  n={len(wr):,}")
    if "best_strategy" in df.columns:
        print(f"\n  Strategy distribution:\n{df['best_strategy'].value_counts().to_string()}")
    if "setup_type" in df.columns:
        print(f"\n  Setup type distribution:\n{df['setup_type'].value_counts().to_string()}")
    print("─" * 54)


# ─── STANDALONE TEST ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from ml_data_loader    import load_ticker_universe, load_all
    from ml_feature_engine import build_feature_dataset

    print("=== Outcome Labeling — standalone test ===")
    tickers  = load_ticker_universe()[:30]
    data     = load_all(tickers)
    features = build_feature_dataset(data)
    labeled  = label_all(data, features)
    label_summary(labeled)
