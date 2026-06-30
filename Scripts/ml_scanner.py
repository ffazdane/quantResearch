"""
ml_scanner.py  —  Daily Opportunity Scanner
─────────────────────────────────────────────
Loads saved ML models, computes today's features for every ticker in the
universe, scores each one, and returns a ranked opportunity table.

Final Opportunity Score (0–100)
────────────────────────────────
  35%  XGBoost win-probability         (primary ML signal)
  20%  Random Forest win-probability   (ensemble diversity)
  15%  Logistic Regression win-prob    (calibrated)
  15%  Relative Strength vs SPY        (normalised 20D/50D)
  15%  Liquidity proxy                 (log-dollar volume, normalised)

The raw model probabilities are blended into a 0–100 score, then the
relative-strength and liquidity signals are added as boosters / penalties.

Classification bands
────────────────────
  Score ≥ 75   →  Deploy
  Score 60–74  →  Watch
  Score 45–59  →  Monitor
  Score < 45   →  Reject

Usage
─────
  from ml_scanner import scan
  ranked = scan(data_dict, models_dict)

Run
───
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_scanner.py
"""

import os
import sys
import json
import datetime
import warnings
import numpy  as np
import pandas as pd

warnings.filterwarnings("ignore")

HERE         = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT = os.path.dirname(HERE)
ML_DATA_DIR  = os.path.join(TICKERS_ROOT, "ML_Data")

try:
    from sklearn.impute import SimpleImputer
    SKLEARN_OK = True
except ImportError:
    SKLEARN_OK = False

from ml_feature_engine import build_feature_dataset, ML_FEATURE_COLS

# ─── CLASSIFICATION LABELS ────────────────────────────────────────────────────
SCORE_BANDS = [
    (75, "Deploy"),
    (60, "Watch"),
    (45, "Monitor"),
    (0,  "Reject"),
]


def _classify(score: float) -> str:
    for threshold, label in SCORE_BANDS:
        if score >= threshold:
            return label
    return "Reject"


# ─── MARKET REGIME DETECTION ─────────────────────────────────────────────────

def _detect_regime(hmm_model, spy_df: pd.DataFrame) -> str:
    """
    Run HMM on the last 60 days of SPY to detect current regime.
    Returns 'Bull', 'Sideways', or 'Bear'.  Falls back to 'Unknown'.
    """
    if hmm_model is None or spy_df is None or len(spy_df) < 20:
        return "Unknown"
    try:
        c       = spy_df["close"].astype(float)
        log_ret = np.log(c / c.shift(1)).dropna()
        rvol    = log_ret.rolling(10).std().dropna()
        common  = log_ret.index.intersection(rvol.index)[-60:]
        X       = np.column_stack([log_ret.loc[common].values,
                                   rvol.loc[common].values])
        states  = hmm_model.predict(X)
        current = int(states[-1])
        labels  = getattr(hmm_model, "_state_labels", {})
        return labels.get(current, f"State{current}")
    except Exception:
        return "Unknown"


# ─── SCORE COMPUTATION ────────────────────────────────────────────────────────

def _get_proba(model, X: np.ndarray) -> np.ndarray:
    """Return positive-class probability array, handle missing predict_proba."""
    if model is None:
        return np.full(len(X), 0.5)
    try:
        return model.predict_proba(X)[:, 1]
    except Exception:
        return np.full(len(X), 0.5)


def _normalise_series(s: pd.Series, lo: float = 5, hi: float = 95) -> pd.Series:
    """Percentile-normalise a series to [0, 1]."""
    p_lo = np.nanpercentile(s, lo)
    p_hi = np.nanpercentile(s, hi)
    if p_hi == p_lo:
        return pd.Series(0.5, index=s.index)
    return ((s - p_lo) / (p_hi - p_lo)).clip(0, 1)


def compute_scores(
    feature_df: pd.DataFrame,
    models: dict,
) -> pd.DataFrame:
    """
    Score every row in feature_df using the loaded model ensemble.

    Parameters
    ──────────
    feature_df  output of build_feature_dataset, LATEST row per ticker
    models      dict returned by ml_trainer.load_models()

    Returns
    ───────
    DataFrame with columns:
        ticker, company, sector, price, setup_type,
        score_xgb, score_rf, score_lr,
        rs_score, liquidity_score, final_score, classification,
        + all original feature columns
    """
    feat_cols  = models.get("feature_cols", ML_FEATURE_COLS)
    imputer    = models.get("imputer")
    scaler     = models.get("scaler")
    xgb_model  = models.get("xgb")
    rf_model   = models.get("rf")
    lr_model   = models.get("lr")

    # Align to available columns
    avail = [c for c in feat_cols if c in feature_df.columns]

    X_raw = feature_df[avail].copy()

    # Encode categorical setup_type
    if "setup_type" in X_raw.columns:
        setup_map = {
            "BullBreakout": 5, "BullPullback": 4, "Basing": 3,
            "Sideways": 2, "Reversal": 1, "Downtrend": 0,
        }
        X_raw["setup_type"] = X_raw["setup_type"].map(setup_map).fillna(2)

    X_num = X_raw.select_dtypes(include=[np.number]).values

    # Impute
    if imputer is not None:
        try:
            X_imp = imputer.transform(X_num)
        except Exception:
            imp2  = SimpleImputer(strategy="median")
            X_imp = imp2.fit_transform(X_num)
    else:
        X_imp = np.nan_to_num(X_num, nan=0.0)

    # Scale (for LR)
    if scaler is not None:
        try:
            X_sc = scaler.transform(X_imp)
        except Exception:
            X_sc = X_imp
    else:
        X_sc = X_imp

    # Model probabilities (0–1)
    p_xgb = _get_proba(xgb_model, X_imp)
    p_rf  = _get_proba(rf_model,  X_imp)
    p_lr  = _get_proba(lr_model,  X_sc)

    out = feature_df.copy()
    out["prob_xgb"] = p_xgb
    out["prob_rf"]  = p_rf
    out["prob_lr"]  = p_lr

    # Weighted ML blend → 0–100
    ml_blend = (0.50 * p_xgb + 0.30 * p_rf + 0.20 * p_lr) * 100

    # Relative strength sub-score (0–100)
    rs20  = out.get("rs_vs_spy_20d", pd.Series(0.0, index=out.index)).fillna(0)
    rs50  = out.get("rs_vs_spy_50d", pd.Series(0.0, index=out.index)).fillna(0)
    rs_raw = 0.6 * rs20 + 0.4 * rs50
    rs_norm = _normalise_series(rs_raw) * 100

    # Liquidity sub-score (0–100)
    liq_raw  = out.get("log_dollar_vol_20d",
                       pd.Series(0.0, index=out.index)).fillna(0)
    relv     = out.get("relative_volume",
                       pd.Series(1.0, index=out.index)).fillna(1)
    liq_raw2 = liq_raw + 0.5 * np.log1p(relv)
    liq_norm = _normalise_series(liq_raw2) * 100

    # Final composite score
    out["ml_score"]        = ml_blend
    out["rs_score"]        = rs_norm
    out["liquidity_score"] = liq_norm
    out["final_score"] = (
        0.70 * ml_blend +
        0.15 * rs_norm  +
        0.15 * liq_norm
    ).clip(0, 100).round(1)

    out["classification"] = out["final_score"].apply(_classify)

    return out


# ─── LATEST-ROW EXTRACTION ────────────────────────────────────────────────────

def extract_latest_rows(features: pd.DataFrame) -> pd.DataFrame:
    """
    From a full historical feature DataFrame, keep only the most recent
    row per ticker.  This becomes the 'live' snapshot for scanning.
    """
    latest = (
        features
        .reset_index()
        .sort_values("date")
        .groupby("ticker", as_index=False)
        .last()
        .set_index("date")
    )
    return latest


# ─── SETUP WIN RATES (from training history) ──────────────────────────────────

def compute_setup_stats(labeled_df: pd.DataFrame) -> pd.DataFrame:
    """
    Compute win-rate and avg-return per setup type from historical data.
    Returns a summary DataFrame useful for the dashboard.
    """
    if labeled_df is None or len(labeled_df) == 0:
        return pd.DataFrame()
    grp = labeled_df.groupby("setup_type").agg(
        n_trades    = ("winner_20d", "count"),
        win_rate    = ("winner_20d", "mean"),
        avg_ret_20d = ("return_20d", "mean"),
        avg_dd_20d  = ("max_dd_20d", "mean"),
        hit_5pct    = ("hit_5pct",   "mean"),
    ).reset_index()
    grp["win_rate"]    = (grp["win_rate"]    * 100).round(1)
    grp["hit_5pct"]    = (grp["hit_5pct"]    * 100).round(1)
    grp["avg_ret_20d"] = (grp["avg_ret_20d"] * 100).round(2)
    grp["avg_dd_20d"]  = (grp["avg_dd_20d"]  * 100).round(2)
    return grp.sort_values("win_rate", ascending=False)


# ─── MAIN SCAN FUNCTION ───────────────────────────────────────────────────────

def scan(
    data: dict[str, pd.DataFrame],
    models: dict,
    labeled_df: pd.DataFrame = None,
) -> dict:
    """
    Full scanning pipeline.

    1. Build feature dataset from *data*
    2. Extract latest row per ticker
    3. Score with ensemble
    4. Detect market regime (HMM on SPY)
    5. Compile ranked opportunity table

    Returns dict with keys:
        ranked      : ranked DataFrame (best first)
        regime      : str ('Bull' / 'Sideways' / 'Bear' / 'Unknown')
        setup_stats : win-rate by setup type (if labeled_df provided)
        scan_date   : datetime.date
    """
    print("\n  Building live feature snapshot …")
    features = build_feature_dataset(data)
    latest   = extract_latest_rows(features)

    print(f"  Scoring {len(latest)} tickers …")
    scored   = compute_scores(latest, models)

    # Detect market regime
    spy_df = data.get("SPY")
    regime = _detect_regime(models.get("hmm"), spy_df)
    print(f"  Market regime   : {regime}")

    # Sort descending
    ranked = scored.sort_values("final_score", ascending=False).reset_index()

    # Key display columns first
    display_cols = [
        "ticker", "company", "sector",
        "price", "final_score", "classification",
        "setup_type",
        "prob_xgb", "prob_rf", "prob_lr",
        "ml_score", "rs_score", "liquidity_score",
        "trend_strength_20d", "trend_strength_50d",
        "distance_from_50sma", "distance_from_200sma",
        "rsi_14", "atr_pct", "realized_vol_20d",
        "rs_vs_spy_20d", "above_200sma",
        "date",
    ]
    available_display = [c for c in display_cols if c in ranked.columns]
    rest = [c for c in ranked.columns if c not in available_display]
    ranked = ranked[available_display + rest]

    setup_stats = compute_setup_stats(labeled_df) if labeled_df is not None else None

    return {
        "ranked":      ranked,
        "regime":      regime,
        "setup_stats": setup_stats,
        "scan_date":   datetime.date.today(),
        "n_tickers":   len(ranked),
        "n_deploy":    int((ranked["classification"] == "Deploy").sum()),
        "n_watch":     int((ranked["classification"] == "Watch").sum()),
    }


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    sys.path.insert(0, HERE)
    from ml_data_loader import load_ticker_universe, load_all
    from ml_trainer     import load_models

    print("\n" + "=" * 60)
    print("  ML Daily Scanner")
    print("=" * 60)

    models = load_models()
    if not models:
        print("  No trained models found. Run ml_trainer.py first.")
        sys.exit(1)

    tickers = load_ticker_universe()
    data    = load_all(tickers)
    result  = scan(data, models)

    ranked  = result["ranked"]
    print(f"\n  Scan date  : {result['scan_date']}")
    print(f"  Regime     : {result['regime']}")
    print(f"  Universe   : {result['n_tickers']} tickers")
    print(f"  Deploy     : {result['n_deploy']}")
    print(f"  Watch      : {result['n_watch']}")
    print(f"\n  Top 15 Opportunities:")
    print(ranked[["ticker", "final_score", "classification",
                  "setup_type", "price", "rsi_14"]].head(15).to_string(index=False))
