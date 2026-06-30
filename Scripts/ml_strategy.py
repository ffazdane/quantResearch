"""
ml_strategy.py  —  Strategy Recommendation Engine
───────────────────────────────────────────────────
Maps each scored ticker's features + ML classification into a specific
options-trade recommendation:

  BullishCalendar       20/40 DTE ~25Δ call calendar
  BullishDiagonal       20/40 DTE diagonal (different strikes)
  BullishVertical       Bull call spread (directional, cheaper)
  IronCondor            Neutral / income play (low-vol environment)
  Avoid                 No trade — signals conflicting or risk too high

For each ticker the engine produces a full recommendation card:
  - strategy name
  - expected window (DTE)
  - invalidation level (price that breaks the thesis)
  - risk flags (earnings proximity, IV rank, sector headwind)
  - confidence tier (Deploy / Watch / Monitor / Reject)

Also produces feature contribution scores explaining *why* the ticker
was ranked where it was.

Usage
─────
  from ml_strategy import recommend_all
  recs = recommend_all(ranked_df, data_dict)

Run
───
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_strategy.py
"""

import os
import sys
import datetime
import numpy  as np
import pandas as pd
from typing import Optional

HERE         = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT = os.path.dirname(HERE)

# ─── STRATEGY RULES ───────────────────────────────────────────────────────────
# Ordered: first matching rule wins.
# Each rule: (strategy_name, required_conditions_dict)
#   Each condition: feature_column → (operator_string, value)
# 'classification' is the text label from the scanner.

_STRATEGY_RULES = [
    # ── Avoid cases first ──────────────────────────────────────────────────
    ("Avoid", {
        "classification":  ("in",  ["Reject"]),
    }),
    ("Avoid", {
        "distance_from_200sma": ("<", -0.15),
        "rsi_14":               ("<",  35),
        "classification":       ("in",  ["Reject", "Monitor"]),
    }),

    # ── Iron Condor: range-bound, low vol ─────────────────────────────────
    ("IronCondor", {
        "classification":        ("in", ["Watch", "Monitor"]),
        "realized_vol_20d":      ("<",  0.25),
        "atr_pct":               ("<",  0.025),
        "bb_width":              ("<",  0.12),
    }),

    # ── Bullish Calendar: pullback into uptrend, moderate IV ──────────────
    ("BullishCalendar", {
        "classification":        ("in", ["Deploy", "Watch"]),
        "setup_type":            ("in", ["BullPullback", "Basing"]),
        "above_200sma":          ("==", 1),
    }),

    # ── Bullish Diagonal: breakout with trend, IV pick-up ─────────────────
    ("BullishDiagonal", {
        "classification":        ("in", ["Deploy"]),
        "setup_type":            ("in", ["BullBreakout", "BullPullback"]),
        "trend_strength_50d":    (">",  0.08),
    }),

    # ── Bullish Vertical: strong directional move expected ────────────────
    ("BullishVertical", {
        "classification":        ("in", ["Deploy", "Watch"]),
        "setup_type":            ("in", ["BullBreakout"]),
        "rsi_14":                (">",  55),
        "rs_vs_spy_20d":         (">",  0.02),
    }),

    # ── Default for Watch/Monitor ─────────────────────────────────────────
    ("BullishCalendar", {
        "classification":        ("in", ["Deploy", "Watch"]),
    }),
    ("Avoid", {}),  # absolute fallback
]


def _eval_condition(val, op: str, threshold) -> bool:
    """Evaluate a single rule condition."""
    try:
        if op == ">":
            return float(val) > threshold
        if op == "<":
            return float(val) < threshold
        if op == ">=":
            return float(val) >= threshold
        if op == "<=":
            return float(val) <= threshold
        if op == "==":
            return val == threshold
        if op == "in":
            return val in threshold
        if op == "not_in":
            return val not in threshold
    except (TypeError, ValueError):
        return False
    return False


def _apply_rules(row: pd.Series) -> str:
    """Return the first strategy whose conditions are all satisfied."""
    for strategy, conditions in _STRATEGY_RULES:
        if all(
            _eval_condition(row.get(col), op, val)
            for col, (op, val) in conditions.items()
        ):
            return strategy
    return "Avoid"


# ─── DTE & WINDOW MAPPING ────────────────────────────────────────────────────

_STRATEGY_META = {
    "BullishCalendar": {
        "dte":      "20 / 40 DTE",
        "window":   "20–40 days",
        "delta":    "~25Δ OTM call",
    },
    "BullishDiagonal": {
        "dte":      "20 / 60 DTE",
        "window":   "20–60 days",
        "delta":    "~30Δ / 50Δ diagonal",
    },
    "BullishVertical": {
        "dte":      "20–30 DTE",
        "window":   "5–20 days",
        "delta":    "~40Δ debit spread",
    },
    "IronCondor": {
        "dte":      "20–30 DTE",
        "window":   "15–25 days",
        "delta":    "~15Δ each wing",
    },
    "Avoid": {
        "dte":      "—",
        "window":   "—",
        "delta":    "—",
    },
}


# ─── INVALIDATION LEVEL ───────────────────────────────────────────────────────

def _invalidation(row: pd.Series) -> str:
    """
    Return a plain-English invalidation description.
    Uses SMA50 or SMA200 depending on setup.
    """
    setup = row.get("setup_type", "")
    sma50 = row.get("sma50",  np.nan)
    sma200= row.get("sma200", np.nan)
    price = row.get("price",  np.nan)

    if setup in ("BullBreakout", "BullPullback", "Basing"):
        if not np.isnan(sma50):
            return f"Close below 50-SMA  (${sma50:.2f})"
    if not np.isnan(sma200):
        return f"Close below 200-SMA (${sma200:.2f})"
    return "Close below entry support"


# ─── RISK FLAGS ───────────────────────────────────────────────────────────────

def _risk_flags(row: pd.Series) -> list[str]:
    """Return a list of active risk strings."""
    flags = []
    rv = float(row.get("realized_vol_20d", 0) or 0)
    if rv > 0.55:
        flags.append(f"High realized vol ({rv:.0%})")
    if float(row.get("atr_pct", 0) or 0) > 0.04:
        flags.append("Wide ATR — large intraday swings")
    if float(row.get("above_200sma", 1) or 1) == 0:
        flags.append("Below 200-SMA — structure weak")
    if float(row.get("rs_vs_spy_20d", 0) or 0) < -0.04:
        flags.append("Lagging SPY on 20D basis")
    if float(row.get("distance_from_200sma", 0) or 0) > 0.30:
        flags.append("Extended (+30% vs 200-SMA) — gap-fill risk")
    if not flags:
        flags.append("No major risk flags")
    return flags


# ─── FEATURE CONTRIBUTION ─────────────────────────────────────────────────────

_CONTRIB_FEATURES = {
    "trend_strength_50d":   "50D Trend",
    "rs_vs_spy_20d":        "RS vs SPY",
    "rsi_14":               "RSI",
    "distance_from_50sma":  "Dist from 50-SMA",
    "volume_dryup_score":   "Vol Dry-up",
    "bb_position":          "BB Position",
    "cloud_position":       "Ichimoku Cloud",
    "hh_hl_combined":       "HH/HL Momentum",
}

# Mapping of feature → (direction of 'good', scale)
# direction  1 = higher is better, -1 = lower is better
_CONTRIB_DIRECTION = {
    "trend_strength_50d":   (1,  0.20),
    "rs_vs_spy_20d":        (1,  0.12),
    "rsi_14":               (1,  100),     # score when between 50-70 is best
    "distance_from_50sma":  (-1, 0.10),   # less extended is better
    "volume_dryup_score":   (1,  100),
    "bb_position":          (1,  1.0),
    "cloud_position":       (1,  0.20),
    "hh_hl_combined":       (1,  100),
}


def _feature_contributions(row: pd.Series) -> dict[str, float]:
    """
    Returns a dict of {label: contribution_score 0–100}
    for the 8 most important features.
    """
    contribs = {}
    for feat, label in _CONTRIB_FEATURES.items():
        val = float(row.get(feat, np.nan) or 0)
        direction, scale = _CONTRIB_DIRECTION.get(feat, (1, 1))

        if feat == "rsi_14":
            # RSI: best around 55-65
            if 50 <= val <= 70:
                score = 80 + (val - 50) / 20 * 20
            elif val > 70:
                score = max(0, 100 - (val - 70) * 3)
            else:
                score = max(0, val / 50 * 70)
        elif feat == "distance_from_50sma":
            # Prefer slightly above SMA, penalise extreme extension
            if -0.03 <= val <= 0.05:
                score = 80.0
            elif val > 0.05:
                score = max(0, 80 - (val - 0.05) / 0.15 * 80)
            else:
                score = max(0, 80 + val / 0.03 * 20)
        else:
            normalised = (val / scale * direction)
            score = min(100, max(0, 50 + normalised * 50))

        contribs[label] = round(score, 1)
    return contribs


# ─── RECOMMENDATION CARD ─────────────────────────────────────────────────────

def build_recommendation(row: pd.Series) -> dict:
    """
    Build a full recommendation card for one ticker row.
    """
    strategy = _apply_rules(row)
    meta     = _STRATEGY_META.get(strategy, _STRATEGY_META["Avoid"])
    inv      = _invalidation(row)
    risks    = _risk_flags(row)
    contribs = _feature_contributions(row)

    ticker = str(row.get("ticker", ""))
    score  = float(row.get("final_score", 0) or 0)
    cls_   = str(row.get("classification", ""))
    setup  = str(row.get("setup_type", ""))
    price  = float(row.get("price", 0) or 0)

    return {
        "ticker":            ticker,
        "final_score":       round(score, 1),
        "classification":    cls_,
        "setup_type":        setup,
        "strategy":          strategy,
        "dte":               meta["dte"],
        "expected_window":   meta["window"],
        "target_delta":      meta["delta"],
        "invalidation":      inv,
        "risk_flags":        risks,
        "feature_contribs":  contribs,
        # Key stats for display
        "price":             round(price, 2),
        "trend_50d_pct":     round(float(row.get("trend_strength_50d", 0) or 0) * 100, 1),
        "rsi_14":            round(float(row.get("rsi_14", 0)           or 0), 1),
        "rs_vs_spy_20d_pct": round(float(row.get("rs_vs_spy_20d", 0)    or 0) * 100, 1),
        "atr_pct":           round(float(row.get("atr_pct", 0)          or 0) * 100, 2),
        "realized_vol_pct":  round(float(row.get("realized_vol_20d", 0) or 0) * 100, 1),
        "company":           str(row.get("company", "")),
        "sector":            str(row.get("sector", "")),
    }


# ─── BATCH RECOMMENDATIONS ────────────────────────────────────────────────────

def recommend_all(ranked_df: pd.DataFrame) -> list[dict]:
    """
    Build recommendation cards for every ticker in ranked_df.

    Parameters
    ──────────
    ranked_df   output of ml_scanner.scan()["ranked"]

    Returns
    ───────
    List of recommendation dicts, ordered by final_score descending.
    """
    recs = []
    for _, row in ranked_df.iterrows():
        try:
            recs.append(build_recommendation(row))
        except Exception as e:
            print(f"  [WARN] Recommendation failed for {row.get('ticker','?')}: {e}")
    return recs


def recs_to_dataframe(recs: list[dict]) -> pd.DataFrame:
    """
    Flatten the recommendation list into a tidy DataFrame for Excel / HTML output.
    """
    flat = []
    for r in recs:
        row = {k: v for k, v in r.items()
               if k not in ("feature_contribs", "risk_flags")}
        row["risk_summary"]    = " | ".join(r.get("risk_flags", []))
        row["top_contributor"] = max(
            r.get("feature_contribs", {"—": 0}),
            key=r.get("feature_contribs", {"—": 0}).get,
            default="—"
        )
        flat.append(row)
    return pd.DataFrame(flat)


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    sys.path.insert(0, HERE)
    from ml_data_loader import load_ticker_universe, load_all
    from ml_trainer     import load_models
    from ml_scanner     import scan

    print("\n" + "=" * 60)
    print("  ML Strategy Recommendation Engine — test")
    print("=" * 60)

    models  = load_models()
    tickers = load_ticker_universe()
    data    = load_all(tickers)

    result  = scan(data, models)
    recs    = recommend_all(result["ranked"])

    print(f"\n  Recommendations generated: {len(recs)}")
    for r in recs[:5]:
        print(f"\n  Ticker   : {r['ticker']}  (${r['price']:.2f})")
        print(f"  Score    : {r['final_score']}  [{r['classification']}]")
        print(f"  Setup    : {r['setup_type']}")
        print(f"  Strategy : {r['strategy']}")
        print(f"  Window   : {r['expected_window']}")
        print(f"  Invalid  : {r['invalidation']}")
        print(f"  Risk     : {'; '.join(r['risk_flags'])}")
