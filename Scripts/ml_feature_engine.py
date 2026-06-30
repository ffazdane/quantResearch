"""
ml_feature_engine.py  —  Feature Engineering Engine
────────────────────────────────────────────────────
For each ticker's OHLCV DataFrame, computes three layers of features:

  Layer 1 – Price Action
      SMA/EMA deviation, trend strength, pullback depth, Darvas box
      breakout, higher-high/higher-low momentum, gap detection, RSI,
      MACD, Bollinger band position, Ichimoku cloud position.

  Layer 2 – Liquidity / Volume
      Average dollar volume, relative volume, volume dry-up score,
      50-day volume trend.

  Layer 3 – Relative Strength & Market Regime
      20D/50D performance vs SPY & QQQ; position in 52-week range;
      above/below major MAs; MA stack alignment.

  Layer 4 – Volatility
      ATR%, realised volatility (5D / 20D annualised), Bollinger width.

  Layer 5 – Setup Classification
      Each row is tagged:
        BullBreakout | BullPullback | Basing | Sideways | Downtrend | Reversal

All features are computed for every historical row so the same function
works for training AND live scanning (just use the last row).

Usage
─────
  from ml_feature_engine import build_feature_dataset
  features = build_feature_dataset(data_dict, spy_df=data["SPY"], qqq_df=data["QQQ"])

Run (standalone test)
─────────────────────
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_feature_engine.py
"""

import os
import sys
import numpy  as np
import pandas as pd
from typing import Optional

# ─── LOW-LEVEL INDICATOR HELPERS ─────────────────────────────────────────────

def _ema(series: pd.Series, span: int) -> pd.Series:
    return series.ewm(span=span, adjust=False).mean()


def _rsi(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    gain  = delta.clip(lower=0).rolling(period).mean()
    loss  = (-delta.clip(upper=0)).rolling(period).mean()
    rs    = gain / loss.replace(0, np.nan)
    return (100 - 100 / (1 + rs)).clip(0, 100)


def _macd(close: pd.Series, fast: int = 12, slow: int = 26, signal: int = 9):
    """Returns (macd_line, signal_line, histogram)."""
    fast_ema = _ema(close, fast)
    slow_ema = _ema(close, slow)
    line     = fast_ema - slow_ema
    sig      = _ema(line, signal)
    return line, sig, line - sig


def _atr(high: pd.Series, low: pd.Series, close: pd.Series,
         period: int = 14) -> pd.Series:
    prev_c = close.shift(1)
    tr = pd.concat([
        high - low,
        (high - prev_c).abs(),
        (low  - prev_c).abs(),
    ], axis=1).max(axis=1)
    return tr.rolling(period).mean()


def _ichimoku(high: pd.Series, low: pd.Series):
    """Returns (tenkan, kijun, span_a, span_b)."""
    tenkan = (high.rolling(9).max()  + low.rolling(9).min())  / 2
    kijun  = (high.rolling(26).max() + low.rolling(26).min()) / 2
    span_a = ((tenkan + kijun) / 2).shift(26)
    span_b = ((high.rolling(52).max() + low.rolling(52).min()) / 2).shift(26)
    return tenkan, kijun, span_a, span_b


def _bollinger(close: pd.Series, period: int = 20, k: float = 2.0):
    """Returns (lower, mid, upper)."""
    mid = close.rolling(period).mean()
    std = close.rolling(period).std()
    return mid - k * std, mid, mid + k * std


def _volume_dryup(volume: pd.Series,
                  short: int = 5, long_: int = 20) -> pd.Series:
    """
    0–100 score where 100 = extreme volume dry-up (consolidation signal).
    Uses: 1 - (recent_avg / long_avg) capped and scaled.
    """
    avg_l = volume.rolling(long_).mean()
    avg_s = volume.rolling(short).mean()
    ratio = (avg_s / avg_l.replace(0, np.nan)).clip(0, 2)
    return ((1 - ratio / 2) * 100).clip(0, 100)


# ─── SETUP CLASSIFIER ────────────────────────────────────────────────────────

# Ordered rule set — first match wins
_SETUP_RULES = [
    # (name,            conditions as (col, op, val) tuples)
    # BullBreakout: strong 50D trend, near highs, positive momentum
    ("BullBreakout",  [("trend_strength_50d",  ">",  0.10),
                       ("distance_from_50sma", ">",  0.03),
                       ("rsi_14",              ">",  55)]),
    # BullPullback: uptrend intact, pulled back to near SMA20
    ("BullPullback",  [("trend_strength_50d",  ">",  0.04),
                       ("distance_from_200sma",">", -0.01),   # above 200 SMA
                       ("distance_from_20sma", "<",  0.02),
                       ("rsi_14",              "<",  60)]),
    # Basing: tight range near SMAs
    ("Basing",        [("trend_strength_50d",  ">", -0.05),
                       ("trend_strength_50d",  "<",  0.05),
                       ("distance_from_50sma", ">", -0.05),
                       ("distance_from_50sma", "<",  0.05)]),
    # Reversal: oversold but beginning to recover
    ("Reversal",      [("distance_from_200sma","<", -0.15),
                       ("rsi_14",              "<",  38),
                       ("trend_strength_20d",  ">",  0.02)]),
    # Downtrend: clearly below key averages
    ("Downtrend",     [("trend_strength_50d",  "<", -0.05),
                       ("distance_from_200sma","<", -0.05)]),
    # Default
    ("Sideways",      []),
]


def _classify_setup(row: pd.Series) -> str:
    ops = {">": float.__gt__, "<": float.__lt__,
           ">=": float.__ge__, "<=": float.__le__}
    for name, conditions in _SETUP_RULES:
        if not conditions:
            return name
        if all(
            ops[op](float(row.get(col, 0) or 0), val)
            for col, op, val in conditions
        ):
            return name
    return "Sideways"


# ─── MAIN FEATURE COMPUTATION ────────────────────────────────────────────────

# Columns that form the ML feature matrix (used by trainer + scanner)
ML_FEATURE_COLS = [
    # trend / momentum
    "trend_strength_20d", "trend_strength_50d", "trend_strength_200d",
    # SMA distances
    "distance_from_20sma", "distance_from_50sma", "distance_from_200sma",
    # structure
    "pullback_depth", "hh_hl_combined", "darvas_box_breakout",
    "pos_52w",
    # gap
    "gap_up_recent",
    # technicals
    "rsi_14", "rsi_5",
    "macd_histogram", "macd_bullish",
    # volatility
    "atr_pct", "realized_vol_20d", "realized_vol_5d",
    "bb_width", "bb_position",
    # Ichimoku
    "cloud_position",
    # volume
    "relative_volume", "volume_dryup_score",
    "log_dollar_vol_20d",
    # relative strength
    "rs_vs_spy_20d", "rs_vs_spy_50d", "rs_vs_qqq_20d",
    # MA flags
    "above_20sma", "above_50sma", "above_200sma",
    "sma20_above_50", "sma50_above_200",
    # regime
    "spy_above_200",
]


def compute_features(
    df: pd.DataFrame,
    spy_df: Optional[pd.DataFrame] = None,
    qqq_df: Optional[pd.DataFrame] = None,
) -> pd.DataFrame:
    """
    Compute all features for one ticker's OHLCV DataFrame.

    Parameters
    ──────────
    df      : DatetimeIndex, columns: open high low close volume
    spy_df  : SPY OHLCV (for relative strength + regime flag)
    qqq_df  : QQQ OHLCV

    Returns
    ───────
    DataFrame with same index as df, one column per feature.
    Includes metadata columns: ticker, company, sector.
    """
    c = df["close"].astype(float)
    h = df["high"].astype(float)
    l = df["low"].astype(float)
    v = df["volume"].astype(float)
    o = df["open"].astype(float)

    feat = pd.DataFrame(index=df.index)

    # ── Moving averages ───────────────────────────────────────────────────────
    sma20  = c.rolling(20).mean()
    sma50  = c.rolling(50).mean()
    sma200 = c.rolling(200).mean()
    feat["sma20"]  = sma20
    feat["sma50"]  = sma50
    feat["sma200"] = sma200

    # ── Trend strength (% change over N days) ────────────────────────────────
    feat["trend_strength_20d"]  = c / c.shift(20)  - 1
    feat["trend_strength_50d"]  = c / c.shift(50)  - 1
    feat["trend_strength_200d"] = c / c.shift(200) - 1

    # ── SMA distances ────────────────────────────────────────────────────────
    feat["distance_from_20sma"]  = c / sma20.replace(0, np.nan)  - 1
    feat["distance_from_50sma"]  = c / sma50.replace(0, np.nan)  - 1
    feat["distance_from_200sma"] = c / sma200.replace(0, np.nan) - 1

    # ── Pullback depth: distance from most recent 50D high ───────────────────
    high_50              = h.rolling(50).max()
    feat["pullback_depth"] = c / high_50.replace(0, np.nan) - 1   # 0=at high, -0.15=-15%

    # ── Higher-high / higher-low momentum (% of rising bars over 20 days) ────
    feat["higher_high_score"] = (h.diff() > 0).rolling(20).mean() * 100
    feat["higher_low_score"]  = (l.diff() > 0).rolling(20).mean() * 100
    feat["hh_hl_combined"]    = (feat["higher_high_score"] + feat["higher_low_score"]) / 2

    # ── Darvas box breakout ───────────────────────────────────────────────────
    feat["darvas_high"]         = c.shift(1).rolling(20).max()
    feat["darvas_box_breakout"] = (c > feat["darvas_high"]).astype(int)

    # ── Gap features ─────────────────────────────────────────────────────────
    gap_pct = o / c.shift(1) - 1
    feat["gap_pct"]       = gap_pct
    feat["gap_up_recent"] = gap_pct.rolling(5).max().clip(0, 0.15)   # largest up-gap in 5D

    # ── Volume ───────────────────────────────────────────────────────────────
    avg_vol_20           = v.rolling(20).mean()
    avg_vol_5            = v.rolling(5).mean()
    dollar_vol           = c * v
    avg_dollar_vol_20    = dollar_vol.rolling(20).mean()

    feat["avg_volume_20d"]     = avg_vol_20
    feat["avg_dollar_volume"]  = avg_dollar_vol_20
    feat["log_dollar_vol_20d"] = np.log1p(avg_dollar_vol_20.clip(lower=1))
    feat["relative_volume"]    = (avg_vol_5 / avg_vol_20.replace(0, np.nan)).clip(0, 10)
    feat["volume_dryup_score"] = _volume_dryup(v)

    # ── RSI ───────────────────────────────────────────────────────────────────
    feat["rsi_14"] = _rsi(c, 14)
    feat["rsi_5"]  = _rsi(c,  5)

    # ── MACD ──────────────────────────────────────────────────────────────────
    macd_line, macd_sig, macd_hist = _macd(c)
    feat["macd_line"]      = macd_line
    feat["macd_signal"]    = macd_sig
    feat["macd_histogram"] = macd_hist
    feat["macd_bullish"]   = (macd_hist > 0).astype(int)

    # ── ATR and realised volatility ───────────────────────────────────────────
    atr14 = _atr(h, l, c, 14)
    feat["atr_14"]           = atr14
    feat["atr_pct"]          = (atr14 / c.replace(0, np.nan)).clip(0, 0.5)

    log_ret = np.log(c / c.shift(1))
    feat["realized_vol_20d"] = (log_ret.rolling(20).std() * np.sqrt(252)).clip(0, 5)
    feat["realized_vol_5d"]  = (log_ret.rolling(5).std()  * np.sqrt(252)).clip(0, 5)

    # ── Bollinger bands ───────────────────────────────────────────────────────
    bb_lo, bb_mid, bb_hi = _bollinger(c)
    band_width = (bb_hi - bb_lo).replace(0, np.nan)
    feat["bb_width"]    = (band_width / bb_mid.replace(0, np.nan)).clip(0, 2)
    feat["bb_position"] = ((c - bb_lo) / band_width).clip(-0.5, 1.5)   # 0=lower band, 1=upper

    # ── Ichimoku cloud ────────────────────────────────────────────────────────
    tenkan, kijun, span_a, span_b = _ichimoku(h, l)
    feat["tenkan"]        = tenkan
    feat["kijun"]         = kijun
    cloud_top    = pd.concat([span_a, span_b], axis=1).max(axis=1)
    cloud_bot    = pd.concat([span_a, span_b], axis=1).min(axis=1)
    feat["cloud_top"]     = cloud_top
    feat["cloud_bottom"]  = cloud_bot
    feat["cloud_position"] = ((c - cloud_top) / c.replace(0, np.nan)).clip(-0.5, 0.5)

    # ── 52-week range position ────────────────────────────────────────────────
    hi_52w = c.rolling(252).max()
    lo_52w = c.rolling(252).min()
    rng_52w = (hi_52w - lo_52w).replace(0, np.nan)
    feat["pos_52w"]  = ((c - lo_52w) / rng_52w).clip(0, 1)
    feat["hi_52w"]   = hi_52w
    feat["lo_52w"]   = lo_52w

    # ── MA alignment flags ────────────────────────────────────────────────────
    feat["above_20sma"]     = (c > sma20).astype(int)
    feat["above_50sma"]     = (c > sma50).astype(int)
    feat["above_200sma"]    = (c > sma200).astype(int)
    feat["sma20_above_50"]  = (sma20 > sma50).astype(int)
    feat["sma50_above_200"] = (sma50 > sma200).astype(int)

    # ── Relative strength vs SPY ──────────────────────────────────────────────
    if spy_df is not None and len(spy_df) > 0:
        spy_c = spy_df["close"].reindex(df.index, method="ffill").astype(float)
        feat["rs_vs_spy_20d"] = (c / c.shift(20) - 1) - (spy_c / spy_c.shift(20) - 1)
        feat["rs_vs_spy_50d"] = (c / c.shift(50) - 1) - (spy_c / spy_c.shift(50) - 1)
        spy_sma200 = spy_c.rolling(200).mean()
        feat["spy_above_200"] = (spy_c > spy_sma200).astype(int)
    else:
        feat["rs_vs_spy_20d"] = np.nan
        feat["rs_vs_spy_50d"] = np.nan
        feat["spy_above_200"] = np.nan

    if qqq_df is not None and len(qqq_df) > 0:
        qqq_c = qqq_df["close"].reindex(df.index, method="ffill").astype(float)
        feat["rs_vs_qqq_20d"] = (c / c.shift(20) - 1) - (qqq_c / qqq_c.shift(20) - 1)
    else:
        feat["rs_vs_qqq_20d"] = np.nan

    # ── Price metadata ────────────────────────────────────────────────────────
    feat["price"]  = c
    feat["volume"] = v

    # ── Metadata ─────────────────────────────────────────────────────────────
    for col in ("ticker", "company", "sector", "industry"):
        if col in df.columns:
            feat[col] = df[col]
        else:
            feat[col] = ""

    # ── Setup classification (must be last — uses feature columns) ────────────
    feat["setup_type"] = feat.apply(_classify_setup, axis=1)

    return feat


# ─── BATCH BUILD ─────────────────────────────────────────────────────────────

def build_feature_dataset(
    data: dict[str, pd.DataFrame],
    spy_df: Optional[pd.DataFrame] = None,
    qqq_df: Optional[pd.DataFrame] = None,
) -> pd.DataFrame:
    """
    Compute features for every ticker in *data*.

    Automatically pulls SPY/QQQ from *data* if not passed explicitly.
    Excludes benchmark ETFs from the output (they are input only).

    Returns a concatenated DataFrame; (date, ticker) identifies each row.
    """
    spy = spy_df if spy_df is not None else data.get("SPY")
    qqq = qqq_df if qqq_df is not None else data.get("QQQ")

    SKIP = {"SPY", "QQQ", "IWM", "XLK", "XLE", "XLF", "XLV", "XLI"}

    frames = []
    for ticker, df in data.items():
        if ticker in SKIP:
            continue
        try:
            f = compute_features(df, spy_df=spy, qqq_df=qqq)
            frames.append(f)
        except Exception as e:
            print(f"  [WARN] Feature compute failed for {ticker}: {e}")

    if not frames:
        return pd.DataFrame()

    out = pd.concat(frames).sort_index()
    return out


# ─── STANDALONE TEST ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    sys.path.insert(0, HERE := os.path.dirname(os.path.abspath(__file__)))
    from ml_data_loader import load_ticker_universe, load_all

    print("=== Feature Engineering — standalone test ===")
    tickers = load_ticker_universe()[:30]   # small test
    data    = load_all(tickers)
    features = build_feature_dataset(data)
    print(f"Feature dataset shape : {features.shape}")
    print(f"Columns               : {list(features.columns[:10])} …")
    print(f"Setup type counts     :\n{features['setup_type'].value_counts()}")
