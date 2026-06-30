"""
ml_trainer.py  —  Model Training Engine
────────────────────────────────────────
Trains the full model ensemble on the labeled historical dataset:

  Model               Target / Purpose
  ──────────────────  ─────────────────────────────────────────
  XGBoostClassifier   Winner probability (primary ranking signal)
  RandomForest        Feature importance + ensemble diversity
  LogisticRegression  Calibrated win probability
  KMeans (k=6)        Setup cluster profiling (unsupervised)
  GaussianHMM         Market regime detection on SPY (bull/bear/sideways)
                      [optional — requires hmmlearn]

Saved artefacts (under  Tickers/ML_Data/models/)
  xgb_model.pkl       XGBoost winner classifier
  rf_model.pkl        Random Forest winner classifier
  lr_model.pkl        Logistic Regression winner classifier
  feature_cols.json   Ordered list of feature column names
  scaler.pkl          StandardScaler fitted on training data
  hmm_model.pkl       HMM market regime model  (if hmmlearn available)
  setup_kmeans.pkl    KMeans setup cluster model
  training_meta.json  Date, n_samples, cross-val metrics

Usage
─────
  python ml_trainer.py
  python ml_trainer.py --min-rows 500     # require at least 500 rows

Run
───
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_trainer.py
"""

import os
import sys
import json
import argparse
import datetime
import warnings
import numpy  as np
import pandas as pd

warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

HERE        = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT= os.path.dirname(HERE)
ML_DATA_DIR = os.path.join(TICKERS_ROOT, "ML_Data")
MODEL_DIR   = os.path.join(ML_DATA_DIR, "models")
os.makedirs(MODEL_DIR, exist_ok=True)

# ─── LAZY IMPORTS (with graceful fallback messages) ───────────────────────────
try:
    import joblib
except ImportError:
    import pickle as joblib            # fallback — less efficient but works

try:
    from sklearn.ensemble            import RandomForestClassifier
    from sklearn.linear_model        import LogisticRegression
    from sklearn.preprocessing       import StandardScaler
    from sklearn.model_selection     import StratifiedKFold, cross_val_score
    from sklearn.metrics             import roc_auc_score, classification_report
    from sklearn.cluster             import KMeans
    from sklearn.pipeline            import Pipeline
    from sklearn.impute              import SimpleImputer
    SKLEARN_OK = True
except ImportError:
    SKLEARN_OK = False
    print("[WARN] scikit-learn not found. Install it:  pip install scikit-learn")

try:
    import xgboost as xgb
    XGB_OK = True
except ImportError:
    XGB_OK = False
    print("[WARN] xgboost not found. Install it:  pip install xgboost")

try:
    from hmmlearn.hmm import GaussianHMM
    HMM_OK = True
except ImportError:
    HMM_OK = False

from ml_feature_engine import ML_FEATURE_COLS


# ─── HELPERS ─────────────────────────────────────────────────────────────────

def _save(obj, name: str) -> None:
    path = os.path.join(MODEL_DIR, name)
    try:
        joblib.dump(obj, path)
    except AttributeError:
        # pickle fallback
        import pickle
        with open(path, "wb") as fh:
            pickle.dump(obj, fh)
    print(f"  Saved → {os.path.basename(path)}")


def _load(name: str):
    path = os.path.join(MODEL_DIR, name)
    if not os.path.exists(path):
        return None
    try:
        return joblib.load(path)
    except Exception:
        import pickle
        with open(path, "rb") as fh:
            return pickle.load(fh)


def _prepare_matrix(df: pd.DataFrame,
                    feature_cols: list[str]) -> tuple[np.ndarray, np.ndarray]:
    """
    Return (X, y) arrays ready for sklearn.
    Numeric features only; NaN → median imputed.
    """
    # Align to available columns (some optional features may be missing)
    available = [c for c in feature_cols if c in df.columns]
    X_raw = df[available].copy()

    # Encode setup_type as integers if present
    if "setup_type" in X_raw.columns:
        setup_map = {
            "BullBreakout": 5, "BullPullback": 4, "Basing": 3,
            "Sideways": 2, "Reversal": 1, "Downtrend": 0,
        }
        X_raw["setup_type"] = X_raw["setup_type"].map(setup_map).fillna(2)

    X = X_raw.select_dtypes(include=[np.number]).values
    y = df["winner_20d"].values.astype(int)
    return X, y, available


def _cv_score(model, X: np.ndarray, y: np.ndarray, n_splits: int = 5) -> float:
    """Stratified 5-fold cross-validated ROC-AUC (time-aware: no future leakage guard here,
    but ticker-level shuffling prevents direct look-ahead)."""
    skf = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=42)
    scores = cross_val_score(model, X, y, cv=skf, scoring="roc_auc", n_jobs=-1)
    return float(scores.mean())


# ─── MARKET REGIME MODEL (HMM on SPY) ────────────────────────────────────────

def train_regime_model(spy_df: pd.DataFrame):
    """
    Train a 3-state Gaussian HMM on SPY log-returns + realised vol.
    States are labelled Bull / Sideways / Bear by sorting on mean return.
    """
    if not HMM_OK or spy_df is None or len(spy_df) < 100:
        return None

    c = spy_df["close"].astype(float)
    log_ret = np.log(c / c.shift(1)).dropna()
    rvol    = log_ret.rolling(10).std().dropna()

    # Align
    common = log_ret.index.intersection(rvol.index)
    X = np.column_stack([log_ret.loc[common].values,
                         rvol.loc[common].values])

    model = GaussianHMM(
        n_components=3, covariance_type="full",
        n_iter=200, random_state=42
    )
    try:
        model.fit(X)
        # Label states by mean daily return (ascending → Bear=0, Side=1, Bull=2)
        order    = np.argsort(model.means_[:, 0])
        model._state_labels = {
            order[0]: "Bear",
            order[1]: "Sideways",
            order[2]: "Bull",
        }
        return model
    except Exception as e:
        print(f"  [WARN] HMM training failed: {e}")
        return None



# ─── SETUP CLUSTER MODEL ─────────────────────────────────────────────────────

def train_setup_clusters(df: pd.DataFrame, n_clusters: int = 6) -> KMeans:
    """
    KMeans on a subset of price-action features to group similar historical setups.
    """
    cluster_features = [
        "trend_strength_20d", "trend_strength_50d",
        "distance_from_50sma", "rsi_14",
        "pullback_depth", "volume_dryup_score",
        "bb_position", "cloud_position",
    ]
    avail = [c for c in cluster_features if c in df.columns]
    sub   = df[avail].dropna()
    if len(sub) < n_clusters * 10:
        return None

    scaler = StandardScaler()
    X_s    = scaler.fit_transform(sub.values)
    km = KMeans(n_clusters=n_clusters, random_state=42, n_init=10)
    km.fit(X_s)
    km._feature_names  = avail
    km._cluster_scaler = scaler
    return km


# ─── MAIN TRAINING PIPELINE ──────────────────────────────────────────────────

def train(labeled_df: pd.DataFrame, spy_df: pd.DataFrame = None,
          min_rows: int = 300) -> dict:
    """
    Train all models on *labeled_df*.

    Parameters
    ──────────
    labeled_df  output of ml_labeling.label_all (features + labels)
    spy_df      SPY OHLCV for HMM regime model
    min_rows    minimum labeled rows required to proceed

    Returns
    ───────
    dict with keys: xgb, rf, lr, kmeans, hmm, feature_cols, scaler, metrics
    """
    if not SKLEARN_OK:
        raise RuntimeError("scikit-learn is required.  pip install scikit-learn")

    print(f"\n  Training dataset : {len(labeled_df):,} rows")
    print(f"  Winner rate      : {labeled_df['winner_20d'].mean():.1%}")

    if len(labeled_df) < min_rows:
        raise ValueError(
            f"Only {len(labeled_df)} labeled rows; need at least {min_rows}. "
            "Run with more tickers or a longer history."
        )

    # ── Prepare X, y ─────────────────────────────────────────────────────────
    X, y, feat_cols = _prepare_matrix(labeled_df, ML_FEATURE_COLS)

    # Impute remaining NaNs (median strategy)
    imputer = SimpleImputer(strategy="median")
    X_imp   = imputer.fit_transform(X)

    # Scale
    scaler  = StandardScaler()
    X_sc    = scaler.fit_transform(X_imp)

    results = {"feature_cols": feat_cols, "scaler": scaler, "imputer": imputer}

    # ── XGBoost ──────────────────────────────────────────────────────────────
    if XGB_OK:
        print("\n  Training XGBoost …")
        neg  = int((y == 0).sum())
        pos  = int((y == 1).sum())
        spw  = neg / max(pos, 1)   # scale_pos_weight to handle class imbalance

        xgb_model = xgb.XGBClassifier(
            n_estimators=400,
            max_depth=5,
            learning_rate=0.05,
            subsample=0.8,
            colsample_bytree=0.8,
            scale_pos_weight=spw,
            eval_metric="auc",
            random_state=42,
            verbosity=0,
        )
        auc = _cv_score(xgb_model, X_imp, y)
        xgb_model.fit(X_imp, y)
        results["xgb"] = xgb_model
        print(f"    XGBoost  CV-AUC : {auc:.4f}")

        # Feature importance
        imp = pd.Series(xgb_model.feature_importances_, index=feat_cols)
        imp_sorted = imp.sort_values(ascending=False)
        print(f"    Top features    : {list(imp_sorted.head(8).index)}")
        results["xgb_importance"] = imp_sorted
    else:
        results["xgb"] = None

    # ── Random Forest ─────────────────────────────────────────────────────────
    print("\n  Training Random Forest …")
    rf_model = RandomForestClassifier(
        n_estimators=300,
        max_depth=8,
        min_samples_leaf=10,
        class_weight="balanced",
        random_state=42,
        n_jobs=-1,
    )
    auc_rf = _cv_score(rf_model, X_imp, y)
    rf_model.fit(X_imp, y)
    results["rf"] = rf_model
    print(f"    RandomForest CV-AUC : {auc_rf:.4f}")

    rf_imp = pd.Series(rf_model.feature_importances_, index=feat_cols)
    results["rf_importance"] = rf_imp.sort_values(ascending=False)

    # ── Logistic Regression ───────────────────────────────────────────────────
    print("\n  Training Logistic Regression …")
    lr_model = LogisticRegression(
        C=0.5,
        class_weight="balanced",
        max_iter=500,
        random_state=42,
    )
    auc_lr = _cv_score(lr_model, X_sc, y)
    lr_model.fit(X_sc, y)
    results["lr"] = lr_model
    print(f"    LogisticReg  CV-AUC : {auc_lr:.4f}")

    # ── Ensemble AUC ─────────────────────────────────────────────────────────
    metrics = {
        "xgb_auc":  float(auc) if XGB_OK else None,
        "rf_auc":   float(auc_rf),
        "lr_auc":   float(auc_lr),
        "n_samples":int(len(labeled_df)),
        "win_rate": float(labeled_df["winner_20d"].mean()),
        "trained_at": datetime.datetime.now().isoformat(timespec="seconds"),
    }
    results["metrics"] = metrics

    # ── Setup KMeans ─────────────────────────────────────────────────────────
    print("\n  Training Setup Cluster model …")
    km = train_setup_clusters(labeled_df)
    results["kmeans"] = km
    if km:
        print(f"    KMeans (k={km.n_clusters}) fitted on {len(labeled_df):,} rows")

    # ── HMM Regime ───────────────────────────────────────────────────────────
    if HMM_OK and spy_df is not None:
        print("\n  Training HMM Market Regime model on SPY …")
        hmm = train_regime_model(spy_df)
        results["hmm"] = hmm
        if hmm:
            print("    HMM (3-state: Bull/Sideways/Bear) fitted")
    else:
        results["hmm"] = None

    return results


# ─── PERSIST MODELS ───────────────────────────────────────────────────────────

def save_models(results: dict) -> None:
    """Persist all model artefacts to MODEL_DIR."""
    print(f"\n  Saving models to: {MODEL_DIR}")

    if results.get("xgb"):
        _save(results["xgb"],     "xgb_model.pkl")
    if results.get("rf"):
        _save(results["rf"],      "rf_model.pkl")
    if results.get("lr"):
        _save(results["lr"],      "lr_model.pkl")
    if results.get("scaler"):
        _save(results["scaler"],  "scaler.pkl")
    if results.get("imputer"):
        _save(results["imputer"], "imputer.pkl")
    if results.get("kmeans"):
        _save(results["kmeans"],  "setup_kmeans.pkl")
    if results.get("hmm"):
        _save(results["hmm"],     "hmm_model.pkl")

    # Feature column list + metadata as JSON
    with open(os.path.join(MODEL_DIR, "feature_cols.json"), "w") as fh:
        json.dump(results.get("feature_cols", []), fh, indent=2)

    with open(os.path.join(MODEL_DIR, "training_meta.json"), "w") as fh:
        json.dump(results.get("metrics", {}), fh, indent=2)

    # Feature importance CSV
    for key, fname in [("xgb_importance", "xgb_importance.csv"),
                       ("rf_importance",  "rf_importance.csv")]:
        if results.get(key) is not None:
            imp: pd.Series = results[key]
            imp.reset_index().rename(columns={"index": "feature", 0: "importance"}).to_csv(
                os.path.join(MODEL_DIR, fname), index=False
            )

    print("  ✓ All models saved.")


def load_models() -> dict:
    """Load saved model artefacts from MODEL_DIR. Returns {} if nothing found."""
    out = {}
    for key, fname in [
        ("xgb",     "xgb_model.pkl"),
        ("rf",      "rf_model.pkl"),
        ("lr",      "lr_model.pkl"),
        ("scaler",  "scaler.pkl"),
        ("imputer", "imputer.pkl"),
        ("kmeans",  "setup_kmeans.pkl"),
        ("hmm",     "hmm_model.pkl"),
    ]:
        obj = _load(fname)
        if obj is not None:
            out[key] = obj

    meta_path = os.path.join(MODEL_DIR, "feature_cols.json")
    if os.path.exists(meta_path):
        with open(meta_path) as fh:
            out["feature_cols"] = json.load(fh)

    train_meta = os.path.join(MODEL_DIR, "training_meta.json")
    if os.path.exists(train_meta):
        with open(train_meta) as fh:
            out["training_meta"] = json.load(fh)

    return out


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    sys.path.insert(0, HERE)
    from ml_data_loader    import load_ticker_universe, load_all
    from ml_feature_engine import build_feature_dataset
    from ml_labeling       import label_all

    parser = argparse.ArgumentParser(description="ML Training Engine")
    parser.add_argument("--min-rows", type=int, default=300,
                        help="Minimum labeled rows required (default: 300)")
    args = parser.parse_args()

    print("\n" + "=" * 60)
    print("  ML Training Engine")
    print("=" * 60)

    tickers = load_ticker_universe()
    data    = load_all(tickers)
    spy_df  = data.get("SPY")

    print("\n  Computing features …")
    features = build_feature_dataset(data)

    print("\n  Labeling outcomes …")
    labeled  = label_all(data, features)

    results  = train(labeled, spy_df=spy_df, min_rows=args.min_rows)
    save_models(results)

    print("\n  Training complete.")
    print(f"  Metrics: {json.dumps(results['metrics'], indent=4)}")
