"""
ml_dashboard.py  —  Dashboard / Ranking UI
───────────────────────────────────────────
Generates a self-contained HTML dashboard file showing:

  1.  Header metrics bar  (universe size, Deploy count, market regime)
  2.  Top-10 opportunity cards  (Deploy tier)
  3.  Full ranked ticker table  (sortable, color-coded)
  4.  Feature contribution bar charts  (top 10 tickers)
  5.  Win-rate by setup type  (if historical stats available)
  6.  Market regime panel

Output saved to:  Tickers/Output Excel/ml_dashboard_YYYYMMDD_HHMM.html

Usage
─────
  from ml_dashboard import build_dashboard
  build_dashboard(recs, scan_result, output_path)

Run
───
  & "C:/Users/KP9MWT/AppData/Local/Python/pythoncore-3.14-64/python.exe" ml_dashboard.py
"""

import os
import sys
import json
import glob
import datetime
import numpy  as np
import pandas as pd
from typing import Optional

HERE         = os.path.dirname(os.path.abspath(__file__))
TICKERS_ROOT = os.path.dirname(HERE)
OUTPUT_DIR   = os.path.join(TICKERS_ROOT, "Output Excel")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ─── COLOR PALETTE (matches existing brand) ───────────────────────────────────
PALETTE = {
    "navy":    "#1F4E79",
    "blue":    "#2E75B6",
    "ltblue":  "#DEEAF1",
    "green":   "#E2EFDA",
    "yellow":  "#FFF2CC",
    "salmon":  "#FCE4D6",
    "white":   "#FFFFFF",
    "text":    "#1a1a2e",
}

CLR_CLASS = {
    "Deploy":  ("#E2EFDA", "#276041", "▲"),
    "Watch":   ("#FFF2CC", "#7B5800", "◆"),
    "Monitor": ("#DEEAF1", "#1F4E79", "●"),
    "Reject":  ("#FCE4D6", "#8B1A1A", "▼"),
}

CLR_SETUP = {
    "BullBreakout":  "#276041",
    "BullPullback":  "#2E75B6",
    "Basing":        "#7B5800",
    "Sideways":      "#888888",
    "Reversal":      "#9C6B00",
    "Downtrend":     "#8B1A1A",
}

CLR_REGIME = {
    "Bull":     ("#E2EFDA", "#276041"),
    "Sideways": ("#FFF2CC", "#7B5800"),
    "Bear":     ("#FCE4D6", "#8B1A1A"),
    "Unknown":  ("#DEEAF1", "#1F4E79"),
}

CLR_STRAT = {
    "BullishCalendar": "#2E75B6",
    "BullishDiagonal": "#1F4E79",
    "BullishVertical": "#276041",
    "IronCondor":      "#7B5800",
    "Avoid":           "#8B1A1A",
}


# ─── MINI BAR (feature contribution inline SVG) ──────────────────────────────

def _mini_bar(score: float, color: str = "#2E75B6", width: int = 100) -> str:
    """Render an inline SVG bar showing a 0-100 score."""
    filled = max(0, min(100, score)) / 100 * width
    return (
        f'<svg width="{width}" height="12" style="vertical-align:middle">'
        f'<rect width="{width}" height="12" rx="3" fill="#e8edf2"/>'
        f'<rect width="{filled:.1f}" height="12" rx="3" fill="{color}"/>'
        f'</svg>'
    )


# ─── SCORE GAUGE ──────────────────────────────────────────────────────────────

def _score_badge(score: float, cls_: str) -> str:
    bg, fg, icon = CLR_CLASS.get(cls_, ("#DEEAF1", "#1F4E79", "●"))
    return (
        f'<span style="background:{bg};color:{fg};font-weight:700;'
        f'padding:3px 10px;border-radius:14px;font-size:0.82rem;white-space:nowrap;">'
        f'{icon} {score:.1f} {cls_}</span>'
    )


# ─── STRATEGY BADGE ───────────────────────────────────────────────────────────

def _strat_badge(strat: str) -> str:
    c = CLR_STRAT.get(strat, "#888")
    return (
        f'<span style="background:{c}22;color:{c};font-weight:600;'
        f'padding:2px 8px;border-radius:10px;font-size:0.78rem">{strat}</span>'
    )


# ─── SETUP BADGE ──────────────────────────────────────────────────────────────

def _setup_badge(setup: str) -> str:
    c = CLR_SETUP.get(setup, "#888")
    return (
        f'<span style="color:{c};font-weight:600;font-size:0.8rem">{setup}</span>'
    )


# ─── OPPORTUNITY CARD ─────────────────────────────────────────────────────────

def _opportunity_card(r: dict) -> str:
    bg, fg, icon = CLR_CLASS.get(r["classification"], ("#DEEAF1", "#1F4E79", "●"))
    strat_c = CLR_STRAT.get(r["strategy"], "#1F4E79")

    # Feature contributions mini-bars
    contrib_html = ""
    for label, val in list(r.get("feature_contribs", {}).items())[:6]:
        bar_c = "#276041" if val >= 70 else "#2E75B6" if val >= 50 else "#ccc"
        contrib_html += (
            f'<div style="display:flex;align-items:center;gap:6px;'
            f'margin-bottom:3px;font-size:0.73rem">'
            f'<span style="width:100px;text-align:right;color:#555">{label}</span>'
            f'{_mini_bar(val, bar_c, 80)}'
            f'<span style="color:#333;font-weight:600;width:30px">{val:.0f}</span>'
            f'</div>'
        )

    risks_html = " &nbsp;·&nbsp; ".join(
        f'<span style="color:#8B1A1A">{x}</span>'
        for x in r.get("risk_flags", []) if x != "No major risk flags"
    ) or '<span style="color:#276041">No major risk flags</span>'

    trend_clr = "#276041" if r["trend_50d_pct"] >= 0 else "#8B1A1A"
    rs_clr    = "#276041" if r["rs_vs_spy_20d_pct"] >= 0 else "#8B1A1A"

    return f'''
<div style="background:white;border-radius:12px;padding:16px 20px;
            box-shadow:0 2px 10px rgba(0,0,0,0.08);
            border-left:5px solid {bg};margin-bottom:12px;">
  <div style="display:flex;align-items:flex-start;justify-content:space-between;flex-wrap:wrap;gap:8px;">
    <div>
      <span style="font-size:1.3rem;font-weight:800;color:{PALETTE["navy"]}">{r["ticker"]}</span>
      <span style="font-size:0.82rem;color:#666;margin-left:8px">{r["company"]}</span>
      <span style="font-size:0.78rem;color:#999;margin-left:4px">| {r["sector"]}</span>
      <div style="margin-top:4px">{_setup_badge(r["setup_type"])}</div>
    </div>
    <div style="text-align:right">
      {_score_badge(r["final_score"], r["classification"])}
      <div style="margin-top:6px">{_strat_badge(r["strategy"])}</div>
    </div>
  </div>

  <div style="display:flex;gap:24px;margin:10px 0;flex-wrap:wrap;">
    <div><span style="font-size:0.72rem;color:#888">PRICE</span><br>
         <strong style="font-size:0.95rem">${r["price"]:.2f}</strong></div>
    <div><span style="font-size:0.72rem;color:#888">RSI</span><br>
         <strong style="font-size:0.95rem">{r["rsi_14"]:.1f}</strong></div>
    <div><span style="font-size:0.72rem;color:#888">50D TREND</span><br>
         <strong style="font-size:0.95rem;color:{trend_clr}">{r["trend_50d_pct"]:+.1f}%</strong></div>
    <div><span style="font-size:0.72rem;color:#888">RS vs SPY</span><br>
         <strong style="font-size:0.95rem;color:{rs_clr}">{r["rs_vs_spy_20d_pct"]:+.1f}%</strong></div>
    <div><span style="font-size:0.72rem;color:#888">ATR%</span><br>
         <strong style="font-size:0.95rem">{r["atr_pct"]:.2f}%</strong></div>
    <div><span style="font-size:0.72rem;color:#888">RVOL</span><br>
         <strong style="font-size:0.95rem">{r["realized_vol_pct"]:.0f}%</strong></div>
    <div><span style="font-size:0.72rem;color:#888">WINDOW</span><br>
         <strong style="font-size:0.95rem">{r["expected_window"]}</strong></div>
    <div><span style="font-size:0.72rem;color:#888">DTE</span><br>
         <strong style="font-size:0.95rem">{r["dte"]}</strong></div>
  </div>

  <div style="display:flex;gap:16px;flex-wrap:wrap;margin-top:6px;">
    <div style="flex:1;min-width:240px;">
      <div style="font-size:0.72rem;font-weight:700;color:#555;margin-bottom:4px;">
        FEATURE CONTRIBUTIONS
      </div>
      {contrib_html}
    </div>
    <div style="flex:1;min-width:220px;">
      <div style="font-size:0.72rem;font-weight:700;color:#555;margin-bottom:4px;">
        TRADE DETAILS
      </div>
      <div style="font-size:0.78rem;color:#444;line-height:1.9">
        <b>Strategy:</b> {r["strategy"]}<br>
        <b>Invalidation:</b> {r["invalidation"]}<br>
        <b>Risk:</b> {risks_html}
      </div>
    </div>
  </div>
</div>'''


# ─── RANKED TABLE ROW ─────────────────────────────────────────────────────────

def _table_row(r: dict, rank: int, stripe: bool) -> str:
    bg_, fg_, icon = CLR_CLASS.get(r["classification"], ("#DEEAF1", "#1F4E79", "●"))
    row_bg = "#fafbfc" if stripe else "white"
    sc = CLR_SETUP.get(r["setup_type"], "#888")
    trend_c = "#276041" if r["trend_50d_pct"] >= 0 else "#8B1A1A"
    rs_c    = "#276041" if r["rs_vs_spy_20d_pct"] >= 0 else "#8B1A1A"

    ml_bar = _mini_bar(r.get("ml_score", 50))
    rs_bar = _mini_bar(r.get("rs_score", 50), "#276041")

    return f'''<tr style="background:{row_bg}">
  <td style="text-align:center;color:#888;font-size:0.8rem">{rank}</td>
  <td><strong style="color:{PALETTE["navy"]}">{r["ticker"]}</strong>
      <div style="font-size:0.72rem;color:#888;max-width:140px;
           overflow:hidden;white-space:nowrap;text-overflow:ellipsis">{r["company"]}</div></td>
  <td style="font-size:0.78rem;color:{sc}">{r["setup_type"]}</td>
  <td><span style="background:{bg_};color:{fg_};padding:2px 8px;
       border-radius:10px;font-weight:700;font-size:0.8rem">{icon} {r["final_score"]:.1f}</span></td>
  <td style="text-align:center">{_strat_badge(r["strategy"])}</td>
  <td style="text-align:right">${r["price"]:.2f}</td>
  <td style="text-align:right;color:{trend_c};font-weight:600">{r["trend_50d_pct"]:+.1f}%</td>
  <td style="text-align:right">{r["rsi_14"]:.1f}</td>
  <td style="text-align:right;color:{rs_c}">{r["rs_vs_spy_20d_pct"]:+.1f}%</td>
  <td>{ml_bar}</td>
  <td>{rs_bar}</td>
  <td style="font-size:0.75rem;color:#555">{r["invalidation"]}</td>
</tr>'''


# ─── SETUP WIN-RATE CHART ────────────────────────────────────────────────────

def _setup_stats_section(setup_stats: pd.DataFrame) -> str:
    if setup_stats is None or len(setup_stats) == 0:
        return ""

    rows_html = ""
    for _, row in setup_stats.iterrows():
        wr = float(row.get("win_rate", 0))
        wr_bar = _mini_bar(wr, "#276041" if wr >= 55 else "#2E75B6")
        sc = CLR_SETUP.get(row["setup_type"], "#888")
        rows_html += f'''<tr>
  <td><span style="color:{sc};font-weight:600">{row["setup_type"]}</span></td>
  <td style="text-align:right">{int(row["n_trades"]):,}</td>
  <td>{wr_bar} <span style="font-weight:700">{wr:.1f}%</span></td>
  <td style="text-align:right;color:{"#276041" if row["avg_ret_20d"]>=0 else "#8B1A1A"};font-weight:600">
      {row["avg_ret_20d"]:+.2f}%</td>
  <td style="text-align:right;color:#8B1A1A">{row["avg_dd_20d"]:+.2f}%</td>
  <td style="text-align:right">{row["hit_5pct"]:.1f}%</td>
</tr>'''

    return f'''
<div class="section">
  <div class="sec-title">Win Rate by Setup Type  <span class="badge-info">Historical 2yr</span></div>
  <table class="data-table">
    <thead><tr>
      <th>Setup Type</th><th>Trades</th><th>Win Rate (≥3% / ≤5% DD)</th>
      <th>Avg 20D Return</th><th>Avg Max DD</th><th>Hit +5%</th>
    </tr></thead>
    <tbody>{rows_html}</tbody>
  </table>
</div>'''


# ─── PIPELINE 1 CALENDAR PORTFOLIO SECTION ───────────────────────────────────

def _p1_calendar_section() -> str:
    """
    Load the latest calendar_portfolio_*.xlsx from Output Excel and render
    the 'All Candidates' sheet as an HTML table block for the dashboard.
    Returns empty string if the file is not found.
    """
    _dirs = [OUTPUT_DIR, os.path.dirname(os.path.abspath(__file__)),
             os.path.dirname(OUTPUT_DIR)]
    try:
        files = [f for d in _dirs
                 for f in glob.glob(os.path.join(d, "calendar_portfolio_*.xlsx"))]
        if not files:
            return ""
        f = sorted(files, key=os.path.basename)[-1]
        df = pd.read_excel(f, sheet_name="All Candidates", header=1)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all").head(50)
        if df.empty:
            return ""

        fname = os.path.basename(f)

        # Build header
        th = "".join(f"<th>{c}</th>" for c in df.columns)

        # Market condition colour
        COND_CLR = {
            "Bull":     ("#E2EFDA", "#276041"),
            "Bear":     ("#FCE4D6", "#8B1A1A"),
            "Sideways": ("#FFF2CC", "#7B5800"),
        }

        rows_html = ""
        for i, (_, row) in enumerate(df.iterrows()):
            cond      = str(row.get("Market_Condition", row.get("Condition", "")))
            bg, _     = COND_CLR.get(cond, ("#fafbfc", "#333"))
            stripe    = "#fafbfc" if i % 2 == 0 else "white"
            row_bg    = bg if cond in COND_CLR else stripe
            cells = ""
            for col in df.columns:
                val = row[col]
                if pd.isna(val):
                    val = "—"
                elif isinstance(val, float):
                    val = f"{val:.2f}"
                cells += f"<td>{val}</td>"
            rows_html += f'<tr style="background:{row_bg};font-size:0.8rem">{cells}</tr>'

        legend = " &nbsp; ".join(
            f'<span style="background:{bg};color:{fg};padding:2px 8px;'
            f'border-radius:8px;font-size:0.75rem;font-weight:600">{c}</span>'
            for c, (bg, fg) in COND_CLR.items()
        )

        return f'''
<div class="section">
  <div class="sec-title">
    📅  Pipeline 1 — Calendar Portfolio  <span class="badge-info">{fname}</span>
    <span style="margin-left:12px">{legend}</span>
  </div>
  <div style="overflow-x:auto">
  <table class="data-table">
    <thead><tr>{th}</tr></thead>
    <tbody>{rows_html}</tbody>
  </table>
  </div>
</div>'''
    except Exception as e:
        return f'<div class="section" style="color:#8B1A1A">Pipeline 1 calendar data unavailable: {e}</div>'


def _p1_momentum_section() -> str:
    """
    Load the latest momentum_candidates_*.xlsx and render the 'Candidates'
    sheet as an HTML table block. Returns empty string if not found.
    """
    _dirs2 = [OUTPUT_DIR, os.path.dirname(os.path.abspath(__file__)),
              os.path.dirname(OUTPUT_DIR)]
    try:
        files = [f for d in _dirs2
                 for f in glob.glob(os.path.join(d, "momentum_candidates_*.xlsx"))]
        if not files:
            return ""
        f   = sorted(files, key=os.path.basename)[-1]
        df  = pd.read_excel(f, sheet_name="Candidates", header=1)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all").head(30)
        if df.empty:
            return ""

        fname = os.path.basename(f)
        th    = "".join(f"<th>{c}</th>" for c in df.columns)

        rows_html = ""
        for i, (_, row) in enumerate(df.iterrows()):
            score_val = row.get("Score", row.get("score", 0))
            try:
                score_val = float(score_val)
            except Exception:
                score_val = 0
            row_bg = "#E2EFDA" if score_val >= 70 else "#FFF2CC" if score_val >= 50 else ("white" if i % 2 == 0 else "#fafbfc")
            cells = ""
            for col in df.columns:
                val = row[col]
                if pd.isna(val):
                    val = "—"
                elif isinstance(val, float):
                    val = f"{val:.2f}"
                cells += f"<td>{val}</td>"
            rows_html += f'<tr style="background:{row_bg};font-size:0.8rem">{cells}</tr>'

        return f'''
<div class="section">
  <div class="sec-title">
    🚀  Pipeline 1 — Momentum Candidates  <span class="badge-info">{fname}</span>
  </div>
  <div style="overflow-x:auto">
  <table class="data-table">
    <thead><tr>{th}</tr></thead>
    <tbody>{rows_html}</tbody>
  </table>
  </div>
</div>'''
    except Exception as e:
        return ""


# ─── MAIN HTML BUILDER ────────────────────────────────────────────────────────

def build_dashboard(
    recs: list[dict],
    scan_result: dict,
    output_path: Optional[str] = None,
) -> str:
    """
    Build and write the HTML dashboard.

    Parameters
    ──────────
    recs        list of recommendation dicts from ml_strategy.recommend_all()
    scan_result dict from ml_scanner.scan()
    output_path optional override for output file path

    Returns
    ───────
    str: path of the written HTML file
    """
    today     = scan_result.get("scan_date", datetime.date.today())
    regime    = scan_result.get("regime", "Unknown")
    n_total   = scan_result.get("n_tickers", len(recs))
    n_deploy  = scan_result.get("n_deploy", sum(1 for r in recs if r["classification"] == "Deploy"))
    n_watch   = scan_result.get("n_watch",  sum(1 for r in recs if r["classification"] == "Watch"))
    setup_stats = scan_result.get("setup_stats")

    ts_str = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    if output_path is None:
        output_path = os.path.join(OUTPUT_DIR, f"ml_dashboard_{ts_str}.html")

    rg_bg, rg_fg = CLR_REGIME.get(regime, ("#DEEAF1", "#1F4E79"))

    # ── Top 10 opportunity cards ─────────────────────────────────────────────
    deploy_recs = [r for r in recs if r["classification"] == "Deploy"][:10]
    top_cards   = "\n".join(_opportunity_card(r) for r in deploy_recs)

    # ── Full ranked table ────────────────────────────────────────────────────
    table_rows = "\n".join(
        _table_row(r, i + 1, i % 2 == 0)
        for i, r in enumerate(recs)
        if r["classification"] != "Reject"
    )
    reject_rows = "\n".join(
        _table_row(r, i + 1, i % 2 == 0)
        for i, r in enumerate(r for r in recs if r["classification"] == "Reject")
    )

    # ── Setup stats section ──────────────────────────────────────────────────
    setup_section = _setup_stats_section(setup_stats)

    # ── Pipeline 1 sections ──────────────────────────────────────────────────
    p1_calendar_section  = _p1_calendar_section()
    p1_momentum_section  = _p1_momentum_section()

    # ── Score distribution (Plotly) ──────────────────────────────────────────
    scores_json = json.dumps([r["final_score"] for r in recs])
    labels_json = json.dumps([r["ticker"] for r in recs[:40]])
    scores_top_json = json.dumps([r["final_score"] for r in recs[:40]])
    clrs_json = json.dumps([
        CLR_CLASS.get(r["classification"], ("#DEEAF1","#1F4E79",""))[0]
        for r in recs[:40]
    ])

    # Strat distribution
    strat_counts = {}
    for r in recs:
        strat_counts[r["strategy"]] = strat_counts.get(r["strategy"], 0) + 1
    strat_labels = json.dumps(list(strat_counts.keys()))
    strat_vals   = json.dumps(list(strat_counts.values()))
    strat_colors = json.dumps([CLR_STRAT.get(s, "#888") for s in strat_counts])

    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ML Opportunity Engine — {today}</title>
<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
<style>
  * {{ box-sizing:border-box; margin:0; padding:0; }}
  body {{ font-family:"Inter","Segoe UI",Arial,sans-serif;
           background:#f0f2f5; color:{PALETTE["text"]}; }}
  header {{
    background:linear-gradient(135deg,{PALETTE["navy"]} 0%,{PALETTE["blue"]} 100%);
    color:white; padding:18px 28px; display:flex;
    align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px;
  }}
  header h1 {{ font-size:1.35rem; font-weight:700; }}
  header p  {{ font-size:0.82rem; opacity:0.85; margin-top:4px; }}
  .badge {{ background:rgba(255,255,255,0.22); border-radius:20px;
              padding:6px 14px; font-size:0.8rem; font-weight:600; }}
  .badge-info {{ background:{PALETTE["ltblue"]}; color:{PALETTE["navy"]};
                  border-radius:10px; padding:2px 8px; font-size:0.73rem; font-weight:600; }}
  .metrics {{ display:flex; gap:12px; padding:14px 22px; flex-wrap:wrap; }}
  .card {{ background:white; border-radius:10px; padding:14px 20px;
             box-shadow:0 2px 8px rgba(0,0,0,0.07); flex:1; min-width:130px;
             text-align:center; }}
  .card .val {{ font-size:1.7rem; font-weight:700; color:{PALETTE["navy"]}; }}
  .card .lbl {{ font-size:0.73rem; color:#666; margin-top:2px; }}
  .regime-card {{ border-left:5px solid {rg_fg}; text-align:left;
                   background:{rg_bg}; }}
  .regime-card .val {{ color:{rg_fg}; font-size:1.3rem; }}
  .section {{ padding:4px 22px 12px; }}
  .sec-title {{ font-size:1rem; font-weight:700; color:{PALETTE["navy"]};
                  padding:12px 0 8px; border-bottom:2px solid #e0e6ed;
                  margin-bottom:10px; }}
  .data-table {{ width:100%; border-collapse:collapse; font-size:0.82rem; }}
  .data-table th {{ background:{PALETTE["navy"]}; color:white; padding:8px 10px;
                      text-align:left; font-weight:600; white-space:nowrap; }}
  .data-table td {{ padding:7px 10px; border-bottom:1px solid #edf0f4;
                      vertical-align:middle; }}
  .data-table tbody tr:hover {{ background:#f5f8ff !important; }}
  .chart-row {{ display:flex; gap:0; flex-wrap:wrap; }}
  .disclaimer {{ background:#fff8e1; border-left:4px solid #f9a825;
                   padding:10px 22px; font-size:0.75rem; color:#5d4037;
                   line-height:1.6; }}
  footer {{ text-align:center; padding:16px; font-size:0.73rem; color:#888;
              background:white; margin-top:20px; border-top:1px solid #e0e6ed; }}
  details summary {{ cursor:pointer; font-size:0.85rem; color:{PALETTE["blue"]};
                       font-weight:600; padding:4px 0; }}
</style>
</head>
<body>

<!-- ── HEADER ─────────────────────────────────────────────── -->
<header>
  <div>
    <div style="font-size:1.05rem;font-weight:800;letter-spacing:.5px">FazDane Analytics</div>
    <div style="font-size:.72rem;opacity:.65;letter-spacing:1px;text-transform:uppercase">ML Opportunity Engine</div>
  </div>
  <div style="text-align:center;flex:1;padding:0 16px">
    <h1>⚡  Performance Learning &amp; Opportunity Detection</h1>
    <p>{n_total} tickers scored  ·  {n_deploy} Deploy  ·  {n_watch} Watch  ·  {today}</p>
  </div>
  <div class="badge">v1.0</div>
</header>

<!-- ── METRICS BAR ────────────────────────────────────────── -->
<div class="metrics">
  <div class="card"><div class="val">{n_total}</div><div class="lbl">Tickers Scanned</div></div>
  <div class="card" style="border-left:4px solid #276041">
    <div class="val" style="color:#276041">{n_deploy}</div>
    <div class="lbl">Deploy</div></div>
  <div class="card" style="border-left:4px solid #7B5800">
    <div class="val" style="color:#7B5800">{n_watch}</div>
    <div class="lbl">Watch</div></div>
  <div class="card" style="border-left:4px solid #1F4E79">
    <div class="val" style="color:#1F4E79">{sum(1 for r in recs if r["classification"]=="Monitor")}</div>
    <div class="lbl">Monitor</div></div>
  <div class="card" style="border-left:4px solid #8B1A1A">
    <div class="val" style="color:#8B1A1A">{sum(1 for r in recs if r["classification"]=="Reject")}</div>
    <div class="lbl">Reject</div></div>
  <div class="card regime-card">
    <div class="val">{regime}</div>
    <div class="lbl">Market Regime</div></div>
  <div class="card">
    <div class="val" style="font-size:1.1rem">{recs[0]["ticker"] if recs else "—"}</div>
    <div class="lbl">Top Pick</div></div>
</div>

<!-- ── CHARTS ─────────────────────────────────────────────── -->
<div class="chart-row">
  <div id="scoreChart" style="width:65%;min-width:320px;height:280px"></div>
  <div id="stratChart" style="width:35%;min-width:240px;height:280px"></div>
</div>

<!-- ── TOP DEPLOY OPPORTUNITIES ──────────────────────────── -->
<div class="section">
  <div class="sec-title">🚀  Top Deploy Opportunities</div>
  {top_cards if top_cards else '<p style="color:#888;font-size:0.85rem">No Deploy-tier tickers today.</p>'}
</div>

<!-- ── FULL RANKED TABLE (non-reject) ────────────────────── -->
<div class="section">
  <div class="sec-title">📋  Full Opportunity Ranking  <span class="badge-info">Deploy + Watch + Monitor</span></div>
  <div style="overflow-x:auto">
  <table class="data-table">
    <thead><tr>
      <th>#</th><th>Ticker</th><th>Setup</th><th>Score</th><th>Strategy</th>
      <th>Price</th><th>50D Trend</th><th>RSI</th><th>RS vs SPY</th>
      <th>ML Score</th><th>RS Score</th><th>Invalidation</th>
    </tr></thead>
    <tbody>{table_rows}</tbody>
  </table>
  </div>
</div>

<!-- ── SETUP WIN-RATE ─────────────────────────────────────── -->
{setup_section}

<!-- ── PIPELINE 1: CALENDAR PORTFOLIO ────────────────────── -->
{p1_calendar_section}

<!-- ── PIPELINE 1: MOMENTUM CANDIDATES ───────────────────── -->
{p1_momentum_section}

<!-- ── REJECTED TICKERS (collapsed) ──────────────────────── -->
<div class="section">
  <details>
    <summary>▶ Rejected Tickers ({sum(1 for r in recs if r["classification"]=="Reject")})</summary>
    <div style="overflow-x:auto;margin-top:8px">
    <table class="data-table">
      <thead><tr>
        <th>#</th><th>Ticker</th><th>Setup</th><th>Score</th><th>Strategy</th>
        <th>Price</th><th>50D Trend</th><th>RSI</th><th>RS vs SPY</th>
        <th>ML Score</th><th>RS Score</th><th>Invalidation</th>
      </tr></thead>
      <tbody>{reject_rows}</tbody>
    </table>
    </div>
  </details>
</div>

<!-- ── DISCLAIMER ─────────────────────────────────────────── -->
<div class="disclaimer">
  ⚠ This dashboard is for research and educational purposes only.
  It does not constitute investment advice. Past ML model performance does not guarantee
  future results. Always conduct your own due diligence before entering any trade.
  Options trading involves substantial risk of loss.
</div>

<footer>
  FazDane Analytics — ML Opportunity Engine — Generated {datetime.datetime.now().strftime("%Y-%m-%d %H:%M")}
</footer>

<!-- ── PLOTLY CHARTS ───────────────────────────────────────── -->
<script>
(function() {{
  // Score bar chart — top 40 tickers
  var labels  = {labels_json};
  var scores  = {scores_top_json};
  var colors  = {clrs_json};
  Plotly.newPlot("scoreChart", [{{
    type: "bar", x: labels, y: scores,
    marker: {{ color: colors, opacity: 0.9 }},
    hovertemplate: "<b>%{{x}}</b><br>Score: %{{y:.1f}}<extra></extra>"
  }}], {{
    title: {{ text: "Final Opportunity Score — Top 40", font: {{ size: 13 }} }},
    margin: {{ t:40, b:60, l:40, r:20 }},
    yaxis: {{ range:[0,100], title:"Score" }},
    xaxis: {{ tickangle:-45 }},
    plot_bgcolor: "#fafbfc", paper_bgcolor: "#fafbfc",
    height: 270
  }}, {{responsive:true, displayModeBar:false}});

  // Strategy pie chart
  Plotly.newPlot("stratChart", [{{
    type: "pie",
    labels: {strat_labels},
    values: {strat_vals},
    marker: {{ colors: {strat_colors} }},
    textinfo: "label+percent",
    hoverinfo: "label+value"
  }}], {{
    title: {{ text: "Strategy Distribution", font:{{ size:13 }} }},
    margin: {{ t:40, b:20, l:20, r:20 }},
    showlegend: false, height: 270,
    paper_bgcolor: "#fafbfc"
  }}, {{responsive:true, displayModeBar:false}});
}})();
</script>
</body>
</html>'''

    with open(output_path, "w", encoding="utf-8") as fh:
        fh.write(html)

    print(f"  Dashboard → {os.path.basename(output_path)}")
    return output_path


# ─── CLI ENTRY POINT ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    sys.path.insert(0, HERE)
    from ml_data_loader import load_ticker_universe, load_all
    from ml_trainer     import load_models
    from ml_scanner     import scan
    from ml_strategy    import recommend_all

    print("\n" + "=" * 60)
    print("  ML Dashboard Generator — test")
    print("=" * 60)

    models  = load_models()
    if not models:
        print("  No trained models found. Run ml_trainer.py first.")
        sys.exit(1)

    tickers = load_ticker_universe()
    data    = load_all(tickers)
    result  = scan(data, models)
    recs    = recommend_all(result["ranked"])

    path    = build_dashboard(recs, result)
    print(f"  Done. Open: {path}")
