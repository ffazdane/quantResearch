"""
Brand dashboard_20260606_1157.html with FazDane logo + disclaimer.
Writes to same file in-place.
"""
import base64, os

DASH = r"C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\Output Excel\dashboard_20260606_1157.html"
LOGO = r"C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Logo\FazDane.png"

logo_b64 = base64.b64encode(open(LOGO, "rb").read()).decode()
logo_src  = f"data:image/png;base64,{logo_b64}"

src = open(DASH, encoding="utf-8").read()

# ── 1. Replace <title> ────────────────────────────────────────────────────────
src = src.replace(
    "<title>Price Cluster Dashboard  –  2026-06-06</title>",
    "<title>FazDane Analytics — Price Cluster Dashboard 2026-06-06</title>"
)

# ── 2. Add header logo CSS ────────────────────────────────────────────────────
HEADER_CSS = """  .brand-logo { height:48px; width:auto; display:block; }
  .brand-name { font-size:1.05rem; font-weight:800; letter-spacing:0.5px;
                color:rgba(255,255,255,0.95); }
  .brand-tag  { font-size:0.72rem; color:rgba(255,255,255,0.65);
                letter-spacing:1px; text-transform:uppercase; margin-top:1px; }
  .disclaimer-bar {
    background:#fff8e1; border-left:4px solid #f9a825;
    padding:10px 22px; font-size:0.75rem; color:#5d4037;
    line-height:1.6;
  }
"""
src = src.replace("  footer {\n", HEADER_CSS + "  footer {\n")

# ── 3. Replace <header> block ─────────────────────────────────────────────────
OLD_HEADER = """<header>
  <div>
    <h1>📊  Price Cluster Dashboard</h1>
    <p>101 Liquid Tickers  ·  8 Price Clusters  ·  6mo Lookback  ·  2026-06-06</p>
  </div>
  <div class="badge">⭐ QQQ · IWM · SPY  highlighted</div>
</header>"""

NEW_HEADER = f"""<header>
  <div style="display:flex;align-items:center;gap:16px;">
    <img src="{logo_src}" class="brand-logo" alt="FazDane Analytics Logo">
    <div>
      <div class="brand-name">FazDane Analytics</div>
      <div class="brand-tag">Quantitative Trading Research</div>
    </div>
  </div>
  <div style="text-align:center;flex:1;padding:0 20px;">
    <h1 style="font-size:1.3rem;font-weight:700;">📊  Price Cluster Dashboard</h1>
    <p style="font-size:0.82rem;opacity:0.85;margin-top:3px;">
      101 Liquid Tickers  ·  8 Price Clusters  ·  6mo Lookback  ·  2026-06-06
    </p>
  </div>
  <div class="badge">⭐ QQQ · IWM · SPY  highlighted</div>
</header>
<div class="disclaimer-bar">
  ⚠️ <strong>Disclaimer:</strong> FazDane Analytics is a quantitative research platform intended
  <strong>for informational and educational purposes only</strong>. Nothing on this dashboard
  constitutes financial advice, an offer to buy or sell securities, or a solicitation of any
  investment. Cluster assignments and analytics are derived from historical data using
  statistical models and <strong>do not guarantee future performance</strong>. All investments
  involve risk, including the possible loss of principal. Data sourced from Yahoo Finance —
  accuracy is not warranted. Always conduct your own due diligence and consult a licensed
  financial advisor before making investment decisions.
</div>"""

src = src.replace(OLD_HEADER, NEW_HEADER)

# ── 4. Replace <footer> block ─────────────────────────────────────────────────
OLD_FOOTER = """<footer>
  Generated 2026-06-06 · Data: Yahoo Finance (6mo) · Price Clustering: K-Means (K=8, PCA 2D) ·
  Features: Ann Return, Ann Vol, Sharpe, Skewness, Max Drawdown, Beta/SPY, Liquidity Score
</footer>"""

NEW_FOOTER = """<footer>
  <div style="margin-bottom:6px;">
    <strong style="color:#1F4E79;font-size:0.85rem;">FazDane Analytics</strong>
    &nbsp;·&nbsp; Generated 2026-06-06
    &nbsp;·&nbsp; Data: Yahoo Finance (6mo)
    &nbsp;·&nbsp; Price Clustering: K-Means (K=8, PCA 2D)
    &nbsp;·&nbsp; Features: Ann Return, Ann Vol, Sharpe, Skewness, Max Drawdown, Beta/SPY, Liquidity Score
  </div>
  <div style="font-size:0.7rem;color:#aaa;max-width:800px;margin:0 auto;">
    For informational purposes only. Not financial advice. Past performance does not guarantee
    future results. © 2026 FazDane Analytics. All rights reserved.
  </div>
</footer>"""

src = src.replace(OLD_FOOTER, NEW_FOOTER)

open(DASH, "w", encoding="utf-8").write(src)
print("Done — branding applied.")
print(f"File: {DASH}")
