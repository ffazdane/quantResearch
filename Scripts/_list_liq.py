import os, glob
import openpyxl

OUTPUT_DIR = r"C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\Output Excel"

tmp_liq = os.path.join(OUTPUT_DIR, "_liq_tmp.xlsx")
liq_files = sorted(glob.glob(os.path.join(OUTPUT_DIR, "liquid_above120_*.xlsx")))
liq_src = tmp_liq if os.path.exists(tmp_liq) else (liq_files[-1] if liq_files else None)
print(f"Using: {os.path.basename(liq_src)}")

wb = openpyxl.load_workbook(liq_src, read_only=True, data_only=True)
ws = wb.active
rows = list(ws.values)
wb.close()

header = [str(c).strip() if c else "" for c in rows[1]]
print("Headers:", header)

tk_idx  = next(i for i,h in enumerate(header) if "ticker" in h.lower())
liq_idx = next(i for i,h in enumerate(header) if "liq" in h.lower() or "score" in h.lower())
pr_idx  = next((i for i,h in enumerate(header) if "price" in h.lower()), None)
nm_idx  = next((i for i,h in enumerate(header) if "company" in h.lower()), None)

data = []
for row in rows[2:]:
    if not row or row[tk_idx] is None: continue
    tkr  = str(row[tk_idx]).strip().upper()
    liq  = float(row[liq_idx]) if row[liq_idx] else 0
    pr   = float(row[pr_idx]) if pr_idx and row[pr_idx] else 0
    nm   = str(row[nm_idx])[:40] if nm_idx and row[nm_idx] else ""
    if pr >= 120:
        data.append((tkr, nm, pr, liq))

data.sort(key=lambda x: -x[3])

print(f"\n{'Rank':>4}  {'Ticker':>7}  {'Price':>8}  {'Liq Score':>9}  Company")
print("-" * 80)
for i, (tkr, nm, pr, liq) in enumerate(data, 1):
    print(f"{i:>4}  {tkr:>7}  ${pr:>7.2f}  {liq:>9.1f}  {nm}")

print(f"\nTotal: {len(data)} tickers above $120")
