"""Filter liquid tickers to price >= $120 and save to Excel."""
import glob, os, pandas as pd, datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR  = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Output Excel")  # output folder
os.makedirs(SCRIPT_DIR, exist_ok=True)  # ensure output folder exists
TICKERS_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # Tickers/

# Search both Output Excel/ and Tickers/ root for liquid_tickers files
files = sorted(glob.glob(os.path.join(SCRIPT_DIR, "liquid_tickers_*.xlsx")) +
               glob.glob(os.path.join(TICKERS_DIR, "liquid_tickers_*.xlsx")))
src = files[-1]
print("Source:", os.path.basename(src))

df = pd.read_excel(src, skiprows=1)
df.columns = [c.strip() for c in df.columns]

price_col = next(c for c in df.columns if "price" in c.lower())
df[price_col] = pd.to_numeric(df[price_col], errors="coerce")

# Sort full list by liq score descending for the pre-filter sheet
score_col_all = next((c for c in df.columns if "score" in c.lower() or "liq" in c.lower()), None)
if score_col_all:
    df[score_col_all] = pd.to_numeric(df[score_col_all], errors="coerce")
    df = df.sort_values(score_col_all, ascending=False).reset_index(drop=True)
    if "Rank" in df.columns:
        df["Rank"] = range(1, len(df) + 1)

filtered = df[df[price_col] >= 120].copy().reset_index(drop=True)

# Re-number rank
if "Rank" in filtered.columns:
    filtered["Rank"] = range(1, len(filtered) + 1)

score_col = next((c for c in filtered.columns if "score" in c.lower() or "liq" in c.lower()), None)
print(f"Tickers above $120: {len(filtered)}")
show_cols = ["Rank", "Ticker", price_col] + ([score_col] if score_col else [])
print(filtered[show_cols].head(30).to_string(index=False))

# Write Excel
thin = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
wb = Workbook()
ws = wb.active
ws.title = "Liquid >120"

today = datetime.date.today().isoformat()
tc = ws.cell(row=1, column=1, value=f"Highly Liquid Tickers  |  Price > $120  |  {today}")
tc.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
tc.fill = PatternFill("solid", fgColor="2E75B6")
tc.alignment = Alignment(horizontal="left", vertical="center")
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(filtered.columns))
ws.row_dimensions[1].height = 22

hdr_fill = PatternFill("solid", fgColor="1F4E79")
hdr_font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
for ci, col in enumerate(filtered.columns, 1):
    c = ws.cell(row=2, column=ci, value=col)
    c.fill = hdr_fill; c.font = hdr_font
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDER
    ws.column_dimensions[get_column_letter(ci)].width = max(12, len(str(col)) + 2)
ws.row_dimensions[2].height = 18
ws.freeze_panes = "A3"

fill_top = PatternFill("solid", fgColor="E2EFDA")
fill_alt = PatternFill("solid", fgColor="DEEAF1")
fill_wht = PatternFill("solid", fgColor="FFFFFF")
dfont = Font(name="Calibri", size=10)
bfont = Font(name="Calibri", size=10, bold=True)

for ri, (_, row) in enumerate(filtered.iterrows()):
    er = ri + 3
    fill = fill_top if ri < 10 else (fill_alt if ri % 2 == 0 else fill_wht)
    font = bfont if ri < 10 else dfont
    for ci, val in enumerate(row, 1):
        c = ws.cell(row=er, column=ci, value=val)
        c.fill = fill; c.font = font; c.border = BORDER
        cn = filtered.columns[ci - 1].lower()
        if "price" in cn and val is not None:
            c.number_format = '"$"#,##0.00'
        elif any(k in cn for k in ("sprd", "spread", "iv_")) and val is not None:
            c.number_format = '0.00"%"'
        elif any(k in cn for k in ("vol", "_oi", "open")) and val is not None:
            c.number_format = "#,##0"
        elif any(k in cn for k in ("score", "liq")) and val is not None:
            c.number_format = "0.0"


# ── Sheet 2: Full list (all tickers, pre-price-filter) ─────────────────────
ws2 = wb.create_sheet("All Tickers (Pre-Filter)")
today = datetime.date.today().isoformat()
tc2 = ws2.cell(row=1, column=1, value=f"All Liquid Tickers — No Price Filter  |  {today}")
tc2.font = Font(bold=True, name="Calibri", size=12, color="FFFFFF")
tc2.fill = PatternFill("solid", fgColor="1F4E79")
tc2.alignment = Alignment(horizontal="left", vertical="center")
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
ws2.row_dimensions[1].height = 22

for ci, col in enumerate(df.columns, 1):
    c = ws2.cell(row=2, column=ci, value=col)
    c.fill = hdr_fill; c.font = hdr_font
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDER
    ws2.column_dimensions[get_column_letter(ci)].width = max(12, len(str(col)) + 2)
ws2.row_dimensions[2].height = 18
ws2.freeze_panes = "A3"

fill_below = PatternFill("solid", fgColor="FCE4D6")   # salmon = below $120
for ri, (_, row) in enumerate(df.iterrows()):
    er = ri + 3
    price_val = pd.to_numeric(row.get(price_col), errors="coerce")
    below_120 = pd.notna(price_val) and price_val < 120
    fill2 = fill_top if ri < 10 else (fill_below if below_120 else (fill_alt if ri % 2 == 0 else fill_wht))
    font2 = bfont if ri < 10 else dfont
    for ci, val in enumerate(row, 1):
        c = ws2.cell(row=er, column=ci, value=val)
        c.fill = fill2; c.font = font2; c.border = BORDER
        cn = df.columns[ci - 1].lower()
        if "price" in cn and val is not None:
            c.number_format = '"$"#,##0.00'
        elif any(k in cn for k in ("sprd", "spread", "iv_")) and val is not None:
            c.number_format = '0.00"%"'
        elif any(k in cn for k in ("vol", "_oi", "open")) and val is not None:
            c.number_format = "#,##0"
        elif any(k in cn for k in ("score", "liq")) and val is not None:
            c.number_format = "0.0"
    ws2.row_dimensions[er].height = 15

# Legend note
note_row = len(df) + 4
nc = ws2.cell(row=note_row, column=1,
              value="🟧 Salmon rows = price below $120 (excluded from portfolio pipeline)")
nc.font = Font(italic=True, name="Calibri", size=9, color="B71C1C")
ws2.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)

ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
out = os.path.join(SCRIPT_DIR, f"liquid_above120_{ts}.xlsx")
wb.save(out)
print(f"Saved -> {out}")
print(f"  Sheet 1: {len(filtered)} tickers >= $120")
print(f"  Sheet 2: {len(df)} tickers total (pre-filter)")


