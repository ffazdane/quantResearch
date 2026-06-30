"""
Trace why AMD is not in the calendar portfolio final list.
Checks each filtering stage.
"""
import os, glob
import openpyxl

OUTPUT_DIR = r"C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\Output Excel"
CANDS_PER_CLUSTER = 6
PICKS_PER_CLUSTER = 3

# ── 1. Check cluster file ─────────────────────────────────────────────────────
tmp_cl = os.path.join(OUTPUT_DIR, "_clusters_tmp.xlsx")
clust_files = sorted(glob.glob(os.path.join(OUTPUT_DIR, "correlation_clusters_*.xlsx")))
clust_file = tmp_cl if os.path.exists(tmp_cl) else (clust_files[-1] if clust_files else None)
if not clust_file:
    print("ERROR: no cluster file"); exit()

wb = openpyxl.load_workbook(clust_file, read_only=True, data_only=True)
cl_sheet = next((s for s in wb.sheetnames if "cluster" in s.lower()), wb.sheetnames[0])
ws = wb[cl_sheet]
rows = list(ws.values)
wb.close()
header = [str(c).strip() if c else "" for c in rows[1]]
print("Cluster file headers:", header)

# find ticker/cluster columns
tk_col_idx = next(i for i,h in enumerate(header) if "ticker" in h.lower())
cl_col_idx = next(i for i,h in enumerate(header) if "cluster" in h.lower())

amd_row = None
cluster_map = {}
for row in rows[2:]:
    if not row or row[tk_col_idx] is None: continue
    tkr = str(row[tk_col_idx]).strip().upper()
    cl  = int(row[cl_col_idx]) if row[cl_col_idx] else None
    if cl:
        cluster_map.setdefault(cl, []).append(tkr)
    if tkr == "AMD":
        amd_row = row
        amd_cluster = cl
        print(f"\n[STAGE 1 - CLUSTER FILE] AMD FOUND → Cluster {cl}")

if amd_row is None:
    print("\n[STAGE 1 - CLUSTER FILE] AMD NOT FOUND ← filtered before clustering")
    exit()

# ── 2. Check liq file ─────────────────────────────────────────────────────────
tmp_liq = os.path.join(OUTPUT_DIR, "_liq_tmp.xlsx")
liq_files = sorted(glob.glob(os.path.join(OUTPUT_DIR, "liquid_above120_*.xlsx")))
liq_src = tmp_liq if os.path.exists(tmp_liq) else (liq_files[-1] if liq_files else None)
if not liq_src:
    print("ERROR: no liq file"); exit()

wb2 = openpyxl.load_workbook(liq_src, read_only=True, data_only=True)
ws2 = wb2.active
rows2 = list(ws2.values)
wb2.close()
header2 = [str(c).strip() if c else "" for c in rows2[1]]
print("\nLiq file headers:", header2)

tk2_idx  = next(i for i,h in enumerate(header2) if "ticker" in h.lower())
liq_idx  = next((i for i,h in enumerate(header2) if "liq" in h.lower() or "score" in h.lower()), None)
pr_idx   = next((i for i,h in enumerate(header2) if "price" in h.lower()), None)

liq_map = {}
amd_in_liq = False
for row in rows2[2:]:
    if not row or row[tk2_idx] is None: continue
    tkr = str(row[tk2_idx]).strip().upper()
    liq = float(row[liq_idx]) if liq_idx is not None and row[liq_idx] else 0
    liq_map[tkr] = liq
    if tkr == "AMD":
        amd_in_liq = True
        price = row[pr_idx] if pr_idx else "N/A"
        print(f"[STAGE 2 - LIQ FILE] AMD FOUND → Liq Score={liq:.1f}, Price={price}")

if not amd_in_liq:
    print("\n[STAGE 2 - LIQ FILE] AMD NOT FOUND ← dropped by liquidity/price filter")
    exit()

# ── 3. Check candidate ranking per cluster ─────────────────────────────────────
members = cluster_map.get(amd_cluster, [])
ranked  = sorted(members, key=lambda t: -liq_map.get(t, 0))
print(f"\n[STAGE 3 - CANDIDATE SELECTION] Cluster {amd_cluster} has {len(members)} members:")
for i, t in enumerate(ranked):
    marker = " ← AMD" if t == "AMD" else ""
    selected = "✓ SELECTED" if i < CANDS_PER_CLUSTER else "✗ DROPPED (rank > 6)"
    print(f"  {i+1:2d}. {t:8s} liq={liq_map.get(t,0):.1f}  {selected}{marker}")

amd_rank = ranked.index("AMD") + 1
if amd_rank > CANDS_PER_CLUSTER:
    print(f"\n→ AMD DROPPED AT STAGE 3: Ranked #{amd_rank} in cluster {amd_cluster}, only top {CANDS_PER_CLUSTER} fetched")
    exit()

print(f"\n→ AMD passes stage 3 (rank #{amd_rank}), should have been fetched for option chain")

# ── 4. Check calendar portfolio Excel ─────────────────────────────────────────
port_files = sorted(glob.glob(os.path.join(OUTPUT_DIR, "Calendar_Portfolio_*.xlsx")))
if port_files:
    wb3 = openpyxl.load_workbook(port_files[-1], read_only=True, data_only=True)
    for shname in ["All Candidates", wb3.sheetnames[1] if len(wb3.sheetnames) > 1 else None]:
        if shname and shname in wb3.sheetnames:
            ws3 = wb3[shname]
            rows3 = list(ws3.values)
            header3 = [str(c).strip() if c else "" for c in rows3[1]]
            tk3_idx = next((i for i,h in enumerate(header3) if "ticker" in h.lower()), None)
            if tk3_idx is None: continue
            amd_candidates = [r for r in rows3[2:] if r and r[tk3_idx] == "AMD"]
            if amd_candidates:
                print(f"\n[STAGE 4 - ALL CANDIDATES sheet] AMD row: {amd_candidates[0]}")
            else:
                print(f"\n[STAGE 4 - ALL CANDIDATES sheet] AMD NOT in '{shname}' → option chain fetch failed or calendar_metrics returned None")
    wb3.close()
