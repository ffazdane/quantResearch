import openpyxl, shutil, os, tempfile
src = r'C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\Output Excel\Research_20260606_0859.xlsx'
tmp = os.path.join(tempfile.gettempdir(), 'research_tmp2.xlsx')
shutil.copy2(src, tmp)
wb = openpyxl.load_workbook(tmp, data_only=True)

for sh in wb.sheetnames:
    ws = wb[sh]
    print(f'\n=== {sh} (all {ws.max_row} rows) ===')
    colors_seen = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if cell.fill and cell.fill.fgColor:
                clr = cell.fill.fgColor.rgb
                if clr and clr not in ('00000000','FFFFFFFF','FF000000',''):
                    row_vals = [ws.cell(row=cell.row, column=c).value for c in range(1,5)]
                    key = clr
                    if key not in colors_seen:
                        colors_seen[key] = (cell.row, str(row_vals))
    for clr, (r, sample) in sorted(colors_seen.items()):
        print(f'  #{clr}  row {r}  {sample}')
