import openpyxl

wb = openpyxl.load_workbook('files/source.xlsx', read_only=True)
sheet = wb.active

header = [cell.value for cell in sheet[1]]
try:
    lncel_col_idx = header.index("LNCEL name")
    
    unique_names = set()
    for i, row in enumerate(sheet.iter_rows(min_row=2, values_only=True)):
        name = row[lncel_col_idx]
        if name:
            unique_names.add(name)
            
    print(f"Total unique names: {len(unique_names)}")
    # Print 10 names that don't match the _Lxx_ pattern
    not_matching = [name for name in unique_names if '_L' not in name]
    print(f"Names without _Lxx_ pattern ({len(not_matching)}):")
    for name in not_matching[:20]:
        print(name)
except Exception as e:
    print(e)
