import openpyxl
import json

wb = openpyxl.load_workbook('debt_data.xlsx', data_only=True)
data_out = {}

for sheetname in wb.sheetnames:
    ws = wb[sheetname]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        continue
    
    headers = [str(cell) if cell is not None else f"Column_{i+1}" for i, cell in enumerate(rows[0])]
    sample_rows = []
    for r in rows[1:6]:
        row_dict = {}
        for idx, val in enumerate(r):
            col_name = headers[idx] if idx < len(headers) else f"Column_{idx+1}"
            row_dict[col_name] = str(val) if val is not None else "0"
        sample_rows.append(row_dict)
    
    data_out[sheetname] = {
        "num_rows": len(rows),
        "num_cols": len(headers),
        "headers": headers,
        "sample": sample_rows
    }

with open("debt_structure.json", "w") as f:
    json.dump(data_out, f, indent=2)

print("Saved debt_structure.json successfully!")
