import openpyxl
import json
import os

def clean_val(val):
    if val is None:
        return 0
    if isinstance(val, (int, float)):
        return val
    s = str(val).strip()
    if s == "" or s == "-" or s.lower() == "n/a" or s.lower() == "null" or s.lower() == "none":
        return 0
    # Try parsing number
    try:
        if "." in s:
            return float(s)
        return int(s)
    except ValueError:
        return s

def parse_sheet_with_header_detection(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    
    # Find row with maximum non-empty cells to use as header row
    best_header_idx = 0
    max_non_empty = 0
    
    for idx, r in enumerate(rows[:15]):
        non_empty = sum(1 for c in r if c is not None and str(c).strip() != "")
        if non_empty > max_non_empty:
            max_non_empty = non_empty
            best_header_idx = idx
            
    header_row = rows[best_header_idx]
    headers = []
    seen = {}
    for i, cell in enumerate(header_row):
        val = str(cell).strip() if cell is not None and str(cell).strip() != "" else f"Column_{i+1}"
        if val in seen:
            seen[val] += 1
            headers.append(f"{val}_{seen[val]}")
        else:
            seen[val] = 1
            headers.append(val)
            
    data_rows = []
    for r in rows[best_header_idx + 1:]:
        # Skip completely empty rows
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        row_dict = {}
        for idx, cell in enumerate(r):
            if idx < len(headers):
                row_dict[headers[idx]] = clean_val(cell)
        data_rows.append(row_dict)
        
    return headers, data_rows

wb = openpyxl.load_workbook('debt_data.xlsx', data_only=True)

out = {}
for sheetname in wb.sheetnames:
    ws = wb[sheetname]
    headers, rows = parse_sheet_with_header_detection(ws)
    out[sheetname] = {
        "headers": headers,
        "rows": rows
    }

os.makedirs("src/data", exist_ok=True)
with open("src/data/initialDebtData.json", "w") as f:
    json.dump(out, f, indent=2, default=str)

print("Generated src/data/initialDebtData.json successfully!")
print(f"Master rows: {len(out.get('Master', {}).get('rows', []))}")
print(f"Inputs rows: {len(out.get('Inputs', {}).get('rows', []))}")
print(f"Repayment rows: {len(out.get('Repayment', {}).get('rows', []))}")
