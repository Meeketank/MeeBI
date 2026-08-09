import openpyxl
import json

wb = openpyxl.load_workbook('debt_data.xlsx', data_only=True)

for sheetname in wb.sheetnames:
    ws = wb[sheetname]
    print(f"\n================ SHEET: {sheetname} ================")
    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if r_idx > 10:
            break
        non_empty = [f"Col {c_idx+1}: {repr(val)}" for c_idx, val in enumerate(row) if val is not None]
        print(f"Row {r_idx} ({len(non_empty)} non-empty): {non_empty[:8]}")
