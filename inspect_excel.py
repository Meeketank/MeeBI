import openpyxl
import pandas as pd
import json

excel_file = "debt_data.xlsx"
wb = openpyxl.load_workbook(excel_file, data_only=True)
print("Sheet Names:", wb.sheetnames)

info = {}

for sheet_name in wb.sheetnames:
    df = pd.read_excel(excel_file, sheet_name=sheet_name)
    info[sheet_name] = {
        "columns": [str(c).strip() for c in df.columns],
        "shape": list(df.shape),
        "head_sample": df.head(3).fillna("0").to_dict(orient="records")
    }

print("\n--- Summary ---")
for s, data in info.items():
    print(f"\nSheet: '{s}' (Rows: {data['shape'][0]}, Cols: {data['shape'][1]})")
    print("Columns:", data['columns'][:15], "..." if len(data['columns']) > 15 else "")

with open("excel_analysis.json", "w") as f:
    json.dump(info, f, indent=2, default=str)
print("Saved analysis to excel_analysis.json")
