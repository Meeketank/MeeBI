import openpyxl
import json

wb = openpyxl.load_workbook('debt_data.xlsx', data_only=True)

# Master
ws_m = wb['Master']
master_headers = [str(cell.value).strip() if cell.value is not None else f"Unnamed_{i+1}" for i, cell in enumerate(ws_m[7])]
print("Master Headers count:", len(master_headers))
print("Master Headers:", master_headers)

# Inputs
ws_i = wb['Inputs']
input_headers = [str(cell.value).strip() if cell.value is not None else f"Unnamed_{i+1}" for i, cell in enumerate(ws_i[3]) if cell.value is not None]
print("\nInputs Headers count:", len(input_headers))
print("Inputs Headers:", input_headers)

# Repayment
ws_r = wb['Repayment']
repay_headers = [str(cell.value).strip() if cell.value is not None else f"Unnamed_{i+1}" for i, cell in enumerate(ws_r[7])]
print("\nRepayment Headers count:", len(repay_headers))
print("Repayment Headers first 20:", repay_headers[:20])
print("Repayment Headers last 20:", repay_headers[-20:])

# Check for date columns in Repayment
repay_date_cols = repay_headers[repay_headers.index("Till Current Period Repayment"):] if "Till Current Period Repayment" in repay_headers else repay_headers[90:]
print("Repayment schedule columns count:", len(repay_date_cols))
print("Sample Repayment schedule columns:", repay_date_cols[:15])
