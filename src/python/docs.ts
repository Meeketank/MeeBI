// The Python reference shown next to the editor, and starter scripts.

export const PY_API_DOC = `# Python runs on this computer, with no internet.
# pandas, NumPy and SciPy are included.
#
# meebi.table("Sales")        a table as a pandas DataFrame
# meebi.set_table("Summary", df)   result on its own new sheet
#                              (running again replaces that sheet)
# meebi.tables()  meebi.sheets()   names
# meebi.sheet("Sales")        a sheet     meebi.active_sheet()
# meebi.add_sheet("Notes")    meebi.alert("Done")
#
# s = meebi.sheet("Sales")
# s.get_value("B2")           s.get_values("A1:C10")
# s.get_formula("C2")         s.to_frame()   (used range as DataFrame)
# s.set_value("B2", 42)       s.set_value("C2", "=A2*B2")
# s.set_values("E1", df)      (a DataFrame, list of rows or dict)
# s.enter("D2", "01-04-2025") (as if typed: dates, %, amounts)
# s.format("A1:C1", bold=True, fill="#dbeafe",
#          number_format="#,##0.00", align="center")
# s.clear("A2:C100")          s.sort_by("Amount", ascending=False)
# s.filter("Region", "eq", "North")   s.freeze(1)
# s.insert_rows(5, 2)         s.delete_columns("C")
# s.add_chart("A1:B13", "line", "Sales by month")
# s.last_row("A")             s.used_range()
#
# print() shows in the output. The last line's value is shown too.
# Reads see the workbook as it was when the script started.
# A whole run is one Undo step (Ctrl+Z).
#
# In a cell, as in Excel:  =PY("xl(""A1:C20"", headers=True)")
#   xl() reads a range (a DataFrame with pandas, else a list of rows),
#   the last line is the result and spills; #BUSY! while it runs,
#   #PYTHON! with the message when it fails.
# In a report, a Python visual draws \`dataset\` with matplotlib.`;

export const PY_SAMPLES: { name: string; code: string }[] = [
  {
    name: 'Totals by category (pandas)',
    code: `import pandas as pd

# change these to your own table and columns
df = meebi.table("Transactions")
summary = df.groupby("Category")["Revenue"].sum().sort_values(ascending=False)
meebi.set_table("Summary", summary)
summary`,
  },
  {
    name: 'Describe every number column',
    code: `import pandas as pd

name = meebi.tables()[0]
df = meebi.table(name)
stats = df.describe().T.round(2)
meebi.set_table(f"{name} stats", stats)
stats`,
  },
  {
    name: 'Monthly totals',
    code: `import pandas as pd

df = meebi.table("Transactions")
monthly = df.groupby(df["Date"].dt.to_period("M"))["Revenue"].sum()
meebi.set_table("Monthly", monthly)`,
  },
  {
    name: 'Correlation matrix (NumPy)',
    code: `import numpy as np
import pandas as pd

df = meebi.table(meebi.tables()[0])
numbers = df.select_dtypes("number")
meebi.set_table("Correlations", numbers.corr().round(3))`,
  },
  {
    name: 'Clean text in the active sheet',
    code: `s = meebi.active_sheet()
rows = s.get_values()
for r, row in enumerate(rows, start=1):
    for c, v in enumerate(row):
        if isinstance(v, str) and v != v.strip():
            col = chr(65 + c) if c < 26 else None
            if col:
                s.set_value(f"{col}{r}", " ".join(v.split()))
print("done")`,
  },
];
