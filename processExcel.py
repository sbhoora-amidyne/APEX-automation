import pandas as pd
from pathlib import Path

EXCEL = Path(__file__).with_name("test.xlsx")   # put the file next to the script

def load_rows(path, sheet=0):
    df = pd.read_excel(path, sheet_name=sheet, dtype=str).fillna("")
    df.columns = df.columns.str.strip()                   # tidy header names
    return df.to_dict(orient="records")                   # list of {column: value}

# rows = load_rows(EXCEL)
# print(rows)

# print("Columns:", list(rows[0].keys()) if rows else "none")

# for i, row in enumerate(rows, start=1):
#     print(i, row)

