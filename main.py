import pandas as pd
import os

filepaths = os.listdir("invoices")
print(filepaths)

for path in filepaths:
    print(path)
    df = pd.read_excel(f"invoices/{path}", sheet_name="Sheet 1")
    print(df.head())
