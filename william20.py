# -----------------------------
# William Gann Dates Excel Maker
# Fetch Nifty, Dow, Nasdaq from YFinance
# Years: 2023, 2024, 2025
# -----------------------------

import pandas as pd
import yfinance as yf

# -----------------------------
# INDEX SYMBOLS
# -----------------------------
symbols = {
    "Nifty": "^NSEI",
    "Dow": "^DJI",
    "Nasdaq": "^IXIC"
}

# -----------------------------
# GANN DATE WINDOWS
# -----------------------------
gann_ranges = [
    ("02-08", "02-10"),
    ("03-21", "03-23"),
    ("05-03", "05-07"),
    ("06-20", "06-25"),
    ("08-03", "08-08"),
    ("09-21", "09-24"),
    ("11-08", "11-11"),
    ("12-20", "12-24")
]

years = [2023, 2024, 2025]

# Expand all date ranges for each year
date_ranges = []
for year in years:
    for start, end in gann_ranges:
        s = pd.to_datetime(f"{year}-{start}")
        e = pd.to_datetime(f"{year}-{end}")
        date_ranges.append((s, e))

# -----------------------------
# FILTER FUNCTION
# -----------------------------
def filter_gann_dates(df):
    mask = pd.Series([False] * len(df), index=df.index)
    for start, end in date_ranges:
        mask = mask | ((df.index >= start) & (df.index <= end))
    return df[mask]

# -----------------------------
# CREATE EXCEL FILE
# -----------------------------
output_file = "gann_market_data.xlsx"
writer = pd.ExcelWriter(output_file, engine="openpyxl")

for name, symbol in symbols.items():
    print(f"Downloading {name} ({symbol}) ...")
    df = yf.download(symbol, start="2023-01-01", end="2025-12-31")

    if df.empty:
        print(f"⚠ No data found for {name}")
        continue

    df_gann = filter_gann_dates(df)
    df_gann["Gann Window"] = "Financial Crisis Window"

    df_gann.to_excel(writer, sheet_name=name)

writer.close()

print("\n✅ Excel file generated successfully:")
print(f"➡ {output_file}")
