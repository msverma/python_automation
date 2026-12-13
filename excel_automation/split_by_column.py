import re
import pandas as pd
from pathlib import Path

# ---------- SETTINGS: change these ----------
INPUT_FILE = Path(r"D:\JN\Monthly_Report\combined.csv")   # .csv or .xlsx
SPLIT_COLUMN = "Category"                                   # column to split by (Region, Salesperson, ...)
OUTPUT_FOLDER = Path(r"D:\JN\Monthly_Report\Split_Output")
OUTPUT_FORMAT = "xlsx"                                    # "xlsx" or "csv"
# --------------------------------------------

def safe_name(value) -> str:
    """Turn a value into a safe file name (removes \\ / : * ? " < > |)."""
    text = "Unknown" if pd.isna(value) or str(value).strip() == "" else str(value).strip()
    return re.sub(r'[\\/:*?"<>|]', "_", text)

# 1. Read the big file
if not INPUT_FILE.exists():
    raise SystemExit(f"File not found: {INPUT_FILE}")

print(f"Reading {INPUT_FILE.name} ...", end=" ")
if INPUT_FILE.suffix.lower() == ".csv":
    df = pd.read_csv(INPUT_FILE)
else:
    df = pd.read_excel(INPUT_FILE)
print(f"done ({len(df)} rows, {len(df.columns)} columns)")

# 2. Find the split column (ignores capital letters and extra spaces)
lookup = {c.strip().lower(): c for c in df.columns}
key = SPLIT_COLUMN.strip().lower()
if key not in lookup:
    raise SystemExit(f"Column '{SPLIT_COLUMN}' not found.\nAvailable columns: {list(df.columns)}")
col = lookup[key]

# 3. Split and save one file per value
OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
df["_key"] = df[col].map(safe_name)          # NaN/blank values go to "Unknown"
groups = list(df.groupby("_key"))
print(f"Found {len(groups)} unique values in '{col}'. Splitting...\n")

saved = 0
for i, (name, part) in enumerate(groups, start=1):
    out = OUTPUT_FOLDER / f"{name}.{OUTPUT_FORMAT}"
    part = part.drop(columns="_key")
    print(f"[{i}/{len(groups)}] {name}: {len(part)} rows ->", end=" ")
    try:
        if OUTPUT_FORMAT == "csv":
            part.to_csv(out, index=False)
        else:
            part.to_excel(out, index=False)
        print("saved")
        saved += 1
    except Exception as e:
        print(f"FAILED: {e}")

# 4. Check: rows in = rows out
total_out = sum(len(p) for _, p in groups)
print(f"\nFinished: {saved}/{len(groups)} files saved in {OUTPUT_FOLDER}")
print(f"Row check: {len(df)} rows in, {total_out} rows split ->", "OK" if len(df) == total_out else "MISMATCH")