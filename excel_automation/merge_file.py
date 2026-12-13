import pandas as pd
from pathlib import Path

folder = Path(r"D:\JN\Monthly_Report")
files = sorted(folder.glob("*.xlsx"))   # use "*.csv" for CSV files

if not files:
    raise SystemExit(f"No .xlsx files found in {folder}")

print(f"Found {len(files)} files. Starting...\n")

frames = []
for i, f in enumerate(files, start=1):
    print(f"[{i}/{len(files)}] Reading {f.name} ...", end=" ")
    try:
        part = pd.read_excel(f).assign(source_file=f.name)   # read_csv for CSV
        frames.append(part)
        print(f"done ({len(part)} rows)")
    except Exception as e:
        print(f"FAILED: {e}")

print("\nCombining...")
df = pd.concat(frames, ignore_index=True)

print("Saving combined.csv ...")
df.to_csv(folder / "combined.csv", index=False)

print(f"\nFinished: {len(frames)}/{len(files)} files combined, {len(df)} rows total")