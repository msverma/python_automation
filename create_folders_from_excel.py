

import pandas as pd
from pathlib import Path
import re

excel_path = r"D:\JN\Python_Test\data.xlsx"   # your file location
column_name = "Data"                    # your column header

df = pd.read_excel(excel_path, usecols=[column_name], dtype=str, sheet_name='Sheet1')
names = df[column_name].dropna().str.strip()
names = names[names != ""].unique().tolist()

print(f"Found {len(names)} names")

print(names)
destination = Path(r"D:\JN\Python_Test")   # your location
print(destination.resolve())
destination.mkdir(parents=True, exist_ok=True)
print(f"Folders will be created in: {destination.resolve()}")

# created = 0
# existing = 0

# for name in names:
#     folder = destination / name

#     if folder.exists():
#         print(f"Already exists: {name}")
#         existing += 1
#     else:
#         folder.mkdir()
#         print(f"Created: {name}")
#         created += 1

# print(f"\nCreated: {created}, already existed: {existing}")
RESERVED = {"CON", "PRN", "AUX", "NUL",
            *(f"COM{i}" for i in range(1, 10)),
            *(f"LPT{i}" for i in range(1, 10))}

def clean_name(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)   # invalid characters
    name = name.strip().rstrip(". ")                     # no trailing dots or spaces
    if name.split(".")[0].upper() in RESERVED:           # reserved Windows names
        name = f"_{name}"
    return name

created = existing = failed = 0

for original in names:
    name = clean_name(original)

    if not name:
        print(f"Skipped invalid name: {original!r}")
        failed += 1
        continue

    folder = destination / name
    try:
        folder.mkdir()
        print(f"Created: {name}")
        created += 1
    except FileExistsError:
        print(f"Already exists: {name}")
        existing += 1
    except OSError as error:
        print(f"Failed: {original!r} ({error})")
        failed += 1

print(f"\nCreated: {created}, already existed: {existing}, failed: {failed}")


