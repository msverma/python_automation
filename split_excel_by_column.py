import pandas as pd
from pathlib import Path
import re  # use this libary to clean the file name with special characters

excel_path = r"D:\JN\Python_Test\raw_data.xlsx"   # your file location
output_folder = Path(r"D:\JN\Python_Test\split_files")   # destination folder where the split files will be saved
split_column = "category"                   #  write the column name you want to split the excel file by


df = pd.read_excel(excel_path) 
df.columns = df.columns.str.strip() # strip any leading or trailing spaces from column names
print(df.columns)
print(f"Total records: {len(df)}")
print(df[split_column].value_counts(dropna=False))

output_folder.mkdir(parents=True, exist_ok=True)
print(f"Files will be saved in: {output_folder.resolve()}")

# created = 0

# for value, group in df.groupby(split_column, dropna=False):
#     name = "Blank" if pd.isna(value) else str(value)
#     file_path = output_folder / f"{name}.xlsx"

#     group.to_excel(file_path, index=False)
#     print(f"Created: {file_path.name} ({len(group)} records)")
#     created += 1

# print(f"\nTotal files created: {created}")

 #fixed the issue of special characters in the file name by adding a function to clean the file name
def safe_filename(value):
    if pd.isna(value):
        return "Blank"
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value))  # invalid symbols
    name = name.strip().rstrip(". ")[:100]                    # limit long names
    return name or "Blank"

used_names = set()
created = 0

for value, group in df.groupby(split_column, dropna=False):
    base = safe_filename(value)
    name = base
    number = 2
    while name.lower() in used_names:    # don't overwrite a similar name
        name = f"{base}_{number}"
        number += 1
    used_names.add(name.lower())

    file_path = output_folder / f"{name}.xlsx"
    group.to_excel(file_path, index=False)
    print(f"Created: {file_path.name} ({len(group)} records)")
    created += 1

print(f"\nTotal files created: {created}")