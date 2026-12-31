# this script merges all Excel files in a folder into one Excel file, while also logging any files that have different columns than the majority of files.
from pathlib import Path
import pandas as pd
import logging
from collections import Counter

# -------------find all Excel files in the input folder--------------

input_folder = Path(r"D:\JN\Monthly_Report")   # Local folder path where the Excel files are located

files = sorted(
    f for f in input_folder.glob("*.xlsx")
    if not f.name.startswith("~$")               # skip Excel's temporary files
)

print(f"Found {len(files)} files")
# for f in files:
#     print(f.name)


# read each Excel file and store its content in a list of DataFrames

frames = []

for f in files:
    df = pd.read_excel(f)
    df.columns = df.columns.astype(str).str.strip()
    df = df.dropna(how="all")          # remove completely empty rows
    df["SourceFile"] = f.name          # shows which file each row came from
    frames.append(df)
    print(f"{f.name}: {len(df)} rows, {len(df.columns) - 1} columns")


# check if any frames were added
    if not frames:
        raise ValueError("No Excel files to merge")

# # warn if any file has different columns
# expected = set(frames[0].columns)
# for f, frame in zip(files, frames):
#     different = expected.symmetric_difference(frame.columns)
#     if different:
#         print(f"Warning: {f.name} has different columns: {different}")

#--------------------creating log folder and setting up logging to a file----------------------

log_folder = Path(r"D:\JN\Python_Test\merged_output")   # same as your output folder
log_folder.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    filename=log_folder / "merge_log.log",
    filemode="w",                               # new log on each run
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO,
    force=True,
)

# every column found across all files
# the column layout used by most files is the standard
standard = Counter(frozenset(frame.columns) for frame in frames).most_common(1)[0][0]
problem_files = 0

for f, frame in zip(files, frames):
    missing = sorted(standard - set(frame.columns))
    different = sorted(set(frame.columns) - standard)

    if missing or different:
        logging.warning(f"{f.name} - missing: {missing}, different: {different}")
        problem_files += 1

if problem_files == 0:
    logging.info("All files have matching columns")

print(f"Files with column problems: {problem_files}")
print(f"Log saved in: {log_folder / 'merge_log.log'}")

merged = pd.concat(frames, ignore_index=True)

print(f"Total rows: {len(merged)}")
print(f"Total columns: {len(merged.columns)}")


# create output folder and save the merged DataFrame to a new Excel file

#output_folder = input_folder.parent / "merged_output"  # to create a new folder called "merged_output" in the parent directory of the input folder
output_folder = Path(r"D:\JN\Python_Test\merged_output")   # Custom output folder path where the merged Excel file will be saved
output_folder.mkdir(parents=True, exist_ok=True)
output_file = output_folder / "merged_data.xlsx"

if len(merged) > 1_048_575:
    raise ValueError("Too many rows for one Excel sheet")

merged.to_excel(output_file, index=False)
print(f"Saved {len(merged)} rows to: {output_file}")