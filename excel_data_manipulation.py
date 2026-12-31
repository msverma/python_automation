# Read the file and check the columns (now)
# Filter by column by value and delete records based on one or more columns value
# Add calculation columns
# Change data types (text to number, number to text)
# Save the result to a new file

import pandas as pd
from pathlib import Path


excel_path = r"D:\JN\Python_Test\raw_data.xlsx"   # your input file location

df = pd.read_excel(excel_path)
df.columns = df.columns.astype(str).str.strip()

print(f"Total records: {len(df)}")
#print(df.dtypes)     # data type of each column
#print(df.head())

# column name : values to delete
delete_rules = {
    "region": ["East", "West"],
    "segment": ["Consumer"],
}
match_mode = "all"   # "all" = every column must match, "any" = one is enough

if match_mode not in ("all", "any"):
    raise ValueError('match_mode must be "all" or "any"')

masks = []
for column, values in delete_rules.items():
    if column not in df.columns:
        raise ValueError(f"Column not found: {column}")

    if pd.api.types.is_numeric_dtype(df[column]):
        mask = df[column].isin(values)
    else:
        wanted = [str(v).strip().lower() for v in values]
        mask = df[column].astype(str).str.strip().str.lower().isin(wanted)

    print(f"{column} {values}: {mask.sum()} records match")
    masks.append(mask)

if masks:
    combined = pd.concat(masks, axis=1)
    to_delete = combined.all(axis=1) if match_mode == "all" else combined.any(axis=1)

    df = df[~to_delete].reset_index(drop=True)
    print(f"Deleted: {to_delete.sum()}, remaining: {len(df)}")


#------------add cost and profit_percent field-------------------

    # make sure sales and profit are numbers
for column in ["sales", "profit"]:
    df[column] = pd.to_numeric(df[column], errors="coerce")

df["cost"] = (df["sales"] - df["profit"]).round(2)

# zero sales gives a blank instead of a divide-by-zero result
sales = df["sales"].where(df["sales"] != 0)
df["profit_percent"] = (df["profit"] / sales * 100).round(2)

#print(df[["sales", "profit", "cost", "profit_percent"]].head())
print(f"Added cost and profit_percent columns, total records: {len(df)}")
#----------------change data types----------------------

# put your column names here (use [] if none)
text_columns = ["postalcode"]
integer_columns = ["quantity"]  # whole numbers
float_columns = ["sales", "discount", "profit"]      # decimal numbers  
date_columns = ["orderdate", "shipdate"]


for column in text_columns + integer_columns + float_columns + date_columns:
    if column not in df.columns:
        raise ValueError(f"Column not found: {column}")

def to_text(value):
    if pd.isna(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))       # 42420.0 -> "42420"
    return str(value).strip()

def report_failed(column, converted):
    failed = converted.isna() & df[column].notna()
    if failed.any():
        print(f"{column}: {failed.sum()} values could not be converted, "
              f"e.g. {df.loc[failed, column].head(3).tolist()}")

for column in text_columns:
    df[column] = df[column].map(to_text)

def to_number(column):
    values = df[column]
    if not pd.api.types.is_numeric_dtype(values):
        values = values.astype("string").str.replace(r"[,$₹\s]", "", regex=True)
    converted = pd.to_numeric(values, errors="coerce").astype("float64")
    report_failed(column, converted)
    return converted

for column in integer_columns:
    converted = to_number(column)
    decimals = converted.notna() & (converted % 1 != 0)
    if decimals.any():
        raise ValueError(f"{column} has decimal values, "
                         f"e.g. {converted[decimals].head(3).tolist()}. "
                         "Move it to float_columns.")
    df[column] = converted.astype("Int64")

for column in float_columns:
    df[column] = to_number(column)

for column in date_columns:
    converted = pd.to_datetime(df[column], errors="coerce",
                               format="mixed", dayfirst=True)
    report_failed(column, converted)
    df[column] = converted

#print(df.dtypes)

# save the result to a new file

output_file = Path(r"D:\JN\Python_Test\manipulated_data.xlsx")   # destination your saved file location

if output_file.resolve() == Path(excel_path).resolve():
    raise ValueError("Output file must be different from the input file")

output_file.parent.mkdir(parents=True, exist_ok=True)
df.to_excel(output_file, index=False)

print(f"Saved {len(df)} records to: {output_file}")