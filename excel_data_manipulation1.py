# this script reads an Excel file, deletes records based on specified criteria, 
# converts column data types, adds calculated fields,
# and saves the result to a new Excel file.
# it delete records based on one or more columns value, 
# add calculation columns, change data types (text to number, number to text) and save the result to a new file


from pathlib import Path
import pandas as pd

# ===== SETTINGS: change these =====
excel_path = Path(r"D:\JN\Python_Test\raw_data.xlsx")  # your input file location
output_file = Path(r"D:\JN\Python_Test\manipulated_data.xlsx")  # your output file location

# deleted one after another, in this order (use [] to delete nothing)
delete_steps = [
    ("region", ["East"]),
    ("segment", ["Consumer"]),
    ("shipmode", ["Second Class"]),
]

# column data types (use [] if none)
text_columns = ["postalcode"]
integer_columns = ["quantity"]
float_columns = ["sales", "discount", "profit"]
date_columns = ["orderdate", "shipdate"]
# ==================================


def check_columns(df):
    needed = [*[column for column, _ in delete_steps], *text_columns, *integer_columns,
              *float_columns, *date_columns, "sales", "profit"]
    missing = [c for c in dict.fromkeys(needed) if c not in df.columns]
    if missing:
        raise ValueError(f"Columns not found: {missing}")


def delete_records(df):
    for number, (column, values) in enumerate(delete_steps, start=1):
        if pd.api.types.is_numeric_dtype(df[column]):
            mask = df[column].isin(values)
        else:
            wanted = [str(v).strip().lower() for v in values]
            mask = df[column].astype(str).str.strip().str.lower().isin(wanted)

        df = df[~mask]
        print(f"Step {number}: {column} {values} -> deleted {mask.sum()}, "
              f"remaining {len(df)}")
    return df.reset_index(drop=True)


def to_text(value):
    if pd.isna(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def report_failed(df, column, converted):
    failed = converted.isna() & df[column].notna()
    if failed.any():
        print(f"{column}: {failed.sum()} values could not be converted, "
              f"e.g. {df.loc[failed, column].head(3).tolist()}")


def to_number(df, column):
    values = df[column]
    if not pd.api.types.is_numeric_dtype(values):
        values = values.astype("string").str.replace(r"[,$₹\s]", "", regex=True)
    converted = pd.to_numeric(values, errors="coerce").astype("float64")
    report_failed(df, column, converted)
    return converted


def convert_types(df):
    for column in text_columns:
        df[column] = df[column].map(to_text)

    for column in integer_columns:
        converted = to_number(df, column)
        decimals = converted.notna() & (converted % 1 != 0)
        if decimals.any():
            raise ValueError(f"{column} has decimal values. Move it to float_columns.")
        df[column] = converted.astype("Int64")

    for column in float_columns:
        df[column] = to_number(df, column)

    for column in date_columns:
        converted = pd.to_datetime(df[column], errors="coerce",
                                   format="mixed", dayfirst=True)
        report_failed(df, column, converted)
        df[column] = converted
    return df


def add_calculations(df):
    for column in ["sales", "profit"]:
        df[column] = to_number(df, column)

    df["cost"] = (df["sales"] - df["profit"]).round(2)
    sales = df["sales"].where(df["sales"] != 0)   # avoid divide by zero
    df["profit_percent"] = (df["profit"] / sales * 100).round(2)
    return df


def main():
    if output_file.resolve() == excel_path.resolve():
        raise ValueError("Output file must be different from the input file")

    df = pd.read_excel(excel_path)
    df.columns = df.columns.astype(str).str.strip()
    print(f"Total records: {len(df)}")

# function calls
    check_columns(df)
    df = delete_records(df)
    df = convert_types(df)
    df = add_calculations(df)

    output_file.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(output_file, index=False)
    print(f"Saved {len(df)} records to: {output_file}")


if __name__ == "__main__":
    main()