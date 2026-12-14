#purpose: cleans a csv/xlsx file (or all files in a folder) according to the rules below, and saves a cleaned file + rejected rows

import re # for regular expressions
import pandas as pd
from pathlib import Path

# =====================  SETTINGS: change these  =====================
#INPUT_PATH    = Path(r"D:\JN\Monthly_Report\combined.csv")  # one file OR a folder (cleans every csv/xlsx in it)
INPUT_PATH    = Path(r"D:\JN\Monthly_Report")  # a folder (cleans every csv/xlsx in it)
FILE_TYPES    = [".xlsx"]       # when INPUT_PATH is a folder, only these file types are read (e.g. [".xlsx", ".csv"])

OUTPUT_FOLDER = Path(r"D:\JN\Monthly_Report\output_folder") # cleaned/rejected files go here
OUTPUT_FORMAT = "xlsx"          # "xlsx" or "csv"
HEADER_ROW    = 0               # row number of the headers (0 = first row; use 2 if headers start on row 3)

# Column names: write them in any style ("Order Date", "order_date" both work)
RENAME_MAP      = {}                          # e.g. {"Sales Amt": "sales"}
DATE_COLUMNS    = ["Order Date","orderdate","shipdate"] # these columns are parsed as dates
DAY_FIRST       = True                        # True for 02/03/2025 = 2 March (India/UK); False = US style
DATE_FORMAT_OUT = "%Y-%m-%d"
NUMBER_COLUMNS  = ["Sales","Quantity","Discount","profit"]                   # strips currency symbols/commas: "Rs 1,200" -> 1200
TEXT_COLUMNS    = ["Region", "Salesperson","customername","category","sub_category"]   # trims spaces and fixes capitalisation
TEXT_CASE       = "title"                     # "title", "upper", "lower" or None
#DUPLICATE_COLUMNS = ["Order ID","orderid"]              # rows with the same value here are duplicates; None = whole row
DUPLICATE_COLUMNS = None             # rows with the same value here are duplicates; None = whole row

DROP_IF_MISSING = ["Order ID","orderid"]                # rows missing these go to the rejected file
FILL_MISSING    = {"Region": "Unknown", "Sales": 0, "Quantity": 1}  # fill missing values with these defaults   

NON_NEGATIVE    = ["Sales","sales"]                   # negative values -> rejected file
ALLOWED_VALUES  = {}      # e.g. {"Region": ["North", "South", "East", "West"]}
# ====================================================================    
#ALLOWED_VALUES  = {"Region":   ["North", "South", "East", "West"],"Category": ["Electronics", "Clothing", "Grocery", "Furniture"],}                          # e.g. {"Region": ["North", "South", "East", "West"]}
# ====================================================================

NA_TEXT = {"", "nan", "none", "null", "n/a", "na", "-", "--", "#n/a"}

def norm(name):
    """'Order Date ' -> 'order_date'"""
    return re.sub(r"[^0-9a-z]+", "_", str(name).strip().lower()).strip("_")

def clean_text(v):
    if not isinstance(v, str):
        return v
    v = re.sub(r"\s+", " ", v).strip()
    return float("nan") if v.lower() in NA_TEXT else v

def fix_case(v):
    if not isinstance(v, str) or not TEXT_CASE:
        return v
    return {"title": v.title, "upper": v.upper, "lower": v.lower}[TEXT_CASE]()

def to_number(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    if not isinstance(v, str):
        return float("nan")
    s = v.strip()
    negative = (s.startswith("(") and s.endswith(")")) or s.startswith("-")
    s = re.sub(r"[^0-9.]", "", s)
    try:
        return -float(s) if negative else float(s)
    except ValueError:
        return float("nan")

def parse_dates(s):
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    num = pd.to_numeric(s, errors="coerce")
    serial = num.between(20000, 80000)                       # Excel serial dates like 45678
    from_serial = pd.to_datetime(num.where(serial), unit="D", origin="1899-12-30")
    text_only = s.where(num.isna())                          # only real text goes to the text parser
    iso = text_only.astype(str).str.match(r"^\s*\d{4}[-/.]\d{1,2}[-/.]\d{1,2}")   # 2025-03-05 is always year-month-day
    from_iso = pd.to_datetime(text_only.where(iso), dayfirst=False, errors="coerce", format="mixed")
    from_other = pd.to_datetime(text_only.where(~iso), dayfirst=DAY_FIRST, errors="coerce", format="mixed")
    return from_serial.combine_first(from_iso).combine_first(from_other)

def excel_date_format(fmt):
    for a, b in [("%Y", "yyyy"), ("%y", "yy"), ("%B", "mmmm"), ("%b", "mmm"), ("%m", "mm"), ("%d", "dd")]:
        fmt = fmt.replace(a, b)
    return fmt

def save(df, path, date_cols):
    if OUTPUT_FORMAT == "csv":
        out = df.copy()
        for c in date_cols:
            out[c] = out[c].dt.strftime(DATE_FORMAT_OUT)
        out.to_csv(path, index=False, encoding="utf-8-sig")
        return
    from openpyxl.styles import Font
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="Data")
        ws = w.sheets["Data"]
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for i, col in enumerate(ws.columns, start=1):
            width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:500])
            ws.column_dimensions[col[0].column_letter].width = min(width + 2, 50)
            if df.columns[i - 1] in date_cols:
                for c in col[1:]:
                    c.number_format = excel_date_format(DATE_FORMAT_OUT)

def clean_file(path):
    LOG = []
    def log(msg=""):
        print(msg)
        LOG.append(msg)

    def existing(cols, df, what):
        found = []
        for c in cols:
            if norm(c) in df.columns:
                found.append(norm(c))
            else:
                log(f"  WARNING: column '{c}' ({what}) not found - skipped")
        return found

    log(f"=== Cleaning {path.name} ===")
    df = pd.read_csv(path, header=HEADER_ROW) if path.suffix.lower() == ".csv" else pd.read_excel(path, header=HEADER_ROW)
    rows_in = len(df)
    log(f"Read {rows_in} rows, {len(df.columns)} columns")

    # 1. Column names
    names, seen = [], {}
    rename = {norm(k): norm(v) for k, v in RENAME_MAP.items()}
    for c in df.columns:
        n = norm(c) or "column"
        n = rename.get(n, n)
        seen[n] = seen.get(n, 0) + 1
        names.append(n if seen[n] == 1 else f"{n}_{seen[n]}")
    df.columns = names
    log("Column names standardised: " + ", ".join(names))

    # 2. Text: trim spaces, turn 'N/A', '-', blanks into real blanks
    for c in df.columns:
        if df[c].dtype == object or pd.api.types.is_string_dtype(df[c]):
            df[c] = df[c].map(clean_text)
    for c in existing(TEXT_COLUMNS, df, "text"):
        df[c] = df[c].map(fix_case)

    # 3. Numbers
    for c in existing(NUMBER_COLUMNS, df, "number"):
        before = df[c].notna()
        df[c] = df[c].map(to_number).astype(float)
        bad = (before & df[c].isna()).sum()
        if df[c].dropna().mod(1).eq(0).all():
            df[c] = df[c].astype("Int64")
        log(f"Numbers cleaned in '{c}'" + (f" - {bad} value(s) could not be read and were blanked" if bad else ""))

    # 4. Dates
    date_cols = existing(DATE_COLUMNS, df, "date")
    for c in date_cols:
        original = df[c]
        df[c] = parse_dates(original)
        bad = original.notna() & df[c].isna()
        msg = f"Dates cleaned in '{c}'"
        if bad.any():
            msg += f" - {bad.sum()} value(s) not recognised and blanked, e.g. {list(original[bad].astype(str).head(3))}"
        log(msg)

    # 5. Duplicates
    subset = existing(DUPLICATE_COLUMNS, df, "duplicates") if DUPLICATE_COLUMNS else None
    dup = df.duplicated(subset=subset or None, keep="first")
    df = df[~dup]
    log(f"Duplicates removed: {int(dup.sum())}" + (f" (by {subset})" if subset else " (whole row)"))

    # 6. Missing values
    missing = df.isna().sum()
    missing = missing[missing > 0]
    log("Missing values before fixing: " + (", ".join(f"{k}={v}" for k, v in missing.items()) or "none"))
    rejected = []
    for c in existing(DROP_IF_MISSING, df, "required"):
        m = df[c].isna()
        if m.any():
            rejected.append(df[m].assign(reject_reason=f"missing {c}"))
            df = df[~m]
    for c, value in FILL_MISSING.items():
        if norm(c) in df.columns:
            df[norm(c)] = df[norm(c)].fillna(value)
        else:
            log(f"  WARNING: column '{c}' (fill) not found - skipped")

    # 7. Validation rules
    for c in existing(NON_NEGATIVE, df, "non-negative"):
        m = df[c] < 0
        if m.any():
            rejected.append(df[m].assign(reject_reason=f"negative {c}"))
            df = df[~m]
    for c, allowed in ALLOWED_VALUES.items():
        if norm(c) in df.columns:
            m = df[norm(c)].notna() & ~df[norm(c)].isin(allowed)
            if m.any():
                rejected.append(df[m].assign(reject_reason=f"{norm(c)} not in allowed list"))
                df = df[~m]

    # 8. Save
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
    ext = "csv" if OUTPUT_FORMAT == "csv" else "xlsx"
    clean_path = OUTPUT_FOLDER / f"cleaned_{path.stem}.{ext}"
    save(df.reset_index(drop=True), clean_path, date_cols)
    n_rej = 0
    if rejected:
        rej = pd.concat(rejected, ignore_index=True)
        n_rej = len(rej)
        save(rej, OUTPUT_FOLDER / f"rejected_{path.stem}.{ext}", date_cols)
        log("Rejected rows by reason: " + ", ".join(f"{k}={v}" for k, v in rej["reject_reason"].value_counts().items()))

    log("\n--- SUMMARY ---")
    log(f"Rows in:        {rows_in}")
    log(f"Duplicates:     -{int(dup.sum())}")
    log(f"Rejected:       -{n_rej}  (saved in rejected_{path.stem}.{ext})" if n_rej else "Rejected:       0")
    log(f"Rows out:       {len(df)}  (saved in {clean_path.name})")
    check = rows_in - int(dup.sum()) - n_rej == len(df)
    log("Row check:      " + ("OK" if check else "MISMATCH"))
    (OUTPUT_FOLDER / f"{path.stem}_cleaning_log.txt").write_text("\n".join(LOG), encoding="utf-8")
    log(f"Log saved:      {path.stem}_cleaning_log.txt\n")

def main():
    if INPUT_PATH.is_dir():
        files = [f for f in sorted(INPUT_PATH.iterdir())
                 if f.suffix.lower() in FILE_TYPES
                 and not f.name.startswith(("cleaned_", "rejected_", "~$"))]
    elif INPUT_PATH.exists():
        files = [INPUT_PATH]
    else:
        raise SystemExit(f"Not found: {INPUT_PATH}")
    if not files:
        raise SystemExit(f"No {FILE_TYPES} files found in {INPUT_PATH}")
    print(f"Found {len(files)} file(s) to clean\n")
    for i, f in enumerate(files, start=1):
        print(f"[{i}/{len(files)}]")
        try:
            clean_file(f)
        except Exception as e:
            print(f"FAILED on {f.name}: {e}\n")

if __name__ == "__main__":
    main()