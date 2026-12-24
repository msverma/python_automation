"""
Automated Sales Report Pipeline (single-file version)

Steps:
  1. Connect & explore : look at tables, columns, sample rows      <- DONE
  2. Extract           : run SQL query into a pandas DataFrame      <- DONE
  3. Clean             : fix duplicates, nulls, text, dates         <- DONE
  4. Analyse           : build one table per report sheet           <- DONE
  5. Excel             : write sheets + charts                      <- DONE
  6. Email             : send report through Gmail                  <- DONE
  7. Schedule          : run automatically
"""
import os
import smtplib
import sqlite3
import ssl
from datetime import date
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

ENV_PATH = Path(__file__).resolve().parent / ".env"   # .env must sit next to this script
load_dotenv(ENV_PATH)      # reads GMAIL_ADDRESS / GMAIL_APP_PASSWORD

# ------------------------------------------------------------------ CONFIG
DB_PATH = "store.db"      # keep this file in the same folder as this script

pd.set_option("display.width", 200)
pd.set_option("display.max_columns", None)


# ------------------------------------------------- STEP 1: CONNECT & EXPLORE
def get_connection(db_path=DB_PATH):
    """Open the SQLite database (fails clearly if the file is missing)."""
    if not Path(db_path).exists():
        raise FileNotFoundError(
            f"'{db_path}' not found. Put it next to this script "
            f"or give the full path. Current folder: {Path.cwd()}"
        )
    return sqlite3.connect(db_path)


def explore_database(db_path=DB_PATH, sample_rows=5):
    """Print every table with its row count, columns, types and sample rows."""
    conn = get_connection(db_path)
    tables = pd.read_sql(
        "SELECT name FROM sqlite_master "
        "WHERE type = 'table' AND name NOT LIKE 'sqlite_%'", conn
    )["name"].tolist()
    print(f"Database: {db_path}")
    print(f"Tables found: {tables}\n")

    for table in tables:
        count = conn.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0]
        print("=" * 70)
        print(f"TABLE: {table}   ({count} rows)")
        print("=" * 70)
        columns = pd.read_sql(f'PRAGMA table_info("{table}")', conn)
        print(columns[["name", "type"]].to_string(index=False), "\n")
        print(f"First {sample_rows} rows:")
        print(pd.read_sql(f'SELECT * FROM "{table}" LIMIT {sample_rows}', conn), "\n")
    conn.close()


# --------------------------------------------------------------- STEP 2: EXTRACT
# Aliases give clean snake_case names (note: "sub category" has a space, so it
# must be wrapped in double quotes in SQL).
SALES_QUERY = """
SELECT
    rowid            AS row_id,
    orderid          AS order_id,
    orderdate        AS order_date,
    shipdate         AS ship_date,
    shipmode         AS ship_mode,
    customerid       AS customer_id,
    customername     AS customer_name,
    segment,
    country,
    city,
    state,
    postalcode       AS postal_code,
    region,
    productid        AS product_id,
    category,
    "sub category"   AS sub_category,
    productname      AS product_name,
    sales,
    quantity,
    discount,
    profit
FROM sales
"""


def extract_data(db_path=DB_PATH, query=SALES_QUERY):
    """Run the SQL query and return the result as a pandas DataFrame."""
    conn = get_connection(db_path)
    df = pd.read_sql(query, conn)
    conn.close()
    return df


def inspect_data(df):
    """Print a data-quality profile so we know exactly what to fix in Step 3."""
    print(f"Rows: {len(df)}   Columns: {df.shape[1]}\n")

    print("Column types:")
    print(df.dtypes.to_string(), "\n")

    nulls = df.isnull().sum()
    print("Missing values per column:")
    print(nulls[nulls > 0].to_string() if nulls.any() else "None", "\n")

    dup_cols = [c for c in df.columns if c != "row_id"]
    print("Fully duplicate rows (ignoring row_id):", df.duplicated(subset=dup_cols).sum(), "\n")

    # --- date checks (dates are stored as text, so convert to test them)
    order = pd.to_datetime(df["order_date"], errors="coerce")
    ship = pd.to_datetime(df["ship_date"], errors="coerce")
    print("Order date range:", order.min().date(), "to", order.max().date())
    print("Ship  date range:", ship.min().date(), "to", ship.max().date())
    print("Unreadable dates: order =", order.isna().sum(), " ship =", ship.isna().sum())
    bad = (ship < order).sum()
    print(f"Rows where ship_date is BEFORE order_date: {bad} "
          f"({bad / len(df):.1%})   <- should be 0\n")
    print("Order dates with day <= 12 (could be swapped):",
          (order.dt.day <= 12).sum(), "\n")

    # --- text columns: look for case / spacing problems
    for col in ["segment", "region", "category", "ship_mode"]:
        print(f"{col}: {sorted(df[col].dropna().unique())}")

    print("\nNumeric summary:")
    print(df[["sales", "quantity", "discount", "profit"]].describe().round(2))


# ----------------------------------------------------------------- STEP 3: CLEAN
CATEGORY_COLS = ["ship_mode", "segment", "country", "region", "category", "sub_category"]
FREE_TEXT_COLS = ["order_id", "customer_id", "customer_name", "city", "state",
                  "product_id", "product_name"]
NUMBER_COLS = ["sales", "quantity", "discount", "profit"]


def swap_day_month(dates):
    """Swap month and day for every date whose day number is <= 12."""
    swap = dates.dt.day <= 12
    fixed = dates.copy()
    parts = pd.DataFrame({"year": dates.dt.year,
                          "month": dates.dt.day,
                          "day": dates.dt.month})
    fixed[swap] = pd.to_datetime(parts[swap], errors="coerce")
    return fixed


def clean_data(raw):
    """Clean the extracted data. Returns (clean_df, log_of_changes)."""
    df = raw.copy()
    log = []

    def note(step, rows, detail=""):
        log.append({"step": step, "rows_affected": int(rows), "detail": detail})

    # 1. Text: trim spaces, collapse double spaces, Title Case for category columns
    changed = 0
    for col in CATEGORY_COLS + FREE_TEXT_COLS:
        before = df[col].astype("string")
        after = before.str.strip().str.replace(r"\s+", " ", regex=True)
        if col in CATEGORY_COLS:
            after = after.str.title()
        changed += int((before != after).fillna(False).sum())
        df[col] = after
    note("Text cleanup (spaces / letter case)", changed)

    # 2. Data types
    for col in ["order_date", "ship_date"]:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    for col in NUMBER_COLS:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    # postal codes are labels, not numbers: keep leading zeros (e.g. 02138)
    df["postal_code"] = (df["postal_code"].astype("string")
                         .str.replace(r"\.0$", "", regex=True).str.zfill(5))
    note("Converted dates, numbers and postal codes to proper types", 0)

    # 3. Missing values
    must_have = ["order_id", "order_date", "ship_date", "sales", "quantity"]
    missing_mask = df[must_have].isnull().any(axis=1)
    note("Dropped rows missing order id / dates / sales / quantity", missing_mask.sum())
    df = df[~missing_mask]
    text_cols = CATEGORY_COLS + ["customer_name", "city", "state", "product_name"]
    filled = int(df[text_cols].isnull().sum().sum())
    df[text_cols] = df[text_cols].fillna("Unknown")
    note("Filled missing text values with 'Unknown'", filled)
    df["profit"] = df["profit"].fillna(0)
    df["discount"] = df["discount"].fillna(0)

    # 4. Duplicates (identical in every column except row_id)
    dup_mask = df.duplicated(subset=[c for c in df.columns if c != "row_id"])
    note("Removed duplicate rows", dup_mask.sum())
    df = df[~dup_mask]

    # 5. Impossible values
    bad = (df["sales"] <= 0) | (df["quantity"] <= 0) | (~df["discount"].between(0, 1))
    note("Removed rows with sales<=0, quantity<=0 or discount outside 0-1", bad.sum())
    df = df[~bad]

    # 6. Swapped dates: only fix if the data proves it (ship date before order date)
    before_bad = int((df["ship_date"] < df["order_date"]).sum())
    new_order = swap_day_month(df["order_date"])
    new_ship = swap_day_month(df["ship_date"])
    after_bad = int((new_ship < new_order).sum())
    if after_bad < before_bad:
        moved = int(((new_order != df["order_date"]) | (new_ship != df["ship_date"])).sum())
        df["order_date"], df["ship_date"] = new_order, new_ship
        note("Fixed swapped day/month in dates", moved,
             f"ship-before-order rows: {before_bad} -> {after_bad}")
    else:
        note("Date check: no swapped dates fixed", 0,
             f"ship-before-order rows: {before_bad}")
    leftover = df["ship_date"] < df["order_date"]
    if leftover.any():
        note("Removed rows where ship date is still before order date", leftover.sum())
        df = df[~leftover]

    # 7. Helper columns used by the analysis sheets
    df["year"] = df["order_date"].dt.year
    df["quarter"] = df["order_date"].dt.quarter
    df["month"] = df["order_date"].dt.month
    df["month_name"] = df["order_date"].dt.strftime("%b")
    df["year_month"] = df["order_date"].dt.strftime("%Y-%m")
    df["shipping_days"] = (df["ship_date"] - df["order_date"]).dt.days
    df["profit_margin_pct"] = (df["profit"] / df["sales"] * 100).round(2)

    df = df.sort_values(["order_date", "order_id"]).reset_index(drop=True)
    note("Final clean rows", len(df), f"(started with {len(raw)})")
    return df, log


def print_cleaning_report(log):
    print("\nCLEANING REPORT")
    print("-" * 70)
    for item in log:
        extra = f"  [{item['detail']}]" if item["detail"] else ""
        print(f"{item['step']:<62} {item['rows_affected']:>6}{extra}")


# --------------------------------------------------------------- STEP 4: ANALYSE
def summarize(df, by):
    """Standard business metrics for any grouping (region, segment, category...)."""
    out = (df.groupby(by)
             .agg(orders=("order_id", "nunique"),
                  quantity=("quantity", "sum"),
                  sales=("sales", "sum"),
                  profit=("profit", "sum"),
                  avg_discount_pct=("discount", lambda x: x.mean() * 100))
             .reset_index())
    out["profit_margin_pct"] = out["profit"] / out["sales"] * 100
    out["sales_share_pct"] = out["sales"] / out["sales"].sum() * 100
    return out.sort_values("sales", ascending=False).round(2).reset_index(drop=True)


def build_analysis(df, cleaning_log):
    """Return {sheet name: DataFrame}. Step 5 writes each one as an Excel sheet."""
    sheets = {}

    # 1. Summary: headline numbers
    kpis = [
        ("Total sales", round(df["sales"].sum(), 2)),
        ("Total profit", round(df["profit"].sum(), 2)),
        ("Profit margin (%)", round(df["profit"].sum() / df["sales"].sum() * 100, 2)),
        ("Total orders", df["order_id"].nunique()),
        ("Total customers", df["customer_id"].nunique()),
        ("Units sold", int(df["quantity"].sum())),
        ("Average order value", round(df["sales"].sum() / df["order_id"].nunique(), 2)),
        ("Average shipping days", round(df["shipping_days"].mean(), 1)),
        ("Data from", df["order_date"].min().strftime("%d %b %Y")),
        ("Data to", df["order_date"].max().strftime("%d %b %Y")),
    ]
    sheets["Summary"] = pd.DataFrame(kpis, columns=["Metric", "Value"])

    # 2. Monthly trend with month-over-month growth
    monthly = (df.groupby("year_month")
                 .agg(orders=("order_id", "nunique"), sales=("sales", "sum"),
                      profit=("profit", "sum"))
                 .reset_index())
    monthly["sales_growth_pct"] = monthly["sales"].pct_change() * 100
    sheets["Monthly Trend"] = monthly.round(2)

    # 3-4. Category and sub-category
    sheets["Category"] = summarize(df, "category")
    sheets["Sub Category"] = summarize(df, ["category", "sub_category"])

    # 5-6. Region and segment
    sheets["Region"] = summarize(df, "region")
    sheets["Segment"] = summarize(df, "segment")

    # 7. Top 10 customers
    top_customers = (df.groupby(["customer_id", "customer_name"])
                       .agg(orders=("order_id", "nunique"), sales=("sales", "sum"),
                            profit=("profit", "sum"))
                       .reset_index()
                       .sort_values("sales", ascending=False).head(10))
    sheets["Top Customers"] = top_customers.round(2).reset_index(drop=True)

    # 8. Top 10 products
    top_products = (df.groupby(["product_name", "category"])
                      .agg(quantity=("quantity", "sum"), sales=("sales", "sum"),
                           profit=("profit", "sum"))
                      .reset_index()
                      .sort_values("sales", ascending=False).head(10))
    sheets["Top Products"] = top_products.round(2).reset_index(drop=True)

    # 9. Data quality: the cleaning report
    quality = pd.DataFrame(cleaning_log).rename(columns={
        "step": "Cleaning step", "rows_affected": "Rows affected", "detail": "Details"})
    sheets["Data Quality"] = quality

    return sheets


# ------------------------------------------------------------------ STEP 5: EXCEL
REPORT_DIR = Path("reports")
HEADER_COLOR = "#1F3864"
COLORS = ["#2E75B6", "#ED7D31", "#70AD47", "#FFC000", "#7030A0", "#A5A5A5"]

# Which charts go on which sheet: (type, category columns, value columns, title)
CHARTS = {
    "Monthly Trend": [
        ("line", ["year_month"], ["sales", "profit"], "Monthly Sales & Profit"),
        ("column", ["year_month"], ["orders"], "Orders per Month"),
    ],
    "Category": [
        ("column", ["category"], ["sales", "profit"], "Sales & Profit by Category"),
        ("pie", ["category"], ["sales"], "Sales Share by Category"),
    ],
    "Sub Category": [
        ("bar", ["category", "sub_category"], ["sales"], "Sales by Sub-Category"),
    ],
    "Region": [
        ("column", ["region"], ["sales", "profit"], "Sales & Profit by Region"),
        ("pie", ["region"], ["sales"], "Sales Share by Region"),
    ],
    "Segment": [
        ("column", ["segment"], ["sales", "profit"], "Sales & Profit by Segment"),
        ("pie", ["segment"], ["sales"], "Sales Share by Segment"),
    ],
    "Top Customers": [
        ("bar", ["customer_name"], ["sales"], "Top 10 Customers by Sales"),
    ],
    "Top Products": [
        ("bar", ["product_name"], ["sales"], "Top 10 Products by Sales"),
    ],
}


def pretty(col):
    """sales_share_pct -> 'Sales Share %'"""
    return col.replace("_pct", " %").replace("_", " ").title()


def make_formats(wb):
    return {
        "header": wb.add_format({"bold": True, "font_color": "white", "bg_color": HEADER_COLOR,
                                 "border": 1, "align": "center", "valign": "vcenter",
                                 "text_wrap": True}),
        "money": wb.add_format({"num_format": "#,##0.00"}),
        "pct": wb.add_format({"num_format": "0.00"}),
        "int": wb.add_format({"num_format": "#,##0"}),
        "text": wb.add_format({}),
        "kpi_label": wb.add_format({"bold": True, "border": 1, "bg_color": "#DDEBF7"}),
        "kpi_money": wb.add_format({"num_format": "#,##0.00", "border": 1, "align": "right"}),
        "kpi_pct": wb.add_format({"num_format": '0.00"%"', "border": 1, "align": "right"}),
        "kpi_int": wb.add_format({"num_format": "#,##0", "border": 1, "align": "right"}),
        "kpi_text": wb.add_format({"border": 1, "align": "right"}),
    }


def column_format(col, fmts):
    if col in ("sales", "profit"):
        return fmts["money"]
    if col.endswith("_pct"):
        return fmts["pct"]
    if col in ("orders", "quantity"):
        return fmts["int"]
    return fmts["text"]


def write_table(writer, name, df, fmts):
    """Write one DataFrame as a formatted sheet (header, widths, filter, freeze)."""
    df.to_excel(writer, sheet_name=name, index=False, header=False, startrow=1)
    ws = writer.sheets[name]
    for i, col in enumerate(df.columns):
        ws.write(0, i, pretty(col), fmts["header"])
        longest = df[col].astype(str).str.len().max() if len(df) else 0
        ws.set_column(i, i, min(max(len(pretty(col)), longest) + 3, 45),
                      column_format(col, fmts))
    ws.set_row(0, 30)
    ws.freeze_panes(1, 0)
    if len(df):
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    return ws


def make_chart(wb, sheet, df, kind, cat_cols, val_cols, title):
    """Build one native Excel chart that reads its data from the sheet."""
    cols, n = list(df.columns), len(df)
    chart = wb.add_chart({"type": kind})
    categories = [sheet, 1, cols.index(cat_cols[0]), n, cols.index(cat_cols[-1])]

    for k, val in enumerate(val_cols):
        c = cols.index(val)
        series = {"name": pretty(val), "categories": categories,
                  "values": [sheet, 1, c, n, c]}
        color = COLORS[k % len(COLORS)]
        if kind == "line":
            series["line"] = {"color": color, "width": 2.25}
        elif kind == "pie":
            series["points"] = [{"fill": {"color": COLORS[j % len(COLORS)]}} for j in range(n)]
            series["data_labels"] = {"percentage": True, "leader_lines": True}
        else:
            series["fill"] = {"color": color}
        chart.add_series(series)

    chart.set_title({"name": title, "name_font": {"size": 13}})
    if kind == "pie":
        chart.set_legend({"position": "right"})
    elif len(val_cols) > 1:
        chart.set_legend({"position": "bottom"})
    else:
        chart.set_legend({"none": True})

    if kind == "bar":                          # horizontal bars: biggest on top
        chart.set_y_axis({"reverse": True})
        chart.set_x_axis({"num_format": "#,##0", "major_gridlines": {"visible": True}})
        chart.set_size({"width": 700, "height": max(340, 26 * n + 120)})
    elif kind == "pie":
        chart.set_size({"width": 480, "height": 340})
    else:
        chart.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True}})
        if n > 12:                             # many months: tilt and thin the labels
            chart.set_x_axis({"num_font": {"rotation": -45}, "interval_unit": 3})
        chart.set_size({"width": 700, "height": 340})
    return chart


def write_summary(writer, wb, tables, fmts):
    """Summary sheet: KPI table on the left, yearly table + chart on the right."""
    kpi = tables["Summary"]
    ws = wb.add_worksheet("Summary")
    writer.sheets["Summary"] = ws

    kpi_formats = {"Total sales": "kpi_money", "Total profit": "kpi_money",
                   "Average order value": "kpi_money", "Profit margin (%)": "kpi_pct",
                   "Total orders": "kpi_int", "Total customers": "kpi_int",
                   "Units sold": "kpi_int"}
    ws.write(0, 0, "Metric", fmts["header"])
    ws.write(0, 1, "Value", fmts["header"])
    for r, (metric, value) in enumerate(kpi.itertuples(index=False), start=1):
        ws.write(r, 0, metric, fmts["kpi_label"])
        ws.write(r, 1, value, fmts[kpi_formats.get(metric, "kpi_text")])
    ws.set_column(0, 0, 26)
    ws.set_column(1, 1, 18)

    # yearly totals, built from the monthly table
    monthly = tables["Monthly Trend"]
    yearly = (monthly.assign(year=monthly["year_month"].str[:4])
                     .groupby("year")[["orders", "sales", "profit"]].sum()
                     .round(2).reset_index())
    for i, col in enumerate(yearly.columns):
        ws.write(0, 3 + i, pretty(col), fmts["header"])
    for r, row in enumerate(yearly.itertuples(index=False), start=1):
        ws.write(r, 3, row.year, fmts["kpi_text"])
        ws.write(r, 4, row.orders, fmts["kpi_int"])
        ws.write(r, 5, row.sales, fmts["kpi_money"])
        ws.write(r, 6, row.profit, fmts["kpi_money"])
    ws.set_column(3, 3, 10)
    ws.set_column(4, 6, 16)

    n = len(yearly)
    chart = wb.add_chart({"type": "column"})
    for k, col in enumerate(["sales", "profit"]):
        c = list(yearly.columns).index(col) + 3
        chart.add_series({"name": pretty(col), "categories": ["Summary", 1, 3, n, 3],
                          "values": ["Summary", 1, c, n, c],
                          "fill": {"color": COLORS[k]}})
    chart.set_title({"name": "Sales & Profit by Year", "name_font": {"size": 13}})
    chart.set_legend({"position": "bottom"})
    chart.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True}})
    chart.set_size({"width": 640, "height": 340})
    ws.insert_chart(max(len(kpi), n) + 3, 0, chart)


def save_report(tables, out_dir=REPORT_DIR):
    """Write all tables to one Excel workbook and return its path."""
    out_dir.mkdir(exist_ok=True)
    path = out_dir / f"Sales_Report_{date.today():%Y-%m-%d}.xlsx"

    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        wb = writer.book
        fmts = make_formats(wb)
        write_summary(writer, wb, tables, fmts)           # first sheet

        for name, df in tables.items():
            if name == "Summary":
                continue
            ws = write_table(writer, name, df, fmts)
            next_row = 1
            for kind, cat_cols, val_cols, title in CHARTS.get(name, []):
                chart = make_chart(wb, name, df, kind, cat_cols, val_cols, title)
                ws.insert_chart(next_row, len(df.columns) + 1, chart)
                next_row += 19                            # stack charts downwards
    return path


# ------------------------------------------------------------------ STEP 6: EMAIL
def send_report_email(report_path, recipients, subject=None, body=None):
    """
    Send the Excel report as an attachment through Gmail.

    Needs a .env file next to this script (never upload it to GitHub):
        GMAIL_ADDRESS=yourname@gmail.com
        GMAIL_APP_PASSWORD=abcdefghijklmnop      <- 16-char Google App Password
    """
    sender = os.getenv("GMAIL_ADDRESS")
    app_password = (os.getenv("GMAIL_APP_PASSWORD") or "").replace(" ", "")   # Google shows it with spaces
    missing = [name for name, value in (("GMAIL_ADDRESS", sender),
                                        ("GMAIL_APP_PASSWORD", app_password)) if not value]
    if missing:
        raise ValueError(f"Missing or empty in .env: {', '.join(missing)}. "
                         f"File looked at: {ENV_PATH} (exists: {ENV_PATH.exists()})")

    report_path = Path(report_path)
    if not report_path.exists():
        raise FileNotFoundError(f"Report not found: {report_path}")
    if isinstance(recipients, str):
        recipients = [recipients]

    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = subject or f"Sales Report - {date.today():%d %b %Y}"
    msg.set_content(body or (
        "Hello,\n\n"
        "Please find attached the latest sales report "
        "(summary, trends, regions, categories, top customers and products).\n\n"
        "This email was sent automatically.\n"
    ))
    msg.add_attachment(
        report_path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=report_path.name,
    )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ssl.create_default_context()) as server:
        server.login(sender, app_password)
        server.send_message(msg)
    print(f"Email sent to: {', '.join(recipients)}")


# ------------------------------------------------------------------------ MAIN
if __name__ == "__main__":
    raw = extract_data()
    # inspect_data(raw)        # un-comment to see the raw data-quality profile
    clean, cleaning_log = clean_data(raw)
    print_cleaning_report(cleaning_log)

    report_tables = build_analysis(clean, cleaning_log)
    print("\n", report_tables["Summary"].to_string(index=False))

    report_path = save_report(report_tables)
    print(f"\nExcel report saved: {report_path.resolve()}")

    # Step 6: un-comment after your .env file is ready
    send_report_email(report_path, ["madhusudanverma27@gmail.com"])