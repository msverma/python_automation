import re
from datetime import date
from pathlib import Path
import pandas as pd
import xlsxwriter

# =====================  SETTINGS: change these  =====================
INPUT_FILE    = Path(r"D:\JN\Monthly_Report\output_folder\cleaned_1.xlsx")   # cleaned Superstore data (.xlsx or .csv)
OUTPUT_FOLDER = Path(r"D:\JN\Monthly_Report\Reports")
REPORT_TITLE  = "Superstore Sales Report"
CURRENCY      = "$"
TOP_N         = 10          # how many products in the "Top products" table and chart
DAY_FIRST     = False       # only used if the dates in your file are stored as text

# Column names in file (capitals/spaces/hyphens don't matter)
COLUMNS = {
    "date": "orderdate",  "region": "region",  "category": "category",
    "sub_category": "sub_category",  "sales": "sales",
    "profit": "profit",  "order_id": "orderid",  "product": "productname",   # these last three are optional
}
# ====================================================================

BLUE, ORANGE, GREEN, GOLD, GREY = "#2E75B6", "#ED7D31", "#70AD47", "#FFC000", "#595959"
PALETTE = [BLUE, ORANGE, GREEN, GOLD, "#7F7F7F", "#9E480E"]
MONEY = '"{0}"#,##0;[Red]-"{0}"#,##0'.format(CURRENCY)
PCT = "0.0%;[Red]-0.0%"


def norm(name):
    return re.sub(r"[^0-9a-z]+", "_", str(name).strip().lower()).strip("_")

def fmoney(v):
    return f"-{CURRENCY}{abs(v):,.0f}" if v < 0 else f"{CURRENCY}{v:,.0f}"

def cell(v):
    """Make any pandas/numpy value safe to write with xlsxwriter."""
    if isinstance(v, pd.Timestamp):
        return None if pd.isna(v) else v.to_pydatetime()
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v.item() if hasattr(v, "item") else v


# ------------------------------ 1. load ------------------------------
def load_data():
    if not INPUT_FILE.exists():
        raise SystemExit(f"File not found: {INPUT_FILE}")
    print(f"Reading {INPUT_FILE.name} ...", end=" ")
    df = pd.read_csv(INPUT_FILE) if INPUT_FILE.suffix.lower() == ".csv" else pd.read_excel(INPUT_FILE)
    df.columns = [norm(c) for c in df.columns]
    print(f"done ({len(df)} rows)")

    col = {k: norm(v) for k, v in COLUMNS.items()}
    missing = [COLUMNS[k] for k in ("date", "region", "category", "sub_category", "sales") if col[k] not in df.columns]
    if missing:
        raise SystemExit(f"Columns not found: {missing}\nAvailable columns: {list(df.columns)}")
    for k in ("profit", "order_id", "product"):
        if col[k] not in df.columns:
            print(f"  Note: optional column '{COLUMNS[k]}' not found - the parts that need it are skipped")
            col[k] = None

    d = col["date"]
    if not pd.api.types.is_datetime64_any_dtype(df[d]):
        df[d] = pd.to_datetime(df[d], errors="coerce", dayfirst=DAY_FIRST, format="mixed")
    for k in ("sales", "profit"):
        if col[k]:
            df[col[k]] = pd.to_numeric(df[col[k]], errors="coerce")
    if df[d].isna().any():
        print(f"  WARNING: {int(df[d].isna().sum())} row(s) have no valid date - left out of the monthly trend")
    if df[col["sales"]].isna().any():
        print(f"  WARNING: {int(df[col['sales']].isna().sum())} row(s) have no valid sales value")
    return df, col


# ------------------------------ 2. analysis ------------------------------
def summarize(df, col, by):
    g = df.groupby(col[by])
    out = pd.DataFrame({"sales": g[col["sales"]].sum()})
    if col["profit"]:
        out["profit"] = g[col["profit"]].sum()
        out["margin"] = out["profit"] / out["sales"].replace(0, float("nan"))
    if col["order_id"]:
        out["orders"] = g[col["order_id"]].nunique()
    return out.sort_values("sales", ascending=False).reset_index().rename(columns={col[by]: "name"})

def monthly_table(df, col):
    d = col["date"]
    m = df.dropna(subset=[d])
    g = m.groupby(m[d].dt.to_period("M"))
    out = pd.DataFrame({"sales": g[col["sales"]].sum()})
    if col["profit"]:
        out["profit"] = g[col["profit"]].sum()
    out = out.reset_index()
    out["name"] = out[d].dt.strftime("%b %Y")
    return out.drop(columns=d)


# ------------------------------ 3. excel ------------------------------
def make_formats(wb):
    def f(**kw):
        return wb.add_format({"font_name": "Calibri", "font_size": 11, **kw})
    line = {"border": 1, "border_color": "#D9D9D9"}
    card = {"bg_color": "#EEF3FA", "indent": 1, "valign": "vcenter"}
    return {
        "title": f(bold=True, font_size=22, font_color=BLUE),
        "subtitle": f(italic=True, font_color=GREY),
        "h2": f(bold=True, font_size=14, font_color=BLUE),
        "bullet": f(text_wrap=True, valign="top"),
        "th": f(bold=True, font_color="#FFFFFF", bg_color=BLUE, align="center", valign="vcenter", border=1, border_color="#FFFFFF"),
        "text": f(**line), "money": f(num_format=MONEY, **line),
        "pct": f(num_format=PCT, **line), "int": f(num_format="#,##0", **line),
        "card_label": f(font_size=10, font_color=GREY, **card),
        "card_text": f(bold=True, font_size=18, font_color=BLUE, **card),
        "card_money": f(bold=True, font_size=18, font_color=BLUE, num_format=MONEY, **card),
        "card_pct": f(bold=True, font_size=18, font_color=BLUE, num_format="0.0%", **card),
        "card_int": f(bold=True, font_size=18, font_color=BLUE, num_format="#,##0", **card),
        "data_money": f(num_format=MONEY), "data_date": f(num_format="yyyy-mm-dd"),
    }

def put(ws, r, c, v, fmt):
    v = cell(v)
    ws.write_blank(r, c, None, fmt) if v is None else ws.write(r, c, v, fmt)

def write_table(ws, r0, title, df, specs, fm):
    """Writes a titled table; returns (first_data_row, last_data_row) as 0-based rows."""
    ws.write(r0, 0, title, fm["h2"])
    for j, (header, _, _) in enumerate(specs):
        ws.write(r0 + 1, j, header, fm["th"])
    for i, rec in enumerate(df.to_dict("records")):
        for j, (_, key, f) in enumerate(specs):
            put(ws, r0 + 2 + i, j, rec[key], fm[f])
    first, last = r0 + 2, r0 + 1 + len(df)
    ws.conditional_format(first, 1, last, 1, {"type": "data_bar", "bar_solid": True, "bar_color": "#BDD7EE"})
    return first, last

def build_report(df, col, path):
    S, P = col["sales"], col["profit"]
    has_profit, has_orders, has_product = bool(P), bool(col["order_id"]), bool(col["product"])

    print("Analysing ...")
    region, category = summarize(df, col, "region"), summarize(df, col, "category")
    subcat, monthly = summarize(df, col, "sub_category"), monthly_table(df, col)
    products = summarize(df, col, "product").head(TOP_N) if has_product else None

    wb = xlsxwriter.Workbook(str(path), {"nan_inf_to_errors": True})
    fm = make_formats(wb)
    ws_sum, ws_ch = wb.add_worksheet("Summary"), wb.add_worksheet("Charts")
    ws_an, ws_data = wb.add_worksheet("Analysis"), wb.add_worksheet("Data")

    # ---- Analysis sheet ----
    print("Writing Analysis tables ...")
    ws_an.set_column(0, 0, 28); ws_an.set_column(1, 4, 15); ws_an.hide_gridlines(2)
    def specs(label):
        s = [(label, "name", "text"), ("Sales", "sales", "money")]
        if has_profit: s += [("Profit", "profit", "money"), ("Margin", "margin", "pct")]
        if has_orders: s.append(("Orders", "orders", "int"))
        return s
    pos, r = {}, 1
    for key, title, label, data in [("region", "Sales by Region", "Region", region),
                                    ("category", "Sales by Category", "Category", category),
                                    ("subcat", "Sales by Sub-Category", "Sub-Category", subcat)]:
        pos[key] = write_table(ws_an, r, title, data, specs(label), fm)
        r = pos[key][1] + 3
    m_specs = [("Month", "name", "text"), ("Sales", "sales", "money")] + ([("Profit", "profit", "money")] if has_profit else [])
    pos["month"] = write_table(ws_an, r, "Monthly Trend", monthly, m_specs, fm)
    r = pos["month"][1] + 3
    if has_product:
        ws_an.set_column(0, 0, 45)
        pos["prod"] = write_table(ws_an, r, f"Top {len(products)} Products by Sales", products, specs("Product"), fm)

    # ---- Charts sheet ----
    print("Drawing charts ...")
    ws_ch.hide_gridlines(2)
    ws_ch.write("B2", "Charts", fm["title"])
    axis_num = {"num_format": f'"{CURRENCY}"#,##0', "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}}

    def rng(key, c):
        a, b = pos[key]
        return ["Analysis", a, c, b, c]
    def title(ch, text):
        ch.set_title({"name": text, "name_font": {"size": 13, "bold": True}})
        ch.set_size({"width": 620, "height": 380})

    c1 = wb.add_chart({"type": "column"})
    c1.add_series({"name": "Sales", "categories": rng("region", 0), "values": rng("region", 1), "fill": {"color": BLUE}, "gap": 80})
    if has_profit:
        c1.add_series({"name": "Profit", "categories": rng("region", 0), "values": rng("region", 2), "fill": {"color": ORANGE}})
    title(c1, "Sales and Profit by Region" if has_profit else "Sales by Region")
    c1.set_y_axis(axis_num); c1.set_legend({"position": "bottom"})
    ws_ch.insert_chart("B4", c1)

    c2 = wb.add_chart({"type": "line"})
    c2.add_series({"name": "Sales", "categories": rng("month", 0), "values": rng("month", 1), "line": {"color": BLUE, "width": 2.25}})
    if has_profit:
        c2.add_series({"name": "Profit", "categories": rng("month", 0), "values": rng("month", 2), "line": {"color": ORANGE, "width": 2.25}})
    title(c2, "Monthly Trend")
    c2.set_y_axis(axis_num); c2.set_x_axis({"interval_unit": 3, "num_font": {"rotation": -45}}); c2.set_legend({"position": "bottom"})
    ws_ch.insert_chart("L4", c2)

    c3 = wb.add_chart({"type": "doughnut"})
    c3.add_series({"name": "Sales", "categories": rng("category", 0), "values": rng("category", 1),
                   "points": [{"fill": {"color": PALETTE[i % len(PALETTE)]}} for i in range(len(category))],
                   "data_labels": {"percentage": True, "font": {"color": "#FFFFFF", "bold": True}}})
    title(c3, "Share of Sales by Category")
    c3.set_hole_size(55); c3.set_legend({"position": "bottom"})
    ws_ch.insert_chart("B25", c3)

    if has_product:
        c4 = wb.add_chart({"type": "bar"})
        c4.add_series({"name": "Sales", "categories": rng("prod", 0), "values": rng("prod", 1), "fill": {"color": GREEN}, "gap": 60})
        title(c4, f"Top {len(products)} Products by Sales")
        c4.set_y_axis({"reverse": True}); c4.set_x_axis(axis_num); c4.set_legend({"none": True})
        ws_ch.insert_chart("L25", c4)

    # ---- Summary sheet ----
    print("Writing Summary ...")
    ws_sum.hide_gridlines(2)
    ws_sum.set_column("A:A", 3); ws_sum.set_column("B:E", 26)
    ws_sum.merge_range("B2:E2", REPORT_TITLE, fm["title"]); ws_sum.set_row(1, 34)
    d = df[col["date"]].dropna()
    sub = f"Generated {date.today():%d %b %Y}"
    if len(d):
        sub += f"   |   Data from {d.min():%d %b %Y} to {d.max():%d %b %Y}"
    ws_sum.merge_range("B3:E3", sub, fm["subtitle"])

    total_sales = float(df[S].sum())
    best_month = monthly.loc[monthly["sales"].idxmax()] if len(monthly) else None
    cards = [("TOTAL SALES", total_sales, "card_money")]
    if has_profit:
        total_profit = float(df[P].sum())
        cards += [("TOTAL PROFIT", total_profit, "card_money"),
                  ("PROFIT MARGIN", total_profit / total_sales if total_sales else None, "card_pct")]
    if has_orders:
        n_orders = int(df[col["order_id"]].nunique())
        cards += [("ORDERS", n_orders, "card_int"),
                  ("AVG ORDER VALUE", total_sales / n_orders if n_orders else None, "card_money")]
    cards += [("TOP REGION", region.loc[0, "name"], "card_text"), ("TOP CATEGORY", category.loc[0, "name"], "card_text")]
    if best_month is not None:
        cards.append(("BEST MONTH", best_month["name"], "card_text"))
    row = 4
    for i in range(0, len(cards), 4):
        for j, (label, value, f) in enumerate(cards[i:i + 4]):
            ws_sum.write(row, 1 + j, label, fm["card_label"])
            put(ws_sum, row + 1, 1 + j, value, fm[f])
        ws_sum.set_row(row + 1, 34)
        row += 3

    ws_sum.write(row, 1, "Highlights", fm["h2"])
    notes = [f"{region.loc[0, 'name']} is the largest region with {fmoney(region.loc[0, 'sales'])} in sales "
             f"({region.loc[0, 'sales'] / total_sales:.0%} of the total).",
             f"{category.loc[0, 'name']} is the top category with {fmoney(category.loc[0, 'sales'])} "
             f"({category.loc[0, 'sales'] / total_sales:.0%} of the total)."]
    if best_month is not None:
        notes.append(f"{best_month['name']} was the best month, with {fmoney(best_month['sales'])} in sales.")
    if has_profit:
        losers = subcat[subcat["profit"] < 0].sort_values("profit").head(5)
        if len(losers):
            notes.append("Loss-making sub-categories: " + ", ".join(f"{n} ({fmoney(p)})" for n, p in zip(losers["name"], losers["profit"])) + ".")
        else:
            notes.append("No sub-category lost money.")
    for i, text in enumerate(notes, start=1):
        ws_sum.merge_range(row + i, 1, row + i, 4, "•  " + text, fm["bullet"]); ws_sum.set_row(row + i, 32)

    # ---- Data sheet ----
    print(f"Writing Data ({len(df)} rows) ...")
    headers = [c.replace("_", " ").title() for c in df.columns]
    columns = []
    for c, h in zip(df.columns, headers):
        f = fm["data_date"] if pd.api.types.is_datetime64_any_dtype(df[c]) else fm["data_money"] if c in (S, P) else None
        columns.append({"header": h, **({"format": f} if f else {})})
    rows = [[cell(v) for v in rec] for rec in df.itertuples(index=False, name=None)]
    if rows:
        ws_data.add_table(0, 0, len(rows), len(columns) - 1,
                          {"data": rows, "columns": columns, "style": "Table Style Medium 2", "name": "SalesData"})
    for j, (c, h) in enumerate(zip(df.columns, headers)):
        longest = df[c].astype(str).str.len().head(300).max() if len(df) else 0
        ws_data.set_column(j, j, min(max(len(h), int(longest)) + 2, 40))
    ws_data.freeze_panes(1, 0)

    ws_sum.activate()
    wb.close()


def main():
    df, col = load_data()
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
    path = OUTPUT_FOLDER / f"Sales_Report_{date.today():%Y-%m-%d}.xlsx"
    try:
        build_report(df, col, path)
    except PermissionError:
        raise SystemExit(f"\nCannot write {path.name} - it is open in Excel. Close it and run again.")
    print(f"\nFinished. Report saved: {path}")
    print("Sheets: Summary, Charts, Analysis, Data")

if __name__ == "__main__":
    main()