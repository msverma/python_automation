# this script reads an Excel file and uploads its content to a Microsoft SQL Server table using SQLAlchemy and pandas.


from sqlalchemy import create_engine, inspect
from sqlalchemy.engine import URL
import pandas as pd
from sqlalchemy import text

server = r"LAPTOP-47GIRGDR\SQLEXPRESS"   # local server name
database = "Sample" #local database name
table_name = "Orders" # local table name
schema = "dbo"

url = URL.create(
    "mssql+pyodbc",
    host=server,
    database=database,
    query={
        "driver": "ODBC Driver 17 for SQL Server",
        "Trusted_Connection": "yes",   # Windows login
    },
)
engine = create_engine(url, fast_executemany=True)

# columns = inspect(engine).get_columns(table_name, schema=schema)
# for col in columns:
#     print(col["name"], col["type"])

print(f"Connected to {server}, database: {database}, table: {schema}.{table_name}")


# Read Excel file

excel_path = r"D:\JN\Python_Test\raw_data.xlsx"   # your file location

df = pd.read_excel(excel_path)
df.columns = df.columns.astype(str).str.strip()
df = df.dropna(how="all")              # remove completely empty rows

print(f"Total records in excel: {len(df)}")
print("Excel columns:", df.columns.tolist())

#print(df.head())

# Mannual mapping of Excel columns to SQL Server columns

# "SQL column": "Excel column"
column_map = {
    "RowID": "rowid",
    "OrderID": "orderid",
    "OrderDate": "orderdate",
    "ShipDate": "shipdate",
    "ShipMode": "shipmode",
    "CustomerID": "customerid",
    "CustomerName": "customername",
    "Segment": "segment",
    "Country": "country",
    "City": "city",
    "State": "state",
    "PostalCode": "postalcode",
    "Region": "region",
    "ProductID": "productid",
    "Category": "category",
    "Sub-Category": "sub_category",
    "ProductName": "productname",
    "Sales": "sales",
    "Quantity": "quantity",
    "Discount": "discount",
    "Profit": "profit",
}

missing = [excel for excel in column_map.values() if excel not in df.columns]
if missing:
    raise ValueError(f"Columns not found in Excel: {missing}")

# select the mapped columns and rename them to the SQL names
df = df[list(column_map.values())]
df.columns = list(column_map.keys())

# prepare data types
df["OrderDate"] = pd.to_datetime(df["OrderDate"])
df["ShipDate"] = pd.to_datetime(df["ShipDate"])
df["PostalCode"] = df["PostalCode"].astype("Int64").astype("string")

print("Mapping done")
#print(df.head())

# upload to SQL Server


try:
    with engine.begin() as conn:   # commits only if everything succeeds
        df.to_sql(
            table_name,
            con=conn,
            schema=schema,
            if_exists="append",    # adds rows, keeps the existing table
            index=False,
            chunksize=1000,
        )
        total = conn.execute(
            text(f"SELECT COUNT(*) FROM [{schema}].[{table_name}]")
        ).scalar()

    print(f"Uploaded {len(df)} records")
    print(f"Table now has {total} records")

except Exception as error:
    print("Upload failed, nothing was saved:")
    print(error)