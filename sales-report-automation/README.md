An end-to-end Python project that automates a weekly sales report: it pulls data
from a SQLite database, cleans it, analyses it, builds an Excel report with charts,
and emails it to recipients.


## What it does
1. **Extract:** reads sales data from SQLite using SQL queries
2. **Clean:** removes duplicates, fixes text and missing values, and repairs swapped day/month dates
3. **Analyse:** builds KPIs and breakdowns by month, category, sub-category, region, segment, top customers and top products
4. **Report:** writes a 9-sheet Excel workbook with formatted tables and 12 native charts
5. **Email:** sends the report as an attachment through Gmail (SMTP)
