# Task 1: Sales Performance Reporting Workbook

Builds a reusable monthly Excel sales report from a raw CSV export.

## Run
One click: run `python run.py`. Or step by step:
```
pip install -r requirements.txt
python generate_data.py
python build_report.py
```
Output: `output/sales_report.xlsx`

For a new month: `python build_report.py path/to/export.csv output/report.xlsx`

## Input columns
`order_id, order_date (YYYY-MM-DD), region, salesperson, product, quantity, unit_price`

One row per order. The included data is synthetic sample data (3,000 orders, Jan to Nov 2026).

## Report contents
- Summary: key numbers, region bar chart, monthly line chart
- Pivot: region and salesperson by product (built with pandas, not a native Excel pivot table)
- Sales by product, region, salesperson
- Top 10 products, top 5 salespeople
- Month-over-month comparison
- Cleaned raw data

## Metric definitions
- Sales = quantity x unit_price
- Average order value = mean sales per order_id
- MoM change % = (this month - previous month) / previous month x 100
