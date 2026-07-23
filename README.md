# Retail Sales Dashboard

Excel project I put together to practise pivot-style reporting and charting
without actually using pivot tables - everything here runs off formulas
instead so it updates itself when the underlying data changes.

The data isn't real. I didn't have an actual retailer's sales figures to work
with, so I generated a plausible-looking dataset (dates, regions, product
categories) to build the reporting on top of.

## Sheets

- **Raw Data** - 220 rows, one per order: date, region, category, product,
  units sold, unit price, and a revenue column that's just `=Units*Price`.
- **Summary** - revenue by region, revenue by category, and a top-5 products
  table, all built with SUMIFS/COUNTIF against the raw data. The top-5 table
  needed a small helper column plus LARGE/INDEX/MATCH since there's no easy
  formula for "rank and look up" otherwise.
- **Dashboard** - a bar chart and a pie chart, both pointing at the Summary
  sheet so they move if the numbers change.

## Why formulas instead of a pivot table

Mainly so the numbers stay live - a pivot table needs a manual refresh
whenever the source data changes, SUMIFS doesn't. Also wanted the practice
with SUMIFS/INDEX/MATCH.
