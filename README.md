# Sales Performance Analysis (2003–2005)

An end-to-end analysis of 2,823 order lines: data cleaning in Power Query, a fact table linked to a date table, DAX measures, and an interactive Power BI dashboard. An Excel workbook with the same analysis and a written PDF report are included.

![Executive overview](images/01_Executive_Overview.png)

## Key results

| Metric | Value |
|---|---|
| Total sales | $10,032,628.85 |
| Orders / customers / countries | 307 / 92 / 19 |
| Shipped order lines / units | 2,617 / 91,403 |
| Average MSRP | 100.72 |
| Top country | USA, 36.2% of sales |
| Top product line | Classic Cars, 39.1% of sales |
| Growth 2003 → 2004 | +34.3% |
| Peak month | November (2003 and 2004) |

Sales are concentrated (the top two customers provide 15.6% of revenue) and strongly seasonal (Q4 is 43–53% of annual sales). 2005 covers January to May only.

## Tasks covered

| # | Task | Where to find it |
|---|---|---|
| 1 | Full name of each customer (company plus contact full name) | Excel sheet `1_Customers`; `CONTACT_FULLNAME` column in the cleaned data |
| 2 | Variety of deal size (Small / Medium / Large) in each country | Dashboard page *Deal Size & Orders*; Excel sheet `2_DealSize_Country` |
| 3 | Total sales in each country | Dashboard pages *Executive Overview* and *Geographic & Pricing*; Excel sheet `3_Sales_Country` |
| 4 | Average MSRP in each country | Dashboard page *Geographic & Pricing*; Excel sheet `4_AvgMSRP_Country` |
| 5 | Total sales for each product line | Dashboard pages *Executive Overview* and *Product Performance*; Excel sheet `5_Sales_ProductLine` |
| 6 | Sales by year, quarter and month, with shipped counts | Dashboard page *Time Trends Overview*; Excel sheet `6_Sales_Time` |
| 7 | Best and least 5 customers by sales | Dashboard page *Customer Value Analysis*; Excel sheet `7_Top_Bottom_Customers` |
| 8 | Data cleaning and validation | Section below; Excel sheet `Cleaning_Log` |

## Repository contents

| File | Description |
|---|---|
| `sales_data_sample.csv` | Original dataset |
| `sales_data_cleaned.csv` | Cleaned dataset |
| `Sales_Analysis.pbix` | Power BI report |
| `Sales_Analysis.xlsx` | Excel workbook: cleaning log, one sheet per task (live formulas), cleaned data |
| `Sales_Performance_Report.pdf` | Written report with findings and observations |
| `images/` | Dashboard screenshots used in this README |

## Data cleaning

| Issue | Action |
|---|---|
| `ORDERDATE` stored as text with a meaningless 12:00 AM time | Split off the time and converted to a Date type |
| `STATE` blank in about half of the rows (countries without states) | Filled from a city-to-region lookup (for example Paris → Île-de-France); country name used when no region exists |
| Misspelled or abbreviated cities (NYC, Aaarhus, Gensve, Koln, Lule, Boras, Kobenhavn, Tsawassen) | Standardised with Replace Values |
| `PRICEEACH` capped at 100 in 1,304 rows, so quantity × price ≠ `SALES` | Kept `SALES` as the authoritative figure; added `PRICEEACH_CORRECTED` = `SALES` ÷ quantity |
| No customer full name | Added `CONTACT_FULLNAME` |
| `POSTALCODE` blank in 76 USA rows | Left blank (cannot be derived reliably) |
| `TERRITORY` value `NA` | Kept: it means North America, not a missing value |

Checks that passed: no blanks or errors in `SALES`, `DEALSIZE` consistent with `SALES`, no duplicate rows, year/month/quarter consistent with the order date.

**MSRP** = Manufacturer's Suggested Retail Price, the recommended list price per unit.

## Power BI model

- **Fact table:** `sales_data_sample` (one row per order line)
- **Date table:** `Date` (calendar 2003–2005, with a Year → Quarter → Month hierarchy), related one-to-many to `ORDERDATE`
- **Measures** (in a `_Measures` table):

```dax
Total Sales   = SUM('sales_data_sample'[SALES])
Order Lines   = COUNTROWS('sales_data_sample')
Orders        = DISTINCTCOUNT('sales_data_sample'[ORDERNUMBER])
Units Ordered = SUM('sales_data_sample'[QUANTITYORDERED])
Shipped Lines = CALCULATE(COUNTROWS('sales_data_sample'), 'sales_data_sample'[STATUS] = "Shipped")
Shipped Units = CALCULATE(SUM('sales_data_sample'[QUANTITYORDERED]), 'sales_data_sample'[STATUS] = "Shipped")
Avg MSRP      = AVERAGE('sales_data_sample'[MSRP])
Deal Size Share = DIVIDE([Order Lines], CALCULATE([Order Lines], ALL('sales_data_sample'[DEALSIZE])))
Customer Rank     = RANKX(ALL('sales_data_sample'[CUSTOMERNAME]), [Total Sales], , DESC, Dense)
Customer Rank Asc = RANKX(ALL('sales_data_sample'[CUSTOMERNAME]), [Total Sales], , ASC, Dense)
```

## Dashboard pages

- **Executive Overview:** KPI cards, sales by country and by product line, a decomposition tree (country → product line → deal size), and Year, Country and Product Line slicers
- **Deal Size & Orders:** deal-size mix by country, order counts, and overall deal-size share
- **Geographic & Pricing:** revenue by country, average MSRP by country, price vs. sales by deal size
- **Product Performance:** units and revenue by product line, top 10 products
- **Time Trends Overview:** monthly revenue trend and a Year → Quarter → Month matrix with shipped lines and units
- **Customer Value Analysis:** top 5 and lowest 5 customers, with year buttons and a year slicer
- **Tip_Country:** report-page tooltip (deal-size donut and average MSRP) shown when hovering over the country chart

**Interactivity:** report-page tooltip, drill-down on the date hierarchy, and bookmarks for 2003, 2004, 2005 and all years.

### Screenshots

**Geographic and pricing**

![Geographic and pricing](images/03_Geographic_and_Pricing.png)

**Deal size and orders**

![Deal size and orders](images/02_Deal_Size_and_Orders.png)

**Top 5 and lowest 5 customers**

![Customer value analysis](images/06_Customer_Value_Analysis.png)

## How to use

1. Open `Sales_Analysis.pbix` in Power BI Desktop (Windows). If the data source path has changed, use *Transform data → Data source settings* to point to your copy of `sales_data_sample.csv`.
2. Use `Sales_Analysis.xlsx` to see the same analysis in formulas, including the full customer name list.
3. Read `Sales_Performance_Report.pdf` for the findings.

## Notes and limitations

- Total sales include all order statuses (cancelled, disputed, on hold, in process, resolved and shipped). Shipped counts filter `STATUS = "Shipped"`.
- Filled `STATE` values are approximate regions, not original data.
- 2005 contains five months only, so full-year comparisons with 2003 and 2004 are not possible.

## Tools

Power BI Desktop (Power Query, DAX), Excel
