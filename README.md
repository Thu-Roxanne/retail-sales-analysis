# Online retail sales performance analysis

An Excel and Power Query analysis of 541,909 transaction lines from a UK online gift retailer (1 December 2010 to 9 December 2011).

![Dashboard showing net revenue by month, cancelled value by month, top products and top markets](images/dashboard.png)

**Tools:** Excel, Power Query (M), Excel formulas and charts

## Business problem

A commercial manager planning the next year asks: "What drives our sales, and where should we focus?" The manager is a scenario for this portfolio project. The transactions are real.

## Key results

| KPI | Result |
| --- | --- |
| Net revenue | £9.73M |
| Orders | 19,772 |
| Average order value | £516 |
| Cancellation rate (by value) | 4.7% |
| Repeat customer rate | 65.3% |
| Net revenue outside the UK | 15.3% |

- **Autumn is the peak.** September to November 2011 brought in 37.7% of net revenue across the 12 full months.
- **Two orders make up 51.6% of cancelled value.** Each was cancelled within about 20 minutes, which suggests entry errors.
- **Repeat customers bring in 92.8% of sales that have a customer ID.** 14.8% of sales have no ID.
- **834 of 3,813 products (21.9%) make up 80% of net revenue.**

## Recommendations

1. Agree stock and staffing for autumn by the end of August.
2. Add a confirmation step for unusually large order quantities.
3. Prioritise keeping existing customers, and capture a customer ID on every order.
4. Treat the Netherlands and Ireland as key accounts: each depends on fewer than 10 identified customers.

## Data cleaning

| Step | Rows |
| --- | --- |
| Raw rows | 541,909 |
| Exact duplicates removed | -5,268 |
| Non-product lines excluded (postage, fees, manual entries) | -2,940 |
| Zero-price or stock-adjustment lines excluded | -2,493 |
| One order entry error excluded (invoice 556444) | -1 |
| Rows used | 531,207 |

## How it works

1. `Clean_Sales` loads the raw file, sets data types, removes duplicates and labels every row as a sale, a cancellation or an exclusion.
2. Four queries summarise the clean rows by month, product, country and customer.
3. The KPIs sheet calculates each metric from those tables. Two checks confirm that the product and country totals match the monthly total.
4. The Dashboard and Findings sheets read from the KPIs sheet and the summary tables.

## Files

- [`retail_sales_analysis.xlsx`](retail_sales_analysis.xlsx): dashboard, findings, KPIs, summary tables and cleaning log
- [`power_query/queries.pq`](power_query/queries.pq): the Power Query code, readable without opening Excel

The raw data is not included. To refresh the queries, download it from the source below and change `FilePath` in the `Clean_Sales` query.

## Limitations

- There is no cost data, so profit is not measured.
- One year of data cannot prove that the autumn peak repeats.
- December 2011 covers only 9 days.
- Reversals booked as "Manual" lines are excluded, so some product sales may be slightly overstated.

## Data source

Chen, D. (2015). *Online Retail* [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5BW33. Licensed under CC BY 4.0.
