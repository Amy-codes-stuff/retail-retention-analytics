# Business Performance & Customer Retention Analytics

Two years of transactions from a UK online retailer, analysed with SQL, Excel and Power BI to answer three questions: how is the business performing, who are its valuable customers, and how many of them stay?

## Findings

Figures cover 1 December 2009 to 9 December 2011.

| Measure | Result |
|---|---|
| Net revenue (after returns) | £18.98M |
| Orders / average order value | 39,516 / £480 |
| Revenue growth, Jan-Nov 2011 vs Jan-Nov 2010 | 2.2% |
| Returns as a share of gross sales | 3.7% |
| Identified customers who ordered more than once | 72.4% |
| Churned (no order in the last 90 days) | 50.7% |
| Cohort retention one month after first order | about 21% |
| Revenue from the United Kingdom | 85.5% |

- **Revenue is concentrated.** The "Champions" segment is a quarter of customers and 70% of identified-customer revenue.
- **Valuable customers are slipping away.** 519 "At risk, high value" customers account for £1.36M and have not ordered for about a year on average.
- **The first repeat order is the weak point.** Only about one in five new customers orders again the following month.

## Recommendations

1. Run a win-back campaign for the 519 at-risk, high-value customers before any broad discounting.
2. Give new customers a reason to order again within 30 days.
3. Protect the Champions with early access to new and seasonal lines.
4. Plan stock and staffing for September to November, the strongest months in both years.

These follow from patterns in the data and have not been tested with an experiment.

## Dashboard

![Performance page](assets/performance.png)

![Customers and retention page](assets/customers.png)

## What is here

| Path | Contents |
|---|---|
| `sql/01_clean.sql` | Cleaning rules |
| `sql/02_analysis.sql` | Monthly KPIs, cohort retention, RFM segments, products, countries (CTEs and window functions) |
| `excel/Retail_KPI_Report.xlsx` | KPI summary, charts and retention heat map |
| `powerbi/Retail_Performance.pbix` | Two-page dashboard with DAX measures |
| `outputs/` | Query results as CSV |
| `src/` | Scripts that rebuild everything |

## Method

- Removed the overlap between the two source sheets, zero-price lines, and non-product codes such as postage, fees and manual adjustments.
- Cancelled invoices count as returns and reduce net revenue.
- About 13.5% of revenue has no customer ID. It counts towards revenue but not towards customer measures.
- Segments score each customer 1 to 5 on recency, frequency and monetary value (RFM).
- Cohort retention leaves out December 2009 (its "new" customers include existing ones) and the incomplete December 2011.

## Reproduce

Needs Python 3, and Excel and Power BI Desktop for the last two steps. Download [Online Retail II](https://archive.ics.uci.edu/dataset/502/online+retail+ii) and unzip it into `data/`.

```powershell
python src/load.py data/online_retail_II.xlsx data/retail.db
python src/run_analysis.py data/retail.db
powershell -ExecutionPolicy Bypass -File src/build_excel.ps1
python src/build_powerbi.py data/retail.db C:\Users\Public\retail-data data/pbi
```

Then open `data/pbi/Retail.pbip` in Power BI Desktop and press Refresh.

## Data

Chen, D. (2012). *Online Retail II* [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5CG6D. Licensed under CC BY 4.0.
