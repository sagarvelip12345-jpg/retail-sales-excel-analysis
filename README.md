# Retail Sales Analysis in Excel (2024–2025)

An end-to-end analysis of a 2-year retail sales dataset, done in Microsoft Excel: planning the questions, cleaning messy data, visualising it, testing patterns statistically and modelling "what if" business scenarios.

> **Status:** portfolio / learning project built on a **fictional sample dataset** created for a virtual internship. The numbers illustrate the method and do not describe a real business. Amounts are assumed to be in Indian rupees (INR) because the file does not state a currency.

## What this project asks

1. How is revenue trending, and when are the peaks?
2. Which categories, products and regions bring in the most revenue and profit?
3. Do discounts sell enough extra units to be worth the lower price?
4. How much revenue is lost to cancelled and returned orders?
5. Does faster delivery relate to better customer ratings?
6. What could revenue and profit look like next year under different pricing and discount decisions?

## Data

| File | What it is |
| --- | --- |
| [`data/sales_clean_anonymised.csv`](data/sales_clean_anonymised.csv) | 1,499 cleaned sample orders, Jan 2024 – Dec 2025, one product per order. The name, email and phone columns are left out because the analysis doesn't need them, and sales reps are labelled `Rep_01`–`Rep_08`. |
| [`data/product_master.csv`](data/product_master.csv) | 23 products with category, list price and unit cost (used to calculate profit). |
| [`docs/data_dictionary.md`](docs/data_dictionary.md) | What every column means. |

The raw file had 15 types of quality problems (duplicates, inconsistent text, impossible values, wrong totals and so on). The full cleaning process is in [`docs/reports/02_data_cleaning.md`](docs/reports/02_data_cleaning.md).

**Where the data comes from:** a fictional dataset made for a virtual internship project. It has 1,535 rows before cleaning.

## Methods and tools

- **Microsoft Excel** for everything in the reports: Remove Duplicates, TRIM/PROPER/EXACT, VLOOKUP and INDEX/MATCH, conditional formatting, data validation, PivotTables and PivotCharts, slicers, sparklines, the Analysis ToolPak (descriptive statistics, correlation, regression, t-tests, ANOVA), CHISQ.TEST, FORECAST.LINEAR, Scenario Manager, Data Tables and Goal Seek.
- **Python (pandas)** is used only in [`scripts/verify_headline_figures.py`](scripts/verify_headline_figures.py), a small check that recomputes the headline numbers from the CSV. It is not part of the original analysis.

The work follows four stages, each with its own report:

| Stage | Report |
| --- | --- |
| 1. Plan: questions, hypotheses, KPIs | [`01_analysis_plan.md`](docs/reports/01_analysis_plan.md) |
| 2. Clean the raw data | [`02_data_cleaning.md`](docs/reports/02_data_cleaning.md) |
| 3. Visualise (10 charts and tables) | [`03_visualisation.md`](docs/reports/03_visualisation.md) |
| 4. Statistics, forecast and scenarios | [`04_statistics_and_scenarios.md`](docs/reports/04_statistics_and_scenarios.md) |

## Key results (on this sample dataset)

"Net revenue" excludes Cancelled and Returned orders.

- **Growth:** net revenue rose from about ₹5.46 million (2024) to ₹6.98 million (2025), up 27.9%. Total net revenue is ₹12.44 million, with a 29.5% profit margin.
- **Concentration:** Electronics (39.6%) and Furniture (35.4%) bring in about 75% of net revenue. Nine of 23 products produce 80% of it.
- **Typical order vs average:** the median order is about ₹3,600 but the mean is about ₹9,494, because a few very large orders pull the average up.
- **Discounts:** margin falls from 33.6% with no discount to 17.0% at a 20% discount, while average quantity per order stays flat (about 2.4–2.8). The statistical tests agree: no significant effect on quantity, a significant fall in margin.
- **Margin vs revenue:** Electronics is the largest category but has the lowest margin (26.1%); Apparel has the highest (39.4%).
- **Cancellations and returns:** 12.4% of orders. The category and payment-method differences seen in the charts were **not** statistically significant, so they may be chance.
- **Delivery and ratings:** no relationship (correlation about −0.02).
- **Forecast:** the base-case model suggests about ₹8.55 million net revenue for 2026 (rough range ₹7.5–9.6 million). This is a straight-line projection from only 24 months.
- **Scenarios:** in the modelled scenarios, capping discounts at 10% does not reduce profit unless more than about 27.8% of volume on the capped orders is lost. The volume-loss and recovery inputs are assumptions, not measured values.

## Charts

![Net revenue by month, 2024 vs 2025](images/monthly_revenue.png)

| | |
| --- | --- |
| ![Revenue and margin by category](images/category_revenue_margin.png) | ![Discount vs margin](images/discount_vs_margin.png) |
| ![Product revenue Pareto](images/pareto_products.png) | ![Cancellation rate by category](images/cancellations_by_category.png) |

## How to reproduce

**Check the headline numbers (needs Python 3.9+):**

```bash
git clone https://github.com/sagarvelip12345-jpg/retail-sales-excel-analysis.git
cd retail-sales-excel-analysis
pip install -r requirements.txt
python scripts/verify_headline_figures.py
```

**Redo the Excel analysis:**

1. Open `data/sales_clean_anonymised.csv` in Excel and turn it into a Table (Insert → Table).
2. Add `data/product_master.csv` as a second sheet if you want to recalculate profit from unit cost.
3. Follow the steps in the reports: pivots and charts (report 03), then the ToolPak tests, forecast and scenarios (report 04). Each section lists the formulas and menu paths used.

The original Excel workbook (pivots, charts, scenarios) is not included in this repository. See [docs/data_dictionary.md](docs/data_dictionary.md) and the reports for how it was built.

## Limitations

- The data is a fictional sample, so the findings show how the analysis works, not how a real business performs.
- Amounts are assumed to be INR; the currency is not stated in the data.
- Only two years of data: enough to compare 2024 with 2025, not enough to prove a seasonal pattern repeats. The forecast is a simple trend line with a wide range.
- A few values are estimates from cleaning (2 quantities and 3 unit prices). Three orders have no total. The reports say the effect is small, and the analysis plan includes a check without them.
- Discount limits, price tolerances and the 5% discount step used in cleaning are assumptions based on patterns in this file.
- Order values are heavily skewed, so t-test and ANOVA p-values are approximate.
- The regression is a straight-line model of a multiplicative relationship, good for ranking drivers, not exact prediction.
- Scenario inputs (volume loss, recovered orders, price reaction) are assumptions. The data cannot measure how customers react to price.
- Correlation and significance do not prove cause.
- Pending and Shipped orders are counted as sales in net revenue.

## Data notice

The dataset is fictional and was made for a virtual internship project. It contains no real customers or business records. The published CSV leaves out the customer name, email and phone columns and labels sales reps as `Rep_01`–`Rep_08`.

## Related projects

- [sales-forecasting-for-a-retail-chain](https://github.com/sagarvelip12345-jpg/sales-forecasting-for-a-retail-chain): time-series regression forecasting of weekly retail sales (Python).
- [retail-store-customer-clustering](https://github.com/sagarvelip12345-jpg/retail-store-customer-clustering): K-Means customer segmentation with PCA and RFM features (Python).

## License

`TODO`: choose a licence for the code and documents (for example MIT), and a separate one for the sample data if you want to allow reuse. Without a licence file, others have no legal permission to reuse the repository.

## Author

`TODO`: your name and link (for example LinkedIn).
