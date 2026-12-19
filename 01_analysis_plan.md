# Data Analysis Plan: Retail Sales Dataset

> **Text-only copy** of the original Word report. Screenshots and chart images were left out on purpose (the screenshots show raw spreadsheets). Sales-rep names are replaced by pseudonyms (Rep_01 to Rep_08).

This plan sets out how I will analyse the cleaned retail sales table (1,499 orders, January 2024 to December 2025) in Excel. It covers the business questions, the hypotheses I want to test, the KPIs and why I chose them, the step-by-step workflow with the Excel features I will use, a timeline and the results I expect.

## 1. Why plan the analysis first

Analysis is only useful when it leads to a decision. If I start from the data, I usually end up with a pile of pivot tables and no clear message. So I start from the decisions a retail manager has to make, and work backwards to the numbers that would inform them.

The common analytical goals this plan covers:

- **Describe:** what happened (revenue, orders, units, profit).

- **Diagnose:** why it happened (which products, regions, discounts or periods drive it).

- **Compare:** which segments perform better or worse than others.

- **Detect problems:** cancellations, returns, slow delivery and low ratings.

- **Support decisions:** stocking, discount policy, regional focus and what to expect next.

## 2. Business objective and questions

**Main objective:** understand what drives revenue and profit across 2024 and 2025, and find where the business can improve through pricing, stock, regional focus or order fulfilment.

| \#  | Question                                                                                  | Decision it supports                             |
|-----|-------------------------------------------------------------------------------------------|--------------------------------------------------|
| Q1  | How is revenue trending over the two years, and when are the peaks?                       | Stock and staffing plans for busy months         |
| Q2  | Which categories, products, regions and cities bring in the most revenue and profit?      | Where to focus stock, marketing and sales effort |
| Q3  | Do discounts sell enough extra units to be worth the lower price?                         | Discount policy                                  |
| Q4  | How much revenue is lost to cancelled and returned orders, and where does it concentrate? | Fixing order and delivery problems               |
| Q5  | How fast are orders delivered, and does speed relate to customer ratings?                 | Fulfilment improvements                          |
| Q6  | How do sales reps and payment methods compare?                                            | Targets, training and payment options            |
| Q7  | How much revenue comes from repeat customers?                                             | Loyalty and retention efforts                    |

## 3. Hypotheses

A hypothesis is a statement I can prove or disprove with the data. Writing them down before I start keeps the analysis honest, because I decide in advance what would count as evidence.

| \#  | Hypothesis                                                                  | How I will test it                                                             | What would disprove it                                    |
|-----|-----------------------------------------------------------------------------|--------------------------------------------------------------------------------|-----------------------------------------------------------|
| H1  | Sales are higher in October to December than in other months                | Monthly net revenue in a pivot table, compared with the yearly monthly average | Q4 months are not above average in both years             |
| H2  | Revenue grew from 2024 to 2025                                              | Year-on-year change in net revenue and orders                                  | 2025 revenue is flat or lower                             |
| H3  | A few categories bring in most of the revenue                               | Revenue share by category and product, with a Pareto ranking                   | Revenue is spread evenly across categories                |
| H4  | Discounts raise units per order but lower profit per order                  | Average quantity and margin by discount level                                  | Orders with discounts do not differ in quantity or margin |
| H5  | Cancellations and returns are higher for some categories or payment methods | Cancellation and return rate by category and by payment method                 | Rates are about the same across groups                    |
| H6  | Faster delivery goes with higher ratings                                    | Average rating by delivery-days band, plus CORREL                              | No clear relationship between delivery days and rating    |

## 4. Dataset criteria and fitness

Before analysing, I check that the data meets the conditions the KPIs rely on. These were met in the Week 1 cleaning work.

| Item             | Detail                                                                                                                                           |
|------------------|--------------------------------------------------------------------------------------------------------------------------------------------------|
| Source           | business_sales_data_clean.xlsx, Excel Table tblSales, plus the Product_Master sheet for unit cost                                                |
| Grain            | One row per order, one product per order                                                                                                         |
| Size and period  | 1,499 orders, 1 January 2024 to 31 December 2025                                                                                                 |
| Dimensions       | Region (4), City (20 plus Unknown), Category (5), Product (23), Sales_Rep (8 plus Unassigned), Payment_Method (5 plus Unknown), Order_Status (5) |
| Measures         | Quantity, Unit_Price, Discount_Pct, Total_Sales, Customer_Rating                                                                                 |
| Calculated later | Delivery days, cost, profit, month, quarter and year                                                                                             |

**Criteria the data must meet:** Order_ID is unique, dates are real Excel dates, amounts are numbers, text labels are standard, and Total_Sales equals Quantity × Unit_Price × (1 − Discount_Pct).

**Rules I will apply in the analysis:**

- Revenue KPIs count every order except those with status Cancelled or Returned. Pending and Shipped orders are counted as booked sales.

- 3 rows have an empty Total_Sales. Sums skip them automatically, and I note this in the results.

- A few values were estimated during cleaning (2 quantities and 3 prices) and are marked in the audit columns. I keep them, and run a check of the main KPIs with and without them to see if they matter.

- "Unknown" and "Unassigned" are kept as their own groups, and left out of rankings of cities and reps.

## 5. KPIs and strategic rationale

I picked a short list of KPIs in two groups. The primary KPIs describe how large the business is and how fast it grows. The supporting KPIs measure the things management can actually change: pricing, delivery, cancellations and customer satisfaction. Every question in Section 2 is covered by at least one KPI.

| KPI                          | Definition                                                    | Why it matters                                                    | Excel method                                         | Question |
|------------------------------|---------------------------------------------------------------|-------------------------------------------------------------------|------------------------------------------------------|----------|
| Net revenue                  | Sum of Total_Sales, excluding Cancelled and Returned orders   | The headline measure of sales; other KPIs are compared against it | SUMIFS, pivot table                                  | Q1, Q2   |
| Orders                       | Count of orders, same exclusions                              | Separates growth from more orders versus bigger orders            | COUNTIFS, pivot table                                | Q1, Q2   |
| Average order value          | Net revenue ÷ orders                                          | Shows whether growth comes from volume or from order size         | Formula on pivot totals, GETPIVOTDATA                | Q1, Q2   |
| Gross profit and margin %    | Total_Sales − Quantity × Unit_Cost; margin = profit ÷ revenue | Revenue alone can hide low-margin products                        | INDEX/MATCH for cost, calculated column, pivot table | Q2, Q3   |
| Growth rate                  | Month-on-month and year-on-year change in net revenue         | Shows trend and seasonality                                       | Pivot by month and year, percentage formulas         | Q1       |
| Units sold                   | Sum of Quantity                                               | Volume view for stock planning                                    | SUMIFS                                               | Q2, Q3   |
| Weighted discount rate       | 1 − Total_Sales ÷ (Quantity × Unit_Price)                     | Shows how much price is given away                                | SUMPRODUCT                                           | Q3       |
| Cancellation and return rate | Cancelled or returned orders ÷ all orders                     | Shows revenue lost and process problems                           | COUNTIFS                                             | Q4       |
| Average delivery days        | Ship_Date − Order_Date, for delivered orders                  | Measures fulfilment speed                                         | Calculated column, AVERAGEIFS                        | Q5       |
| Average rating               | Mean of Customer_Rating (blanks ignored)                      | Measures customer satisfaction                                    | AVERAGEIFS                                           | Q5       |
| Revenue share                | Segment revenue ÷ total revenue, by category, region and rep  | Shows concentration and dependence                                | Pivot "% of Grand Total", RANK                       | Q2, Q6   |
| Repeat customer rate         | Customers with more than one order ÷ all customers            | Shows loyalty                                                     | UNIQUE and COUNTIF                                   | Q7       |

**Why these KPIs.** Net revenue, orders and average order value work as a set: revenue is orders times order value, so together they show where the money comes from. Profit margin stops me from chasing revenue that costs more than it earns. Growth rate gives the numbers context over time. The remaining KPIs link to levers management can pull, so each result can turn into an action.

## 6. Analysis workflow

The workflow runs from the clean table to checked findings. It is shown here in text, step by step.

**Clean table → calculated columns → pivot tables → formula cross-checks → findings → charts (Week 3) → statistics and scenarios (Week 4) → dashboard (Week 5)**

| Stage                      | What I will do                                                                                | Excel features                                                                    | Output                       |
|----------------------------|-----------------------------------------------------------------------------------------------|-----------------------------------------------------------------------------------|------------------------------|
| 1\. Prepare                | Add calculated columns to tblSales: Year, Month, Quarter, Delivery_Days, Unit_Cost, Profit    | Table structured references, INDEX/MATCH, TEXT, EOMONTH                           | Analysis-ready table         |
| 2\. Overview               | Calculate the headline KPIs: revenue, orders, AOV, units, profit, margin                      | SUMIFS, COUNTIFS, AVERAGEIFS, MEDIAN                                              | KPI summary                  |
| 3\. Trends                 | Revenue and orders by month and year; month-on-month and year-on-year change; moving average  | Pivot table with date grouping, percentage formulas, AVERAGE over a rolling range | Trend tables (H1, H2)        |
| 4\. Segments               | Revenue and profit by category, product, region, city and rep; ranking and Pareto share       | Pivot tables, slicers, RANK, SORTBY, running total                                | Ranked tables (H3, Q2, Q6)   |
| 5\. Discounts and profit   | Group orders into discount bands; compare units per order, revenue and margin                 | Pivot table, SUMPRODUCT, CORREL                                                   | Discount analysis (H4)       |
| 6\. Operations and quality | Cancellation and return rates, delivery days and ratings by group                             | COUNTIFS, AVERAGEIFS, pivot table                                                 | Rate tables (H5, H6)         |
| 7\. Customers              | Count repeat customers and their share of revenue                                             | UNIQUE, COUNTIF, SUMPRODUCT                                                       | Repeat customer figures (Q7) |
| 8\. Check                  | Reconcile every pivot total with a direct SUM of the table; rerun KPIs without estimated rows | SUM, GETPIVOTDATA, IF                                                             | Validation table             |
| 9\. Record                 | Write each finding against its hypothesis: supported, not supported, or unclear               | Notes in the workbook                                                             | Findings list                |

**Advanced Excel features and where they are used**

| Feature                                                         | Where                                                           |
|-----------------------------------------------------------------|-----------------------------------------------------------------|
| Pivot tables and slicers                                        | Trends, segments, discount bands, cancellations                 |
| Array and dynamic array formulas (UNIQUE, FILTER, SORT, SORTBY) | Customer counts, top-N lists, rankings                          |
| SUMPRODUCT                                                      | Weighted discount rate, conditional sums across several columns |
| INDEX/MATCH or XLOOKUP                                          | Unit cost from Product_Master                                   |
| SUMIFS, COUNTIFS, AVERAGEIFS                                    | All KPI calculations                                            |
| CORREL and FORECAST.LINEAR                                      | Discount and delivery relationships, a simple forecast          |
| Conditional formatting                                          | Highlighting top and bottom segments                            |

**Key formulas**

| KPI                               | Formula                                                                                                                                                      |
|-----------------------------------|--------------------------------------------------------------------------------------------------------------------------------------------------------------|
| Net revenue                       | =SUMIFS(tblSales\[Total_Sales\],tblSales\[Order_Status\],"\<\>Cancelled",tblSales\[Order_Status\],"\<\>Returned")                                            |
| Orders                            | =COUNTIFS(tblSales\[Order_Status\],"\<\>Cancelled",tblSales\[Order_Status\],"\<\>Returned")                                                                  |
| Delivery days (calculated column) | =IF(tblSales\[@\[Ship_Date\]\]="","",tblSales\[@\[Ship_Date\]\]-tblSales\[@\[Order_Date\]\])                                                                 |
| Profit (calculated column)        | =tblSales\[@\[Total_Sales\]\]-tblSales\[@Quantity\]\*INDEX(Product_Master!\$E\$2:\$E\$24,MATCH(tblSales\[@\[Product_ID\]\],Product_Master!\$A\$2:\$A\$24,0)) |
| Repeat customer rate              | =SUM(--(COUNTIF(tblSales\[Customer_ID\],UNIQUE(tblSales\[Customer_ID\]))\>1))/ROWS(UNIQUE(tblSales\[Customer_ID\]))                                          |
| Year-on-year growth               | =Revenue2025/Revenue2024-1                                                                                                                                   |

## 7. Timeline

The analysis fits into about two working weeks, and the later weekly tasks build on it.

| Phase                        | When         | Work                                                                        | Output                          |
|------------------------------|--------------|-----------------------------------------------------------------------------|---------------------------------|
| 1\. Plan and prepare         | Days 1 to 2  | Confirm questions and KPIs, add calculated columns                          | This plan, analysis-ready table |
| 2\. Core analysis            | Days 3 to 5  | KPI summary, trends, segment pivots                                         | KPI and pivot sheets            |
| 3\. Deeper analysis          | Days 6 to 8  | Discounts and profit, cancellations, delivery and ratings, repeat customers | Findings against H1 to H6       |
| 4\. Check                    | Days 9 to 10 | Reconcile totals, run the estimated-rows check                              | Validation table                |
| 5\. Visualisation            | Week 3       | Charts and a visual report from these results                               | Charts report                   |
| 6\. Statistics and scenarios | Week 4       | Regression, descriptive statistics and what-if models                       | Statistics report               |
| 7\. Dashboard                | Week 5       | Interactive dashboard with slicers                                          | Final dashboard and report      |

## 8. Expected outcomes

By the end of the analysis I expect to have:

- A KPI summary table covering revenue, orders, average order value, profit and margin.

- Monthly and yearly trend tables that show the seasonal pattern and the growth between the two years.

- Ranked tables of categories, products, regions, cities and reps, with each one's share of revenue and profit.

- A comparison of discount levels against units sold and margin.

- Cancellation, return, delivery and rating tables by group.

- A verdict for each hypothesis (supported, not supported or unclear) with the evidence behind it.

- A short list of recommendations, such as where to focus stock, whether the discount policy needs changing, and which order problems to fix first.

These results will feed directly into the charts in Week 3, the statistical models in Week 4 and the dashboard in Week 5.

## 9. Assumptions and limitations

- Amounts are in Indian rupees, as the file does not state a currency.

- Net revenue excludes Cancelled and Returned orders. Pending and Shipped orders are counted as sales, which could be changed if the business treats them differently.

- Unit cost comes from the product master and is assumed to be fixed over the two years.

- Two years of data is enough to compare 2024 with 2025, but too little to be sure a seasonal pattern repeats every year.

- A relationship between two measures, such as discount and quantity, does not prove that one causes the other.

- A few values are estimates from the cleaning stage, and 3 rows have no total. Their effect is small, and I test it in the check stage.
