# Data Visualisation Report: Retail Sales Dataset

> **Text-only copy** of the original Word report. Screenshots and chart images were left out on purpose (the screenshots show raw spreadsheets). Sales-rep names are replaced by pseudonyms (Rep_01 to Rep_08).

This report turns the cleaned retail sales table (1,499 orders, January 2024 to December 2025) into ten Excel visuals. Each one answers a question from my analysis plan, and the report explains why I chose the chart, how I built it, what it shows and what a manager could do with it.

## 1. Objective and approach

The objective is to show clearly how revenue is trending, what drives revenue and profit, whether discounts pay off, and where orders go wrong. I used PivotCharts, standard charts, conditional formatting and sparklines, and matched each chart type to the question.

**Design rules I followed**

- One message per chart, stated in the title.

- Chart type chosen for the question: lines for time, bars for comparison, combo charts for two measures, a heatmap for two dimensions.

- No 3D charts. Columns and bars start at zero, so differences are not exaggerated.

- The same colours throughout: dark blue for the main series, grey for comparison, orange for something to look at.

- Every chart has a title, axis titles, readable labels and the unit (₹).

- Revenue visuals leave out Cancelled and Returned orders. Order-quality visuals use all orders.

## 2. Data and preparation

| Item            | Detail                                                                                              |
|-----------------|-----------------------------------------------------------------------------------------------------|
| Source          | Excel Table tblSales in business_sales_data_clean.xlsx, plus the Product_Master sheet for unit cost |
| Size and period | 1,499 orders, 1 January 2024 to 31 December 2025                                                    |
| Net revenue     | Total_Sales excluding Cancelled and Returned orders: about ₹12.4 million from 1,313 orders          |
| Profit          | Total_Sales − Quantity × Unit_Cost                                                                  |
| Rows skipped    | 3 rows with no Total_Sales are ignored automatically by sums and averages                           |

I added calculated columns to the table. Typing a formula in the first row of a new column makes Excel fill it down the whole table.

| Column        | Formula                                                                                                                          | Used for                                                |
|---------------|----------------------------------------------------------------------------------------------------------------------------------|---------------------------------------------------------|
| Year          | =YEAR(\[@\[Order_Date\]\])                                                                                                       | Trend charts                                            |
| Month         | =TEXT(\[@\[Order_Date\]\],"mmm")                                                                                                 | Monthly charts (pivot tables sort Jan to Dec correctly) |
| Year_Month    | =TEXT(\[@\[Order_Date\]\],"yyyy-mm")                                                                                             | Sparklines                                              |
| Is_net        | =IF(OR(\[@\[Order_Status\]\]="Cancelled",\[@\[Order_Status\]\]="Returned"),0,1)                                                  | Filter for revenue visuals                              |
| Lost_Flag     | =1-\[@\[Is_net\]\]                                                                                                               | Cancellation and return rate                            |
| Unit_Cost     | =INDEX(Product_Master!\$E\$2:\$E\$24,MATCH(\[@\[Product_ID\]\],Product_Master!\$A\$2:\$A\$24,0))                                 | Profit                                                  |
| Profit        | =IF(\[@\[Total_Sales\]\]="","",\[@\[Total_Sales\]\]-\[@Quantity\]\*\[@\[Unit_Cost\]\])                                           | Margin charts                                           |
| Delivery_Days | =IF(\[@\[Ship_Date\]\]="","",\[@\[Ship_Date\]\]-\[@\[Order_Date\]\])                                                             | Delivery chart                                          |
| Delivery_Band | =IF(\[@\[Delivery_Days\]\]="","",IF(\[@\[Delivery_Days\]\]\<=2,"1-2 days",IF(\[@\[Delivery_Days\]\]\<=4,"3-4 days","5-7 days"))) | Rating by delivery speed                                |

All pivot tables sit on one sheet named Pivots. Revenue pivots have Is_net in the Filters area, set to 1. I also added slicers for Year, Region and Category (Insert \> Slicer) and connected them to several pivots through Report Connections, so one click filters many visuals at once.

## 3. The visuals

### V1. Monthly net revenue, 2024 vs 2025 (PivotChart, line)

**Question.** How is revenue trending, and when are the peaks?

**Why this chart.** A line chart is the standard choice for change over time. Putting both years on the same 12-month axis lets me compare the same month across years and see seasonality.

**How I built it.**

1.  Insert \> PivotChart, from tblSales, on the Pivots sheet.

2.  Month in Axis, Year in Legend, Sum of Total_Sales in Values, and Is_net in Filters set to 1.

3.  Changed the chart type to Line with Markers. Formatted 2024 in grey and 2025 in dark blue, with the number format 0.0,,"M".

4.  Added the title "Net revenue by month, 2024 vs 2025 (₹ million)" and axis titles.

**What it shows.** Net revenue rose from about ₹5.46 million in 2024 to ₹6.98 million in 2025 (+27.9%), while orders grew 18.8% (600 to 713), so the average order value also rose (about ₹9,100 to ₹9,800). The fourth quarter made up 30.5% of 2024 revenue and 34.9% of 2025, against 25% if sales were even. December 2025 was the peak at ₹1.02 million. January 2025 (₹0.80 million) was more than double January 2024, with about ₹0.47 million of it from Electronics. In 2024 the strongest months were May, June and December, and November was below average.

**Business implication.** Plan stock and staff for the fourth quarter, and check what drove January 2025 to see whether it can be repeated.

**Figure 1.** Net revenue by month, 2024 vs 2025 (₹ million)

### V2. Net revenue by category (PivotChart, bar)

**Question.** Which categories bring in the money?

**Why this chart.** Horizontal bars sorted from largest to smallest are the easiest way to compare categories with long names. A pie chart would be hard to read here, because the slices differ so much in size.

**How I built it.**

1.  Insert \> PivotChart: Category in Axis, Sum of Total_Sales in Values, Is_net set to 1.

2.  Sorted the values from largest to smallest.

3.  Chose Clustered Bar, ticked "Categories in reverse order" on the axis so the largest bar is on top, and added data labels in ₹ million.

4.  Connected the Year and Region slicers to this pivot.

**What it shows.** Electronics (₹4.93 million, 39.6%) and Furniture (₹4.40 million, 35.4%) bring in 75% of net revenue. Health & Fitness adds 14.3%, Apparel 9.0% and Stationery only 1.6% (₹0.20 million), even though Stationery accounts for 23% of the orders.

**Business implication.** Revenue depends heavily on two categories. Stationery brings volume but very little money.

**Figure 2.** Net revenue by category (₹ million)

 

### V3. Pareto chart of products (combo)

**Question.** How concentrated is revenue across the 23 products?

**Why this chart.** A Pareto chart combines columns (revenue by product) with a cumulative percentage line. It shows at a glance how few products carry most of the revenue.

**How I built it.**

1.  Insert \> PivotChart: Product_Name in Axis, Sum of Total_Sales twice in Values, Is_net set to 1. Sorted from largest to smallest.

2.  On the second Total_Sales field: Value Field Settings \> Show Values As \> % Running Total In \> Product_Name.

3.  Changed the chart to Combo: columns for the first series, a line on the secondary axis (0 to 100%) for the second.

4.  Added a data label on the point where the line passes 80%.

**What it shows.** 9 of the 23 products produce 80% of net revenue. The 27-inch Monitor (18.0%) and Standing Desk (16.8%) together bring in about 35%, and the top four (adding the Ergonomic Office Chair and Noise-Cancelling Headphones) bring in 57%.

**Business implication.** Keep the top sellers well stocked, and review whether the products in the long tail earn their shelf space.

**Figure 3.** Pareto chart of net revenue by product

### V4. Heatmap of revenue by region and category (conditional formatting)

**Question.** Where does each category sell best?

**Why this chart.** A heatmap shows two dimensions at once. It is easier to read than a clustered chart with 20 bars, and the colours lead the eye to the strongest and weakest combinations.

**How I built it.**

1.  Insert \> PivotTable: Region in Rows, Category in Columns, Sum of Total_Sales in Values, Is_net set to 1.

2.  Selected the 20 value cells (not the totals) and applied Home \> Conditional Formatting \> Color Scales, white to dark blue.

3.  Formatted the numbers in ₹ million and linked the Year slicer.

**What it shows.** North is the top region with ₹3.61 million (29.0%), against 23% to 24% for the other three. The largest single cell is North Furniture (₹1.47 million). Electronics is strong everywhere (₹1.14 to ₹1.31 million per region), and Stationery is weak everywhere. Furniture in East (₹0.90 million) and South (₹0.94 million) is well below North.

**Business implication.** North is a model for selling furniture. The same approach could be tried in East and South.

**Figure 4.** Heatmap of net revenue by region and category (₹ million)

### V5. Revenue and profit margin by category (combo chart)

**Question.** Does the biggest category also earn the best margin?

**Why this chart.** Revenue (₹) and margin (%) have different scales, so I used columns for revenue and a line on a secondary axis for margin. Both can be read on the same chart without one hiding the other.

**How I built it.**

1.  PivotChart: Category in Axis, Sum of Total_Sales in Values, Is_net set to 1.

2.  PivotTable Analyze \> Fields, Items & Sets \> Calculated Field, named Margin, with the formula = Profit / Total_Sales.

3.  Added Margin to Values, changed that series to a line with markers on the secondary axis, and formatted it as a percentage.

**What it shows.** Apparel has the highest margin (39.4%) but only ₹1.12 million of revenue. Electronics, the biggest category, has the lowest margin (26.1%). Furniture earned about the same profit as Electronics (₹1.30 million against ₹1.29 million) on ₹0.53 million less revenue. The overall margin is 29.5%.

**Business implication.** Ranking by revenue is misleading. Furniture and Apparel deserve more push, and Electronics pricing and cost need a closer look.

**Figure 5.** Net revenue and profit margin by category

### V6. Discount level against margin and order size (combo chart)

**Question.** Do discounts sell enough extra units to be worth it?

**Why this chart.** I put margin as columns and average quantity as a line on the same chart, across discount levels. If discounts worked, the line would rise while the columns fell. If the line stays flat, the discount buys nothing.

**How I built it.**

1.  PivotChart: Discount_level in Axis, the Margin calculated field and Average of Quantity in Values, Is_net set to 1.

2.  Changed the chart to Combo, with Average of Quantity as a line on the secondary axis (starting at 0).

3.  Added data labels and a note with the CORREL result: =CORREL(tblSales\[Discount_Pct\],tblSales\[Quantity\]).

**What it shows.** Margin falls steadily as the discount rises: 33.6% with no discount, 29.8% at 5%, 25.8% at 10%, 22.2% at 15% and 17.0% at 20%. Average quantity stays between 2.4 and 2.8 units at every level, and the correlation is close to zero (about −0.04), so discounts did not lead to bigger orders. About 40% of orders had no discount, and about 15% had a discount of 15% or more.

**Business implication.** The discounts cost margin without raising order size. The 15% and 20% tiers are the first to review.

**Figure 6.** Discount level against profit margin and average quantity

 

### V7. Cancellation and return rate by category and payment method (bar charts)

**Question.** Where do orders go wrong?

**Why this chart.** Bars of rates (%), not counts, let groups of different size be compared fairly. I used two small bar charts, one by category and one by payment method, and coloured the highest bar orange.

**How I built it.**

1.  PivotChart on all orders (no Is_net filter): Category in Axis, Average of Lost_Flag in Values, formatted as a percentage and sorted from largest to smallest.

2.  Built a second PivotChart the same way with Payment_Method in Axis.

3.  Coloured the highest bar in each chart orange and added data labels.

**What it shows.** 12.4% of all orders were cancelled (7.0%) or returned (5.4%). Electronics has the highest rate (15.4%) and Stationery the lowest (10.5%). By payment method, Debit Card (14.1%) and Cash on Delivery (14.0%) are highest, against 10.7% for Credit Card. The gaps are a few percentage points on groups of a few hundred orders, so I treat them as pointers, not proof.

**Business implication.** Electronics is the largest category by revenue, with an average order of about ₹14,500, so each lost order costs a lot. The reasons for cancellations on Electronics, and on debit card and cash-on-delivery orders, are worth looking into.

**Figure 7.** Cancellation and return rate by category and by payment method

\*Orders with unknown payment method are excluded

 

### V8. Monthly revenue by category and region (sparklines)

**Question.** What shape does the revenue of each category and region take over the 24 months?

**Why this chart.** Sparklines are tiny line charts inside cells. They let me compare the shape of many series in one small table, instead of building ten more large charts.

**How I built it.**

1.  PivotTable: Category in Rows, Year_Month in Columns, Sum of Total_Sales in Values, Is_net set to 1.

2.  Copied the values to a normal range, so the sparklines do not break when the pivot refreshes.

3.  Insert \> Sparklines \> Line, with the 24 monthly cells as the data range and a cell at the end of each row as the location.

4.  Turned on the High Point (green) and Low Point (red) markers. Repeated the steps for Region.

5.  Measured how jumpy each series is with =STDEV.S(range)/AVERAGE(range).

**What it shows.** Each sparkline has its own axis, so it shows shape, and the numbers beside it show scale. Electronics is the most volatile (variation 0.62), with a peak in December 2025 (₹0.61 million), because a few large orders swing the month. Furniture is steadier (0.39) and peaked in May 2024. Stationery is flat and small. Among the regions, North is the steadiest (0.38) and peaked in December 2025, while East is the most volatile (0.66).

**Business implication.** Large orders make monthly sales lumpy, especially in Electronics, so forecasts should use a longer window than one month.

**Figure 8.** Monthly net revenue by category and region, with sparklines (₹ thousand)

### V9. Average rating by delivery speed (column chart)

**Question.** Does faster delivery lead to better ratings?

**Why this chart.** A column chart of the average rating for each delivery band is the simplest way to compare three groups. I fixed the axis at 0 to 5 so that small differences are not exaggerated.

**How I built it.**

1.  PivotChart: Delivery_Band in Axis, Average of Customer_Rating in Values. Blank ratings and blank delivery times are ignored automatically.

2.  Chose Clustered Column, set the vertical axis from 0 to 5 and added data labels with two decimals.

3.  Checked the result with =CORREL(tblSales\[Delivery_Days\],tblSales\[Customer_Rating\]).

**What it shows.** Orders delivered in 1 to 2 days average 4.01, in 3 to 4 days 3.95 and in 5 to 7 days 3.97. The correlation is about −0.02, so there is no relationship. Delivery times are spread evenly from 1 to 7 days, averaging about 4 days. The overall average rating is 3.98, and 73% of ratings are 4 or 5.

**Business implication.** Faster delivery alone would not lift ratings here. Other factors, such as product quality and returns, are worth checking.

**Figure 9.** Average rating by delivery speed

### V10. Sales rep ranking (conditional formatting with data bars)

**Question.** How do the sales reps compare?

**Why this chart.** A ranked table with data bars shows the exact values and the ranking together, so I did not need another large chart. It also uses conditional formatting, which makes the leaders easy to spot.

**How I built it.**

1.  PivotTable: Sales_Rep in Rows, with Sum of Total_Sales, Count of Order_ID and Average of Total_Sales (average order value) in Values, Is_net set to 1. Sorted by revenue.

2.  Selected the revenue cells and applied Home \> Conditional Formatting \> Data Bars with a blue gradient fill.

3.  Applied a colour scale to the average order value column.

**What it shows.** Rep_02 leads with ₹1.86 million from 164 orders, about ₹11,300 per order. Rep_03 has the most orders (192), but only about ₹8,500 per order and ₹1.62 million. Rep_08 is lowest at ₹1.26 million. 21 orders (₹0.34 million) are Unassigned.

**Business implication.** Order value, not order count, separates the reps. It is worth checking whether the top reps sell more Electronics and Furniture.

**Figure 10.** Sales rep ranking: net revenue, orders and average order value

## 3.1 Supporting calculations

These cells check figures quoted in the text

## 4. Key insights and business implications

| Insight                                                                                        | Business implication                                                              | Visual |
|------------------------------------------------------------------------------------------------|-----------------------------------------------------------------------------------|--------|
| Net revenue grew 27.9% from 2024 to 2025, and the fourth quarter is the strongest              | Plan stock and staff for Q4, and find out what drove January 2025                 | V1     |
| Electronics and Furniture bring in 75% of revenue, and 9 of 23 products bring in 80%           | Protect the top sellers and review the long tail                                  | V2, V3 |
| North brings in 29% of revenue and leads in furniture                                          | Try its furniture approach in East and South                                      | V4     |
| Furniture earns as much profit as Electronics on less revenue, and Apparel has the best margin | Push Furniture and Apparel, and check Electronics pricing and cost                | V5     |
| Discounts cut margin from 33.6% to 17.0% without raising order size                            | Tighten discounts, starting with the 15% and 20% tiers                            | V6     |
| 12.4% of orders are cancelled or returned, most often in Electronics                           | Look into the causes in Electronics and on debit card and cash-on-delivery orders | V7     |
| Electronics sales are lumpy from month to month                                                | Forecast over longer windows                                                      | V8     |
| Delivery speed does not relate to ratings                                                      | Look at other drivers of satisfaction                                             | V9     |
| Reps differ in order value, not order count                                                    | Share what the top performers do                                                  | V10    |

## 5. Hypotheses check

These are the hypotheses from my analysis plan.

| Hypothesis                                                         | Result           | Evidence                                                                                        |
|--------------------------------------------------------------------|------------------|-------------------------------------------------------------------------------------------------|
| H1: Sales are higher in October to December                        | Partly supported | Q4 was 30.5% and 34.9% of revenue, above the even 25%, but November 2024 was below average (V1) |
| H2: Revenue grew from 2024 to 2025                                 | Supported        | Revenue +27.9%, orders +18.8% (V1)                                                              |
| H3: A few categories bring in most of the revenue                  | Supported        | Two categories bring in 75%, and 9 products bring in 80% (V2, V3)                               |
| H4: Discounts raise units per order but lower profit               | Partly supported | Margin fell with every discount step, but units did not rise (V6)                               |
| H5: Cancellations and returns differ by category or payment method | Weakly supported | Gaps of only a few percentage points (V7)                                                       |
| H6: Faster delivery goes with higher ratings                       | Not supported    | Ratings are flat across delivery bands (V9)                                                     |

## 6. Limitations

- Net revenue excludes Cancelled and Returned orders. Pending and Shipped orders are counted as sales.

- A few values are estimates from the cleaning stage (2 quantities and 3 prices), and 3 rows have no total. Their effect on the totals is small.

- Two years of data show that revenue grew, but are too little to prove the seasonal pattern repeats every year.

- The charts show relationships, not causes. A discount that does not raise order size does not prove that discounts never work.

- Some groups are small, so the differences in V7 may be partly chance.

- Sparklines show shape only. The scale is in the table beside them.

- Amounts are assumed to be in Indian rupees, as the file does not state a currency.
