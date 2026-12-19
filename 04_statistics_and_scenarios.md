# Statistical Analysis and Scenario Modelling: Retail Sales Dataset

> **Text-only copy** of the original Word report. Screenshots and chart images were left out on purpose (the screenshots show raw spreadsheets). Sales-rep names are replaced by pseudonyms (Rep_01 to Rep_08).

This report applies statistical analysis and scenario modelling in Excel to the cleaned retail sales table (1,499 orders, January 2024 to December 2025). My earlier charts showed patterns. Here I test whether those patterns are real, measure how strong they are, and then model what could happen under different business decisions.

## 1. Objective and dataset

The report answers four questions:

- What does a typical order look like, and how much do orders vary?

- What drives the value of an order, and does discounting change what customers buy?

- Which differences between groups (regions, categories, payment methods) are real, and which could be chance?

- What could revenue and profit look like next year, and under different pricing and discount decisions?

| Item            | Detail                                                                                                                                                         |
|-----------------|----------------------------------------------------------------------------------------------------------------------------------------------------------------|
| Source          | Excel Table tblSales (1,499 cleaned orders) and the Product_Master sheet for unit cost                                                                         |
| Period          | 1 January 2024 to 31 December 2025                                                                                                                             |
| Analysis sample | 1,310 net orders: orders that are not Cancelled or Returned and have a Total_Sales value                                                                       |
| Variables       | Total_Sales, Quantity, Unit_Price, Discount_Pct (0 to 20% in 5% steps), Profit, Customer_Rating, Delivery_Days, Region, Category, Payment_Method, Order_Status |
| Left out        | 186 cancelled or returned orders (used separately in the scenario model) and 3 orders with no total                                                            |
| Currency        | Indian rupees (assumed, as the file does not state one)                                                                                                        |

Profit is Total_Sales minus Quantity × Unit_Cost, with unit cost taken from the product master.

## 2. Statistical methods and why I chose them

| Method                                  | Question it answers                                     | Excel tool                                                 |
|-----------------------------------------|---------------------------------------------------------|------------------------------------------------------------|
| Descriptive statistics                  | What is a typical order, and how spread out are orders? | Data Analysis ToolPak, MEDIAN, STDEV.S, SKEW, QUARTILE.INC |
| Correlation                             | Which measures move together?                           | CORREL, ToolPak Correlation                                |
| Multiple regression                     | What drives order value, and by how much?               | ToolPak Regression, LINEST                                 |
| Simple regression                       | Does discount change quantity or margin?                | SLOPE, INTERCEPT, RSQ, LINEST                              |
| Two-sample t-test                       | Do discounted orders differ from full-price orders?     | T.TEST, ToolPak t-Test                                     |
| ANOVA                                   | Do averages differ across several groups?               | ToolPak Anova: Single Factor                               |
| Chi-square test                         | Do cancellation rates differ across groups?             | CHISQ.TEST                                                 |
| Confidence intervals                    | How precise are the averages?                           | CONFIDENCE.T                                               |
| Trend regression and forecast           | Is revenue growing, and what comes next?                | LINEST, FORECAST.LINEAR, TREND                             |
| Scenario Manager, Data Table, Goal Seek | What happens if discounts, prices or volumes change?    | Data \> What-If Analysis                                   |

I started with descriptive statistics, because every later test depends on knowing how the data is distributed. Correlation and regression then measure relationships, the tests check whether differences between groups are real, and the scenarios turn the results into decisions.

## 3. Preparing the data

1.  Filtered tblSales for Is_Net = 1 and a non-blank Total_Sales, which left 1,310 rows, and copied them as values to a new sheet named Stats.

2.  Put Quantity, Unit_Price and Discount_Pct in three adjacent columns, because the regression tool needs the X variables side by side. Total_Sales, Profit, Customer_Rating, Delivery_Days, Region and Category follow.

3.  Made a second sheet, AllOrders, with Category, Payment_Method and Order_Status for all 1,499 orders, for the cancellation tests.

4.  Turned on the Analysis ToolPak: File \> Options \> Add-ins \> Manage Excel Add-ins \> Go, and ticked Analysis ToolPak.

ToolPak results are fixed values, so I re-ran a tool whenever the data changed.

**Figure 1.** The Stats sheet with the 1,310-order analysis sample

## 4. Descriptive statistics

**Why.** Averages can mislead when data is skewed, so I checked the shape of each variable before any test.

**How I built it.**

1.  Data \> Data Analysis \> Descriptive Statistics, with the Total_Sales column as input, labels in the first row, Summary statistics ticked and Confidence Level for Mean set to 95%. I repeated this for the other variables.

2.  Added formulas for the figures I wanted to read directly: =MEDIAN(range), =QUARTILE.INC(range,1), =SKEW(range) and =STDEV.S(range)/AVERAGE(range) for the coefficient of variation.

3.  Built a histogram: Data \> Data Analysis \> Histogram, with bin limits of 2,000, 5,000, 10,000, 20,000 and 50,000.

| Variable        | n     | Mean  | Median | Std dev | Min | Q1    | Q3     | Max     | Skewness |
|-----------------|-------|-------|--------|---------|-----|-------|--------|---------|----------|
| Total_Sales (₹) | 1,310 | 9,494 | 3,600  | 14,716  | 112 | 1,009 | 11,781 | 152,075 | 3.56     |
| Quantity        | 1,310 | 2.68  | 2      | 2.01    | 1   | 1     | 3      | 10      | 1.82     |
| Unit_Price (₹)  | 1,310 | 3,964 | 2,255  | 4,961   | 125 | 499   | 4,929  | 19,533  | 1.69     |
| Discount_Pct    | 1,310 | 5.8%  | 5.0%   | 6.0%    | 0%  | 0%    | 10%    | 20%     | 0.78     |
| Profit (₹)      | 1,310 | 2,805 | 1,231  | 3,991   | 36  | 360   | 3,614  | 40,075  | 2.98     |
| Customer_Rating | 1,134 | 3.98  | 4      | 1.07    | 1   | 3     | 5      | 5       | −1.02    |
| Delivery_Days   | 1,266 | 3.95  | 4      | 1.97    | 1   | 2     | 6      | 7       | 0.02     |

| Order value band (₹) | Orders | Share |
|----------------------|--------|-------|
| Under 2,000          | 480    | 36.6% |
| 2,000 to 5,000       | 268    | 20.5% |
| 5,000 to 10,000      | 192    | 14.7% |
| 10,000 to 20,000     | 187    | 14.3% |
| 20,000 to 50,000     | 143    | 10.9% |
| Over 50,000          | 40     | 3.1%  |

**What it shows.** Order values are heavily skewed to the right (skewness 3.56). The mean (₹9,494) is far above the median (₹3,600), because a small number of very large orders pull it up. Only 29% of orders are above the mean, 37% are under ₹2,000, and the largest 10% of orders bring in 47% of revenue. The 95% confidence interval for the mean order value is ₹8,696 to ₹10,291 (±₹798). Quantity is small and skewed (median 2 units). Ratings lean high (median 4). Delivery days are symmetric (skewness 0.02), spread evenly from 1 to 7 days.

**Business meaning.** The median is a better description of a typical order than the mean. Revenue depends on a few large orders, so the business needs to protect them.

**Figure 2.** Descriptive statistics output for Total_Sales

| *Total_Sales*           |              |
|-------------------------|--------------|
|                         |              |
| Mean                    | 9493.557481  |
| Standard Error          | 406.5855269  |
| Median                  | 3599.89      |
| Mode                    | 306.7        |
| Standard Deviation      | 14715.92491  |
| Sample Variance         | 216558445\.8 |
| Kurtosis                | 20.61471087  |
| Skewness                | 3.555963904  |
| Range                   | 151962.88    |
| Minimum                 | 111.72       |
| Maximum                 | 152074.6     |
| Sum                     | 12436560.3   |
| Count                   | 1310         |
| Confidence Level(95.0%) | 797.6305054  |
|                         |              |

**Figure 3.** Histogram of order values

## 5. Correlation analysis

**Why.** Correlation shows which measures move together, and tells me where regression is worth running.

**How I built it.** Data \> Data Analysis \> Correlation, with Quantity, Unit_Price, Discount_Pct, Total_Sales, Profit, Customer_Rating and Delivery_Days as the input range, then a colour scale on the matrix. I checked single pairs with =CORREL(range1,range2).

| Pair                              | r     | Reading           |
|-----------------------------------|-------|-------------------|
| Unit_Price and Total_Sales        | 0.75  | Strong positive   |
| Quantity and Total_Sales          | 0.36  | Moderate positive |
| Discount_Pct and Profit           | −0.16 | Weak negative     |
| Discount_Pct and Total_Sales      | −0.06 | Very weak         |
| Quantity and Unit_Price           | −0.06 | None              |
| Discount_Pct and Quantity         | −0.03 | None              |
| Customer_Rating and Delivery_Days | −0.02 | None              |

As a rule of thumb, I read an r below 0.1 as no relationship, 0.1 to 0.3 as weak, 0.3 to 0.5 as moderate and above 0.5 as strong.

**What it shows.** Order value follows unit price much more closely than quantity. Discount has almost no link with quantity, so discounts do not appear to push customers to buy more, but it is linked to lower profit. Ratings do not move with delivery time.

**Business meaning.** The mix of products sold (high-price items) matters more for revenue than the number of units per order. Correlation does not prove cause, so I follow it up with regression and tests.

**Figure 4.** Correlation matrix with colour scale

## 6. Regression analysis

### 6.1 What drives order value? (multiple regression)

**How I built it.**

1.  Data \> Data Analysis \> Regression.

2.  Input Y Range: Total_Sales. Input X Range: the three adjacent columns Quantity, Unit_Price and Discount_Pct. Ticked Labels, Confidence Level 95%, Residuals and Residual Plots, with the output on a new sheet.

3.  Checked the coefficients with =LINEST(known_y,known_x,TRUE,TRUE), entered as an array formula.

| Term         | Coefficient | Std error | t      | p-value  |
|--------------|-------------|-----------|--------|----------|
| Intercept    | −6,668      | 446       | −14.96 | \< 0.001 |
| Quantity     | 2,966       | 104       | 28.42  | \< 0.001 |
| Unit_Price   | 2.30        | 0.04      | 54.36  | \< 0.001 |
| Discount_Pct | −15,616     | 3,513     | −4.44  | \< 0.001 |

Model fit: R² = 0.735, adjusted R² = 0.734, standard error ₹7,586, F = 1,207 (significance F below 0.001), n = 1,310.

**Equation.** Total_Sales = −6,668 + 2,966 × Quantity + 2.30 × Unit_Price − 15,616 × Discount_Pct

**What it shows.** Holding the other two fixed, each extra unit adds about ₹2,966 to an order, each extra ₹1,000 of unit price adds about ₹2,300, and each extra percentage point of discount lowers the order value by about ₹156 (−15,616 × 0.01). All three effects are statistically significant. The model explains 73.5% of the variation in order value. The rest is unexplained because the real relationship is multiplicative (Total = Quantity × Price × (1 − Discount)), which a straight-line model can only approximate. I also checked the residual plot, where errors grow with order size, as I expected for a multiplicative relationship.

**Business meaning.** The model is good for ranking the drivers, not for exact prediction. Price and product mix matter most, then quantity, and discounts reduce order value.

**Figure 5.** Regression summary output (Total_Sales on Quantity, Unit_Price and Discount_Pct)

### 6.2 Does discount change quantity? (simple regression)

I used =SLOPE(Quantity,Discount_Pct), =INTERCEPT(...) and =RSQ(...), and confirmed with the ToolPak Regression output. The slope is −1.16 units per 100% of discount, which is about −0.012 units per percentage point. R² is 0.001 and the p-value is 0.21. **Discount has no significant effect on quantity.**

### 6.3 Does discount change margin? (simple regression)

I calculated each order's margin (Profit ÷ Total_Sales) and regressed it on Discount_Pct. The intercept is 38.2% and the slope is −0.735, with R² = 0.30 and p \< 0.001. **Each extra percentage point of discount lowers the order margin by about 0.74 percentage points.**

| Test                         | Slope  | R²    | p-value  | Reading                  |
|------------------------------|--------|-------|----------|--------------------------|
| Quantity on Discount_Pct     | −1.16  | 0.001 | 0.21     | No effect                |
| Order margin on Discount_Pct | −0.735 | 0.30  | \< 0.001 | Strong, significant fall |

**Business meaning.** Discounts cost margin and do not buy extra units. This confirms what the discount chart in my visualisation report showed, now with a significance test behind it.

**Figure 6.** Scatter chart of order margin against discount with trendline and equation

## 7. Hypothesis tests and confidence intervals

I used a 5% significance level for every test. A p-value below 0.05 means the difference is unlikely to be chance.

| Question                                                   | Test                                 | Result                                       | p-value  | Conclusion                |
|------------------------------------------------------------|--------------------------------------|----------------------------------------------|----------|---------------------------|
| Do discounted orders have a different quantity?            | Two-sample t-test, unequal variances | 2.62 units (789 orders) vs 2.76 (521 orders) | 0.238    | No significant difference |
| Is the margin lower when the discount is 15% or more?      | Two-sample t-test, unequal variances | 25.9% (195 orders) vs 38.1% (521 orders)     | \< 0.001 | Significantly lower       |
| Does average order value differ by region?                 | ANOVA                                | F = 1.02                                     | 0.384    | No difference             |
| Does average order value differ by category?               | ANOVA                                | F = 79.3                                     | \< 0.001 | Strong difference         |
| Do ratings differ by region?                               | ANOVA                                | F = 1.45                                     | 0.226    | No difference             |
| Do cancellation and return rates differ by category?       | Chi-square                           | χ² = 5.29, df = 4                            | 0.259    | No significant difference |
| Do cancellation and return rates differ by payment method? | Chi-square                           | χ² = 2.62, df = 4                            | 0.624    | No significant difference |

**How I ran them.**

1.  **t-tests.** Put the two groups in separate columns, then used Data Analysis \> t-Test: Two-Sample Assuming Unequal Variances, or =T.TEST(range1,range2,2,3). The margin figures are averages of order margins, so they differ slightly from the revenue-weighted margins in my charts.

2.  **ANOVA.** Put each region (or category) in its own column and ran Data Analysis \> Anova: Single Factor. The averages by region are East ₹9,091, North ₹9,697, South ₹8,706 and West ₹10,669. By category they are Furniture ₹18,333, Electronics ₹14,545, Health & Fitness ₹8,452, Apparel ₹5,270 and Stationery ₹652.

3.  **Chi-square.** Counted cancelled or returned orders and other orders for each group with COUNTIFS, calculated the expected counts as row total × column total ÷ grand total, and ran =CHISQ.TEST(observed,expected). The payment test leaves out the 20 orders with an unknown payment method.

**What it shows.** Category changes the order value a lot, but region does not. Discounts reduce margin significantly and do not change quantity. The differences in cancellation and return rates that looked meaningful in my bar charts (15.4% for Electronics against 10.5% for Stationery) are **not statistically significant**, so they may be chance. This changes my earlier reading of that chart from "weakly supported" to "not supported".

### Confidence intervals

I used =CONFIDENCE.T(0.05,STDEV.S(range),COUNT(range)) to get the margin of error, and added it to and subtracted it from the mean.

| Measure         | Mean  | 95% margin | Interval        |
|-----------------|-------|------------|-----------------|
| Order value (₹) | 9,494 | ±798       | 8,696 to 10,291 |
| Quantity        | 2.68  | ±0.11      | 2.57 to 2.79    |
| Customer rating | 3.98  | ±0.06      | 3.91 to 4.04    |
| Delivery days   | 3.95  | ±0.11      | 3.84 to 4.06    |

**Figure 7.** t-test output (quantity, discounted against full price)

 

**Figure 8.** ANOVA output (order value by category)

**Figure 9.** Chi-square test: observed counts, expected counts and CHISQ.TEST result

## 8. Revenue trend and forecast

**Why.** I wanted to know whether the growth in my charts is a real trend, and what revenue to expect in 2026.

**How I built it.**

1.  Built a table of monthly net revenue for the 24 months, with a time index t (1 to 24) and a Q4 flag (1 for October to December, 0 otherwise).

2.  Trend only: Data Analysis \> Regression with revenue as Y and t as X. I checked it with =SLOPE(), =INTERCEPT() and =RSQ().

3.  Trend plus Q4: ran the regression again with t and the Q4 flag as two adjacent X columns, and checked it with =LINEST().

4.  Forecast: for the trend-only model, =FORECAST.LINEAR(25,revenue_range,t_range) and its fill-down for t = 25 to 36. For the second model, intercept + slope × t + Q4 coefficient × Q4 flag. Charted actual and forecast revenue together.

| Model         | Equation                                      | R²    | Notes                                                            |
|---------------|-----------------------------------------------|-------|------------------------------------------------------------------|
| Trend only    | Revenue = 337,350 + 14,467 × t                | 0.276 | Slope p = 0.008                                                  |
| Trend plus Q4 | Revenue = 344,134 + 10,804 × t + 156,037 × Q4 | 0.384 | Trend p = 0.046, Q4 p = 0.069, standard error ₹160,053 per month |

**What it shows.** Monthly revenue is rising by about ₹14,500 each month, and the trend is statistically significant. In the second model, Q4 months are about ₹156,000 higher than other months, but with p = 0.069 that effect is only suggestive at the 5% level. The model explains 38% of the month-to-month variation. The rest is noise from a few large orders.

| 2026 forecast                        | Revenue              | Change vs 2025 (₹6.98 million) |
|--------------------------------------|----------------------|--------------------------------|
| Trend only                           | ₹9.34 million        | +33.9%                         |
| Trend plus Q4 (my base case)         | ₹8.55 million        | +22.5%                         |
| Rough 95% range around the base case | ₹7.5 to ₹9.6 million |                                |

The range is 1.96 × ₹160,053 × √12 on either side of the base case (about ±₹1.09 million). The base case puts Q4 2026 at about ₹2.63 million (October ₹867,000, November ₹878,000, December ₹889,000), roughly 31% of the year.

**Business meaning.** Plan stock and staff around ₹8.5 million for 2026, but keep a budget for the range, because 24 months of data is short and the trend is assumed to continue in a straight line.

**Figure 10.** Monthly regression output and the chart of actual revenue with the 2026 forecast

## 9. Scenario modelling

I built the scenarios on a sheet named Model. Each input sits in one cell, and the results are formulas, so a change in an input updates everything. I used three tools: Scenario Manager for combined scenarios, a two-variable Data Table for price against volume, and Goal Seek for break-even points.

**Baseline (1,310 net orders).**

| Item                                | Amount                                             |
|-------------------------------------|----------------------------------------------------|
| Net revenue                         | ₹12,436,560                                        |
| Cost                                | ₹8,762,630                                         |
| Profit                              | ₹3,673,930 (margin 29.5%)                          |
| Cancelled and returned orders (186) | Revenue ₹1,378,762, cost ₹941,810, profit ₹436,952 |

| Discount level | Orders | Revenue (₹) | Profit (₹) |
|----------------|--------|-------------|------------|
| 0%             | 521    | 5,237,321   | 1,758,111  |
| 5%             | 333    | 3,256,363   | 970,133    |
| 10%            | 261    | 2,592,752   | 667,742    |
| 15%            | 128    | 936,568     | 207,758    |
| 20%            | 67     | 413,556     | 70,186     |

### 9.1 Scenario Manager: discount cap, volume loss and recovered orders

**The question.** What happens to profit if I cap discounts, lose some volume on the capped orders, and win back some cancelled or returned orders?

**How I built it.**

1.  On the Model sheet, created three input cells: Cap (the highest discount allowed), Loss (the share of volume lost on orders that exceed the cap) and Recovery (the share of cancelled and returned orders won back).

2.  Named the columns of the analysis sample as ranges (Net_Qty, Net_Price, Net_Disc, Net_UnitCost) and the lost-order totals as Lost_Revenue and Lost_Cost.

3.  Wrote the outputs as formulas:

    - Revenue: =SUMPRODUCT(Net_Qty\*IF(Net_Disc\>Cap,1-Loss,1)\*Net_Price\*(1-IF(Net_Disc\>Cap,Cap,Net_Disc)))+Recovery\*Lost_Revenue

    - Cost: =SUMPRODUCT(Net_Qty\*IF(Net_Disc\>Cap,1-Loss,1)\*Net_UnitCost)+Recovery\*Lost_Cost

    - Profit: =Revenue-Cost, and margin: =Profit/Revenue

4.  Data \> What-If Analysis \> Scenario Manager \> Add, once for each scenario below, with Cap, Loss and Recovery as the changing cells. Then Summary, with Revenue, Profit and Margin as the result cells.

5.  Checked the model: a cap of 20% with no loss and no recovery gives back the baseline exactly.

| Scenario   | Cap          | Volume loss on capped orders | Recovered lost orders | Revenue (₹) | Profit (₹) | Margin | Profit change    |
|------------|--------------|------------------------------|-----------------------|-------------|------------|--------|------------------|
| Baseline   | 20% (no cap) | 0%                           | 0%                    | 12,436,560  | 3,673,930  | 29.5%  | —                |
| Cautious   | 15%          | 20%                          | 0%                    | 12,374,527  | 3,680,571  | 29.7%  | +6,641 (+0.2%)   |
| Base       | 10%          | 10%                          | 10%                   | 12,535,532  | 3,785,939  | 30.2%  | +112,009 (+3.0%) |
| Optimistic | 10%          | 0%                           | 25%                   | 12,888,037  | 3,889,955  | 30.2%  | +216,025 (+5.9%) |

To see how much each part matters, I also ran the cap on its own, without recovered orders:

| Cap | Volume loss on capped orders | Orders affected | Profit change     |
|-----|------------------------------|-----------------|-------------------|
| 10% | 0%                           | 195             | +₹106,787 (+2.9%) |
| 10% | 10%                          | 195             | +₹68,314 (+1.9%)  |
| 10% | 20%                          | 195             | +₹29,841 (+0.8%)  |
| 5%  | 0%                           | 456             | +₹331,768 (+9.0%) |

**What it shows.** Profit does not fall in any of the three scenarios, even in the cautious case where 20% of the volume on capped orders is lost. The cap does most of the work, and winning back cancelled orders adds more.

**Figure 11.** Scenario Manager summary report

### 9.2 Data Table: price against volume

**The question.** If I raise prices, how much volume can I lose before profit falls?

**How I built it.**

1.  On the Model sheet, created two input cells: Price change and Volume change. Revenue (R) and cost (C) are the baseline figures.

2.  In the top-left corner of the table, wrote the output formula: =(R\*(1+Price)\*(1+Vol)-C\*(1+Vol))/(R-C)-1, the change in profit.

3.  Put the price changes (0%, 2%, 4%, 6%) down the first column and the volume changes (0% to −10%) across the first row.

4.  Selected the whole block and used Data \> What-If Analysis \> Data Table, with the Row input cell set to Volume change and the Column input cell set to Price change.

| Price change \\ Volume change | 0%     | −2%    | −4%    | −6%    | −8%    | −10%   |
|-------------------------------|--------|--------|--------|--------|--------|--------|
| 0%                            | 0.0%   | −2.0%  | −4.0%  | −6.0%  | −8.0%  | −10.0% |
| +2%                           | +6.8%  | +4.6%  | +2.5%  | +0.4%  | −1.8%  | −3.9%  |
| +4%                           | +13.5% | +11.3% | +9.0%  | +6.7%  | +4.5%  | +2.2%  |
| +6%                           | +20.3% | +17.9% | +15.5% | +13.1% | +10.7% | +8.3%  |

**What it shows.** A 2% price rise adds profit unless volume falls by more than 6.3%. For a 4% rise the limit is 11.9%, and for a 6% rise it is 16.9%. These are what-if figures: the data cannot measure how customers react to price (prices differ between products, not over time), so the volume changes are assumptions. I applied the price change to all net orders and kept the unit cost fixed.

**Figure 12.** Two-variable Data Table of profit change

### 9.3 Goal Seek: break-even points

| Question                                                                                 | Goal Seek setup                                                                               | Answer      |
|------------------------------------------------------------------------------------------|-----------------------------------------------------------------------------------------------|-------------|
| How much volume can be lost on capped orders before a 10% cap stops paying?              | Set cell: profit change. To value: 0. By changing: Loss                                       | 27.8%       |
| What price rise offsets a 5% fall in volume?                                             | Set cell: Data Table formula with Volume change = −5%. To value: 0. By changing: Price change | About 1.6%  |
| How much more volume would a 20% discount need to match the profit of full-price orders? | =profit_per_unit_at_0%/profit_per_unit_at_20%-1                                               | About +195% |

Profit per unit sold is ₹1,223 at no discount and ₹415 at a 20% discount. A 20% discount would need nearly three times the volume to break even, and the tests in Section 7 show that discounts do not raise volume at all.

## 10. Insights and recommendations

| Finding                                                   | Evidence                                                                                            | Recommendation                                         |
|-----------------------------------------------------------|-----------------------------------------------------------------------------------------------------|--------------------------------------------------------|
| A typical order is much smaller than the average suggests | Median ₹3,600 against mean ₹9,494; skewness 3.56; the largest 10% of orders bring in 47% of revenue | Report medians, and protect the large orders           |
| Price and product mix drive order value                   | Correlation 0.75 with unit price; category ANOVA p \< 0.001; region ANOVA p = 0.384                 | Focus on category mix, not regional differences        |
| Discounts cost margin and do not raise quantity           | Quantity p = 0.21 and 0.238; margin falls 0.74 points per point of discount (p \< 0.001)            | Cap discounts, starting with the 15% and 20% tiers     |
| A 10% cap pays off unless volume drops sharply            | Profit +₹68,000 to +₹107,000; break-even volume loss 27.8%                                          | Introduce the cap and watch volume                     |
| Cancellation and return differences may be chance         | Chi-square p = 0.259 (category) and 0.624 (payment method)                                          | Aim to reduce the overall 12.4% rate, not one category |
| Revenue is growing about ₹14,500 a month                  | Trend p = 0.008; 2026 forecast ₹8.55 million (range ₹7.5 to ₹9.6 million)                           | Plan stock around the forecast, with a range           |
| Small price rises are low risk if volume holds            | A 2% rise breaks even until volume falls 6.3%                                                       | Test a price rise on a few products first              |
| Ratings do not vary by region or delivery time            | ANOVA p = 0.226; correlation −0.02                                                                  | Look elsewhere for satisfaction drivers                |

## 11. Assumptions and limitations

- The analysis uses net orders. Cancelled and returned orders appear only in the scenario model.

- A few values are estimates from the cleaning stage (2 quantities and 3 prices), and 3 orders have no total. Their effect is small.

- Order values are skewed, and t-tests and ANOVA assume roughly normal data. The sample is large (1,310 orders) and I used the unequal-variance t-test, so the main conclusions are safe, but the p-values should be read as approximate.

- The regression is a straight-line model of a multiplicative relationship. It is good for ranking drivers, not for exact prediction.

- The forecast uses only 24 months, assumes the trend continues, and does not test for patterns between consecutive months. The range is wide for that reason.

- Scenario inputs (volume loss, recovery rate, price reaction) are assumptions, not measured values. The data cannot estimate how customers respond to price.

- Running several tests raises the chance that one looks significant by accident.

- Statistical links do not prove cause.

- Amounts are assumed to be in Indian rupees.
