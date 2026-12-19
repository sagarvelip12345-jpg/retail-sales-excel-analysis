# Data dictionary: `data/sales_clean_anonymised.csv`

One row per order, one product per order. 1,499 rows. Dates are `YYYY-MM-DD`. Amounts are assumed INR. The data is a fictional sample made for a virtual internship project.
Columns marked **(calc)** were calculated in Excel during the analysis (formulas are in the reports).

| Column | Type | Description |
| --- | --- | --- |
| Order_ID | text | Unique order number (ORD-10001 to ORD-11500). |
| Order_Date | date | Date the order was placed. |
| Year, Month, Year_Month | calc | Taken from Order_Date (for example 2025, Dec, 2025-12). |
| Customer_ID | text | Customer code (C0001 to C0450). |
| Region | text | West, South, North or East. |
| City | text | City of delivery (20 cities, plus "Unknown"). |
| Category | text | Electronics, Furniture, Stationery, Apparel or Health & Fitness. |
| Product_ID, Product_Name | text | Matches `product_master.csv`. |
| Quantity | number | Units ordered (2 values estimated during cleaning). |
| Unit_Price | number | Selling price per unit (3 values estimated during cleaning). |
| Discount_Pct | number | Discount as a fraction (0.10 = 10%). Empty for 3 rows that could not be recovered. |
| Discount_Level_Pct | calc | Discount as a whole percent (0, 5, 10, 15, 20). |
| Payment_Method | text | Credit Card, Debit Card, UPI, Net Banking, Cash on Delivery or Unknown. |
| Sales_Rep | text | Labelled Rep_01 to Rep_08, or Unassigned. |
| Order_Status | text | Delivered, Shipped, Pending, Cancelled or Returned. |
| Is_net | calc | 1 if the order is not Cancelled or Returned, otherwise 0. |
| Lost_Flag | calc | 1 if Cancelled or Returned (= 1 − Is_net). |
| Ship_Date | date | Empty when missing or when it was earlier than the order date (54 rows). |
| Customer_Rating | number | 1 to 5. Mostly recorded for delivered orders; invalid values were cleared. |
| Total_Sales | number | Quantity × Unit_Price × (1 − Discount_Pct). Empty for 3 rows. |
| Unit_Cost | calc | Looked up from `product_master.csv`. |
| Profit | calc | Total_Sales − Quantity × Unit_Cost. |
| Profit_Margin | calc | Profit ÷ Total_Sales for the order. |
| Delivery_Days | calc | Ship_Date − Order_Date. |
| Delivery_Band | calc | 1-2 days, 3-4 days or 5-7 days. |

**Left out of this file:** Customer_Name, Customer_Email and Phone, which the analysis does not need.

**Not in this file:** the audit columns described in the cleaning report (which values were original, recovered or estimated).

# Data dictionary: `data/product_master.csv`

| Column | Description |
| --- | --- |
| Product_ID | Product code (P1001 to P5004). |
| Product_Name | Product description. |
| Category | Product category. |
| List_Price | List price per unit. |
| Unit_Cost | Cost per unit, assumed fixed over the two years. |
