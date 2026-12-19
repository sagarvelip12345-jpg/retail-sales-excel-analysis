# Data Cleaning and Preparation Report: Retail Sales Dataset

> **Text-only copy** of the original Word report. Screenshots and chart images were left out on purpose (the screenshots show raw spreadsheets). Sales-rep names are replaced by pseudonyms (Rep_01 to Rep_08).

The raw sales file held 1,535 rows and 20 columns with 15 types of data-quality problems. After cleaning, it holds 1,499 unique, standardized orders ready for pivot-table analysis.

## 1. Objective and scope

This report documents how the raw retail sales file business_sales_data.csv was assessed, cleaned and validated in Microsoft Excel, using conditional formatting, data validation, IF, VLOOKUP, INDEX/MATCH and text functions.

The goal is a dataset that is free of duplicates, consistently formatted, internally correct and ready for the analysis planned in the following weeks. Each step below states the problem, the method, the formula and the result, with before-and-after screenshots.

| **Item**        | **Detail**                                                                                                                     |
|-----------------|--------------------------------------------------------------------------------------------------------------------------------|
| Raw data        | business_sales_data.csv, 1,535 rows × 20 columns, orders from 1 Jan 2024 to 31 Dec 2025                                        |
| Reference table | product_master.csv, 23 products (ID, name, category, list price, unit cost)                                                    |
| Tool            | Microsoft Excel                                                                                                                |
| Working method  | Raw data kept untouched on its own sheet; all cleaning done on a copy (the Clean sheet), with helper columns and audit columns |

## 2. Dataset overview

Each row is one order for one product, so the file holds 1,500 distinct orders plus 35 repeated rows. It covers four regions, five product categories, eight sales reps and five payment methods. Column letters below are used in the formulas later in the report.

| **Col** | **Column**      | **Type**       | **Description**                                                 |
|---------|-----------------|----------------|-----------------------------------------------------------------|
| A       | Order_ID        | Text           | Unique order number (ORD-10001 to ORD-11500)                    |
| B       | Order_Date      | Date           | Date the order was placed                                       |
| C       | Customer_ID     | Text           | Customer code (C0001 to C0450)                                  |
| D       | Customer_Name   | Text           | Customer full name                                              |
| E       | Customer_Email  | Text           | Customer email address                                          |
| F       | Phone           | Text           | 10-digit mobile number                                          |
| G       | Region          | Text           | West, South, North or East                                      |
| H       | City            | Text           | City of delivery                                                |
| I       | Category        | Text           | Electronics, Furniture, Stationery, Apparel or Health & Fitness |
| J       | Product_ID      | Text           | Product code, matches product_master.csv                        |
| K       | Product_Name    | Text           | Product description                                             |
| L       | Quantity        | Number         | Units ordered                                                   |
| M       | Unit_Price      | Currency (INR) | Selling price per unit                                          |
| N       | Discount_Pct    | Decimal        | Discount as a fraction (0.10 = 10%)                             |
| O       | Payment_Method  | Text           | Credit Card, Debit Card, UPI, Net Banking or Cash on Delivery   |
| P       | Sales_Rep       | Text           | Sales representative who handled the order                      |
| Q       | Order_Status    | Text           | Delivered, Shipped, Pending, Cancelled or Returned              |
| R       | Ship_Date       | Date           | Date the order was shipped                                      |
| S       | Customer_Rating | Number         | Rating from 1 to 5, mostly recorded for delivered orders        |
| T       | Total_Sales     | Currency (INR) | Quantity × Unit_Price × (1 − Discount_Pct)                      |

## 3. Data quality assessment

Profiling the raw file found 15 types of problems. The register below lists each one with the number of rows affected and how it was detected. Each count says what it was measured on: the Raw sheet (1,535 rows) or the unique rows after removing duplicates (1,500).

| **\#** | **Issue**                                 | **Column(s)**                   | **Rows affected**                        | **How detected**                                                                                                                                                                          |
|--------|-------------------------------------------|---------------------------------|------------------------------------------|-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| 1      | Duplicate orders                          | Order_ID                        | 35 (raw)                                 | Excel Remove Duplicates found and removed 35 rows; duplicates also highlighted with conditional formatting                                                                                |
| 2      | Inconsistent text case and extra spaces   | Region, Category, Customer_Name | 90, 80 and 60 (unique rows)              | Pivot table showed padded values as separate items; EXACT(text, PROPER(TRIM(text))) counted the rows that differed. The filter dropdown ignores case and spacing, so it did not show them |
| 3      | Misspelt or inconsistent order status     | Order_Status                    | 50 (unique rows)                         | Filter dropdown showed the misspellings (Pendng, Cancled, Delivrd); an EXACT comparison of the cleaned and original columns found the capitalisation variants it hid                      |
| 4      | Inconsistent payment method               | Payment_Method                  | 59 (unique rows), including 20 blanks    | Filter dropdown showed COD, CC and blanks; an EXACT comparison found “Net banking”, “upi” and “UPI “ with a trailing space                                                                |
| 5      | Missing values                            | 11 columns                      | 355 blank cells (raw)                    | Conditional formatting for blanks; COUNTBLANK                                                                                                                                             |
| 6      | Dates Excel did not convert to real dates | Order_Date, Ship_Date           | 42 and 48 (unique rows)                  | ISNUMBER test; rows returning “Check” after DATEVALUE                                                                                                                                     |
| 7      | Ship date before order date               | Ship_Date, Order_Date           | 24 (unique rows, after dates converted)  | Ship_Date minus Order_Date; negative differences                                                                                                                                          |
| 8      | Impossible quantities                     | Quantity                        | 20, plus 18 blank (unique rows)          | Flag for values below 1 or above 50                                                                                                                                                       |
| 9      | Impossible unit prices                    | Unit_Price                      | 8, plus 18 blank (unique rows)           | Price compared with list price; MIN and MAX showed -499 and 9,999,999                                                                                                                     |
| 10     | Discount outside 0 to 0.3                 | Discount_Pct                    | 10, plus 35 blank (unique rows)          | Flag for values below 0 or above 0.3 (for example -0.1, 0.9, 1.5, 55)                                                                                                                     |
| 11     | Rating outside 1 to 5                     | Customer_Rating                 | 10 (unique rows)                         | Flag for values below 1 or above 5                                                                                                                                                        |
| 12     | Invalid email addresses                   | Customer_Email                  | 35, plus 66 blank (unique rows)          | FIND for exactly one “@” and a dot after it                                                                                                                                               |
| 13     | Inconsistent phone formats                | Phone                           | 54, plus 60 blank (unique rows)          | Formatting stripped, then length checked: 38 reformattable, 16 cut short to 8 digits                                                                                                      |
| 14     | Product name typos and missing IDs        | Product_Name, Product_ID        | 3 rows with misspelt names; 15 blank IDs | UNIQUE on Product_Name returned 25 values instead of 23; filter for blank IDs                                                                                                             |
| 15     | Wrong totals                              | Total_Sales                     | 77 (raw); 39 after inputs were corrected | Recalculated and compared; difference above ₹1                                                                                                                                            |

Two points affect how these counts should be read. The 345 blank cells in Customer_Rating (unique rows) are mostly orders that were not delivered, so they are not counted as missing values. Rows in issues 8, 9, 10 and 15 overlap, because a bad quantity, price or discount also makes the stored total wrong.

## 4. Cleaning strategy and decision rules

The order of the steps matters. Duplicates go first so no later count is inflated, and product IDs are repaired before prices are checked against the list price. Quantity, price and discount are fixed before totals are recalculated, because the total depends on all three. The Raw sheet is never changed, so the original values stay available as evidence. On the Clean sheet, each fix was built in a helper column, checked, and pasted back as values, with an audit column recording what changed.Back up the raw data and copy it to a working sheet named Clean; add Product_Master and Map sheets.

1.  Back up the raw data, copy it to a working sheet named Clean, and add the Product_Master and Map sheets.

2.  Remove duplicate orders.

3.  Standardise text (case and spaces).

4.  Standardise Order_Status and Payment_Method with mapping tables.

5.  Convert all dates to true Excel dates.

6.  Repair Product_ID and Product_Name with INDEX/MATCH.

7.  Correct ship dates, prices, quantities, discounts and ratings.

8.  Recalculate Total_Sales.

9.  Validate emails and phone numbers, and recover missing ones.

10. Clean City and Sales_Rep.

11. Finalise the dataset, then add conditional formatting and data validation (Section 6).

The decision rules below say what happens when a value cannot simply be corrected. Every change is recorded in an audit column, so each repaired or estimated value can be traced.

| **Issue**                           | **Decision**                                                                                                                                            | **Reason**                                                          |
|-------------------------------------|---------------------------------------------------------------------------------------------------------------------------------------------------------|---------------------------------------------------------------------|
| Duplicate orders                    | Remove Duplicates on all 20 columns, keeping the first copy                                                                                             | The copies are identical and add no information                     |
| Case and spacing                    | PROPER(TRIM()) on Region, Category and Customer_Name                                                                                                    | Pivot tables treat “WEST” and “West” as different items             |
| Status and payment variants         | Map to the standard list with VLOOKUP; blank payment methods become “Unknown”                                                                           | Keeps a controlled vocabulary                                       |
| Dates stored as text                | Convert with DATEVALUE; rebuild the rest with DATE                                                                                                      | Dates must be real dates to sort and calculate                      |
| Missing or wrong Product_ID or name | Restore from the other field using Product_Master                                                                                                       | Both fields exist in the master                                     |
| Ship date before order date         | Clear the ship date and leave it empty                                                                                                                  | The true date cannot be recovered                                   |
| Missing or invalid Unit_Price       | Recover from Total ÷ (Quantity × (1 − Discount)) if within 10% of list price; otherwise use the list price and mark it as an estimate                   | The total still holds the true price; list price is the last resort |
| Missing or invalid Quantity         | Recover from the total, accepting only whole numbers from 1 to 50; estimate only when one whole number fits; remove the row if nothing can be recovered | Quantity must be a whole number                                     |
| Missing or invalid Discount_Pct     | Recover from the total, rounded to the nearest 5% and accepted only if within half a percent; otherwise leave empty and label “Unrecoverable”           | Valid discounts in this file are 0, 5, 10, 15 and 20%               |
| Rating outside 1 to 5               | Clear the value                                                                                                                                         | The true rating cannot be recovered                                 |
| Total_Sales wrong or blank          | Recalculate every row; leave empty if the discount is missing                                                                                           | Total is a derived field                                            |
| Invalid or blank email or phone     | Validate, then fill from another order of the same customer; otherwise leave blank                                                                      | Each customer has one email and one phone, checked first            |

## 5. Step-by-step cleaning process

Each step follows the same pattern: the problem, the method, the formula and the result. Row references are shown for the first data row and filled down the column*.* (Row 1536 is the Raw sheet’s last row, not the Clean sheet’s.)

**Step 1: Back up the data and set up the workbook**

**Problem.** Cleaning in place would destroy the evidence of the original errors.

**Method.** Import business_sales_data.csv into a sheet named Raw, copy it to Clean, and import product_master.csv as Product_Master. Add a Map sheet for the lookup tables used in Step 4.

**Result.** Raw data stays unchanged; all fixes happen on Clean.

### Step 2: Remove duplicate orders

**Problem.** 35 orders appear twice with identical values, which would overstate sales and order counts.

**Method.** I selected all 20 data columns and used Data \> Remove Duplicates. Excel compared entire rows, so only rows identical in every column were treated as duplicates. Excel then reported how many duplicate values were found and removed.

**Result.** Rows fall from 1,535 to 1,500, one row per Order_ID. Excel reported 35 duplicate rows removed and 1,500 unique rows remaining.

### Step 3: Standardise text case and spacing

**Problem.** While building a pivot table, I noticed the same region showing up as more than one item, for example "West" and a version with extra spaces. The filter dropdown didn't show this. I compared each cell against PROPER(TRIM(text)) using EXACT and found 90 Region, 80 Category and 60 Customer_Name values with extra spaces or the wrong capitalisation (like "WEST" or "electronics").

**Method.** I inserted a helper column next to each field and used TRIM to remove extra spaces and PROPER to fix the capitalisation. I then copied the results and pasted them as values over the original columns. After refreshing the pivot table, each region and category appeared only once.

**Formula.** =PROPER(TRIM(text)), where *text* is the cell being cleaned. To count the affected cells beforehand, I used =EXACT(text, PROPER(TRIM(text))) and counted the FALSE results with =COUNTIF(range, FALSE).

**Result.** Region now has 4 values, Category has 5, and customer names are consistently capitalised.

### Step 4: Standardise Order_Status and Payment_Method

**Problem.** Both columns had the same value written in different ways, which would split into extra groups in a pivot table. Order_Status had misspellings (Pendng, Cancled, Delivrd) and capitalisation errors (DELIVERED, delivered, shipped). Payment_Method had abbreviations (COD, CC), capitalisation errors (Net banking, Credit card, upi), a trailing space ("UPI ") and 20 blank cells. The filter dropdown showed only 8 payment values, because it ignores case and spacing, so it hid several of these.

**Method.** I used UNIQUE on each column to list its values, then built a small mapping table on the Map sheet matching each variant to its standard name. I then used VLOOKUP with an exact match to bring in the cleaned name. VLOOKUP ignores case, so "DELIVERED" and "delivered" are handled by the one "Delivered" entry.

The first Payment_Method lookup returned \#N/A for the 20 blank cells, which I confirmed by comparing them side by side with the original. I wrapped the formula in IFERROR to label them "Unknown". It also turned four "UPI " rows into "Unknown", because the hidden trailing space stopped the exact match. Putting TRIM inside the lookup fixed this.

**Formula.**

- Order_Status: =VLOOKUP(text, mapping_table, 2, FALSE)

- Payment_Method: =IFERROR(VLOOKUP(TRIM(text), mapping_table, 2, FALSE), "Unknown")

where *text* is the cell being cleaned.

To count the corrected rows, I compared each cleaned column with the original using EXACT and counted the FALSE results with =COUNTIF(range, FALSE).

**Result.** 50 Order_Status rows changed (26 misspellings and 24 capitalisation errors), and 59 Payment_Method rows changed (20 blanks, 16 abbreviations, 19 capitalisation errors and 4 with a trailing space). Order_Status now has 5 values (Delivered, Shipped, Pending, Cancelled, Returned), and Payment_Method has 5 methods plus "Unknown".

**Before**

**After**

\* The blank cells are labelled as “Unknown”.

### Step 5: Convert dates to real Excel dates

**Problem.** Some dates were stored as text, so they couldn't be sorted or used in date calculations. Excel converted most of them automatically when I opened the CSV, but 42 order dates and 78 ship dates still came back as "Check" after the first conversion. The ship date total included 30 blank cells.

**Method.** I tested each cell with ISNUMBER to see whether it was already a real date, and converted the rest with DATEVALUE. Anything it couldn't read showed "Check" through IFERROR, which made those rows easy to filter.

The 42 order dates were in the format "Nov 03, 2025", which DATEVALUE didn't recognise on my system. I filtered for "Check" and rebuilt each date with DATE, pulling out the year, month and day with RIGHT, LEFT, MID and MATCH. I then pasted the results as values and formatted the column as yyyy-mm-dd.

The ship date column worked the same way. Of its 78 "Check" rows, 30 were blank cells with no date to convert, so I cleared those and left them empty. The other 48 were text dates like "Jul 17, 2024", which I fixed with the same DATE formula.

**Formula.**

- First pass: =IF(ISNUMBER(text), text, IFERROR(DATEVALUE(text), "Check"))

- For the leftovers: =DATE(RIGHT(text,4), MATCH(LEFT(text,3), month_list, 0), MID(text,5,2))

where *text* is the date cell and *month_list* is the list of month abbreviations, Jan to Dec.

**Result.** Every order date is now a real date, and COUNT returned 1,500. Ship dates are all real dates except the 30 blanks, which I left empty on purpose. The dates sort correctly from 1 Jan 2024 to 31 Dec 2025.

**Before**

**After**

\* The blanks in the ship_date column are kept as it is.

### Step 6: Repair Product_ID and Product_Name

**Problem.** 15 rows had no Product_ID, and 3 rows had a misspelt product name, so they didn’t match the product master (a reference table of the 23 valid products, with Product_ID, name, category, list price and unit cost). The Product_ID filter showed the blanks straight away. For the names, UNIQUE on Product_Name returned 25 values, but the master has only 23 products. That pointed to 2 misspelt names, “Wirless Mouse” (2 rows) and “Ergonomic Office Chiar” (1 row).

**Method.** I copied the product master into the workbook as its own sheet, Product_Master, and used INDEX/MATCH against it.

I filled the blank IDs first, by looking up each product name. My first version returned \#N/A for the 3 rows with misspelt names, because those names aren’t in the master, even though the rows already had a correct ID. I changed the formula to keep any existing ID and look one up only when the ID is blank. The EXACT comparison with the original column showed 15 rows changed, and I pasted the results as values over Product_ID.

I then rewrote every product name from its ID, since the ID is the more reliable key. Comparing with the original names showed exactly 3 changes, which matched the misspellings. I pasted the cleaned names over the original column.

Finally, I added a category check. It compares each row’s Category with the category the master holds for that Product_ID, to confirm the corrected IDs and names sit in the right category.

**Formula.**

- ID: =IF(id\<\>"", id, IFERROR(INDEX(id_column, MATCH(name, name_column, 0)), "Check"))

- Name: =IFERROR(INDEX(name_column, MATCH(id, id_column, 0)), "Check")

- Category check: =IF(category=INDEX(category_column, MATCH(id, id_column, 0)), "OK", "Mismatch")

where *id*, *name* and *category* are the cells in the same row, and the column ranges are from the Product_Master sheet.

**Result.** All 15 blank IDs are filled and the 3 misspelt names are corrected. Every Product_ID and Product_Name now matches the product master, and the category check returned “OK” for all rows.

**Before**

**After**

### Step 7: Correct prices, discounts, quantities, ratings and ship dates

**Problem.** Several numeric fields had impossible or missing values:

- 24 ship dates were earlier than the order date.

- 26 Unit_Price values were blank (18) or impossible (8: zero, negative or 9,999,999).

- 38 Quantity values were blank (18), zero or negative (13), or far too high (7, such as 150 and 999).

- 45 Discount_Pct values were blank (35) or outside the valid range (10, such as 1.5, 55, 0.9 and -0.1).

- 10 Customer_Rating values were outside 1 to 5.

**Method.** I worked in helper columns and kept the original values until each result was checked. The order mattered, because each fix relies on the one before it.

*Ship_Date.* I subtracted Order_Date from Ship_Date, labelled empty ship dates “Blank”, and flagged the 24 negative differences. The true dates can’t be recovered, so I cleared them and left the rest of each row unchanged.

*Unit_Price.* Prices vary by about 3% around the list price, so copying the list price would be inaccurate. I first fetched each product’s list price from Product_Master with INDEX/MATCH, and labelled any price more than 10% away from it as invalid. I then recovered the price from Total_Sales, which still held the true value, and accepted it only if it was within 10% of the list price. 23 rows were recovered this way. For the other 3, the total or quantity was also missing, so I used the list price and marked them as estimates.

*Quantity.* I recovered it from the total in the same way, and accepted the result only if it was a whole number between 1 and 50. 35 rows were recovered. Of the remaining 3, two had only one whole-number quantity that fitted the total, price and discount, so I used it and marked it as estimated. The third had an impossible quantity (150) and a blank total, with nothing to recover from, so I removed that row. The dataset now has 1,499 rows.

*Discount_Pct.* I recovered the discount from the total, rounded it to the nearest 5%, and accepted it only if it was within half a percent of that value. The valid discounts in this file are only 0, 5, 10, 15 and 20%, which is why the 5% rule was used. 42 rows were recovered. 3 rows could not be, because two had a blank total and the third had a stored total that matched no valid discount. I left these empty and labelled them “Unrecoverable”.

My first audit column labelled 17 recovered rows as “original”, because Excel treats a blank cell as equal to 0. I fixed the formula so it compares only when the original discount is a number.

*Customer_Rating.* A rating can’t be rebuilt from any other column, so I cleared the 10 invalid values and left them blank. Averages ignore blank cells.

**Formula.**

- Ship check: =IF(ship="","Blank",ship-order)

- List price: =INDEX(price_column, MATCH(id, id_column, 0))

- Price check: =IF(price="","Blank",IF(ABS(price/list_price-1)\>0.1,"Invalid","OK"))

- Recovered price: =ROUND(total/(qty\*(1-discount)),2)

- Recovered quantity: =total/(price\*(1-discount)), accepted only if it is a whole number from 1 to 50

- Recovered discount: =1-total/(qty\*price), then =ROUND(ROUND(calc/0.05,0)\*0.05,2)

where *total*, *qty*, *price* and *discount* are the cells in the same row.

**Result.** No price, quantity, discount or rating is out of range, and no ship date comes before its order date. Each audit column shows which rows were original, recovered from the total, estimated or unrecoverable. The 3 unrecoverable discount rows stay in the dataset with empty values, and the sums and averages ignore them.

### Step 8: Recalculate Total_Sales

**Problem.** After fixing quantity, price and discount, I checked whether each stored total still matched its inputs. 29 totals were blank, and 39 stored totals differed from quantity × price × (1 − discount) by more than ₹1. Dividing each stored total by the recalculated one showed a clear pattern: 14 were about 10% too high, 14 were about 10% too low, 10 were double the correct value, and one differed by a small amount. The data can’t tell me what caused this. In real data, it could come from manual edits, totals not updated after a price or discount change, or different calculation rules between systems.

**Method.** I rebuilt the total from the three cleaned fields and compared it with the stored total before changing anything. A ₹1 tolerance absorbed rounding, and on the correct rows the difference was never more than a paisa. Each row was labelled by the result: OK, Blank, Mismatch or Check (where the discount was still missing).

Total_Sales is a derived field, and the quantity, price and discount in these rows had already passed their own checks. So I replaced the stored totals with the recalculated value, including the 29 blanks. I kept an audit column showing which rows were original, filled or corrected, then pasted the new totals as values over the old column.

3 rows could not be recalculated, because their discount was also unrecoverable. I left Total_Sales empty for them and labelled them “Unrecoverable”. They remain in the dataset, and sums and averages ignore the blanks.

**Formula.**

- New total: =IF(AND(ISNUMBER(qty), ISNUMBER(price), ISNUMBER(discount)), ROUND(qty\*price\*(1-discount), 2), "Check")

- Comparison: =IF(new="Check", "Check", IF(total="", "Blank", IF(ABS(total-new)\>1, "Mismatch", "OK")))

where *qty*, *price*, *discount* and *total* are the cells in the same row.

**Result.** Total_Sales is now consistent with its inputs on every row except the 3 unrecoverable ones. Of 1,499 rows, about 1,430 were already correct, 27 blank totals were filled, 39 wrong totals were corrected, and 3 were left empty. A second run of the comparison showed no mismatches.

### Step 9: Validate emails and phone numbers

**Problem.** 66 emails were blank and 35 were malformed. The bad ones were of four kinds: john.doe@, not_an_email, name#gmail.com and priya@@mail.com. For phone numbers, 60 were blank and 54 were not in a clean 10-digit form. Of these, 38 were just formatted differently (+91 96678-40357, 915-224-6275 or an extra leading 0), and 16 were cut short to 8 digits.

**Method.** *Emails.* I kept an email only if it had exactly one “@” and a dot after it, and converted it to lower case. For the 101 rows with a blank or invalid email, I looked up a valid one from another order with the same Customer_ID. I first checked that no customer had two different emails, so the lookup was safe. This recovered 96 rows. The other 5 belong to customers with no valid email on any order, so I left them blank.

*Phone numbers.* I stripped the +91, dashes and spaces, then kept the last 10 digits. Anything shorter than 10 digits was cleared, since the missing digits can’t be guessed. As with emails, I filled the blank and cleared numbers from the same customer’s other orders. This recovered 75 rows, and 1 stayed blank.

I stored the phone numbers as text, because they are identifiers and not values used in calculations.

I built an audit column for each field. My first phone audit labelled almost every row “reformatted”, because the raw phone was stored as a number and the stripped version as text, so Excel saw them as different. Comparing them as text fixed it.

**Formula.**

- Email check: =IF(AND(LEN(text)-LEN(SUBSTITUTE(text,"@",""))=1, ISNUMBER(FIND(".",text,FIND("@",text)))), LOWER(TRIM(text)), "")

- Phone: strip the formatting with =SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(text,"+91",""),"-","")," ",""), then =IF(LEN(stripped)\>=10, RIGHT(stripped,10), "").

- Recover from the same customer: =IF(valid\<\>"", valid, IFERROR(INDEX(valid_range, MATCH(1, INDEX((customer_range=customer)\*(valid_range\<\>""),0), 0)), ""))

where *text* is the cell being cleaned, *valid* is the cleaned value in the same row, and the ranges cover the whole column.

**Result.** All remaining emails and phone numbers are valid and consistently formatted. 5 emails and 1 phone number are blank. The audit columns show how many rows were original, reformatted, recovered or missing.

### Step 10: *Clean City and Sales_Rep*.

**Problem.** City had 30 blank cells and Sales_Rep had 25. Neither column had spelling, case or spacing problems, and each had a normal set of values (20 cities and 8 reps). Left as they were, the blanks would show up as “(blank)” in pivot tables and in the dashboard.

**Method.** Each customer had only one city, so I filled blank cities from another order with the same Customer_ID, using INDEX/MATCH. That recovered 29 rows, and the last one, which belongs to a customer with no city on any order, was labelled “Unknown”. A Region and City pivot showed that every city sits under one region.

Sales_Rep can’t be recovered this way, because most customers were handled by more than one rep. I labelled the 25 blanks “Unassigned”, so they stay in the dataset as their own group.

**Formula.**

- City: =IF(city\<\>"", city, IFERROR(INDEX(city_range, MATCH(1, INDEX((customer_range=customer)\*(city_range\<\>""),0), 0)), "Unknown"))

- Sales_Rep: =IF(rep="", "Unassigned", rep)

where *city*, *rep* and *customer* are the cells in the same row, and the ranges cover the whole column.

**Result.** No blank cells remain in either column. City now has 20 cities plus “Unknown”, and Sales_Rep has 8 reps plus “Unassigned”.

### Step 11: Finalise the clean dataset

**Method.** I deleted the temporary helper columns and kept the audit columns, so each recovered or estimated value can still be traced. I converted the data into an Excel Table named tblSales, froze the header row and saved the file as business_sales_data_clean.xlsx. As a last check, I ran counts across the whole table to confirm that the changes from every step had worked together.

**Result.** The clean table has 1,499 rows, one per order. Dates are real dates, amounts and quantities are numbers, and the text columns are consistent. The only blanks left are the ones that can’t be recovered or are expected: 5 emails, 1 phone number, 3 discounts, 3 totals, ratings for orders that weren’t rated, and ship dates that were missing or impossible. The dataset is ready for the pivot tables and analysis in the next tasks.

## 6. Data validation and conditional formatting

Conditional formatting makes problems visible, and data validation stops new ones from being typed in. I applied the formatting rules to the Raw sheet to show the problems, and to the Clean sheet to show that they are gone.

### 6.1 Conditional formatting rules

The rules were applied to A2:T1536 on Raw and A2:T1500 on Clean. Red marks impossible or inconsistent values, orange marks wrong capitalisation or extra spaces, and yellow marks blank cells.

| **Purpose**                         | **Applies to** | **Rule**                                       | **Colour** |
|-------------------------------------|----------------|------------------------------------------------|------------|
| Duplicate order numbers             | Column A       | Highlight Cells Rules \> Duplicate Values      | Red        |
| Blank cells (not ratings)           | A2:T1536       | =AND(ISBLANK(A2),COLUMN()\<\>19)               | Yellow     |
| Wrong case or spaces: Customer_Name | Column D       | =AND(D2\<\>"",NOT(EXACT(D2,PROPER(TRIM(D2))))) | Orange     |
| Wrong case or spaces: Region        | Column G       | same, with G2                                  | Orange     |
| Wrong case or spaces: Category      | Column I       | same, with I2                                  | Orange     |
| Quantity out of range               | Column L       | =AND(ISNUMBER(\$L2),OR(\$L2\<1,\$L2\>50))      | Red        |
| Unit_Price impossible               | Column M       | =AND(ISNUMBER(\$M2),OR(\$M2\<=0,\$M2\>100000)) | Red        |
| Discount outside 0 to 30%           | Column N       | =AND(ISNUMBER(\$N2),OR(\$N2\<0,\$N2\>0.3))     | Red        |

On the Raw sheet, the rules highlighted 70 duplicate cells (35 pairs), 95 Region, 83 Category and 60 Customer_Name cells, 21 quantities, 8 prices, 10 discounts, 10 ratings, 23 ship dates and 77 totals, plus the blank cells. On the Clean sheet, only the blanks that could not be recovered remain highlighted.

### 6.2 Data validation rules

I added data validation to the Clean sheet to stop invalid values from being entered. Each rule has an input message and a Stop-style error alert.

| **Column**      | **Allow**    | **Setting**                                                          |
|-----------------|--------------|----------------------------------------------------------------------|
| Order_ID        | Custom       | =COUNTIF(\$A:\$A,A2)=1 (no duplicate order numbers)                  |
| Region          | List         | West, South, North, East                                             |
| Category        | List         | Electronics, Furniture, Stationery, Apparel, Health & Fitness        |
| Order_Status    | List         | Delivered, Shipped, Pending, Cancelled, Returned                     |
| Payment_Method  | List         | Credit Card, Debit Card, UPI, Net Banking, Cash on Delivery, Unknown |
| Quantity        | Whole number | Between 1 and 50                                                     |
| Unit_Price      | Decimal      | Greater than 0                                                       |
| Discount_Pct    | Decimal      | Between 0 and 0.3                                                    |
| Customer_Rating | Whole number | Between 1 and 5                                                      |
| Ship_Date       | Custom       | =R2\>=B2 (ship date not before order date)                           |

## 7. Before and after results

Cleaning reduced the file from 1,535 rows to 1,499 orders and removed every counted error that could be fixed. The few values that could not be recovered were left empty and labelled in the audit columns. “Before” counts are on the Raw sheet unless marked otherwise.

| **Metric**                                                            | **Before**                     | **After**                                        |
|-----------------------------------------------------------------------|--------------------------------|--------------------------------------------------|
| Total rows                                                            | 1,535                          | 1,499 (35 duplicates and 1 unusable row removed) |
| Duplicate Order_IDs                                                   | 35                             | 0                                                |
| Distinct Region spellings (case and spacing sensitive)                | 16                             | 4                                                |
| Distinct Category spellings                                           | 20                             | 5                                                |
| Distinct Order_Status spellings                                       | 11                             | 5                                                |
| Distinct Payment_Method spellings (including blank)                   | 12                             | 6 (five methods plus “Unknown”)                  |
| Dates not converted on import (Order_Date and Ship_Date, unique rows) | 42 and 48                      | 0                                                |
| Ship date before order date                                           | 26 (24 after dates converted)  | 0 (cleared)                                      |
| Blank Product_ID                                                      | 15                             | 0                                                |
| Product names not found in the master                                 | 3                              | 0                                                |
| Impossible quantities                                                 | 21                             | 0                                                |
| Impossible unit prices                                                | 8                              | 0                                                |
| Discounts outside 0 to 0.3                                            | 10                             | 0                                                |
| Ratings outside 1 to 5                                                | 10                             | 0 (cleared)                                      |
| Wrong Total_Sales                                                     | 77 (39 after inputs corrected) | 0                                                |
| Blank Total_Sales                                                     | 30                             | 3 (unrecoverable, left empty)                    |
| Missing or invalid emails (unique rows)                               | 101                            | 5                                                |
| Missing or short phone numbers (unique rows)                          | 76                             | 1                                                |
| Blank discounts or invalid (unique rows)                              | 45                             | 3                                                |

To produce these counts in Excel, build a Cleaning_Log sheet that points at Raw and Clean with COUNTA, COUNTBLANK, COUNTIF and SUMPRODUCT, so the before-and-after figures update from the data instead of being typed in.

## 8. Readiness for analysis, assumptions and conclusion

### 8.1 Readiness for further analysis

The cleaned table is ready for pivot tables, charts and statistics because every field now has one consistent meaning and format.

- **Grouping works.** Four regions, five categories, five statuses and five payment methods mean each pivot table row is a real group, not a spelling variant.

- **Time analysis works.** Dates are true Excel dates from January 2024 to December 2025, so monthly trends, seasonality and year-on-year comparisons can be built directly.

- **Totals are trustworthy.** Total_Sales is recalculated from quantity, price and discount, so revenue KPIs add up correctly, and the product master adds unit cost for profit analysis.

- **Structure supports dashboards.** The tblSales table expands automatically and works with slicers, which the Week 5 dashboard needs.

- **Duplicates are gone.** One row per order means order counts and averages are not inflated.

### 8.2 Assumptions and limitations

- Amounts are assumed to be in Indian rupees; the file does not state a currency.

- The limits used (quantity up to 50, discount up to 30%, price within 10% of list price) and the 5% discount step are assumptions drawn from the patterns in this file. Typical values are far inside them, and they can be changed.

- A blank or invalid discount is recovered from the stored total. If that total was itself wrong, the recovered discount can be off.

- Ratings are mostly blank for orders that were not delivered; this is expected and not treated as missing data.

- One row with an impossible quantity (150) and no total was removed. Two quantities were estimated from the total, price and discount, and three unit prices use the list price as an estimate. All are marked in the audit columns.

- Emails, phone numbers and cities were filled from other orders of the same customer, after checking that each customer has only one value. Customers with no valid value stay blank (City shows “Unknown”).

- Date conversion depends on the computer's regional settings; ambiguous dates such as 12/07/2024 were read as day/month/year.

- Cancelled and returned orders were kept. Later analysis should decide whether to exclude them from revenue figures.

### 8.3 Conclusion

The raw file contained 15 types of data-quality problems across 1,535 rows. A planned sequence of Excel steps using Remove Duplicates, TRIM, PROPER, EXACT, VLOOKUP, INDEX/MATCH, IF, IFERROR, DATEVALUE, DATE and text functions, backed by conditional formatting and data validation, turned it into a documented table of 1,499 unique orders. The audit columns and decision rules make every change traceable, and the dataset is ready for the planning, visualisation and modelling tasks in the coming weeks.
