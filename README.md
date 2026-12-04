# Executive Sales Dashboard - Superstore Analytics (Excel)

![Superstore sales dashboard](Superstore%20Dashboard.png)

[Download the Excel file](Superstore_Sales_Dashboard.xlsx)

## Contents

1. [Project Overview](#project-overview)
2. [Objective](#objective)
3. [Problem Statement - What Are We Solving?](#problem-statement---what-are-we-solving)
4. [Tools Used](#tools-used)
5. [Dataset Description](#dataset-description)
6. [Data Cleaning & Preparation](#data-cleaning--preparation)
7. [Dashboard Features](#dashboard-features)
8. [Key Insights](#key-insights)
9. [Recommendations](#recommendations)

---

## Project Overview

This project builds an executive sales dashboard in Microsoft Excel using the Superstore sales dataset (10,194 order lines, January 2023 - December 2026, United States and Canada).

The dashboard gives leadership a one-page view of revenue, profit, profit margin, monthly trend, product and sub-category performance, regional and state performance, delivery speed and loss-making sales. Four slicers (Region, Year, Segment, Category) filter the whole page at once.

The aim is not only a clear dashboard but an evidence-backed explanation of where the company makes money and where it loses it, and why.

## Objective

- Clean and standardize a raw transactional dataset (dates, postal codes, data types).
- Calculate core KPIs: Total Sales, Total Profit, Profit Margin %.
- Analyze performance over time, by product, sub-category, region, state, segment, ship mode and discount level.
- Build an interactive dashboard with PivotTables, Pivot Charts, linked charts and slicers.
- Find at least one actionable insight that explains why profit behaves as it does.

## Problem Statement - What Are We Solving?

Sales are growing, but revenue alone does not show whether the business is healthy. This project answers:

- Are we growing, and is the growth profitable?
- Which products, categories, regions and states create profit, and which destroy it?
- Is discounting driving sales at the cost of margin?
- Where should the business focus, or cut back, to improve profitability?

## Tools Used

| Tool | Purpose |
|------|---------|
| Microsoft Excel | Data cleaning, analysis, and dashboard creation |
| Power Query | Importing the CSV, setting data types, fixing date formats and postal codes |
| Pivot Tables | Summarizing data by year, month, product, sub-category, region, state, segment and ship mode |
| Slicers | Interactive filtering by Region, Year, Segment and Category |
| Charts | Combo, line, bar, column, pie, waterfall and filled map visuals |
| Excel Formulas | Calculated columns, a calculated field for Margin, and VLOOKUP formulas that link the map and waterfall to the pivots |

## Dataset Description

**File:** SuperstoreData.csv
**Size:** 10,194 rows x 20 original columns (27 after adding calculated columns)
**Period:** January 2023 - December 2026
**Geography:** United States and Canada

| Column | Description |
|--------|-------------|
| Order ID | ID of the order (one order can contain several products) |
| Order Date | Date the order was placed |
| Ship Date | Date the order was shipped |
| Ship Mode | Shipping method (Standard Class, Second Class, First Class, Same Day) |
| Customer ID | Unique customer identifier |
| Customer Name | Name of the customer |
| Segment | Customer segment (Consumer, Corporate, Home Office) |
| Country/Region | United States or Canada |
| City | City of delivery |
| State/Province | State or province of delivery |
| Postal Code | Postal/ZIP code (stored as text; Canadian codes are alphanumeric) |
| Region | Sales region (West, East, Central, South) |
| Product ID | Unique product identifier |
| Category | Furniture, Office Supplies, Technology |
| Sub-Category | 17 sub-groups such as Phones, Chairs, Binders |
| Product Name | Name of the product sold |
| Sales | Revenue of the line item |
| Quantity | Units sold |
| Discount | Discount rate applied (0 to 0.8, i.e., 0% to 80%) |
| Profit | Profit of the line item (negative = loss) |

**Calculated columns added**

| Column | Formula | Purpose |
|--------|---------|---------|
| Discount Band | `=IFS([@Discount]=0,"No Discount",[@Discount]<=0.2,"1-20%",[@Discount]<=0.4,"21-40%",TRUE,"40%+")` | Groups discounts to measure their effect on profit |
| Profit Margin % | `=[@Profit]/[@Sales]` | Row-level profitability (not used for overall margin) |
| Year | `=YEAR([@[Order Date]])` | Yearly analysis and Year slicer |
| Month No. | `=MONTH([@[Order Date]])` | Correct month sorting |
| Month Name | `=TEXT([@[Order Date]],"mmm")` | Readable monthly trend labels |
| Ship Days | `=[@[Ship Date]]-[@[Order Date]]` | Delivery speed analysis |
| Loss Order | `=IF([@Profit]<0,1,0)` | Counts loss-making order lines |

**Note:** overall margin is calculated in pivots as a calculated field, Profit / Sales, never as the average of row margins (which would give a wrong answer).

## Data Cleaning & Preparation

| What I found | What I did |
|--------------|------------|
| Dates were mixed up. Some Order Dates and Ship Dates showed as real dates, while others (like 1/13/2023) stayed as plain text. All of them were written month first (mm-dd-yyyy). | I imported the file again using Power Query and set both date columns to Date using the English (United States) locale, so every date was read correctly. Then I changed the display to dd-mm-yyyy. |
| 449 US ZIP codes had only 4 digits. Excel had dropped the zero at the start (for example 02108 showed as 2108), mainly for MA, NJ, CT, RI, NH, VT and ME. | In Power Query I added the missing zero for US codes and saved Postal Code as Text. |
| 200 Canadian postal codes had letters and only 3 characters (like M5H). | I kept them as they are. Canadian codes are meant to have letters, and the source only gives the first 3 characters. I don't use postal codes in any calculation. |
| Numbers were being read as text. This made my Discount Band formula wrongly label every row as "40%+". | I set Sales, Profit and Discount to Decimal Number and Quantity to Whole Number. |
| 2 rows were exact duplicates. | I found them and deleted the duplicate rows. |
| Ship Date earlier than Order Date? | I checked every row. There were none. |

**Columns I added**

I added these columns to the table so I could analyze the data in more ways:

| Column | What it does |
|--------|--------------|
| Year | Lets me compare years and filter by year |
| Month No. and Month Name | Show months in the right order on the monthly trend |
| Profit Margin % | Shows the margin of each row (profit divided by sales) |
| Ship Days | Number of days between ordering and shipping |
| Discount Band | Groups discounts into No Discount, 1-20%, 21-40% and 40%+ |
| Loss Order | Marks a row as 1 if it lost money, so I can count loss-making sales |

## Dashboard Features

- **KPI cards:** Total Sales, Total Profit and Profit Margin %
- **Sales, Profit and Margin by Year:** combo chart (columns plus a margin line)
- **Monthly Trend and Seasonality:** line chart with one line per year
- **Total Profit by Sub-category:** bar chart with losses highlighted in red
- **Total Sales by Region:** pie chart of each region's share
- **Average Delivery Time by Ship Mode:** column chart
- **Share of Order Lines That Lose Money:** column chart by category
- **How Discounts Change Profit:** waterfall chart (the headline insight)
- **Profit Margin by State:** filled map, red for loss-making states and green for profitable ones
- **Slicers:** Region, Year, Segment and Category, connected to the pivots behind the charts so the whole page responds
- Linked charts (waterfall and map) are driven by formulas that read the pivots, so they also respond to the slicers
- Consistent colours: blue for Sales, green for Profit, red for losses

## Key Insights

1. **When we give no discount, we earn a 29.6% margin. When the discount goes above 20%, we start losing money.** At 21-40% discount the margin is **-15.3%**, and at 40% or more it is **-77.4%**.

2. **Those heavy discounts cost us $136K.** They are only 14% of our order lines and 16% of our sales, but they wipe out a big part of the profit. Without them, we would have earned about **$428K** instead of **$292K**.

3. **Sales are growing well.** They went from **$494K in 2023 to $746K in 2026**, which is 51% more. Profit almost doubled, from $52K to $96K.

4. In **2024** sales dropped a little to **$473K**, but profit went up to **$62K** and margin jumped from **10.5% to 13.1%**. We earned more from less.

5. In **2026 the business grew faster than we earned.** Sales went up 21% over 2025, but margin slipped from 13.5% to 12.9%. The reason for this could be higher discounts.

6. **Most sales happen at the end of the year.** September, November and December bring about 43% of all sales. January and February are the slowest months.

7. **Tables, Bookcases and Supplies lose money.** Tables lose the most, about **$17.8K**. More than half of the Tables sales had a discount above 20%, and those sales lost $30.8K. The rest of the Tables sales actually made $13.0K. So the problem is the discounts, not the product.

8. **Furniture is our weakest category.** It earns only about **2.6% margin**, while Office Supplies and Technology earn about 17%.

9. **Our best sellers are not always profitable.** Of the top 10 products by sales, **3 lose money** (the High-Speed Automatic Electric Letter Opener, the Cisco Telepresence System EX90 and the GBC DocuBind P400), and the HON 5400 Series Task Chairs earn exactly break-even.

10. **12 states lose money, about $98K in total.** The biggest losses are in Texas (-$25.7K), Ohio (-$17.0K), Pennsylvania (-$15.6K) and Illinois (-$12.6K). These states give an average discount of about 34%, while the profitable states give only about 4%.

11. **The Central region is the weakest.** It has the lowest margin (7.9%) and the highest average discount (24%). The West region is the best, with a 15.0% margin and only an 11% average discount.

12. **Canada is small but efficient.** It is only about 1.3% of sales, but it earns a 20.1% margin.

13. **We do not depend on a few customers.** Our top 10 customers make up only about 6.6% of sales, so the risk is low.

14. **Most orders go by Standard Class.** It carries 59% of sales, so its delivery speed matters the most.

## Recommendations

1. **Stop giving discounts above 20%**, or at least ask a manager to approve them. This is the quickest way to win back some of the $136K that has been lost.

2. **Check the prices of Tables and Bookcases.** They lose money mainly because of heavy discounts.

3. **Look at the 12 losing states**, starting with Texas, Ohio, Pennsylvania and Illinois, and find out why discounts are so high there.

4. **Fix the Central region.** It gives the most discounts but earns the least, so the discounts are not helping.

5. **Find out why margin fell in 2026**, even though sales grew. Discount levels are the first place I would look.

6. **Review the three best sellers that lose money.** Either raise their prices or change the supplier.

7. **Get ready for September to December.** That is when about 43% of sales happen, so stock and staff should be planned around it.
