# Delivery & Logistics Performance Dashboard (Power BI)

A beginner-friendly Power BI project where I analyzed e-commerce order delivery performance using the public Olist orders dataset. This report explains how I built it, step by step, including the mistakes I made and how I fixed them.

> **Question the dashboard answers:** *Are orders being delivered on time, and is performance getting better or worse over time?*

---

## Table of Contents
1. [Project Overview](#1-project-overview)
2. [Tools I Used](#2-tools-i-used)
3. [The Dataset](#3-the-dataset)
4. [Exploring and Cleaning the Data](#4-exploring-and-cleaning-the-data)
5. [Choosing My KPIs](#5-choosing-my-kpis)
6. [Building the Calculations](#6-building-the-calculations)
7. [Building the Dashboard](#7-building-the-dashboard)
8. [What the Data Shows](#8-what-the-data-shows)
9. [Problems I Ran Into and How I Solved Them](#9-problems-i-ran-into-and-how-i-solved-them)
10. [Limitations](#10-limitations)
11. [What I Learned](#11-what-i-learned)
12. [Next Steps](#12-next-steps)

---

## 1. Project Overview

This was my first Power BI dashboard project. I wanted to practice the full workflow: choose a topic, find data, understand it, clean it, write calculations, and present the results visually.

I chose **delivery and logistics** because the KPIs are easy to understand (on-time rate, delivery time, cancellations), and the data naturally includes dates, which makes it good practice for trends over time.

I deliberately kept the dashboard small. I would rather have a few accurate, easy-to-read KPIs than a crowded page that is confusing.

---

## 2. Tools I Used

- **Power BI Desktop** (data loading, Power Query, DAX, report design)
- **Microsoft Excel** (I converted the CSV to `.xlsx` to inspect it)
- **VMware Fusion** (I ran Power BI Desktop inside a Windows virtual machine)
- **OneDrive** (file storage and backup)

---

## 3. The Dataset

I used the **Olist Brazilian E-Commerce** dataset from Kaggle. It is split into several files, the way a database is split into tables (orders, customers, order items, reviews, and so on).

For this project I used only the **orders table**:

| Detail | Value |
|---|---|
| Rows | 99,441 orders |
| Columns | 8 |
| Date range | September 2016 to October 2018 |
| Unique order IDs | 99,441 (no duplicates) |

**Columns:**

| Column | Meaning |
|---|---|
| `order_id` | Unique ID of each order |
| `customer_id` | ID linking the order to the customers table |
| `order_status` | delivered, shipped, canceled, unavailable, invoiced, processing, created, approved |
| `order_purchase_timestamp` | When the customer placed the order |
| `order_approved_at` | When payment was approved |
| `order_delivered_carrier_date` | When the seller handed the package to the courier |
| `order_delivered_customer_date` | When the package reached the customer |
| `order_estimated_delivery_date` | The delivery date promised to the customer |

### Something I noticed about the IDs
Both `order_id` and `customer_id` had 99,441 unique values. That means `customer_id` is **generated per order** and is not a true customer identifier. The real customer identifier (`customer_unique_id`) lives in the separate customers table. This matters if you ever want to count unique customers or repeat buyers, because counting `customer_id` would just count orders.

### Why only one table?
I decided my dashboard should contain only the necessary KPIs. The orders table alone contains everything needed to measure delivery performance. Other tables (customers, products, sellers) would add "by state" or "by category" views, but I left them for a later version.

---

## 4. Exploring and Cleaning the Data

Before building anything, I inspected the file and checked its quality.

### What I found

- **No duplicate orders.** All 99,441 order IDs were unique.
- **Blank dates are normal, not errors.** Orders that were canceled or never shipped do not have a delivery date. There were roughly 160 blank approval dates, 1,783 blank carrier dates, and 2,965 blank customer delivery dates. I did **not** fill these with zeros or fake dates, because that would distort my averages.
- **8 orders were marked "delivered" but had no delivery date.** I excluded these from delivery calculations by letting the calculations skip blank values.
- **Status mix:** 96,478 delivered (about 97%), 1,107 shipped, 625 canceled, 609 unavailable, 314 invoiced, 301 processing, 5 created, 2 approved.
- **Sparse months at the edges.** September 2016 had only 4 orders, October 2016 had 324, and December 2016 had 1. September and October 2018 were nearly empty. There were **no orders at all in November 2016**.

### Cleaning checklist I followed
- Gave the table a clear name (`Orders`)
- Confirmed the first row was used as headers
- Set the correct data types (text for IDs, date/time for the timestamps)
- Checked for duplicates and errors
- Left meaningful blanks untouched
- Compared the row count after loading (99,441)

### Power Query's 1,000-row preview
At one point I thought my data was being cut off at 1,000 rows. It wasn't. Power Query only **profiles** the first 1,000 rows by default; the full dataset still loads when you click Close & Apply. I switched the status bar to "Column profiling based on entire data set" to see the real statistics.

---

## 5. Choosing My KPIs

I started with a long list of possible KPIs and then cut it down to six, all calculable from the orders table:

| # | KPI | What it tells me |
|---|---|---|
| 1 | **Total Orders** | Overall order volume |
| 2 | **On-Time Delivery %** | Share of delivered orders that arrived by the promised date |
| 3 | **Late Delivery %** | Share of delivered orders that arrived after the promised date |
| 4 | **Avg Delivery Time (days)** | Average days from purchase to arrival |
| 5 | **Cancellation Rate %** | Share of all orders that were canceled |
| 6 | **Avg Days Late** | How late a late order is, on average |

A trend chart (**Late Delivery % by month**) sits alongside the KPIs to show how performance changes over time.

---

## 6. Building the Calculations

### Column vs. measure: the most important thing I learned

| | New column | New measure |
|---|---|---|
| Calculated | Once per row, stored in the table | On the fly, based on what is shown |
| Gives | One value for **each order** | One **summary number** |
| Examples here | Delivery Days, Is Late, Days Late | Late Delivery %, Avg Delivery Time |

My rule of thumb: if every order needs its own answer, make a **column**. If the whole report needs one answer, make a **measure**.

### Helper columns (one value per order)

**Is Late** (1 = late, 0 = on time, blank = not delivered):

```DAX
Is Late =
IF(
    ISBLANK(Orders[order_delivered_customer_date]),
    BLANK(),
    IF(
        INT(Orders[order_delivered_customer_date]) > INT(Orders[order_estimated_delivery_date]),
        1,
        0
    )
)
```

`INT` removes the time of day, so an order delivered at 3 pm on the promised date still counts as on time.

**Delivery Days** (days from purchase to arrival):

```DAX
Delivery Days =
IF(
    ISBLANK(Orders[order_delivered_customer_date]),
    BLANK(),
    DATEDIFF(Orders[order_purchase_timestamp], Orders[order_delivered_customer_date], DAY)
)
```

**Days Late** (days past the promised date, late orders only):

```DAX
Days Late =
IF(
    Orders[Is Late] = 1,
    DATEDIFF(Orders[order_estimated_delivery_date], Orders[order_delivered_customer_date], DAY),
    BLANK()
)
```

I used `BLANK()` instead of `0` on purpose. `AVERAGE` skips blanks but counts zeros, so zeros for on-time orders would have dragged the average down from about 10.6 days to under 1 day.

**Year Month** (a text label like `2017-03`, used for the trend chart):

```DAX
Year Month = FORMAT(Orders[order_purchase_timestamp], "yyyy-mm")
```

### Measures (one summary number)

```DAX
Total Orders = COUNTROWS(Orders)
```

```DAX
Cancellation Rate % =
DIVIDE(
    CALCULATE(COUNTROWS(Orders), Orders[order_status] = "canceled"),
    COUNTROWS(Orders)
)
```

```DAX
Late Delivery % =
DIVIDE(
    SUM(Orders[Is Late]),
    COUNT(Orders[Is Late])
)
```

```DAX
On-Time Delivery % = 1 - [Late Delivery %]
```

```DAX
Avg Delivery Time (days) = AVERAGE(Orders[Delivery Days])
```

```DAX
Avg Days Late = AVERAGE(Orders[Days Late])
```

`DIVIDE` is used instead of `/` because it returns a blank instead of an error if the denominator is zero.

### Checking my work
I checked my measures against numbers I calculated separately from the raw file:

| Check | Expected | My dashboard |
|---|---|---|
| Total orders | 99,441 | 99,441 |
| Canceled orders | 625 | 625 |
| Cancellation rate | 0.63% | 0.63% |
| Late rate | 6.77% | 6.77% |
| Avg days late | about 10.6 | 10.62 |

---

## 7. Building the Dashboard

**Layout:**
- **Title and subtitle** at the top ("Delivery & Logistics Performance, Olist orders, Jan 2017 to Aug 2018")
- **KPI cards:** Total Orders, Cancellation Rate, Avg Days Late, Avg Delivery Time (days)
- **Donut/pie chart:** On-Time vs. Late Delivery
- **Line chart:** Late Delivery % by month (2017-01 to 2018-08)

**Design choices:**
- A dark brown background with light cards, so the numbers stand out
- Only a small number of colors
- Cards aligned and evenly spaced using the Format tab's Align and Distribute tools
- The date range stated in the subtitle so viewers know what period they are looking at

**Line chart setup:** I put my `Year Month` column on the X-axis, the `Late Delivery %` measure on the Y-axis, sorted the axis by Year Month (ascending), and filtered out the months with very few orders.

---

## 8. What the Data Shows

| KPI | Result |
|---|---|
| Total Orders | 99,441 |
| On-Time Delivery % | 93.23% |
| Late Delivery % | 6.77% |
| Avg Delivery Time | 12.50 days |
| Cancellation Rate | 0.63% |
| Avg Days Late | 10.62 days |

**Findings:**
- **Delivery was reliable overall.** More than 93% of delivered orders arrived by the promised date.
- **When orders were late, they were quite late.** The average late order arrived more than 10 days after the promise.
- **Cancellations were rare**, at under 1% of orders.
- **Late deliveries were not steady over time.** The late rate stayed low (around 3%) for much of 2017, rose to roughly 12% around **November 2017**, and peaked near **19% in February to March 2018**. It then fell to its lowest point around **June 2018** before starting to creep up again in July and August.

I can't tell from this table alone *why* the spikes happened. The November 2017 bump may be related to heavy shopping-season demand, but I would need more data (for example sellers, regions, or carriers) to confirm any cause.

---

## 9. Problems I Ran Into and How I Solved Them

Being honest about the mistakes is the most useful part of this report, because they are the things I learned from.

| Problem | Cause | Fix |
|---|---|---|
| Card showed the ID itself instead of a count | Power BI defaults to "First" on a text column | Changed the field to **Count (Distinct)** |
| Percentage showed as 0.01 | The measure returned a decimal (0.0063) | Formatted the measure as a **percentage** with 2 decimals |
| "Cannot find the column" error | My formula used a different table name than the one in my model, after I re-imported with a new name | Used the exact table name (`Orders`) and picked columns from the autocomplete list |
| "A single value cannot be determined" error | I created **Delivery Days** as a *measure* instead of a *column* | Deleted it and recreated it with **Table tools > New column** |
| "Too many arguments passed to DATEDIFF" | A closing bracket was in the wrong place, so `BLANK()` ended up inside `DATEDIFF` | Moved the bracket so `BLANK()` became the "otherwise" part of the `IF` |
| Blank card for Late Delivery % | A leftover filter (`order_status = canceled`) copied from an earlier card | Cleared the filter and used a fresh card |
| Year did not show on the line chart | The chart was drilled down to the Month level and the date hierarchy kept hiding the year | Created my own **Year Month** column and used that on the X-axis |
| Chart sorted by value, not by date | The axis was sorted by Late Delivery % | Used **Sort axis > Year Month > Ascending** |
| Chart spiked to 100% at the start | September 2016 had only 4 orders, so the percentage was meaningless | Filtered out months with very few orders |
| Two cards showing the same average | One was a measure and the other was the raw column averaged in a card | Kept the measure and deleted the duplicate |
| Visuals looked tiny in the VM | Power BI follows Windows display scaling | Increased the display scale in Windows |

---

## 10. Limitations

- **Only one table.** I did not include location, product, seller, or review data, so I cannot say *where* or *why* deliveries are late.
- **Sparse months were hidden from the trend chart.** Late 2016 and September to October 2018 have too few orders for reliable percentages. The KPI cards still include all orders.
- **No orders in November 2016.** The dataset has a gap there; I did not investigate the reason.
- **Delivery time counts whole calendar days.** My Delivery Days column counts calendar-day boundaries, so it can differ slightly from a calculation using exact hours and minutes.
- **Late is judged against the estimated date only.** The dataset does not include customer reviews or return data in the orders table, so I cannot connect lateness to customer satisfaction.

---

## 11. What I Learned

- **Plan before building.** Defining a clear question and a short KPI list made the project far easier.
- **Check your data first.** Looking at nulls, duplicates, and date ranges early saved me from wrong conclusions.
- **Columns vs. measures.** Understanding when to use each was my biggest "aha" moment.
- **Small samples mislead.** A percentage based on a handful of orders is not reliable, so I filtered them out of the trend chart.
- **Always validate.** Comparing my Power BI numbers against independent calculations gave me confidence that my DAX was correct.
- **Simple is better.** A small, accurate dashboard is more useful than a big confusing one.
- **Read error messages.** Most of my errors had a clear message that pointed to the fix.

---

## 12. Next Steps

If I continue this project, I would:

1. Add the **customers table** and relate it to orders on `customer_id`, to show **late delivery % by state** and add a map.
2. Add the **order items** and **sellers** tables to study freight cost and **seller-level performance**.
3. Add the **reviews** table to test whether late deliveries lead to lower review scores.
4. Build a proper **Date table** and add slicers for year and month.
5. Break delivery time into stages (approval, handoff to courier, transit) to see **where** delays happen.
6. Publish the report to the Power BI Service.

---

## Project Files

- `DELIVERY_PROJECT.pbix`: the Power BI report
- `olist_orders_dataset.xlsx`: the orders data (converted from CSV)
- `README.md`: this report

## Data Source and Credit

Dataset: **Brazilian E-Commerce Public Dataset by Olist**, available on Kaggle. Please check the dataset's page for its license and terms of use before reusing the data.

## Screenshots

*(Add your dashboard screenshot here, for example `![Dashboard](images/dashboard.png)`)*

---

*Built as a learning project. Feedback and suggestions are welcome.*
