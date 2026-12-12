<div align="center">

# 🛒 Amazon Workforce & Sales Intelligence Dashboard

### An end-to-end Excel analytics project: from raw order data to an interactive business dashboard

![Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?logo=microsoftexcel&logoColor=white)
![PivotTables](https://img.shields.io/badge/Feature-PivotTables%20%26%20Slicers-blue)
![XLOOKUP](https://img.shields.io/badge/Function-XLOOKUP-orange)
![Status](https://img.shields.io/badge/Status-Completed-brightgreen)

</div>

---

## 📸 Dashboard Preview

![Amazon Workforce and Sales Intelligence Dashboard](Amazon Workforce and Sales Dashboard (New)/images/Amazon Workforce And Sales Intelligence Dashboard Screenshot 1.png)

> 💡 **Tip:** GitHub cannot render Excel slicers or interactivity. Download the `.xlsx` file from this repo to filter the dashboard by **Region**, **Payment Method** and **Delivery Status**.

---

## 📑 Table of Contents

1. [Project Overview](#-project-overview)
2. [Business Problem](#-business-problem)
3. [Objectives](#-objectives)
4. [Dataset Description](#-dataset-description)
5. [Tools & Excel Features Used](#-tools--excel-features-used)
6. [Step-by-Step Project Workflow](#-step-by-step-project-workflow)
7. [Brainstorming: Business Questions & Answers](#-brainstorming-business-questions--answers)
8. [Dashboard Components](#-dashboard-components)
9. [Key Findings](#-key-findings)
10. [Recommendations](#-recommendations)
11. [Limitations & Future Improvements](#-limitations--future-improvements)
12. [Repository Structure](#-repository-structure)
13. [How to Use This Project](#-how-to-use-this-project)
14. [Author](#-author)

---

## 📌 Project Overview

This project analyses **100 customer orders placed in 2023** on an Amazon-style e-commerce platform. The goal is to turn raw transactional data into an **interactive Excel dashboard** that helps a business manager understand:

- 💰 **How much money** is being made (and how much is *actually* realised)
- 📦 **How well** orders are being fulfilled
- 🌍 **Which regions and products** drive performance
- 🚚 **Where delivery operations** need improvement

The workbook combines a cleaned data table, master/lookup tables, PivotTables, KPI cards, charts and slicers, all built natively in **Microsoft Excel**.

---

## ❗ Business Problem

The business sells across five regions and five product categories, but leadership cannot easily answer:

- Which products and regions generate the most revenue?
- How much of the booked revenue is **actually delivered** versus cancelled or stuck in transit?
- Is delivery fast enough? Which regions are struggling?
- Where is revenue being lost to cancellations?

A single, interactive dashboard was needed to answer these questions at a glance.

---

## 🎯 Objectives

| # | Objective |
|---|-----------|
| 1 | Identify the most successful product category by revenue |
| 2 | Find the region with the highest order cancellation rate |
| 3 | Measure delivery efficiency (orders delivered within 2 days) |
| 4 | Combine multiple sheets into one analysis-ready dataset using `XLOOKUP` |
| 5 | Provide data-driven recommendations to improve delivery performance |

---

## 🗂️ Dataset Description

The workbook contains **8 sheets**:

| Sheet | Purpose | Size |
|-------|---------|------|
| 🧾 `AmazonSales` | Main fact table of all orders (`Table1`) | 100 orders × 21 columns |
| 🧠 `Brain Storming` | Business questions, objectives, analysis & insights | 5 questions |
| 📊 `Dashboard` | Final interactive dashboard (6 charts, KPI cards, slicers) | n/a |
| 📈 `KPIs` | KPI pivots and calculations feeding the dashboard | n/a |
| 🔄 `PivotTable` | Pivot tables behind each chart | 6 pivots |
| 📦 `ProductMaster` | Product ID → Name, Category, Cost Price, Description | 22 products |
| 🎯 `RegionGoals` | Sales target per region | 5 regions |
| 👥 `CustomerMaster` | Customer ID → Name, Type, City, State | 49 customers |

**Date range:** orders from **7 Jan 2023 to 31 Dec 2023**
**Regions:** Central, East, North, South, West
**Categories:** Electronics, Home, Fashion, Toys, Books
**Payment methods:** Amazon Pay, Apple Pay, Credit Card, Debit Card, PayPal
**Fulfillment partners:** Amazon Logistics, DHL, UPS, FedEx, USPS
**Customer types:** Individual, Business, Prime

### 📖 Data Dictionary (`AmazonSales`)

| Column | Type | Description |
|--------|------|-------------|
| Order ID | Raw | Unique order identifier (ORD0001 to ORD0100) |
| Order Date | Raw | Date the order was placed |
| Delivery Date | Raw | Date delivered (blank if not delivered) |
| Cancel Date | Raw | Date cancelled (blank if not cancelled) |
| Customer ID | Raw | Links to `CustomerMaster` |
| Product ID | Raw | Links to `ProductMaster` |
| Region | Raw | Sales region |
| Sale Price/Unit | Raw | Unit selling price |
| Quantity | Raw | Units ordered |
| Total Amount | Raw | Order value |
| Payment Method | Raw | Payment type used |
| Delivery Status | Raw | `Delivered`, `In Transit` or `Cancelled` |
| Fulfillment Partner | Raw | Logistics carrier |
| **Delivery Time** | 🧮 Calculated | Days between order and delivery |
| **Product Category** | 🔎 XLOOKUP | Pulled from `ProductMaster` |
| **Product Name** | 🔎 XLOOKUP | Pulled from `ProductMaster` |
| **Customer Name** | 🔎 XLOOKUP | Pulled from `CustomerMaster` |
| **Customer Type** | 🔎 XLOOKUP | Pulled from `CustomerMaster` |
| **Effective Sale** | 🧮 Calculated | Revenue counted only if the order was delivered |
| **Cancelled Orders** | 🧮 Calculated | 1 if cancelled, else 0 |
| **Delivery Performance** | 🧮 Calculated | `Fast` (≤ 2 days) or `Slow` (> 2 days) |

---

## 🛠️ Tools & Excel Features Used

- 📗 **Microsoft Excel** (365 / 2021 or later, required for `XLOOKUP`)
- 🔎 **XLOOKUP**: cross-sheet data enrichment
- 🧮 **IF / IFERROR**: business-rule columns
- 📊 **PivotTables & GETPIVOTDATA**: aggregation and rate calculations
- 📋 **Excel Tables (structured references)**: dynamic, readable formulas
- 🎛️ **Slicers**: interactive filtering
- 📈 **PivotCharts** (column, bar, line, pie): visual storytelling
- 🎨 **Dashboard design**: KPI cards, layout, colour theme

---

## 🪜 Step-by-Step Project Workflow

### 🔹 Step 1: Understand the Data & Define the Questions
Reviewed all columns and decided which business questions the data could answer (see [Brainstorming](#-brainstorming-business-questions--answers)). Questions were written **before** building anything, so every chart answers a real question.

### 🔹 Step 2: Data Preparation & Structuring
- Converted the raw range into an **Excel Table** (`Table1`) so formulas and pivots expand automatically.
- Created clean **master tables**: `ProductMaster` (`Table2`), `CustomerMaster` (`Table4`), `RegionGoals` (`Table3`).
- Checked consistency: every order's status agrees with its dates, with **no overlap**:
  - `Delivered` → has a Delivery Date and no Cancel Date
  - `Cancelled` → has a Cancel Date and no Delivery Date
  - `In Transit` → has neither

### 🔹 Step 3: Data Enrichment with `XLOOKUP`
Pulled attributes from the master sheets instead of copy-pasting, so the data stays accurate when masters change.

```excel
Product Category = XLOOKUP([@[Product ID]], Table2[Product ID], Table2[Category])
Product Name     = XLOOKUP([@[Product ID]], ProductMaster!$A$2:$A$23, ProductMaster!$B$2:$B$23)
Customer Name    = XLOOKUP([@[Customer ID]], CustomerMaster!$A$2:$A$50, CustomerMaster!$B$2:$B$50, "Not Found")
Customer Type    = IFERROR(XLOOKUP([@[Customer ID]], CustomerMaster!$A$2:$A$50, CustomerMaster!$C$2:$C$50), "Not Found")
```

### 🔹 Step 4: Create Calculated Columns (Business Logic)

```excel
Delivery Time        = IF([@[Delivery Date]]>[@[Order Date]], [@[Delivery Date]]-[@[Order Date]], "")
Effective Sale       = IF([@[Delivery Status]]="Delivered", [@[Total Amount]], 0)
Cancelled Orders     = IF([@[Delivery Status]]="Cancelled", 1, 0)
Delivery Performance = IF([@[Delivery Time]]="", "", IF([@[Delivery Time]]<=2, "Fast", "Slow"))
```

💡 **Why `Effective Sale`?** Total revenue counts every order placed, but a cancelled or in-transit order has not earned the business any money yet. `Effective Sale` separates *booked* revenue from *realised* revenue.

### 🔹 Step 5: Build PivotTables
Six PivotTables were created on the `PivotTable` sheet:

| # | Pivot | Rows | Values |
|---|-------|------|--------|
| 1 | Sales by Category | Product Category | Sum of Total Amount |
| 2 | Sales by Region | Region | Sum of Total Amount |
| 3 | Delivery Status | Delivery Status | Count of Order ID |
| 4 | Monthly Sales | Order Date (Months) | Sum of Total Amount |
| 5 | Effective vs Total Sales | Order Date (Months) | Sum of Effective Sale and Total Amount |
| 6 | Avg Delivery Time | Region | Average of Delivery Time |

### 🔹 Step 6: Calculate KPIs
On the `KPIs` sheet, KPI pivots were created for total revenue, effective revenue, delivery status counts, fast-delivery %, top 3 regions and highest-selling product. The regional cancellation rate uses `GETPIVOTDATA`:

```excel
Cancellation Rate = GETPIVOTDATA("Sum of Cancelled Orders", $G$4, "Region", "North")
                  / GETPIVOTDATA("Count of Order ID",       $G$4, "Region", "North")
```

### 🔹 Step 7: Design Charts
Matched each question to the right chart type:

| Question type | Chart |
|---------------|-------|
| Compare categories / regions | 📊 Column chart |
| Compare two measures by month | 📊 Clustered column (Effective vs Total) |
| Trend over time | 📈 Line chart |
| Share of a whole | 🥧 Pie chart |
| Rank by value | 📉 Horizontal bar chart |

### 🔹 Step 8: Add Slicers for Interactivity
Slicers for **Region**, **Payment Method** and **Delivery Status** are connected to all pivots, so every chart and KPI updates together when you click a filter.

### 🔹 Step 9: Assemble the Dashboard
Arranged slicers on the left, charts in the middle and KPI cards on the right, using a consistent Amazon-inspired navy/orange colour theme, so the most important numbers are readable in seconds.

### 🔹 Step 10: Document Insights & Recommendations
Wrote the analysis, insight and action for each question in the `Brain Storming` sheet (summarised below).

---

## 🧠 Brainstorming: Business Questions & Answers

### ❓ Q1. What is the most successful product category by revenue?

- **🎯 Objective:** Identify the category generating the highest revenue.
- **🔍 Analysis:** PivotTable with `Product Category` in Rows and `Sum of Total Amount` in Values, then compared categories.
- **📊 Result:**

| Category | Revenue |
|----------|--------:|
| 🥇 Electronics | **15,209** |
| 🥈 Home | 10,951 |
| Fashion | 3,872 |
| Toys | 3,511 |
| Books | 1,715 |

- **💡 Insight:** Electronics leads, and together with Home accounts for roughly **74%** of total revenue. This signals strong demand, so expanding the Electronics range could lift revenue further.

---

### ❓ Q2. Which region has the highest order cancellation rate?

- **🎯 Objective:** Find the region with the highest % of cancelled orders.
- **🔍 Analysis:** Cancellation Rate = Cancelled Orders ÷ Total Orders, per region.
- **📊 Result:**

| Region | Cancelled | Total Orders | Cancellation Rate |
|--------|----------:|-------------:|------------------:|
| 🔴 North | 10 | 25 | **40.0%** |
| Central | 5 | 14 | 35.7% |
| West | 8 | 23 | 34.8% |
| South | 4 | 20 | 20.0% |
| East | 3 | 18 | 16.7% |
| **Overall** | **30** | **100** | **30.0%** |

- **💡 Insight:** North has the highest cancellation rate. It is also the **top revenue region**, so the revenue at risk is large. Possible causes include inventory shortages, delivery delays or customer-related issues.

---

### ❓ Q3. How many orders were delivered within 2 days?

- **🎯 Objective:** Evaluate delivery efficiency against a 2-day target.
- **🔍 Analysis:** Classified delivered orders as `Fast` (≤ 2 days) or `Slow` using an `IF` formula, then summarised with a PivotTable.
- **📊 Result:**

| Delivery Speed | Orders | Share of delivered orders |
|----------------|-------:|--------------------------:|
| ⚡ Fast (≤ 2 days) | 11 | **32.35%** |
| 🐢 Slow (> 2 days) | 23 | 67.65% |
| **Total delivered** | **34** | 100% |

- **💡 Insight:** Only about **1 in 3** delivered orders met the 2-day target. Improving logistics and route optimisation could raise the fast-delivery share and customer satisfaction.

> 📝 **Note:** The 32.35% is calculated on the **34 delivered orders** (the only orders with a delivery time), not on all 100 orders.

---

### ❓ Q4. How has `XLOOKUP` simplified cross-sheet analysis?

- **🎯 Objective:** Bring customer and product details from master sheets into the sales data.
- **🔍 Analysis:** Matched `Customer ID` / `Product ID` against the master sheets with `XLOOKUP`, returning `"Not Found"` when there is no match:
  ```excel
  =XLOOKUP([@[Customer ID]], CustomerMaster!$A$2:$A$50, CustomerMaster!$B$2:$B$50, "Not Found")
  ```
- **💡 Insight:** `XLOOKUP` created a direct, live link between sales data and master data. It **improved accuracy, removed manual copy-paste, minimised lookup errors** and made the dashboard easier to maintain, with a clear advantage over `VLOOKUP` because it looks in any direction and has a built-in "not found" argument.

---

### ❓ Q5. What recommendations would improve delivery performance?

- **🎯 Objective:** Turn dashboard findings into actions.
- **🔍 Evidence from the dashboard:**
  1. Only 11 of 34 delivered orders (32.35%) arrived within 2 days
  2. 67.65% of delivered orders took longer than 2 days
  3. North has the highest cancellation rate (40%)
  4. Electronics is the top category, so its delivery speed matters most
- **✅ Recommendations:**
  1. 🚚 Optimise delivery routes and partner with reliable logistics providers
  2. 🔍 Investigate North for stock shortages, delays or courier problems
  3. 📱 Prioritise dispatch for high-revenue categories such as Electronics
  4. 📦 Keep adequate inventory in high-demand regions
  5. 📊 Review the dashboard regularly to catch problems earlier
- **💡 Insight:** Reducing delays and cancellations, especially in North and in Electronics, is the quickest route to better customer satisfaction and revenue.

---

## 📊 Dashboard Components

### 🔢 KPI Cards

| KPI | Value | Meaning |
|-----|------:|---------|
| 💰 Total Revenue | **35,258** | Value of all 100 orders placed |
| ✅ Effective Revenue | **13,656** | Value of delivered orders only |
| ⚡ Fast Deliveries | **32.35%** | Delivered orders arriving in ≤ 2 days |
| 🏆 Top 3 Regions | North 10,491 · West 8,359 · South 7,317 | Highest-selling regions |
| 📱 Highest Selling Product | **Smartphone** (9,644) | Top product by revenue |

### 📈 Charts

| Chart | Type | What it shows |
|-------|------|---------------|
| Total Sales by Product Category | Column | Electronics is the clear leader |
| Sales by Month | Clustered column | Effective vs Total sales for each month |
| % Delivery Status | Pie | Cancelled 30% · Delivered 34% · In Transit 36% |
| Monthly Sales Trend | Line | Peaks in May and **Nov (6,312)** |
| Average Delivery Time (Days) | Bar | East 4.3 · Central 4.2 · North 3.6 · West 3.4 · South 3.3 |
| Total Sales by Region | Column | North > West > South > Central > East |

### 🎛️ Slicers
**Region** · **Payment Method** · **Delivery Status**

---

## 🔑 Key Findings

1. 💸 **Only 38.7% of booked revenue is realised.** Effective revenue is 13,656 out of 35,258.
2. 🚧 **41.5% of revenue (14,641) is still in transit**, so there is a large pipeline to protect, and **19.7% (6,961) has been lost to cancellations**.
3. 📱 **Electronics + Home drive about 74% of sales**, and Smartphone alone contributes 9,644.
4. 🔴 **North is both the best-selling and the worst-cancelling region** (40% cancellation rate).
5. 🐢 **Only about one in three delivered orders is fast**, and the average delivery time is roughly 3.8 days.
6. 📅 **November is the strongest month** (6,312 total, 4,810 effective), a likely seasonal peak. March, April and August had **zero effective sales**.
7. 🌍 **East and Central are the slowest to deliver** (about 4.2–4.3 days), while South is the fastest (3.3 days).

### 🔎 Extra exploratory observation (not on the dashboard)
Carriers differ in cancellation rate (USPS 36%, DHL and FedEx 33%, Amazon Logistics 28%, UPS 24%) and in average delivery time (FedEx 4.4 days, DHL 3.0 days). ⚠️ Each partner has only 14–29 orders, so treat this as a hint to investigate, not a conclusion.

---

## ✅ Recommendations

| Priority | Action | Why |
|:--------:|--------|-----|
| 🔥 High | Investigate North's 40% cancellations (stock, courier, customer issues) | Biggest revenue region with the worst cancellation rate |
| 🔥 High | Speed up Electronics dispatch and delivery | Top revenue category and customer expectations are high |
| 🔶 Medium | Optimise routes and review carriers for East and Central | Slowest average delivery times |
| 🔶 Medium | Convert the in-transit pipeline faster and track ageing orders | 41.5% of revenue is not yet realised |
| 🔷 Ongoing | Track Fast-Delivery %, Cancellation Rate and Effective Revenue monthly | Catch problems before they become losses |

---

## ⚠️ Limitations & Future Improvements

**Limitations**
- The dataset is small (**100 orders**), so regional and partner-level conclusions are directional rather than statistically strong.
- **Total Revenue** includes cancelled and in-transit orders, so use **Effective Revenue** for realised income.
- Delivery Time is only available for delivered orders.
- `RegionGoals` (sales targets) is included in the workbook but is **not yet used** in the dashboard.

**Future improvements** 🚀
- 🎯 Add **Target vs Actual** by region using `RegionGoals`
- 💹 Add **profit and margin** analysis using `Cost Price` from `ProductMaster`
- 👥 Add **customer segmentation** (Individual / Business / Prime) and city-level analysis
- 🚛 Add a **carrier scorecard** (cancellation and delivery time by Fulfillment Partner)
- 🔁 Rebuild the model in **Power BI** or **SQL + Python** for larger datasets

---

## 📁 Repository Structure

```
📦 amazon-workforce-sales-intelligence-dashboard
 ┣ 📂 images
 ┃ ┗ 🖼️ dashboard.png
 ┣ 📊 AMAZON_WORKFORCE_AND_SALES_INTELLIGENCE_DASHBOARD__new_.xlsx
 ┗ 📄 README.md
```

---

## ▶️ How to Use This Project

1. 📥 **Download** the `.xlsx` file from this repository (or clone it):
   ```bash
   git clone https://github.com/<your-username>/amazon-workforce-sales-intelligence-dashboard.git
   ```
2. 📂 Open it in **Microsoft Excel 365 / 2021+** (`XLOOKUP` is not available in Excel 2016/2019).
3. 📊 Go to the **`Dashboard`** sheet and click the slicers to filter.
4. 🧠 Read the **`Brain Storming`** sheet for the question-by-question analysis.
5. 🔄 If you edit the data, use **Data → Refresh All** to update the pivots and charts.

---

## 👤 Author

**Praatik Kohadd**
🔗 [LinkedIn]([https://www.linkedin.com/in/your-profile](https://www.linkedin.com/in/pratik-kohad-%F0%9F%87%AE%F0%9F%87%B3-ab865719a/)) 
· 💻 [GitHub](https://github.com/Pratikkohad1999)

---

<div align="center">

⭐ If you found this project useful, please give it a star! ⭐

</div>

