# Retail Fashion Sales & Profitability Analytics (Excel, Power Query & Power Pivot)

An end-to-end retail business intelligence solution built in **Microsoft Excel** using **Power Query (ETL)**, **Power Pivot (Star Schema Data Modeling)**, and **DAX** across **50,000+ multi-year transactions (2020–2024)**. This project transforms raw, multi-table retail data into an interactive, single-screen executive dashboard to evaluate revenue performance, profit margins, discount effectiveness, store channels, and customer demographics.

![Executive Retail Fashion Dashboard](Images/Executive_Dashboard.png)

---

## 📊 Key Performance Metrics & Business Insights

| Metric | Result | Business Context |
| :--- | :--- | :--- |
| **Total Net Revenue** | **$10,442,960** | Actual revenue retained after deducting discounts and refunded returns |
| **Gross Profit** | **$5,986,435** | Net revenue minus return-adjusted Cost of Goods Sold (COGS) |
| **Weighted Gross Margin** | **57.3%** | Volume-weighted profitability across all completed orders |
| **Return Rate** | **9.9%** | Percentage of total orders returned across physical and online channels |

### Headline Findings
* **Discount Margin Compression:** 0% discount orders drive the majority of volume (~30K orders) and maintain ~60% gross margin, whereas 20%–30% promotional tiers erode gross margin down to ~43% without generating proportional volume lift.
* **Product Pricing & Margin Leakage:** Referential auditing identified catalog SKUs priced below unit cost (`Cost_Price > List_Price`), directly creating negative gross profit transactions.
* **Balanced Omnichannel & Category Mix:** E-Commerce and physical stores (Coimbra, Faro, Lisbon, Porto) generate evenly balanced revenue (~$2.0M–$2.1M per store), while Shoes, Accessories, Dresses, Tops, and Bottoms contribute ~$2.06M–$2.11M each.
* **High-Value Customer Segments:** Customers aged **36–50** and **50+** generate the highest revenue share across Female, Male, and Other segments compared to younger brackets (18–35).

---

## 🏗️ Data Architecture & Star Schema Modeling

Four raw CSV files from the Kaggle *Messy Retail Fashion Data* dataset were ingested, cleaned, and modeled into a **5-table Star Schema** inside Excel's Data Model (Power Pivot) using **Many-to-One (`* : 1`)** relationships:

* **`Cleaned_Sales` (Fact Table):** 50,000+ transaction records containing order dates, quantities, discounts, return flags, lookup keys, and financial calculations.
* **`Dim_Products` (Dimension):** Product catalog (`Product_Id`, `Product_Name`, `Category`, `Season`, `Supplier`, `Cost_Price`, `List_Price`).
* **`Dim_Stores` (Dimension):** Store locations (`Store_Id`, `Store_Name`, `Region`, `Channel`, `Store_Size_M2`).
* **`Dim_Customers` (Dimension):** Customer profiles (`Customer_Id`, `Gender`, `Age`, `Age_Group`, `Email`).
* **`Dim_Calendar` (Dimension):** Generated date table (`Date`, `Year`, `Quarter`, `Month`, `Month_Name`, `Day_Name`) for chronological time-series filtering.

![Power Pivot Star Schema](Images/Star_Schema.png)

---

## 🧹 Data Cleaning & ETL Workflow (Power Query & Formulas)

All data preparation was automated in Power Query prior to loading into the Data Model:

* **Standardization & Formatting:** Applied Title Case headers across all Excel tables, trimmed leading/trailing whitespace on primary/foreign keys, standardized supplier labels (`Supplier_A`, `Supplier_B`, etc.), and consolidated missing category, color, email, and gender (`??`) fields into `"Unknown"` or `"Other"`.
* **Null & Flag Handling (`sales_data`):** Replaced `null` discount values with `0` (Decimal), mapped blank `Customer_Id` records to `"Unknown"` to preserve guest revenue, and created an `Order_Status` conditional column (`0` = `"Delivered"`, `1` = `"Returned"`).
* **Channel Normalization (`store_data`):** Added a `Channel` column classifying `S004` (`Online`) as `"E-Commerce"` and brick-and-mortar locations as `"Physical Store"`, and nulled out `S004`'s placeholder `950 m²` floor size so physical store metrics remain undistorted.
* **Referential Integrity Protection:** Resolved orphan foreign keys (`P999999` in sales and `S999` in stores) by adding `"Unknown"` placeholder records to `Dim_Products` and `Dim_Stores` alongside `XLOOKUP` fallback handling—preventing `#N/A` errors and preserving 100% of transaction volume.
* **Return-Adjusted Financial Logic:** Zeroed out revenue and COGS on returned orders (`Returned = 1`) so refunded transactions never inflate sales or margins:
  * `Net_Revenue = IF([@Returned]=1, 0, [@Quantity] * [@List_Price] * (1 - [@Discount]))`
  * `Gross_Profit = IF([@Returned]=1, 0, [@Net_Revenue] - ([@Quantity] * [@Cost_Price]))`

![Power Query ETL Workflow](Images/Power_query.png)

---

## 📐 DAX Measures & Analytical Pivot Engine

Instead of unweighted row averages, custom **DAX Measures** were created inside Power Pivot to power 6 synchronized Pivot Tables on the `Analysis_Pivots` tab:

```dax
Weighted Gross Margin % := DIVIDE(SUM(Cleaned_Sales[Gross_Profit]), SUM(Cleaned_Sales[Net_Revenue]), 0)

Return Rate % := DIVIDE(SUM(Cleaned_Sales[Returned]), COUNTROWS(Cleaned_Sales), 0)

Average Order Value (AOV) := DIVIDE(SUM(Cleaned_Sales[Net_Revenue]), CALCULATE(COUNTROWS(Cleaned_Sales), Cleaned_Sales[Returned] = 0), 0)