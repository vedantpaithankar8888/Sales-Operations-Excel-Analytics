# 📊 Sales Operations Analytics — Microsoft Excel

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Data Analytics](https://img.shields.io/badge/Domain-Sales%20Operations-0A66C2?style=for-the-badge)
![Dataset](https://img.shields.io/badge/Transactions-2%2C000%2B-orange?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Completed-success?style=for-the-badge)

> An end-to-end **Sales Operations Analytics** workbook built in Microsoft Excel to evaluate transactional revenue, diagnose data quality anomalies, benchmark sales representative performance against monthly targets, and uncover regional product insights across **2,000 orders**.

---

## 📌 Table of Contents
- [Business Objective](#-business-objective)
- [Workbook Architecture & Data Model](#-workbook-architecture--data-model)
- [Methodology & Analytical Modules](#-methodology--analytical-modules)
- [Key Findings & Quantitative Summary](#-key-findings--quantitative-summary)
- [Technical Skills & Functions Used](#-technical-skills--functions-used)
- [How to Explore This Project](#-how-to-explore-this-project)

---

## 🎯 Business Objective
Sales leadership required a reliable, formula-driven Excel workbook to answer high-priority operational questions without altering raw source tables. The project focuses on:
1. **Cross-Table Enrichment**: Dynamically linking order records with product costs, categories, customer demographics, and sales regions.
2. **Data Integrity Auditing**: Detecting duplicate records, formatting inconsistencies, orphaned foreign keys, discontinued SKUs, and potential promo abuse.
3. **Performance & Revenue Intelligence**: Measuring regional/quarterly revenue, tracking rep performance against monthly targets, calculating profit margins, and ranking top contributors.

---

## 🗂️ Workbook Architecture & Data Model
The primary workbook (`13548664-Excel_Minor_Project.xlsx`) is structured into **Source Data** tabs and **Analytical Assessment** tabs:

### 1. Source & Enriched Data
* **`Orders`** *(2,000 rows)*: Core transactional table enriched with **5 dynamic helper columns** (`L:P`) so original columns (`A:K`) remain untouched:
  * `category` & `unit_cost` — pulled from `Products` via `INDEX/MATCH`
  * `segment` & `cust_age` — pulled from `Customers` via `IFERROR(INDEX/MATCH)` to gracefully handle broken foreign keys
  * `sales_region` — pulled from `Sales_Reps` via `INDEX/MATCH`
* **`Customers`**, **`Products`**, **`Sales_Reps`**, **`Targets`**: Normalized dimension tables containing demographics, SKU status/pricing, team lead hierarchies, and monthly rep targets (`Jan-24` to `Dec-24`).

### 2. Analytical Modules
* **`Q1_Lookups`** *(25 Marks)* — Cross-sheet lookups, reverse lookups, 2D matrix lookups, approximate tiering, and self-joins.
* **`Q2_Cleaning`** *(20 Marks)* — Formula-based data quality diagnostics and anomaly detection.
- **`Q3_Aggregation`** *(25 Marks)* — Multi-criteria conditional aggregations, Top-N analysis, and target-vs-actual tiering.
* **`Q4_Pivot`** *(20 Marks)* — 2D regional breakdowns, row-total share percentages, quarterly rollups, and calculated profit margins.
* **`Q5_Advanced`** *(10 Marks)* — Dynamic ranking, cumulative YTD revenue, regional product leaderboards, string aggregation, and multi-condition peak detection.

---

## 🔍 Methodology & Analytical Modules

| Module | Core Problem Solved | Excel Approach Used |
| :--- | :--- | :--- |
| **Q1: Lookups** | Reverse lookup (`rep_name` left of key), 2-way `Targets` lookup, discount slab classification, and self-join for Team Lead names | `VLOOKUP`, `INDEX/MATCH`, Approximate Match (`TRUE`), String Concatenation (`&`) |
| **Q2: Data Cleaning** | Counting unique duplicate IDs, trailing/leading spaces, case-insensitive distinct cities, orphaned `customer_id`s, discontinued SKUs, and suspicious cancellations | `SUMPRODUCT`, `COUNTIF/COUNTIFS`, `LEN` vs `TRIM`, `ISNA(MATCH)` |
| **Q3: Aggregation** | Quarterly city revenue, multi-condition counts/averages, Top-3 rep combined revenue, `Nov-24` target tiering, and Corporate age-bracket revenue | `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `LARGE`, Nested `IF` |
| **Q4: Pivot Analysis** | `South` × `Electronics` intersection, highest single rep-month revenue, `North` Apparel share %, Q4 rollup, and `Delhi` avg profit margin | Conditional `SUMIFS`, `MAX` Matrix Logic, `SUMPRODUCT` Ratio Formulas |
| **Q5: Advanced** | Rank #7 rep identification, cumulative `Jan–Aug 2024` revenue, #2 product in `West` region, Top-5 rep concatenation, and max Bengaluru Grocery order | `LARGE` + `INDEX/MATCH`, `SUMIFS`, `TEXTJOIN`, `MAXIFS` |

---

## 📈 Key Findings & Quantitative Summary

### Data Quality Diagnostics (`Q2_Cleaning`)
- **Duplicate Order IDs:** `20` unique `order_id` values appear more than once.
- **Whitespace Issues:** `15` customer names contain leading or trailing spaces.
- **Distinct Cities (Standardized):** `6` unique cities after normalizing inconsistent casing (`mumbai`, `MUMBAI`, `Mumbai`).
- **Broken Foreign Keys:** `30` orders reference a `customer_id` missing from the `Customers` table.
- **Discontinued SKUs:** `174` orders belong to products marked `is_active = FALSE`.
- **Promo Abuse Indicator:** `58` orders were **Cancelled** while carrying a **>20% discount**.

### Sales & Revenue Highlights (`Q1`, `Q3`, `Q4`, `Q5`)
| Ref | Metric / Business Question | Result |
| :--- | :--- | :--- |
| **Q1.1** | Customer ID for `ORD-00234` | `CUST-0173` |
| **Q1.2** | Product name for `ORD-00456` | `Dumbbells 5kg` |
| **Q1.3** | Sales rep name for `ORD-00987` | `Divya Rao` |
| **Q1.4** | Monthly target for `R012` (`Mar-24`) | `321,255` |
| **Q1.5** | Product category for `ORD-01500` | `Electronics` |
| **Q1.6** | Discount slab for `ORD-00789` | `Bronze` |
| **Q1.7** | Rep & Region string for `ORD-01234` | `Sanjay Kapoor (South)` |
| **Q1.8** | Team Lead for rep `R017` | `Amit Singh` |
| **Q3.1** | Q3 2024 (`Jul–Sep`) revenue — Mumbai | `1,217,239.01` |
| **Q3.2** | Completed orders with discount > 15% | `723` |
| **Q3.3** | Avg order value — Electronics × Corporate | `13,981.40` |
| **Q3.4** | Combined revenue of Top 3 Sales Reps | `3,342,678.55` |
| **Q3.5** | `R015` performance tier (`Nov-24`) | `Below` |
| **Q3.6** | Corporate revenue (customer age 30–40) | `982,568.40` |
| **Q4.1** | Revenue — `South` region × `Electronics` | `1,314,107.39` |
| **Q4.2** | Highest single rep-month revenue | `216,421.52` |
| **Q4.3** | Apparel share of `North` region revenue | `14.02%` |
| **Q4.4** | Q4 2024 (`Oct–Dec`) total revenue | `6,459,442.98` |
| **Q4.5** | Average profit margin — `Delhi` orders | `44.88%` |
| **Q5.1** | Sales Rep ranked #7 by total revenue | `Amit Singh` |
| **Q5.2** | Cumulative revenue (`Jan–Aug 2024`) | `18,050,689.60` |
| **Q5.3** | #2 product by revenue in `West` region | `Smart Watch` |
| **Q5.5** | Highest single order — Bengaluru Grocery | `22,134` |

---

## 🛠️ Technical Skills & Functions Used
- **Lookup & Reference:** `INDEX`, `MATCH`, `VLOOKUP`, `IFERROR`
- **Data Cleaning & Auditing:** `TRIM`, `LEN`, `ISNA`, `SUMPRODUCT`, `COUNTIF`, `COUNTIFS`
- **Statistical & Conditional:** `SUMIFS`, `AVERAGEIFS`, `MAXIFS`, `LARGE`, `IF`, `MAX`
- **Text & Formatting:** `TEXTJOIN`, String Concatenation (`&`), Percentage Formatting

---

## 🚀 How to Explore This Project
1. Download `13548664-Excel_Minor_Project.xlsx` from this repository.
2. Open it in **Microsoft Excel** (2019 / Office 365 recommended for `TEXTJOIN` and `MAXIFS` compatibility).
3. Inspect the **`Orders`** tab (`Columns L:P`) to see the dynamic enrichment formulas, then review **`Q1_Lookups`** through **`Q5_Advanced`** for full formula transparency.
