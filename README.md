# Blinkit India Sales Analytics Dashboard (Excel)

[![Live Dashboard](https://img.shields.io/badge/Live_Dashboard-GitHub_Pages-f8cb46?style=for-the-badge&logo=githubpages&logoColor=111827)](https://aryanpalla198.github.io/blinkit-india-sales-analysis/) [![Download Excel](https://img.shields.io/badge/Download-Blinkit__India__Sales.xlsx-0c831f?style=for-the-badge&logo=microsoftexcel&logoColor=white)](https://github.com/aryanpalla198/blinkit-india-sales-analysis/raw/main/Blinkit_India_Sales.xlsx)

**Live Interactive Dashboard:** https://aryanpalla198.github.io/blinkit-india-sales-analysis/

An interactive **Microsoft Excel** business intelligence dashboard analyzing **197,430 Blinkit India orders** (**₹1.91 Cr** in total sales) across **28 Indian states, 28 major cities, 944 outlet locations, 9 product categories, and 30 products** from **January 1, 2025 to August 31, 2025**.

Built entirely with native Excel BI features — **Structured Excel Tables**, **calculated columns (Indian Financial Year quarters)**, **5 linked Pivot Tables**, **dynamic `GETPIVOTDATA` KPIs**, **multi-sheet connected Slicers**, and a **slicer-reactive Filled Map Chart of India**.

---

## Executive Summary (Full Dataset: Jan–Aug 2025)

| Metric | Value |
| :--- | ---: |
| **Total Orders** | `197,430` |
| **Total Sales (INR)** | `₹19,123,693.89` (`₹1.91 Cr` / `₹19.12M`) |
| **Average Order Value (AOV)** | `₹96.86` |
| **Average Customer Rating** | `4.34 / 5.0` (Range: `1.5 – 5.0`) |
| **Total Rating Count** | `5,591,574` (`5.59M`) |
| **Coverage** | `28 States` · `28 Cities` · `944 Outlet Locations` |
| **Catalog** | `9 Categories` · `30 Products` (Price range: `₹27.20 – ₹391.00`) |
| **Date Range** | `Jan 1, 2025 – Aug 31, 2025` (`243` unique days) |

> **Note on Saved Dashboard View:** When opened, the workbook's `Category` slicer is currently filtered to **`Fruits & Vegetables`**, so the live Dashboard KPI cards display **`47,414` orders**, **`₹2.88M` (`₹2,881,227.82`) sales**, **`₹60.77` AOV**, **`4.34` avg rating**, and **`1.34M` (`1,341,244`) rating count**. Clear the `Category` slicer on the `Dashboard` sheet to view all `197,430` orders across every category.

---

## Workbook Structure

| Sheet | Purpose | Key Contents |
| :--- | :--- | :--- |
| **`Dashboard`** | Executive interactive dashboard | 5 linked KPI cards, Monthly Sales Line Chart, Day-wise Sales Bar Chart, State-wise India Filled Region Map Chart, and 3 interactive Slicers (`State`, `Day of the Week`, `Category`) |
| **`KPI`** | KPI calculation engine | `PivotTable7` summarizing Rating Count, Total Sales, Avg Rating, and Total Orders + `GETPIVOTDATA` formulas driving AOV and linked dashboard card values |
| **`Charts`** | Visuals backend & aggregations | 4 Pivot Tables powering Monthly Sales (`PivotTable8`), Day-of-Week Sales (`PivotTable9`), Indian FY Quarterly Summary (`PivotTable11`), and State-wise Sales (`PivotTable10`) + dynamic `GETPIVOTDATA` staging table (`D38:E65`) for the India Map Chart |
| **`Blinkit_India_Sales_English`** | Raw & enriched source data | Structured Excel Table `blinkit` (`A1:L197431`, **197,430 rows × 12 columns**) including 2 formula-driven helper columns |
| **`Sheet2`** | Auxiliary working sheet | Scratch/placeholder sheet |

---

## Operations & Excel Techniques Implemented

### 1. Data Structuring (`Excel Table`)
- Converted the raw 197,430-row dataset (`A1:L197431`) into a named Structured Excel Table: **`blinkit`**.
- Schema (12 columns): `State`, `City`, `Day of the Week`, `Order Date`, `Outlet Name`, `Location`, `Category`, `Product Name`, `Price (INR)`, `Rating`, `Rating Count`, `Quaterly`.

### 2. Feature Engineering (Structured Table Formulas)
- **Day of the Week Extraction** (`Day of the Week`):
  ```excel
  =TEXT(blinkit[[#This Row],[Order Date]],"dddd")
  ```
- **Indian Financial Year Quarter Mapping** (`Quaterly` — Apr–Jun = Q1, Jul–Sep = Q2, Oct–Dec = Q3, Jan–Mar = Q4):
  ```excel
  ="Q" & CHOOSE(MONTH(blinkit[[#This Row],[Order Date]]), 4,4,4, 1,1,1, 2,2,2, 3,3,3)
  ```
  *(Because the data spans Jan–Aug 2025, it maps to Indian FY `Q4` (Jan–Mar), `Q1` (Apr–Jun), and `Q2` (Jul–Aug).)*

### 3. Pivot Table Modeling & Date Grouping
Built **5 Pivot Tables** sharing a single Pivot Cache (`197,430` records) with grouped date fields (`Days (Order Date)`, `Months (Order Date)`):
- **`PivotTable7` (`KPI`)** — Core headline metrics: `Sum of Rating Count`, `Total Sales`, `Average of Rating`, `Total Orders`
- **`PivotTable8` (`Charts`)** — Monthly Sales breakdown (`Jan`–`Aug`)
- **`PivotTable9` (`Charts`)** — Day-of-Week Sales breakdown (`Sunday`–`Saturday`)
- **`PivotTable10` (`Charts`)** — State-wise Sales breakdown across all `28` Indian states
- **`PivotTable11` (`Charts`)** — Indian FY Quarterly performance (`Q1`, `Q2`, `Q4`): Sales, Avg Rating, Order Count

### 4. Dynamic KPI & Map-Chart Binding (`GETPIVOTDATA`)
- Computed **Average Order Value (AOV)** dynamically from Pivot Table outputs so it recalculates accurately under any slicer filter:
  ```excel
  =GETPIVOTDATA("Total Sales",$A$4)/GETPIVOTDATA("Total Orders",$A$4)
  ```
- Linked each Dashboard KPI card textbox directly to `KPI!A8:E8` (`GETPIVOTDATA`-driven cells).
- Solved Excel's limitation where **Filled Region Map Charts cannot bind directly to Pivot Tables** by creating a staging range (`Charts!D38:E65`) pulling values with:
  ```excel
  =GETPIVOTDATA("Price (INR)",A37,"State",A38)
  ```
  so the India Map Chart dynamically updates whenever slicers change.

### 5. Interactive Slicers & Report Connections
- Connected **5 Slicer Caches** across all Pivot Tables (`Slicer_State`, `Slicer_City`, `Slicer_Day_of_the_Week`, `Slicer_Location`, `Slicer_Category`).
- Exposed **3 executive slicers** on the `Dashboard` tab (`State`, `Day of the Week`, `Category`) styled in `SlicerStyleDark6` with multi-column layouts.

### 6. Data Visualizations
- **Line Chart:** `Total Sales by Month` (Jan–Aug 2025)
- **Bar Chart:** `Day wise Total Sales` (Sunday–Saturday)
- **Filled Region Map Chart:** State-wise Total Sales across India (28 states)
- **KPI Card Strip:** 5 linked metric cards (`Total Sales`, `Total Orders`, `AOV`, `Avg Rating`, `Sum of Rating`)

---

## Key Data Insights (Full Dataset)

### Category Performance
| Category | Orders | Total Sales (INR) | Share of Sales | AOV (INR) | Avg Rating |
| :--- | ---: | ---: | ---: | ---: | ---: |
| **Staples** | 31,666 | ₹6,428,090.02 | 33.6% | ₹203.00 | 4.34 |
| **Fruits & Vegetables** | 47,414 | ₹2,881,227.82 | 15.1% | ₹60.77 | 4.34 |
| **Beverages** | 19,743 | ₹2,866,722.79 | 15.0% | ₹145.20 | 4.34 |
| **Dairy & Eggs** | 35,449 | ₹2,106,586.02 | 11.0% | ₹59.43 | 4.34 |
| **Household** | 10,017 | ₹1,401,600.96 | 7.3% | ₹139.92 | 4.33 |
| **Snacks** | 25,682 | ₹1,284,872.79 | 6.7% | ₹50.03 | 4.34 |
| **Personal Care** | 9,892 | ₹952,278.40 | 5.0% | ₹96.27 | 4.34 |
| **Frozen Foods** | 5,745 | ₹618,385.80 | 3.2% | ₹107.64 | 4.34 |
| **Bakery** | 11,822 | ₹583,929.29 | 3.1% | ₹49.39 | 4.35 |

- **Revenue vs. Volume Split:** **Staples** generates over a third (**33.6%**) of total revenue thanks to a high **₹203.00 AOV**, while **Fruits & Vegetables** leads order volume (**47,414 orders**, 24.0% of all orders) at a **₹60.77 AOV**.
- **Top Revenue Products:** *Rice 5 kg* (₹2.71M), *Atta 5 kg* (₹2.01M), *Toor Dal 1 kg* (₹1.33M), *Coffee 100 g* (₹1.20M), and *Apple 500 g* (₹1.15M, highest volume with 9,594 orders).

### Geographic Distribution
- **Top 5 States by Sales:** **Karnataka** (₹1.94M, 10.1%), **Maharashtra** (₹1.02M, 5.4%), **Telangana** (₹1.01M, 5.3%), **Rajasthan** (₹1.00M, 5.2%), and **Gujarat** (₹995.3K, 5.2%).
- **Bottom 5 States by Sales:** Manipur (₹475.4K), Goa (₹473.3K), Mizoram (₹296.7K), Nagaland (₹217.8K), and Sikkim (₹206.7K).

### Temporal Trends
- **Monthly Trend:** Sales peaked in **January** (`₹2,463,712.31` / 25,398 orders) and **August** (`₹2,434,234.56` / 25,231 orders), with the lowest month in **February** (`₹2,257,796.71` / 23,296 orders — shorter month).
- **Indian FY Quarters:** `Q1` (Apr–Jun: ₹7.18M, 74,163 orders), `Q4` (Jan–Mar: ₹7.10M, 73,096 orders), and `Q2` (Jul–Aug partial: ₹4.84M, 50,171 orders).
- **Day of Week:** **Saturday** leads sales (`₹2,791,912.25` / 28,938 orders), followed by **Thursday** (`₹2,768,401.21`) and **Sunday** (`₹2,764,516.61`); **Monday** is lowest (`₹2,663,525.57`).
- **Ratings Consistency:** Average customer rating is remarkably steady (~**4.33 – 4.35**) across all 9 product categories.

---

## How to Use

1. Download or clone this repository and open **`Blinkit_India_Sales.xlsx`** in **Microsoft Excel (2016 / 2019 / 2021 / Microsoft 365)**.
2. Go to the **`Dashboard`** tab.
3. Use the **`State`**, **`Day of the Week`**, and **`Category`** slicers to filter all KPI cards, trend charts, and the India map dynamically.
4. Click the **Clear Filter** icon on the **`Category`** slicer to view all 9 categories (`197,430` orders / `₹19.12M` total sales).

> **Note:** Slicers and Filled Region Map Charts require desktop Microsoft Excel (Excel Online / Google Sheets may render map charts or slicers differently).

---

## Tools & Skills Showcased

- **Microsoft Excel** — Structured Tables, Pivot Tables, Pivot Cache Date Grouping, `GETPIVOTDATA`, `TEXT`, `CHOOSE`, `MONTH`, Interactive Slicers, Line/Bar/Map Charts, Linked KPI Cards
- **Analytics** — Quick-Commerce Sales Analysis, Indian FY Cohort Grouping, Geographic Performance Mapping, Category Revenue vs. Volume Analysis

---

*Author: Aryan Palla · [GitHub Profile](https://github.com/aryanpalla198)*
