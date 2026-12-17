# Power BI Desktop Build Guide

Follow these steps to assemble the live `.pbix` report from the generated Star-Schema data and DAX measures:

## 1. Import Data (Star Schema)
1. Open **Power BI Desktop** -> **Get Data** -> **Text/CSV** (or paste from `power_query_m_scripts.m` via **Blank Query -> Advanced Editor**).
2. Load all four tables from `data/`:
   - `Fact_Budget_Actual.csv`
   - `Dim_Date.csv`
   - `Dim_Region.csv`
   - `Dim_Department.csv`

## 2. Configure Star Schema Relationships (Model View)
Verify one-to-many (`1:*`) single-direction relationships from Dimensions to Fact:
- `Dim_Date[Date_Key]` -> `Fact_Budget_Actual[Date_Key]`
- `Dim_Region[Region_ID]` -> `Fact_Budget_Actual[Region_ID]`
- `Dim_Department[Dept_ID]` -> `Fact_Budget_Actual[Dept_ID]`
- Mark `Dim_Date` as the **Date Table** using `Month_Start_Date` (for `TOTALYTD` and `PREVIOUSMONTH` time intelligence).
- Sort `Dim_Date[Month_Name]` by `Dim_Date[Month_Num]`.

## 3. Add DAX Measures
1. Select **Enter Data** -> create an empty table named `_Measures`.
2. Copy each measure from `powerbi/dax_measures.dax` into `_Measures`.
3. Format `[Total Budget]`, `[Total Actual]`, `[Variance ($)]` as Currency (`$#,##0`) and `[Variance (%)]` as Percentage (`0.0%`).

## 4. Recommended Report Canvas Layout (16:9)
- **Top Row (KPI Cards):** `Total Budget`, `Total Actual`, `Variance ($)`, `Variance (%)`, `Over Budget Count`
- **Left Sidebar (Slicers):** `Quarter`, `Region_Name`, `Department_Name`, `Category`
- **Center Left:** Clustered Column Chart — `Department_Name` vs `Total Budget` & `Total Actual`
- **Center Right:** Line Chart — `Month_Name` vs `Total Budget` & `Total Actual`
- **Bottom Left:** Matrix Visual — `Region_Name` (Rows) × `Department_Name` (Columns) with `Variance (%)` conditional background color scale
- **Bottom Right:** Smart Narrative / Card displaying `[Dynamic Executive Insight]` alongside the **AI Insights** JSON summary (`output/ai_insights_report.json`).
