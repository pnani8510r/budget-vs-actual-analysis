# Budget vs Actual Analysis — Excel, Power BI, DAX & AI Insights

![Executive BI & AI Dashboard Preview](assets/dashboard_preview.png)

A complete, portfolio-ready **FP&A / Data Analyst** solution for analyzing corporate **Budget vs. Actual** expenses across Regions, Departments, and Fiscal Quarters (FY 2025), combining:

1. **Automated Excel Workbook (`excel/Budget_vs_Actual_Analysis.xlsx`)** — Multi-sheet model using `SUMIFS`, `IF`, `COUNTIF`, Conditional Formatting, Freeze Panes, an interactive `Region × Department` variance heatmap, and native Excel Charts.
2. **Power BI Star-Schema Layer (`data/` + `powerbi/`)** — Clean Dimension & Fact CSVs (`Dim_Date`, `Dim_Region`, `Dim_Department`, `Fact_Budget_Actual`), Power Query M scripts, a full DAX Measures library (KPIs, Time Intelligence `TOTALYTD`/`PREVIOUSMONTH`, and dynamic ranking narratives), and a step-by-step `.pbix` build guide.
3. **AI Variance Insights Engine (`src/ai_insights_engine.py`)** — Zero-dependency statistical anomaly detector (`Z-score >= 1.65` and `>5%` threshold tracking) + narrative executive report generator (works 100% offline, with optional `GEMINI_API_KEY` support).
4. **Interactive BI & AI Web Dashboard (`dashboard/index.html`)** — Offline-ready Power BI–style dashboard with interactive slicers, dynamic KPI cards, hover-tooltip SVG charts, clickable Region × Department heatmap, live AI insights, and filtered CSV export.

---

## Project Structure

```text
budget-vs-actual-analysis/
├── README.md
├── data/
│   ├── Fact_Budget_Actual.csv          # 360 monthly expense records (5 regions × 6 depts × 12 months)
│   ├── Dim_Date.csv                    # Fiscal calendar dimension
│   ├── Dim_Region.csv                  # Region & director dimension
│   └── Dim_Department.csv              # Department & division dimension
├── excel/
│   └── Budget_vs_Actual_Analysis.xlsx  # Multi-sheet Excel model with formulas & charts
├── powerbi/
│   ├── power_query_m_scripts.m         # Power Query M transformations
│   ├── dax_measures.dax                # Core KPIs, Time Intelligence & Dynamic Insight DAX
│   └── POWERBI_BUILD_GUIDE.md          # Step-by-step Power BI Desktop assembly guide
├── src/
│   ├── generate_project_data.py        # Star-schema CSV + Excel workbook generator
│   └── ai_insights_engine.py           # Variance anomaly detector & AI insights generator
├── output/
│   └── ai_insights_report.json         # Structured AI findings & recommendations
└── dashboard/
    ├── index.html                      # Interactive Executive BI & AI Dashboard
    └── data_bundle.js                  # Embedded data bundle for offline file:// viewing
```

---

## How to Run / Refresh Everything

```powershell
python src\ai_insights_engine.py
```

This single command:
1. Regenerates the 4 Star-Schema CSV tables in `data/`.
2. Runs statistical anomaly & variance analysis and exports `output/ai_insights_report.json`.
3. Updates `dashboard/data_bundle.js` for `dashboard/index.html`.
4. Rebuilds `excel/Budget_vs_Actual_Analysis.xlsx` with live formulas, charts, and the `AI_Insights_Summary` tab.

---

## Interview Talking Points (How to Explain This Project)
- **Data Modeling:** *"I structured the dataset into a Star Schema (`Fact_Budget_Actual` linked to `Dim_Date`, `Dim_Region`, and `Dim_Department`) so Power Query transformations stay clean and DAX aggregations remain fast."*
- **Excel Efficiency:** *"Instead of manual copy-paste summaries, the Executive Dashboard uses dynamic `SUMIFS` and `COUNTIF` formulas tied to a structured Excel Table (`FactBudgetActual`), with `ColorScale` and `CellIsRule` conditional formatting to flag >5% overruns automatically."*
- **DAX & Time Intelligence:** *"I implemented `DIVIDE()` for safe Variance % calculations, `TOTALYTD` and `PREVIOUSMONTH` for burn trends, and a `TOPN` DAX measure that dynamically identifies the top over-budget department under any slicer combination."*
- **AI Automation:** *"I built a Python variance engine using Z-score anomaly detection and narrative generation to surface root-cause hotspots—like Q3–Q4 campaign spikes in West Sales & Marketing and cloud cost creep in East IT Infrastructure—and convert raw variance tables into executive recommendations."*
