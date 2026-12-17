"""
AI Variance Insights Engine — Budget vs Actual Analysis
Analyzes Fact_Budget_Actual.csv for over-budget hotspots, statistical anomalies
(Z-score & threshold), quarterly trends, and generates executive insights and
cost-optimization recommendations (offline engine + optional Gemini API support).
"""

from __future__ import annotations

import csv
import json
import math
import os
import urllib.request
from collections import defaultdict
from pathlib import Path

from generate_project_data import build_excel_workbook, generate_star_schema_csvs


BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
DASHBOARD_DIR = BASE_DIR / "dashboard"


def load_fact_rows(csv_path: Path) -> list[dict]:
    """Load Fact_Budget_Actual.csv into typed dictionaries."""
    rows: list[dict] = []
    with csv_path.open("r", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            rows.append(
                {
                    "Transaction_ID": r["Transaction_ID"],
                    "Date_Key": r["Date_Key"],
                    "Month": r["Month"],
                    "Quarter": r["Quarter"],
                    "Region_ID": r["Region_ID"],
                    "Region": r["Region"],
                    "Dept_ID": r["Dept_ID"],
                    "Department": r["Department"],
                    "Category": r["Category"],
                    "Budget_USD": int(r["Budget_USD"]),
                    "Actual_USD": int(r["Actual_USD"]),
                    "Variance_USD": int(r["Variance_USD"]),
                    "Variance_Pct": float(r["Variance_Pct"]),
                    "Status": r["Status"],
                }
            )
    return rows


def _aggregate(rows: list[dict], key_fn) -> list[dict]:
    buckets: dict = defaultdict(lambda: {"budget": 0, "actual": 0, "count": 0, "over_count": 0})
    for r in rows:
        k = key_fn(r)
        b = buckets[k]
        b["budget"] += r["Budget_USD"]
        b["actual"] += r["Actual_USD"]
        b["count"] += 1
        if r["Variance_Pct"] > 0.05:
            b["over_count"] += 1

    result = []
    for k, b in buckets.items():
        var_usd = b["actual"] - b["budget"]
        var_pct = (var_usd / b["budget"]) if b["budget"] else 0.0
        result.append(
            {
                "key": k,
                "budget": b["budget"],
                "actual": b["actual"],
                "variance_usd": var_usd,
                "variance_pct": round(var_pct, 4),
                "count": b["count"],
                "over_count": b["over_count"],
            }
        )
    return result


def _optional_gemini_narrative(prompt_payload: dict) -> str | None:
    """Optionally enrich executive summary via Gemini REST API if GEMINI_API_KEY is set."""
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        return None
    url = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        f"gemini-2.5-flash:generateContent?key={api_key}"
    )
    prompt = (
        "You are a Senior FP&A Data Analyst. Write a crisp 3-sentence executive summary "
        "explaining this FY2025 Budget vs Actual analysis JSON, naming the top over-budget "
        "regions/departments and one concrete cost-control action:\n"
        + json.dumps(prompt_payload)
    )
    body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return data["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception:
        return None


def analyze_budget_variance(rows: list[dict]) -> dict:
    """Run statistical variance & anomaly analysis and build structured AI insights."""
    total_budget = sum(r["Budget_USD"] for r in rows)
    total_actual = sum(r["Actual_USD"] for r in rows)
    net_var_usd = total_actual - total_budget
    net_var_pct = net_var_usd / total_budget if total_budget else 0.0
    over_count = sum(1 for r in rows if r["Variance_Pct"] > 0.05)

    by_region = sorted(_aggregate(rows, lambda r: r["Region"]), key=lambda x: x["variance_usd"], reverse=True)
    by_dept = sorted(_aggregate(rows, lambda r: r["Department"]), key=lambda x: x["variance_usd"], reverse=True)
    by_pair = sorted(
        _aggregate(rows, lambda r: f"{r['Region']} × {r['Department']}"),
        key=lambda x: x["variance_usd"],
        reverse=True,
    )
    by_quarter = sorted(_aggregate(rows, lambda r: r["Quarter"]), key=lambda x: x["key"])

    # Statistical anomaly detection (Z-score on Variance_Pct)
    pcts = [r["Variance_Pct"] for r in rows]
    mean_pct = sum(pcts) / len(pcts)
    std_pct = math.sqrt(sum((p - mean_pct) ** 2 for p in pcts) / len(pcts)) or 0.01

    anomalies = []
    for r in rows:
        z = (r["Variance_Pct"] - mean_pct) / std_pct
        if z >= 1.65 or r["Variance_Pct"] >= 0.18:
            anomalies.append(
                {
                    "Transaction_ID": r["Transaction_ID"],
                    "Month": r["Month"],
                    "Region": r["Region"],
                    "Department": r["Department"],
                    "Category": r["Category"],
                    "Budget_USD": r["Budget_USD"],
                    "Actual_USD": r["Actual_USD"],
                    "Variance_USD": r["Variance_USD"],
                    "Variance_Pct": r["Variance_Pct"],
                    "Z_Score": round(z, 2),
                }
            )
    anomalies.sort(key=lambda x: x["Variance_USD"], reverse=True)

    top_hotspots = [p for p in by_pair if p["variance_usd"] > 0][:5]
    top_savers = sorted([p for p in by_pair if p["variance_usd"] < 0], key=lambda x: x["variance_usd"])[:3]

    top_reg = by_region[0]
    top_dept = by_dept[0]
    q4 = next((q for q in by_quarter if q["key"] == "Q4"), by_quarter[-1])

    fallback_summary = (
        f"FY 2025 total actual spend reached ${total_actual:,.0f} against a budget of ${total_budget:,.0f}, "
        f"resulting in a net overrun of +${net_var_usd:,.0f} (+{net_var_pct * 100:.1f}%) across "
        f"{over_count} over-budget records (>5% threshold). Overruns are heavily concentrated in "
        f"{top_reg['key']} (+${top_reg['variance_usd']:,.0f}, +{top_reg['variance_pct'] * 100:.1f}%) and "
        f"{top_dept['key']} (+${top_dept['variance_usd']:,.0f}, +{top_dept['variance_pct'] * 100:.1f}%), "
        f"peaking in {q4['key']} (+{q4['variance_pct'] * 100:.1f}%). Support functions like "
        f"{by_dept[-1]['key']} ({by_dept[-1]['variance_pct'] * 100:.1f}%) offset part of the overrun."
    )

    llm_summary = _optional_gemini_narrative(
        {
            "total_budget": total_budget,
            "total_actual": total_actual,
            "net_var_usd": net_var_usd,
            "net_var_pct": round(net_var_pct, 4),
            "top_region": top_reg,
            "top_department": top_dept,
            "top_hotspots": top_hotspots[:3],
        }
    )

    hotspots_text = [
        f"{h['key']}: Actual ${h['actual']:,.0f} vs Budget ${h['budget']:,.0f} "
        f"(+${h['variance_usd']:,.0f} / +{h['variance_pct'] * 100:.1f}%, {h['over_count']}/12 months over threshold)"
        for h in top_hotspots
    ]

    anomalies_text = [
        f"{a['Month']} — {a['Region']} {a['Department']} ({a['Category']}): "
        f"+${a['Variance_USD']:,.0f} (+{a['Variance_Pct'] * 100:.1f}%, Z={a['Z_Score']})"
        for a in anomalies[:6]
    ]

    recommendations = [
        f"Cap Q3–Q4 discretionary campaign spend in {top_hotspots[0]['key']} using weekly pacing alerts at 90% budget utilization.",
        f"Audit cloud instance sizing and reserved-instance coverage for {top_hotspots[1]['key']} to eliminate steady monthly creep.",
        f"Reallocate ~3–4% surplus from under-budget {top_savers[0]['key']} ({top_savers[0]['variance_pct'] * 100:.1f}%) or enforce Q4 pre-approval gates for North Operations.",
        "Automate monthly Power BI threshold alerts whenever rolling Variance (%) exceeds +5.0% or Z-Score >= 1.65.",
    ]

    return {
        "kpis": {
            "total_budget": total_budget,
            "total_actual": total_actual,
            "net_variance_usd": net_var_usd,
            "net_variance_pct": round(net_var_pct, 4),
            "over_budget_count": over_count,
            "total_records": len(rows),
        },
        "executive_summary": llm_summary or fallback_summary,
        "ai_mode": "Gemini API" if llm_summary else "Built-in Statistical & Narrative AI Engine",
        "top_hotspots": top_hotspots,
        "top_hotspots_text": hotspots_text,
        "anomalies": anomalies[:10],
        "anomalies_text": anomalies_text,
        "recommendations": recommendations,
        "by_region": by_region,
        "by_department": by_dept,
        "by_quarter": by_quarter,
    }


def export_outputs(rows: list[dict], insights: dict) -> None:
    """Write JSON report and JS bundle for the offline interactive HTML dashboard."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    DASHBOARD_DIR.mkdir(parents=True, exist_ok=True)

    with (OUTPUT_DIR / "ai_insights_report.json").open("w", encoding="utf-8") as f:
        json.dump(insights, f, indent=2)

    bundle = {"rows": rows, "insights": insights}
    with (DASHBOARD_DIR / "data_bundle.js").open("w", encoding="utf-8") as f:
        f.write("window.BUDGET_DATA = ")
        json.dump(bundle, f)
        f.write(";\n")


def main() -> None:
    rows = generate_star_schema_csvs()
    insights = analyze_budget_variance(rows)
    export_outputs(rows, insights)
    xlsx_path = build_excel_workbook(rows, insights)
    print(f"Built Excel workbook: {xlsx_path}")
    print(f"Built AI insights report: {OUTPUT_DIR / 'ai_insights_report.json'}")
    print(f"Built Dashboard bundle: {DASHBOARD_DIR / 'data_bundle.js'}")


if __name__ == "__main__":
    main()
