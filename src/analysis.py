"""Labor-cost variance and forecast analysis for the portfolio case study."""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import LineChart, Reference

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "labor_costs.csv"
OUTPUT = ROOT / "outputs" / "labor_cost_analysis.xlsx"

def analyze(path=DATA):
    df = pd.read_csv(path)
    required = {"month", "department", "labor_category", "budgeted_cost", "actual_cost", "hours_worked"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Missing columns: {sorted(missing)}")
    if len(df) != 144:
        raise ValueError(f"Expected 144 labor records; found {len(df)}")
    df["variance"] = df["actual_cost"] - df["budgeted_cost"]
    df["variance_pct"] = df["variance"] / df["budgeted_cost"]
    summary = {
        "records": int(len(df)),
        "labor_categories": int(df["labor_category"].nunique()),
        "budget": round(float(df["budgeted_cost"].sum()), 2),
        "actual": round(float(df["actual_cost"].sum()), 2),
        "variance": round(float(df["variance"].sum()), 2),
        "variance_pct": float(df["variance"].sum() / df["budgeted_cost"].sum()),
    }
    monthly = df.groupby("month", as_index=False).agg(actual_cost=("actual_cost", "sum"), budgeted_cost=("budgeted_cost", "sum"))
    trailing_monthly_average = float(monthly.tail(3)["actual_cost"].mean())
    summary["three_month_forecast"] = round(trailing_monthly_average * 3, 2)
    category = df.groupby("labor_category", as_index=False).agg(budget=("budgeted_cost", "sum"), actual=("actual_cost", "sum"))
    category["variance"] = category["actual"] - category["budget"]
    return df, monthly, category, summary

def build_workbook(df, monthly, category, summary, output=OUTPUT):
    output.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    dash = wb.active
    dash.title = "Executive Dashboard"
    dash.append(["Labor Cost Forecasting & Financial Variance Analysis"])
    dash.append(["Metric", "Result"])
    for label, key in [("Labor-cost records", "records"), ("Labor categories", "labor_categories"), ("Budget", "budget"), ("Actual cost", "actual"), ("Unfavorable variance", "variance"), ("Variance %", "variance_pct"), ("Three-month forecast", "three_month_forecast")]:
        dash.append([label, summary[key]])
    dash[1][0].font = Font(bold=True, size=14, color="FFFFFF")
    dash[1][0].fill = PatternFill("solid", fgColor="17365D")
    for cell in dash[2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
    for row in (5, 6, 7, 9):
        dash.cell(row, 2).number_format = '"$"#,##0.00'
    dash.cell(8, 2).number_format = "0.0%"
    for title, frame in [("Monthly Trend", monthly), ("Category Variance", category), ("Labor Detail", df)]:
        ws = wb.create_sheet(title)
        ws.append(list(frame.columns))
        for rec in frame.itertuples(index=False, name=None):
            ws.append(list(rec))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="17365D")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(28, max(12, max(len(str(x.value or "")) for x in col) + 2))
    chart = LineChart()
    chart.title = "Monthly Budget vs Actual"
    chart.y_axis.title = "Cost ($)"
    chart.x_axis.title = "Month"
    ws = wb["Monthly Trend"]
    chart.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=13), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=13))
    wb["Executive Dashboard"].add_chart(chart, "D2")
    wb.save(output)
    return output

def run():
    df, monthly, category, summary = analyze()
    path = build_workbook(df, monthly, category, summary)
    print("LABOR SUMMARY", summary)
    print("Workbook:", path)
    return summary

if __name__ == "__main__":
    run()
