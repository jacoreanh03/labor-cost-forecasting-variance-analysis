# Labor Cost Forecasting & Financial Variance Analysis

An Excel-based financial analysis case study using 144 synthetic labor-cost records across three labor categories. The model compares budgeted and actual labor expenses, quantifies cost variances, and forecasts the next three months using a trailing three-month average.

## Resume-aligned outcomes
- 144 labor-cost records across 3 labor categories.
- $1.3M total budget and $1.391M actual cost, producing a $91,000 (7.0%) unfavorable variance.
- $360,000 three-month forecast based on the latest three monthly actuals ($120,000 per month).
- Excel workbook includes an executive dashboard, monthly trend, category variance, and record-level detail.

## Run locally
```bash
python -m pip install -r requirements.txt
python run_analysis.py
python -m unittest discover -s tests -v
```
The workbook is generated at `outputs/labor_cost_analysis.xlsx`.

## Data and methodology
`data/labor_costs.csv` contains exactly 144 synthetic rows: 12 months × 3 labor categories × 4 operating groups. Budget and actual totals reconcile to the illustrative figures above. The forecast is the latest three-month average multiplied by three. All records are synthetic and are not employer or client data. This is a reproducible portfolio case study, not a claim that the supplied sample data are original accounting records.

## Tools
Python, pandas, Excel workbook generation (openpyxl), financial forecasting, budget-versus-actual analysis, and variance analysis.
