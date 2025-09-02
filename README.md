# Commercial Analysis Workbook Generator

This project builds a multi-sheet Excel workbook for **commercial and financial analysis of publishing titles**. It uses **Python (pandas, NumPy, XlsxWriter)** to combine raw assumptions and actual sales into structured reports, dashboards, and P&L calculators.

Open the notebook and **Run All**. Each section prints tables and a few charts.
All numbers are synthetic for illustration.

---

## Features

### 1. Acquisition P&L Model
- Calculates **Net Price, Net Revenue, COGS, Royalties, Contribution Margin, Title Costs, Profit, Margin %, Breakeven Units**.
- Includes a **scenario selector** (Low / Base / High) to test different sales forecasts.
- KPI summary block with total revenue, profit, average margin, and breakeven count.

### 2. Forecast vs Actuals
- Compares **forecast units** against **12-month actuals**.
- Calculates **bias**, **APE %**, and headline KPIs (**MAPE, WAPE, total bias**).

### 3. List Shape Analysis
- Aggregates titles by **publication month**.
- Shows pipeline size, forecast units, and median RRP — useful for spotting gaps or seasonality.

### 4. Schedule Risk Flags
- Tracks **manuscript slippage** (days late) and **last-minute specification changes**.
- Flags projects as *“On time” / “Slipped”* or *“OK” / “Late change”*.

### 5. Sales Performance
- Computes **shipments, returns, sell-through %** per title.
- Provides average sell-through KPI for quick benchmarking.

### 6. Advances Tracker
- Tracks **author advances vs royalties to date**.
- Calculates **% recouped** and highlights whether advances are fully recouped.

### 7. Category Trends
- Summarises **last 12 weeks of sales by category**.
- Computes category shares to highlight growth and decline.

---

## Input Data

The project expects several CSV files (sample files included):

- `sample_acquisition_assumptions.csv` → title-level economics and forecasts  
- `sample_actuals_12m.csv` → actual 12-month sales  
- `sample_schedule.csv` → editorial/schedule metadata  
- `sample_sales_weekly.csv` → weekly title-level shipments, returns, sell-out  
- `sample_category_trends.csv` → weekly category sales  


---

## How to Run

1. Install dependencies:
   ```bash
   pip install pandas numpy xlsxwriter
