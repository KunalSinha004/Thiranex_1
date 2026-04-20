# 📊 Sales & Revenue Analysis Dashboard

A **premium, interactive dashboard** built with Streamlit and Plotly to analyze sales and revenue data. Features a polished dark theme, animated KPI cards, and rich interactive visualizations.

![Python](https://img.shields.io/badge/Python-3.10+-blue)
![Streamlit](https://img.shields.io/badge/Streamlit-1.37+-red)
![Plotly](https://img.shields.io/badge/Plotly-5.22+-purple)

## ✨ Features

### Data Import
- **CSV** — Upload `.csv` files
- **Excel** — Upload `.xlsx` / `.xls` files (sheet selector)
- **SQLite** — Connect to a `.db` file with table name or custom SQL query
- **Auto-detection** of column mappings (date, product, quantity, revenue, etc.)

### KPI Tracking
- 💰 Total Revenue with Month-over-Month growth indicator
- 📦 Units Sold
- 🧾 Order Count
- 💎 Average Order Value
- 🏷️ Category & Region counts

### Interactive Charts (5 tabs)
1. **📈 Revenue Trend** — Line chart with area fill, switchable granularity (Daily / Weekly / Monthly), plus units-sold bar chart
2. **🏆 Top Products** — Horizontal bar chart with gradient coloring + data table
3. **🔍 Breakdown** — Category & Region donut charts, Channel comparison bars, Monthly stacked bar by category
4. **📉 Cumulative** — Cumulative revenue line with area fill
5. **📋 Data Preview** — Searchable, filterable data table with CSV export

### Filters & Slicers (Sidebar)
- 📅 Date range picker
- 📦 Product multi-select
- 🏷️ Category slicer
- 🌍 Region slicer
- 📡 Channel slicer

### Design
- Dark glassmorphism theme with purple / cyan accent gradients
- Animated KPI cards with hover effects
- Responsive layout
- Google Fonts (Inter) typography

## 📁 Expected Columns (recommended)

**Minimum:**
- Date (example: `order_date`)
- Product (example: `product`)
- Quantity (example: `quantity`)
- Either Revenue (example: `revenue`) **or** Unit Price (example: `unit_price`)

**Optional (enables richer analysis):**
- `category`, `region`, `channel`, `order_id`, `discount`

## 🚀 Run Locally

```bash
# Create and activate virtual environment
python -m venv .venv
.\.venv\Scripts\activate        # Windows
# source .venv/bin/activate     # macOS / Linux

# Install dependencies
pip install -r requirements.txt

# Launch dashboard
streamlit run app.py
```

## 📂 Sample Data

A demo dataset with 148 rows (Jan–Apr 2026) is included at `data/sample_sales.csv`.  
Click **🚀 Load sample data** in the app to try it instantly.

## 🛠️ Tech Stack

| Component | Technology |
|-----------|-----------|
| Framework | Streamlit |
| Charts | Plotly |
| Data | Pandas |
| Excel support | openpyxl |
| Database | SQLite3 (stdlib) |
