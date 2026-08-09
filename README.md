# 📊 Sales Performance Analytics Project

An end-to-end sales analytics pipeline built with **Python (pandas)** and **Excel** — cleans messy raw transaction data, runs exploratory analysis, and generates a formatted, multi-sheet Excel dashboard plus chart images.

---

## 🎯 Project Overview

Raw sales data is rarely clean. This project simulates a real-world scenario: 2,000+ transaction records with **missing values, duplicate rows, inconsistent text casing, and data-entry errors** — then builds a repeatable pipeline to clean it, analyze it, and turn it into a business-ready report.

**Why this project:** Instead of a Kaggle notebook that ends at a chart, this goes one step further — the output is an actual Excel deliverable (`outputs/dashboard.xlsx`) that a non-technical stakeholder could open and use directly.

---

## 🛠️ Tech Stack

| Tool | Purpose |
|---|---|
| **Python (pandas)** | Data cleaning, aggregation, EDA |
| **Excel (openpyxl)** | Raw data source + formatted output report |
| **Matplotlib / Seaborn** | Chart generation |
| **Jupyter Notebook** | Step-by-step analysis walkthrough |

---

## 📁 Repository Structure

```
sales-analytics-project/
├── data/
│   ├── raw_sales_data.xlsx        # Raw (intentionally messy) dataset
│   └── cleaned_sales_data.xlsx    # Output of cleaning step
├── notebooks/
│   └── eda_analysis.ipynb         # Interactive analysis walkthrough
├── scripts/
│   ├── generate_sample_data.py    # Generates the synthetic raw dataset
│   └── excel_report_generator.py  # Full pipeline: clean → analyze → Excel report
├── outputs/
│   ├── dashboard.xlsx             # Final formatted multi-sheet report
│   └── charts/                    # PNG chart exports
├── requirements.txt
└── README.md
```

---

## 🚀 How to Run

```bash
# 1. Clone the repo
git clone https://github.com/RahulMahawar310/sales-analytics-project.git
cd sales-analytics-project

# 2. Install dependencies
pip install -r requirements.txt

# 3. (Optional) Regenerate the sample raw dataset
python scripts/generate_sample_data.py

# 4. Run the full pipeline (clean → EDA → Excel report + charts)
python scripts/excel_report_generator.py
```

Or open `notebooks/eda_analysis.ipynb` in Jupyter to walk through the analysis interactively.

---

## 🧹 Data Cleaning Steps

- Removed exact duplicate transaction rows
- Standardized inconsistent `Region` text casing (`north`, `NORTH`, `North` → `North`)
- Filled missing `Region` and `PaymentMode` values instead of dropping rows (preserves revenue data)
- Corrected negative-quantity data-entry errors
- Recomputed `Revenue` post-cleaning to ensure consistency
- Parsed and standardized date fields for time-series grouping

---

## 📈 Key Analysis Performed

- **Monthly revenue trend** — identify growth/decline patterns over the year
- **Region-wise performance** — total revenue and order count by region
- **Category performance** — revenue and units sold by product category
- **Top 10 products** — by total revenue contribution
- **Payment mode split** — revenue distribution across payment methods
- **KPI summary** — total revenue, total orders, average order value, units sold

---

## 📤 Output

Running the pipeline produces:
- `data/cleaned_sales_data.xlsx` — cleaned dataset
- `outputs/dashboard.xlsx` — 7-sheet formatted Excel report (KPI Summary, Monthly Revenue, Region Performance, Category Performance, Top 10 Products, Payment Mode Split, Cleaned Data)
- `outputs/charts/*.png` — 4 chart images (revenue trend, region, category, top products)

---

## 🔮 Possible Extensions

- Deploy as an interactive Streamlit dashboard
- Connect to a live database instead of static Excel files
- Add year-over-year comparison once multi-year data is available
- Add customer segmentation (RFM analysis)

---

## 👤 Author

**Rahul Mahawar**
[GitHub](https://github.com/RahulMahawar310)
