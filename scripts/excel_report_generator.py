"""
excel_report_generator.py
--------------------------
End-to-end pipeline:
1. Load raw sales data (Excel)
2. Clean it (missing values, duplicates, bad entries, inconsistent text)
3. Run EDA (revenue trends, category/region performance, top products)
4. Save a cleaned dataset + a formatted multi-sheet Excel report
5. Save chart images to outputs/charts/

Run:
    python3 scripts/excel_report_generator.py
"""

import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import os

sns.set_style("whitegrid")

RAW_PATH = "data/raw_sales_data.xlsx"
CLEANED_PATH = "data/cleaned_sales_data.xlsx"
REPORT_PATH = "outputs/dashboard.xlsx"
CHARTS_DIR = "outputs/charts"


# ----------------------------------------------------------------------
# STEP 1: LOAD
# ----------------------------------------------------------------------
def load_data(path):
    df = pd.read_excel(path)
    print(f"Loaded {len(df)} rows, {df.shape[1]} columns.")
    return df


# ----------------------------------------------------------------------
# STEP 2: CLEAN
# ----------------------------------------------------------------------
def clean_data(df):
    initial_rows = len(df)

    # 2.1 Remove exact duplicate rows
    df = df.drop_duplicates()

    # 2.2 Fix inconsistent text casing (Region column)
    df["Region"] = df["Region"].astype(str).str.strip().str.title()
    df["Region"] = df["Region"].replace("Nan", pd.NA)

    # 2.3 Fill missing Region with "Unknown" (don't drop — data still useful)
    df["Region"] = df["Region"].fillna("Unknown")

    # 2.4 Fill missing PaymentMode with "Not Specified"
    df["PaymentMode"] = df["PaymentMode"].fillna("Not Specified")

    # 2.5 Fix negative quantity data-entry errors (take absolute value)
    df["Quantity"] = df["Quantity"].abs()

    # 2.6 Recompute Revenue to be safe (in case of upstream errors)
    df["Revenue"] = (
        df["UnitPrice"] * df["Quantity"] * (1 - df["DiscountPct"] / 100)
    ).round(2)

    # 2.7 Ensure OrderDate is datetime
    df["OrderDate"] = pd.to_datetime(df["OrderDate"])
    df["Month"] = df["OrderDate"].dt.to_period("M").astype(str)

    removed = initial_rows - len(df)
    print(f"Cleaning done. Removed {removed} duplicate rows. "
          f"Final: {len(df)} rows.")
    return df


# ----------------------------------------------------------------------
# STEP 3: EDA / AGGREGATIONS
# ----------------------------------------------------------------------
def run_eda(df):
    monthly_revenue = (
        df.groupby("Month")["Revenue"].sum().reset_index()
        .sort_values("Month")
    )

    region_performance = (
        df.groupby("Region")
        .agg(TotalRevenue=("Revenue", "sum"), Orders=("OrderID", "count"))
        .reset_index()
        .sort_values("TotalRevenue", ascending=False)
    )

    category_performance = (
        df.groupby("Category")
        .agg(TotalRevenue=("Revenue", "sum"), UnitsSold=("Quantity", "sum"))
        .reset_index()
        .sort_values("TotalRevenue", ascending=False)
    )

    top_products = (
        df.groupby("Product")["Revenue"].sum()
        .reset_index()
        .sort_values("Revenue", ascending=False)
        .head(10)
    )

    payment_mode_split = (
        df.groupby("PaymentMode")["Revenue"].sum().reset_index()
        .sort_values("Revenue", ascending=False)
    )

    kpis = {
        "Total Revenue": df["Revenue"].sum(),
        "Total Orders": df["OrderID"].nunique(),
        "Average Order Value": df.groupby("OrderID")["Revenue"].sum().mean(),
        "Total Units Sold": df["Quantity"].sum(),
    }

    return {
        "monthly_revenue": monthly_revenue,
        "region_performance": region_performance,
        "category_performance": category_performance,
        "top_products": top_products,
        "payment_mode_split": payment_mode_split,
        "kpis": kpis,
    }


# ----------------------------------------------------------------------
# STEP 4: CHARTS
# ----------------------------------------------------------------------
def save_charts(eda):
    os.makedirs(CHARTS_DIR, exist_ok=True)

    # Monthly revenue trend
    plt.figure(figsize=(9, 5))
    plt.plot(eda["monthly_revenue"]["Month"], eda["monthly_revenue"]["Revenue"],
              marker="o", color="#2563eb")
    plt.xticks(rotation=45)
    plt.title("Monthly Revenue Trend")
    plt.ylabel("Revenue (₹)")
    plt.tight_layout()
    plt.savefig(f"{CHARTS_DIR}/monthly_revenue_trend.png", dpi=150)
    plt.close()

    # Region performance
    plt.figure(figsize=(7, 5))
    sns.barplot(data=eda["region_performance"], x="Region", y="TotalRevenue",
                color="#16a34a")
    plt.title("Revenue by Region")
    plt.ylabel("Revenue (₹)")
    plt.tight_layout()
    plt.savefig(f"{CHARTS_DIR}/region_performance.png", dpi=150)
    plt.close()

    # Category performance
    plt.figure(figsize=(7, 5))
    sns.barplot(data=eda["category_performance"], x="Category", y="TotalRevenue",
                color="#f59e0b")
    plt.title("Revenue by Category")
    plt.ylabel("Revenue (₹)")
    plt.tight_layout()
    plt.savefig(f"{CHARTS_DIR}/category_performance.png", dpi=150)
    plt.close()

    # Top 10 products
    plt.figure(figsize=(8, 5))
    sns.barplot(data=eda["top_products"], y="Product", x="Revenue",
                color="#dc2626")
    plt.title("Top 10 Products by Revenue")
    plt.xlabel("Revenue (₹)")
    plt.tight_layout()
    plt.savefig(f"{CHARTS_DIR}/top_products.png", dpi=150)
    plt.close()

    print(f"Charts saved to {CHARTS_DIR}/")


# ----------------------------------------------------------------------
# STEP 5: EXCEL REPORT
# ----------------------------------------------------------------------
def write_excel_report(df, eda):
    with pd.ExcelWriter(REPORT_PATH, engine="openpyxl") as writer:
        # KPI summary sheet
        kpi_df = pd.DataFrame(
            list(eda["kpis"].items()), columns=["Metric", "Value"]
        )
        kpi_df.to_excel(writer, sheet_name="KPI Summary", index=False)

        eda["monthly_revenue"].to_excel(writer, sheet_name="Monthly Revenue", index=False)
        eda["region_performance"].to_excel(writer, sheet_name="Region Performance", index=False)
        eda["category_performance"].to_excel(writer, sheet_name="Category Performance", index=False)
        eda["top_products"].to_excel(writer, sheet_name="Top 10 Products", index=False)
        eda["payment_mode_split"].to_excel(writer, sheet_name="Payment Mode Split", index=False)
        df.to_excel(writer, sheet_name="Cleaned Data", index=False)

    _format_workbook(REPORT_PATH)
    print(f"Excel report saved to {REPORT_PATH}")


def _format_workbook(path):
    """Apply basic professional formatting: bold headers, colored fill,
    autosized columns — this is the kind of touch that makes an Excel
    deliverable look client-ready instead of a raw pandas dump."""
    from openpyxl import load_workbook

    wb = load_workbook(path)
    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        # Autosize columns
        for col_cells in ws.columns:
            max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
            col_letter = get_column_letter(col_cells[0].column)
            ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

    wb.save(path)


# ----------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------
if __name__ == "__main__":
    df_raw = load_data(RAW_PATH)
    df_clean = clean_data(df_raw)
    df_clean.to_excel(CLEANED_PATH, index=False)
    print(f"Cleaned dataset saved to {CLEANED_PATH}")

    eda_results = run_eda(df_clean)
    save_charts(eda_results)
    write_excel_report(df_clean, eda_results)

    print("\n--- KPI SUMMARY ---")
    for k, v in eda_results["kpis"].items():
        print(f"{k}: {v:,.2f}")
