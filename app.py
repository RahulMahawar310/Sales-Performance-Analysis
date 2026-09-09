import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
import seaborn as sns
from pathlib import Path

st.set_page_config(
    page_title="Sales Performance Dashboard",
    page_icon="📊",
    layout="wide",
)

sns.set_style("whitegrid")

DATA_PATH = Path(__file__).parent / "data" / "cleaned_sales_data.xlsx"

@st.cache_data
def load_data():
    df = pd.read_excel(DATA_PATH)
    df["OrderDate"] = pd.to_datetime(df["OrderDate"])
    return df


df = load_data()

st.sidebar.header("🔎 Filters")

regions = sorted(df["Region"].dropna().unique())
categories = sorted(df["Category"].dropna().unique())
payment_modes = sorted(df["PaymentMode"].dropna().unique())

selected_regions = st.sidebar.multiselect("Region", regions, default=regions)
selected_categories = st.sidebar.multiselect("Category", categories, default=categories)
selected_payment = st.sidebar.multiselect("Payment Mode", payment_modes, default=payment_modes)

min_date, max_date = df["OrderDate"].min(), df["OrderDate"].max()
date_range = st.sidebar.date_input(
    "Order Date Range",
    value=(min_date, max_date),
    min_value=min_date,
    max_value=max_date,
)

mask = (
    df["Region"].isin(selected_regions)
    & df["Category"].isin(selected_categories)
    & df["PaymentMode"].isin(selected_payment)
)

if isinstance(date_range, tuple) and len(date_range) == 2:
    start, end = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])
    mask &= df["OrderDate"].between(start, end)

fdf = df[mask]

st.title("📊 Sales Performance Dashboard")
st.caption("Interactive version of the Sales-Performance-Analysis project")

if fdf.empty:
    st.warning("No data for the selected filters. Adjust filters from the sidebar.")
    st.stop()

total_revenue = fdf["Revenue"].sum()
total_orders = fdf["OrderID"].nunique()
avg_order_value = total_revenue / total_orders if total_orders else 0
total_units = fdf["Quantity"].sum()

k1, k2, k3, k4 = st.columns(4)
k1.metric("Total Revenue", f"₹{total_revenue:,.0f}")
k2.metric("Total Orders", f"{total_orders:,}")
k3.metric("Avg Order Value", f"₹{avg_order_value:,.0f}")
k4.metric("Units Sold", f"{total_units:,}")

st.divider()

st.subheader("📈 Monthly Revenue Trend")
monthly = fdf.groupby("Month", as_index=False)["Revenue"].sum().sort_values("Month")

fig, ax = plt.subplots(figsize=(10, 4))
ax.plot(monthly["Month"], monthly["Revenue"], marker="o", color="#2E86AB")
ax.set_xlabel("Month")
ax.set_ylabel("Revenue")
ax.tick_params(axis="x", rotation=45)
fig.tight_layout()
st.pyplot(fig)

c1, c2 = st.columns(2)

with c1:
    st.subheader("🌍 Region-wise Revenue")
    region_perf = fdf.groupby("Region", as_index=False)["Revenue"].sum().sort_values(
        "Revenue", ascending=False
    )
    fig, ax = plt.subplots(figsize=(5, 4))
    sns.barplot(data=region_perf, x="Region", y="Revenue", ax=ax, palette="Blues_d")
    ax.set_ylabel("Revenue")
    fig.tight_layout()
    st.pyplot(fig)

with c2:
    st.subheader("🏷️ Category-wise Revenue")
    cat_perf = fdf.groupby("Category", as_index=False)["Revenue"].sum().sort_values(
        "Revenue", ascending=False
    )
    fig, ax = plt.subplots(figsize=(5, 4))
    sns.barplot(data=cat_perf, x="Category", y="Revenue", ax=ax, palette="Greens_d")
    ax.set_ylabel("Revenue")
    fig.tight_layout()
    st.pyplot(fig)

st.subheader("🏆 Top 10 Products by Revenue")
top_products = (
    fdf.groupby("Product", as_index=False)["Revenue"]
    .sum()
    .sort_values("Revenue", ascending=False)
    .head(10)
)
fig, ax = plt.subplots(figsize=(10, 4))
sns.barplot(data=top_products, y="Product", x="Revenue", ax=ax, palette="Oranges_d")
fig.tight_layout()
st.pyplot(fig)

st.subheader("💳 Payment Mode Split")
pay_split = fdf.groupby("PaymentMode", as_index=False)["Revenue"].sum()
fig, ax = plt.subplots(figsize=(5, 5))
ax.pie(pay_split["Revenue"], labels=pay_split["PaymentMode"], autopct="%1.1f%%", startangle=90)
ax.axis("equal")
st.pyplot(fig)

with st.expander("📋 View Filtered Data"):
    st.dataframe(fdf, use_container_width=True)
