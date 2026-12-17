import pandas as pd
import numpy as np
import os
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, LineChart, Reference
df = pd.read_csv('sales_data.csv')

print(df.head())
print(df.columns.tolist())

df["Sales"] = df["Quantity"] * df["Unit_Price"]
print("Total Sales:", df["Sales"].sum())

product_sales = df.groupby("Product")["Sales"].sum().sort_values(ascending=False)
print("\n Product wise Sales:")
print(product_sales)

region_sales = df.groupby("Region")["Sales"].sum().sort_values(ascending=False)
print("\n Region wise Sales:")
print(region_sales)

product_sales = df.groupby("Product")["Sales"].sum().sort_values(ascending=False)

total_orders = len(df)
total_quantity = df["Quantity"].sum()
average_order_value = df["Sales"].mean()

print("\nTotal Orders:", total_orders)
print("Total Quantity Sold:", total_quantity)
print("Average Order Value:", round(average_order_value, 2))

top_products = product_sales.idxmax()
top_product_sales = product_sales.max()
top_regions = region_sales.idxmax()
top_region_sales = region_sales.max()

print("Top Product:", top_products, top_product_sales)
print("Top Region:", top_regions, top_region_sales)

summary_df = pd.DataFrame({
    "Metric": ["Total Sales", "Total Orders", "Total Quantity Sold",
               "Average Order Value", "Top Product", "Top Product Sales",
               "Top Region", "Top Region Sales"],
    "Value": [df["Sales"].sum(), total_orders, total_quantity,
              round(average_order_value, 2), top_products, top_product_sales,
              top_regions, top_region_sales]
})

product_df = product_sales.reset_index()
region_df = region_sales.reset_index()

df["Date"] = pd.to_datetime(df["Date"])
daily_sales = df.groupby("Date")["Sales"].sum().reset_index()
daily_sales["Date"] = daily_sales["Date"].dt.date

print("\nDaily Sales:")
print(daily_sales)

with pd.ExcelWriter("sales_summary_report.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    product_df.to_excel(writer, sheet_name="Product Sales", index=False)
    region_df.to_excel(writer, sheet_name="Region Sales", index=False)
    daily_sales.to_excel(writer, sheet_name="Daily Sales", index=False)

    for ws in writer.sheets.values():
     ws.column_dimensions["A"].width = 24
     ws.column_dimensions["B"].width = 18
     ws.freeze_panes = "A2"
     for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
     for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00" if cell.value % 1 else "#,##0"

    ws = writer.sheets["Product Sales"]
    chart = BarChart()
    chart.type = "col"
    chart.title = "Sales by Product"
    chart.y_axis.title = "Sales"
    chart.x_axis.title = "Product"
    data = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row)
    categories = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.legend = None
    chart.height = 8
    chart.width = 14
    ws.add_chart(chart, "D2")

    order_values = df["Sales"].to_numpy()
    stats = [
        ("Mean Order Value", round(float(np.mean(order_values)), 2)),
        ("Median Order Value", round(float(np.median(order_values)), 2)),
        ("Std Dev (Order Value)", round(float(np.std(order_values)), 2)),
        ("Min Order Value", int(np.min(order_values))),
        ("Max Order Value", int(np.max(order_values))),
    ]
    ws = writer.sheets["Summary"]
    start_row = ws.max_row + 2
    ws.cell(row=start_row, column=1, value="Order Value Statistics (NumPy)").font = Font(bold=True)
    for i, (label, value) in enumerate(stats):
        ws.cell(row=start_row + 1 + i, column=1, value=label)
        c = ws.cell(row=start_row + 1 + i, column=2, value=value)
        c.number_format = '#,##0.00'

    ws = writer.sheets["Region Sales"]
    chart = BarChart()
    chart.type = "col"
    chart.title = "Sales by Region"
    chart.y_axis.title = "Sales"
    chart.x_axis.title = "Region"
    data = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row)
    categories = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.legend = None
    chart.height = 8
    chart.width = 14
    ws.add_chart(chart, "D2")

    ws = writer.sheets["Daily Sales"]
    chart = LineChart()
    chart.title = "Daily Sales Trend"
    chart.y_axis.title = "Sales"
    chart.x_axis.title = "Date"
    data = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row)
    categories = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.legend = None
    chart.height = 8
    chart.width = 16
    ws.add_chart(chart, "D2")

os.makedirs("images", exist_ok=True)
colors = ["#1F4E78", "#2E75B6", "#5B9BD5", "#A5C8E8", "#D6E4F0"]
plt.figure(figsize=(9, 5))
bars = plt.bar(product_df["Product"], product_df["Sales"], color=colors)
plt.title("Sales by Product", fontsize=15, fontweight="bold")
plt.ylabel("Sales")
plt.gca().yaxis.set_major_formatter(FuncFormatter(lambda x, p: f"{x:,.0f}"))
plt.grid(axis="y", alpha=0.25)
plt.gca().set_axisbelow(True)
for bar, value in zip(bars, product_df["Sales"]):
    plt.text(bar.get_x() + bar.get_width() / 2, value * 1.02, f"{value:,.0f}", ha="center", fontsize=9)
plt.ylim(0, product_df["Sales"].max() * 1.15)
plt.tight_layout()
plt.savefig("images/product_sales.png", dpi=200)
plt.close()

colors = ["#1F4E78", "#2E75B6", "#5B9BD5", "#A5C8E8"]
plt.figure(figsize=(9, 5))
bars = plt.bar(region_df["Region"], region_df["Sales"], color=colors)
plt.title("Sales by Region", fontsize=15, fontweight="bold")
plt.ylabel("Sales")
plt.gca().yaxis.set_major_formatter(FuncFormatter(lambda x, p: f"{x:,.0f}"))
plt.grid(axis="y", alpha=0.25)
plt.gca().set_axisbelow(True)
for bar, value in zip(bars, region_df["Sales"]):
    plt.text(bar.get_x() + bar.get_width() / 2, value * 1.02, f"{value:,.0f}", ha="center", fontsize=9)
plt.ylim(0, region_df["Sales"].max() * 1.15)
plt.tight_layout()
plt.savefig("images/region_sales.png", dpi=200)
plt.close()

plt.figure(figsize=(10, 5))
plt.plot(daily_sales["Date"], daily_sales["Sales"], color="#1F4E78", marker="o", markersize=4, linewidth=2)
plt.fill_between(daily_sales["Date"], daily_sales["Sales"], color="#5B9BD5", alpha=0.25)
plt.title("Daily Sales Trend", fontsize=15, fontweight="bold")
plt.ylabel("Sales")
plt.gca().yaxis.set_major_formatter(FuncFormatter(lambda x, p: f"{x:,.0f}"))
plt.grid(alpha=0.25)
plt.gcf().autofmt_xdate(rotation=35)
plt.tight_layout()
plt.savefig("images/daily_sales.png", dpi=200)
plt.close()

print("\nReport ban gayi: sales_summary_report.xlsx")
