
import pandas as pd
from datetime import date

# Step 1: Read sales data
df = pd.read_csv("daily-sales-automation/sales.csv")

# Step 2: Calculate total sales
total_sales = df["Sales"].sum()

# Step 3: Calculate brand-wise sales
brand_sales = df.groupby("Brand")["Sales"].sum().reset_index()

# Step 4: Calculate hub-wise sales
hub_sales = df.groupby("Hub")["Sales"].sum().reset_index()

# Step 5: Create Excel report
file_name = "Daily_Sales_Report.xlsx"

with pd.ExcelWriter(file_name, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Raw Sales", index=False)
    brand_sales.to_excel(writer, sheet_name="Brand Summary", index=False)
    hub_sales.to_excel(writer, sheet_name="Hub Summary", index=False)

    summary = pd.DataFrame({
        "Metric": ["Report Date", "Total Sales", "Total Orders"],
        "Value": [str(date.today()), total_sales, len(df)]
    })
    summary.to_excel(writer, sheet_name="Overall Summary", index=False)

print("Total Sales:", total_sales)
print("Report generated successfully:", file_name)
