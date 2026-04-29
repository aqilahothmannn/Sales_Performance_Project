import pandas as pd

# Load the cleaned Excel file
path = r"C:\Users\Aqilah Othman\OneDrive\Desktop\Aqilah\Sales_Performance_Project\Data\Superstore_clean.xlsx"
df = pd.read_excel(path)

# Fix date columns
df["Order Date"] = pd.to_datetime(df["Order Date"])
df["Ship Date"] = pd.to_datetime(df["Ship Date"])

# Extract year and month
df["Order Year"] = df["Order Date"].dt.year
df["Order Month"] = df["Order Date"].dt.month
df["Order Month Name"] = df["Order Date"].dt.strftime("%b")

# Confirm everything loaded correctly
print("Shape:", df.shape)
print("\nData Types:\n", df.dtypes)

# Check first 5 rows 
print(df.head())

# Check for any remaining nulls
print("\nMissing Value:")
print(df.isnull().sum())

# Check basic statistics 
print("\nBasic Stats:")
print(df[["Sales","Profit","Quantity","Discount"]].describe())


# Question 1 - which region generates the most sales and profit?
region_analysis = df.groupby("Region")[["Sales", "Profit"]].sum().reset_index()
region_analysis = region_analysis.sort_values("Sales", ascending=False)

print("Sales & Profit by Region:")
print(region_analysis)

# Question 2 - what are the top 10 best selling products?
top_products = df.groupby("Product Name")[["Sales", "Profit"]].sum().reset_index()
top_products = top_products.sort_values("Sales", ascending=False).head(10)

print("Top 10 Best Selling Products:")
print(top_products)

# Question 3 — How has monthly sales trended over the years?
monthly_sales = df.groupby(["Order Year", "Order Month", "Order Month Name"])["Sales"].sum().reset_index()
monthly_sales = monthly_sales.sort_values(["Order Year", "Order Month"])

print("Monthly Sales Trend:")
print(monthly_sales)

# Question 4 — Which category is most profitable?
category_profit = df.groupby("Category")[["Sales", "Profit"]].sum().reset_index()
category_profit = category_profit.sort_values("Profit", ascending=False)

print("Profit by Category:")
print(category_profit)

# Question 5 — Are there products losing money?
losing_products = df.groupby("Product Name")[["Sales", "Profit"]].sum().reset_index()
losing_products = losing_products[losing_products["Profit"] < 0]
losing_products = losing_products.sort_values("Profit", ascending=True).head(10)

print("Top 10 Products Losing Money:")
print(losing_products)

# Export all results for Power BI
output_path = r"C:\Users\Aqilah Othman\OneDrive\Desktop\Aqilah\Sales_Performance_Project\output\sales_analysis.xlsx"

with pd.ExcelWriter(output_path) as writer:
    df.to_excel(writer, sheet_name="Clean Data", index=False)
    region_analysis.to_excel(writer, sheet_name="Region Analysis", index=False)
    top_products.to_excel(writer, sheet_name="Top Products", index=False)
    monthly_sales.to_excel(writer, sheet_name="Monthly Trend", index=False)
    category_profit.to_excel(writer, sheet_name="Category Profit", index=False)
    losing_products.to_excel(writer, sheet_name="Losing Products", index=False)

print("✅ File exported successfully!")


