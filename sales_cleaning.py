import pandas as pd

# Step 1: Load your Excel file
df = pd.read_excel("sales_data.xlsx")

# Step 2: Show first few rows
print("Original Data:")
print(df.head())

# Step 3: Add Revenue column
df["Revenue"] = df["Quantity"] * df["Price"]

# Step 4: Show the updated data
print("\nData after adding Revenue column:")
print(df)

# Step 5: Save cleaned file
df.to_excel("sales_cleaned.xlsx", index=False)
print("\n✅ Cleaned file saved as sales_cleaned.xlsx")
import sqlite3

# Step 6: Create a SQLite connection (temporary database in memory)
conn = sqlite3.connect(":memory:")

# Step 7: Write our cleaned dataframe to this SQL database
df.to_sql("Sales", conn, index=False, if_exists="replace")

# Step 8: Query 1 - Total Revenue by Region
query1 = "SELECT Region, SUM(Revenue) AS TotalRevenue FROM Sales GROUP BY Region"
result1 = pd.read_sql(query1, conn)
print("\n--- Total Revenue by Region ---")
print(result1)

# Step 9: Query 2 - Top Customers by Revenue
query2 = "SELECT Customer, SUM(Revenue) AS TotalRevenue FROM Sales GROUP BY Customer ORDER BY TotalRevenue DESC"
result2 = pd.read_sql(query2, conn)
print("\n--- Top Customers by Revenue ---")
print(result2)

# Step 10: Query 3 - Total Sales and Average Order Value
query3 = "SELECT COUNT(OrderID) AS TotalOrders, AVG(Revenue) AS AvgOrderValue, SUM(Revenue) AS TotalRevenue FROM Sales"
result3 = pd.read_sql(query3, conn)
print("\n--- Overall Sales Summary ---")
print(result3)

# Close the connection
conn.close()
# Step 11: Export SQL results to Excel (for Power BI)
with pd.ExcelWriter("sales_insights.xlsx") as writer:
    result1.to_excel(writer, sheet_name="Revenue_by_Region", index=False)
    result2.to_excel(writer, sheet_name="Top_Customers", index=False)
    result3.to_excel(writer, sheet_name="Sales_Summary", index=False)

print("\n✅ sales_insights.xlsx file created successfully!")


