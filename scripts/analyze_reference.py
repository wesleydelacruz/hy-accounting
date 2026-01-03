import pandas as pd
import sys

file_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/reference_orders.xlsx'
df = pd.read_excel(file_path)
df.columns = df.columns.str.strip()

print(f"Total rows in {file_path}: {len(df)}")
print("\nType Value Counts:")
print(df['Type'].value_counts())

print("\nSettlement Status (Null = Unsettled):")
print(f"Null settled time count: {df['Order settled time'].isnull().sum()}")

# Check for Nov creations
df['Order created time'] = pd.to_datetime(df['Order created time'], errors='coerce')
nov_created = df[(df['Order created time'].dt.month == 11) & (df['Order created time'].dt.year == 2025)]
print(f"\nOrders created in November: {len(nov_created)}")
print("Nov Created Sum (Post-seller discount):", nov_created[nov_created['Type'] == 'Order']['Subtotal after seller discounts'].sum())

sys.stdout.flush()
