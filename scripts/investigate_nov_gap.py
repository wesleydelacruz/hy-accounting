import pandas as pd
import os

files = [
    '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Oct2025.xlsx',
    '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Nov2025.xlsx',
    '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Dec2025.xlsx'
]

dfs = []
for f in files:
    if os.path.exists(f):
        print(f"Reading {f}...")
        df = pd.read_excel(f)
        df.columns = df.columns.str.strip()
        dfs.append(df)

if not dfs:
    print("No data files found.")
    exit()

all_data = pd.concat(dfs, ignore_index=True)

# Important: ensure times are datetime
all_data['Order created time'] = pd.to_datetime(all_data['Order created time'], errors='coerce')
all_data['Order settled time'] = pd.to_datetime(all_data['Order settled time'], errors='coerce')

# Filter for November 2025 CREATED orders
nov_created = all_data[(all_data['Order created time'].dt.month == 11) & (all_data['Order created time'].dt.year == 2025)].copy()

# Focus on Order types
nov_orders = nov_created[nov_created['Type'] == 'Order'].copy()

# Total Initial GMV (Post-seller discount) for everything created in November
total_created_gmv = nov_orders['Subtotal after seller discounts'].sum()

# Breakdown by settlement status
nov_orders['is_settled'] = nov_orders['Order settled time'].notnull()
settlement_summary = nov_orders.groupby('is_settled')['Subtotal after seller discounts'].sum().reset_index()

print("\n--- November Created Orders Performance ---")
print(f"Total Number of Orders Created in Nov: {len(nov_orders)}")
print(f"Total GMV (Post-seller discount) of Created Orders: ₱{total_created_gmv:,.2f}")

print("\nSettlement Breakdown:")
print(settlement_summary.to_string(index=False))

# Identify potential cancellations/refunds
# In TikTok transaction sheets, a refund typically shows as a negative 'Subtotal after seller discounts' 
# or a separate entry. Let's see if we have negative values.
neg_gmv = nov_orders[nov_orders['Subtotal after seller discounts'] < 0]['Subtotal after seller discounts'].sum()
print(f"\nTotal Negative (Refunded/Returned) GMV in these rows: ₱{neg_gmv:,.2f}")

# Check for orders with 0 settlement amount but non-zero subtotal (might be cancelled before settlement)
unsettled_potential = nov_orders[(nov_orders['is_settled'] == False) & (nov_orders['Subtotal after seller discounts'] > 0)]
print(f"Number of Unsettled Orders with non-zero GMV: {len(unsettled_potential)}")
print(f"Total Unsettled GMV Amount: ₱{unsettled_potential['Subtotal after seller discounts'].sum():,.2f}")

# Also check for cancelled/closed orders if status exists (it usually doesn't in transaction reports)
# But we can look for 'Refund' types that relate to Nov orders
all_nov_ids = nov_orders['Order/adjustment ID'].unique()
nov_refunds = all_data[(all_data['Type'].str.contains('Refund', case=False, na=False)) & (all_data['Related order ID'].isin(all_nov_ids))]
total_refunded_amount = nov_refunds['Subtotal after seller discounts'].sum()
print(f"Total explicitly Refunded GMV for Nov-created orders: ₱{total_refunded_amount:,.2f}")
