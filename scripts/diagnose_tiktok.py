import pandas as pd
import sys

def analyze():
    try:
        path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Nov2025.xlsx'
        print(f"Loading {path}...")
        df = pd.read_excel(path)
        print(f"Loaded {len(df)} rows.")
        
        # Strip columns
        df.columns = [str(c).strip() for c in df.columns]
        print("Columns found:", df.columns.tolist())
        
        if 'Type' in df.columns:
            print("\n--- Transaction Type Breakdown ---")
            counts = df['Type'].value_counts()
            print(counts.to_string())
            
            print("\n--- Summary by Type ---")
            summary = df.groupby('Type').agg({
                'Subtotal after seller discounts': 'sum',
                'Total settlement amount': 'sum'
            })
            print(summary.to_string())
            
            # Specifically for November gap
            print("\n--- November Settlement Investigation ---")
            orders = df[df['Type'] == 'Order'].copy()
            print(f"Total Orders in Transaction File: {len(orders)}")
            print(f"Settled Orders (not null): {orders['Order settled time'].notnull().sum()}")
            print(f"Unsettled Orders (null): {orders['Order settled time'].isnull().sum()}")
            
            total_after_seller = orders['Subtotal after seller discounts'].sum()
            print(f"Total Subtotal After Seller Discounts: ₱{total_after_seller:,.2f}")
            
    except Exception as e:
        print(f"Error: {e}")

if __name__ == '__main__':
    analyze()
    sys.stdout.flush()
