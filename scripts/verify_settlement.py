import pandas as pd
import os
import sys

def verify_nov_settlement():
    base_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/'
    files = ['TikTok-Transactions-Oct2025.xlsx', 'TikTok-Transactions-Nov2025.xlsx', 'TikTok-Transactions-Dec2025.xlsx']
    
    total_nov_settled_gmv = 0
    total_nov_orders = 0
    
    print("Starting Settlement Verification...")
    
    for f in files:
        path = os.path.join(base_path, f)
        if not os.path.exists(path):
            print(f"File not found: {path}")
            continue
            
        print(f"\nProcessing {f}...")
        df = pd.read_excel(path)
        df.columns = [str(c).strip() for c in df.columns]
        
        # Determine date format from sample
        sample_date = df['Order created time'].iloc[0] if not df.empty else "N/A"
        print(f"Sample 'Order created time': {sample_date}")
        
        df['Order created time'] = pd.to_datetime(df['Order created time'], errors='coerce')
        
        # Filter for orders created in November 2025
        nov_mask = (df['Order created time'].dt.month == 11) & (df['Order created time'].dt.year == 2025)
        nov_rows = df[nov_mask & (df['Type'] == 'Order')].copy()
        
        count = len(nov_rows)
        print(f"November-created orders found in this file: {count}")
        
        if count > 0:
            settled_df = nov_rows[nov_rows['Order settled time'].notnull()]
            settled_sum = settled_df['Subtotal after seller discounts'].sum()
            unsettled_df = nov_rows[nov_rows['Order settled time'].isnull()]
            unsettled_sum = unsettled_df['Subtotal after seller discounts'].sum()
            
            print(f"  Settled GMV: ₱{settled_sum:,.2f} ({len(settled_df)} orders)")
            print(f"  Unsettled GMV: ₱{unsettled_sum:,.2f} ({len(unsettled_df)} orders)")
            
            total_nov_settled_gmv += settled_sum
            total_nov_orders += len(settled_df)

    print("\n" + "="*40)
    print(f"Grand Total November-Created GMV (Settled across Oct-Dec): ₱{total_nov_settled_gmv:,.2f}")
    print(f"Total Settled November Orders: {total_nov_orders}")
    
    # Check the SKU report for the comparison
    print("\nChecking SKU Report (Source of the 10M expectation)...")
    sales_report_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/Sales Report - Export by SKU & Date20260102092356575 (1).xlsx'
    sales_df = pd.read_excel(sales_report_path, header=1)
    sales_df['Date'] = pd.to_datetime(sales_df['Date'], errors='coerce')
    nov_sales = sales_df[(sales_df['Date'].dt.month == 11) & (sales_df['Date'].dt.year == 2025)]
    
    valid_sales = nov_sales['Valid Product Sales'].sum()
    print(f"Valid Product Sales for November (from SKU report): ₱{valid_sales:,.2f}")
    
    gap = valid_sales - total_nov_settled_gmv
    print(f"Final Discrepancy (Valid Sales vs Actually Settled): ₱{gap:,.2f}")
    print("="*40)

if __name__ == "__main__":
    verify_nov_settlement()
    sys.stdout.flush()
