import pandas as pd
import os

def analyze_tiktok_gmv():
    files = [
        '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Oct2025.xlsx',
        '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Nov2025.xlsx',
        '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/TikTok-Transactions-Dec2025.xlsx'
    ]
    
    all_data = []
    
    for file in files:
        if not os.path.exists(file):
            print(f"File not found: {file}")
            continue
            
        print(f"Processing {file}...")
        df = pd.read_excel(file)
        
        # Clean column names (strip whitespace)
        df.columns = df.columns.str.strip()
        
    # Logic: 
        # 1. Type == 'Order' (to exclude adjustments/ads/reimbursements)
        # 2. Order settled time is not null (actual settled GMV)
        # 3. Use 'Subtotal after seller discounts' (price after seller discounts, but before platform vouchers)
        # Note: Shipping is already excluded because we use Subtotal, not total settlement.
        
        # Filter for Orders
        df_orders = df[df['Type'] == 'Order'].copy()
        
        # Ensure 'Order settled time' is datetime
        df_orders['Order settled time'] = pd.to_datetime(df_orders['Order settled time'], errors='coerce')
        
        # Filter for settled orders
        df_settled = df_orders[df_orders['Order settled time'].notnull()]
        
        all_data.append(df_settled)
    
    if not all_data:
        print("No data found.")
        return

    combined_df = pd.concat(all_data, ignore_index=True)
    
    # Group by month
    combined_df['Month'] = combined_df['Order settled time'].dt.strftime('%Y-%m')
    
    summary = combined_df.groupby('Month')['Subtotal after seller discounts'].sum().reset_index()
    summary.rename(columns={'Subtotal after seller discounts': 'Settled GMV (Post-seller discount)'}, inplace=True)
    
    # Calculate count of settled orders for context
    counts = combined_df.groupby('Month').size().reset_index(name='Settled Order Count')
    summary = summary.merge(counts, on='Month')
    
    # Export report
    report_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/reports/TikTok_GMV_Summary_Q4_2025.md'
    
    with open(report_path, 'w') as f:
        f.write("# TikTok Q4 GMV Summary (Oct - Dec 2025)\n\n")
        f.write("## Methodology\n")
        f.write("- **Data Source**: Official TikTok Transaction exports for October, November, and December 2025.\n")
        f.write("- **Scope**: Only **Settled Orders** are included in this computation.\n")
        f.write("- **Pricing**: Computed using **`Subtotal after seller discounts`** (the price of the product after seller-funded discounts are applied).\n")
        f.write("- **Shipping**: Excluded (shipping fees are listed separately in transaction files and are not part of the product subtotal).\n\n")
        
        f.write("## Q4 Monthly Summary\n\n")
        f.write("| Month | Settled GMV (Post-seller discount) | Settled Order Count |\n")
        f.write("| :--- | :--- | :--- |\n")
        for _, row in summary.iterrows():
            f.write(f"| {row['Month']} | ₱{row['Settled GMV (Post-seller discount)']:,.2f} | {row['Settled Order Count']:,} |\n")
            
    print(f"Report generated at: {report_path}")
    print("\nSummary Results:")
    print(summary.to_string(index=False))

if __name__ == "__main__":
    analyze_tiktok_gmv()
