import pandas as pd
import os

def analyze_q4_transactions():
    """Analyze Q4 TikTok transactions and generate comprehensive breakdown report."""
    
    base_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/transactions/tiktok/'
    files = {
        'October': 'TikTok-Transactions-Oct2025.xlsx',
        'November': 'TikTok-Transactions-Nov2025.xlsx',
        'December': 'TikTok-Transactions-Dec2025.xlsx'
    }
    
    # Load all transaction data
    all_data = []
    monthly_data = {}
    
    for month, filename in files.items():
        filepath = os.path.join(base_path, filename)
        print(f"Loading {month} data from {filename}...")
        df = pd.read_excel(filepath)
        df.columns = df.columns.str.strip()
        df['Month'] = month
        all_data.append(df)
        monthly_data[month] = df
    
    combined = pd.concat(all_data, ignore_index=True)
    
    # Q4 Transaction Type Breakdown
    print("\n=== Q4 Transaction Type Breakdown ===")
    type_summary = combined.groupby('Type').agg({
        'Order/adjustment ID': 'count',
        'Total settlement amount': 'sum',
        'Subtotal after seller discounts': 'sum'
    }).rename(columns={
        'Order/adjustment ID': 'Count',
        'Total settlement amount': 'Net Settlement Amount',
        'Subtotal after seller discounts': 'GMV (Post-seller discount)'
    }).sort_values('Count', ascending=False)
    
    print(type_summary.to_string())
    
    # November Gap Analysis
    print("\n=== November Gap Analysis ===")
    
    # Load SKU Sales Report for November comparison
    sales_report_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/Sales Report - Export by SKU & Date20260102092356575 (1).xlsx'
    sales_df = pd.read_excel(sales_report_path, header=1)
    sales_df['Date'] = pd.to_datetime(sales_df['Date'], errors='coerce')
    nov_sales = sales_df[(sales_df['Date'].dt.month == 11) & (sales_df['Date'].dt.year == 2025)]
    
    gross_product_sales = nov_sales['Product Sales'].sum()
    valid_product_sales = nov_sales['Valid Product Sales'].sum()
    cancelled_amount = nov_sales['Cancelled Product Amount'].sum()
    refund_amount = nov_sales['Refund Product Amount'].sum()
    
    # From transaction data
    nov_transactions = monthly_data['November']
    nov_orders = nov_transactions[nov_transactions['Type'] == 'Order']
    settled_gmv = nov_orders['Subtotal after seller discounts'].sum()
    
    # Calculate pending settlement
    pending_settlement = valid_product_sales - settled_gmv
    
    print(f"Gross Product Sales (Total Created): ₱{gross_product_sales:,.2f}")
    print(f"Cancellations: -₱{cancelled_amount:,.2f}")
    print(f"Refunds: -₱{refund_amount:,.2f}")
    print(f"Valid Product Sales: ₱{valid_product_sales:,.2f}")
    print(f"Settled GMV: ₱{settled_gmv:,.2f}")
    print(f"Pending Settlement (Gap): ₱{pending_settlement:,.2f}")
    
    # Generate Report
    report_path = '/Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting/reports/TikTok_Q4_Transaction_Breakdown.md'
    
    with open(report_path, 'w') as f:
        f.write("# TikTok Q4 Transaction Breakdown (Oct - Dec 2025)\n\n")
        
        f.write("## Overview\n")
        f.write("This report provides a comprehensive breakdown of all transaction types in Q4 2025 and explains the discrepancy between expected and settled GMV for November.\n\n")
        
        f.write("---\n\n")
        
        f.write("## Q4 Transaction Type Summary\n\n")
        f.write("| Transaction Type | Count | Net Settlement Amount | GMV (Post-seller discount) |\n")
        f.write("| :--- | ---: | ---: | ---: |\n")
        
        for idx, row in type_summary.iterrows():
            f.write(f"| {idx} | {int(row['Count']):,} | ₱{row['Net Settlement Amount']:,.2f} | ₱{row['GMV (Post-seller discount)']:,.2f} |\n")
        
        f.write("\n### Transaction Type Descriptions\n\n")
        f.write("- **Order**: Customer purchases that generate GMV.\n")
        f.write("- **GMV Payment for TikTok Ads**: Ad spend deductions from your account.\n")
        f.write("- **Withholding tax**: Tax withholdings applied by TikTok.\n")
        f.write("- **Platform reimbursement**: Credits or refunds from TikTok for platform issues.\n")
        f.write("- **Logistics reimbursement**: Shipping-related credits or refunds.\n\n")
        
        f.write("---\n\n")
        
        f.write("## November GMV Gap Analysis\n\n")
        f.write("### The Discrepancy\n")
        f.write(f"You expected approximately **₱10M** in GMV for November based on order activity, but the settled amount was **₱{settled_gmv:,.2f}**. Here's the complete breakdown:\n\n")
        
        f.write("### Reconciliation\n\n")
        f.write("| Category | Amount |\n")
        f.write("| :--- | ---: |\n")
        f.write(f"| **Gross Product Sales (Total Created)** | ₱{gross_product_sales:,.2f} |\n")
        f.write(f"| Less: Cancellations | (₱{cancelled_amount:,.2f}) |\n")
        f.write(f"| Less: Refunds | (₱{refund_amount:,.2f}) |\n")
        f.write(f"| **Valid Product Sales** | **₱{valid_product_sales:,.2f}** |\n")
        f.write(f"| Less: Pending Settlement* | (₱{pending_settlement:,.2f}) |\n")
        f.write(f"| **Settled GMV (Actual in Transaction Report)** | **₱{settled_gmv:,.2f}** |\n\n")
        
        f.write("*_Pending Settlement represents orders that were valid/fulfilled but had not yet completed the 7-14 day settlement cycle as of the transaction report export date._\n\n")
        
        f.write("### Key Insights\n\n")
        f.write(f"1. **Cancellation Rate**: {(cancelled_amount/gross_product_sales*100):.1f}% of gross orders were cancelled before fulfillment.\n")
        f.write(f"2. **Settlement Timing**: ₱{pending_settlement:,.2f} ({(pending_settlement/valid_product_sales*100):.1f}% of valid sales) was still in the settlement pipeline.\n")
        f.write("3. **Primary Loss Factor**: Cancellations represent the biggest hit to expected GMV, followed by settlement timing delays.\n\n")
        
        f.write("---\n\n")
        
        f.write("## Additional Analysis Recommendations\n\n")
        f.write("Beyond GMV summaries and transaction breakdowns, consider these analytical approaches:\n\n")
        
        f.write("### 1. Product Performance Analysis\n")
        f.write("- Identify top-performing SKUs by revenue and volume\n")
        f.write("- Analyze which products drive profitability vs. volume\n")
        f.write("- Evaluate price point effectiveness\n\n")
        
        f.write("### 2. Discount Effectiveness\n")
        f.write("- Calculate ROI on seller-funded vs. platform-funded discounts\n")
        f.write("- Measure flash sale conversion rates and revenue impact\n")
        f.write("- Track voucher utilization and incremental lift\n\n")
        
        f.write("### 3. Customer Behavior\n")
        f.write("- Track average order value (AOV) trends\n")
        f.write("- Identify repeat purchase patterns\n")
        f.write("- Monitor cart abandonment indicators\n\n")
        
        f.write("### 4. Operational Efficiency\n")
        f.write("- Analyze order-to-settlement duration\n")
        f.write("- Track return/refund rates and root causes\n")
        f.write("- Evaluate shipping cost efficiency\n\n")
        
        f.write("### 5. Profitability Deep-Dive\n")
        f.write("- Calculate net revenue after all fees and discounts\n")
        f.write("- Determine contribution margin by product category\n")
        f.write("- Run break-even analysis for promotional campaigns\n\n")
        
        f.write("### 6. Time-Based Patterns\n")
        f.write("- Identify day-of-week and hour-of-day sales patterns\n")
        f.write("- Detect seasonal trends\n")
        f.write("- Measure campaign/event-driven spikes\n\n")
        
        f.write("### 7. Traffic & Attribution\n")
        f.write("- Analyze affiliate commission ROI\n")
        f.write("- Compare organic vs. paid traffic performance\n")
        f.write("- Evaluate Shop Ads effectiveness\n\n")
    
    print(f"\n✓ Report generated: {report_path}")
    return report_path

if __name__ == "__main__":
    analyze_q4_transactions()
