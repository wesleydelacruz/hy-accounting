"""
GMV Analysis Script for H&Y Accounting
Generates monthly GMV reports by brand (A's vs H&Y) with bundle splitting
"""

import pandas as pd
import numpy as np
from pathlib import Path

# Define A's brand SKU keywords (excluding bundle)
AS_BRAND_KEYWORDS = [
    "A's Crispy",
    "Crispy Marshmallow",
    "Crispy Yogurt Marshmallow",
    "Fruity Chew",
    "Spicy Latiao"
]

# Bundle keyword
BUNDLE_KEYWORD = "Halloween/Christmas Bundle"

def classify_sku(product_name):
    """Classify a product as 'A's', 'H&Y', or 'BUNDLE'"""
    if pd.isna(product_name):
        return "Unknown"
    
    product_name_str = str(product_name).strip()
    
    if BUNDLE_KEYWORD.lower() in product_name_str.lower():
        return "BUNDLE"
    
    for keyword in AS_BRAND_KEYWORDS:
        if keyword.lower() in product_name_str.lower():
            return "A's"
    
    return "H&Y"

def parse_currency(value):
    """Convert currency string to float"""
    if pd.isna(value):
        return 0.0
    
    if isinstance(value, (int, float)):
        return float(value)
    
    # Remove currency symbol, commas, and spaces
    value_str = str(value).replace('₱', '').replace(',', '').replace(' ', '').strip()
    
    try:
        return float(value_str)
    except:
        return 0.0

def analyze_product_list_gmv(file_path, period_name):
    """
    Analyze a product list file and calculate GMV by brand
    
    Args:
        file_path (str): Path to the product list Excel file
        period_name (str): Name of the period (e.g., "Nov-Dec 2025")
        
    Returns:
        pd.DataFrame: DataFrame with GMV analysis by brand
    """
    # Read the Excel file - row 0 has headers, row 1+ has data
    df_raw = pd.read_excel(file_path, header=0)
    
    # Extract column names from first row
    column_headers = df_raw.iloc[0].values
    
    # Read data starting from row 1 (index 1) with the extracted headers
    df = pd.read_excel(file_path, header=1)
    
    # Rename columns based on actual header row
    # Column 0: ID, Column 1: Product, Column 2: Status, Column 3: GMV, Column 4: Items sold, Column 5: Orders
    df.columns = [
        'ID', 'Product', 'Status', 'GMV', 'Items_Sold', 'Orders',
        'Shop_Tab_GMV', 'Shop_Tab_Items_Sold', 'Shop_Tab_Impressions', 'Shop_Tab_Page_Views',
        'Shop_Tab_Unique_Page_Views', 'Shop_Tab_Unique_Customers', 'Shop_Tab_CTR', 'Shop_Tab_Conversion',
        'LIVE_GMV', 'LIVE_Items_Sold', 'LIVE_Impressions', 'LIVE_Page_Views', 'LIVE_Unique_Page_Views',
        'LIVE_Unique_Customers', 'LIVE_CTR', 'LIVE_Conversion',
        'Video_GMV', 'Video_Items_Sold', 'Video_Impressions', 'Video_Page_Views', 'Video_Unique_Page_Views',
        'Video_Unique_Customers', 'Video_CTR', 'Video_Conversion',
        'Product_Card_GMV', 'Product_Card_Items_Sold', 'Product_Card_Impressions', 'Product_Card_Page_Views',
        'Product_Card_Unique_Page_Views', 'Product_Card_Unique_Customers', 'Product_Card_CTR', 'Product_Card_Conversion'
    ]
    
    # Filter out empty rows and header rows
    df_clean = df[df['Product'].notna() & (df['Product'] != 'Product')].copy()
    
    # Apply classification
    df_clean['Brand_Tag'] = df_clean['Product'].apply(classify_sku)
    
    # Parse GMV and Items Sold as numeric
    df_clean['GMV_Numeric'] = df_clean['GMV'].apply(parse_currency)
    df_clean['Items_Sold_Numeric'] = pd.to_numeric(df_clean['Items_Sold'], errors='coerce').fillna(0)
    df_clean['Orders_Numeric'] = pd.to_numeric(df_clean['Orders'], errors='coerce').fillna(0)
    
    # Add period column
    df_clean['Period'] = period_name
    
    return df_clean

def generate_gmv_summary(df, period_name):
    """
    Generate GMV summary report by brand
    
    Args:
        df (pd.DataFrame): Analyzed product data
        period_name (str): Name of the period
        
    Returns:
        dict: Summary statistics by brand
    """
    summary = {
        'period': period_name,
        'as_brand': {
            'products': [],
            'total_gmv': 0,
            'total_items_sold': 0,
            'total_orders': 0
        },
        'hy_brand': {
            'products': [],
            'total_gmv': 0,
            'total_items_sold': 0,
            'total_orders': 0
        },
        'bundle': {
            'products': [],
            'total_gmv': 0,
            'total_items_sold': 0,
            'total_orders': 0,
            'as_contribution_gmv': 0,  # 50% of bundle GMV
            'hy_contribution_gmv': 0,  # 50% of bundle GMV
            'as_contribution_items': 0,  # Bundle items count
            'hy_contribution_items': 0   # Bundle items count
        }
    }
    
    # A's Brand products
    as_products = df[df['Brand_Tag'] == "A's"].copy()
    for _, row in as_products.iterrows():
        summary['as_brand']['products'].append({
            'name': row['Product'][:80],
            'gmv': row['GMV_Numeric'],
            'items_sold': row['Items_Sold_Numeric'],
            'orders': row['Orders_Numeric']
        })
        summary['as_brand']['total_gmv'] += row['GMV_Numeric']
        summary['as_brand']['total_items_sold'] += row['Items_Sold_Numeric']
        summary['as_brand']['total_orders'] += row['Orders_Numeric']
    
    # H&Y Brand products
    hy_products = df[df['Brand_Tag'] == "H&Y"].copy()
    for _, row in hy_products.iterrows():
        summary['hy_brand']['products'].append({
            'name': row['Product'][:80],
            'gmv': row['GMV_Numeric'],
            'items_sold': row['Items_Sold_Numeric'],
            'orders': row['Orders_Numeric']
        })
        summary['hy_brand']['total_gmv'] += row['GMV_Numeric']
        summary['hy_brand']['total_items_sold'] += row['Items_Sold_Numeric']
        summary['hy_brand']['total_orders'] += row['Orders_Numeric']
    
    # Bundle products (split 50/50 for GMV, equal items for both brands)
    bundle_products = df[df['Brand_Tag'] == "BUNDLE"].copy()
    for _, row in bundle_products.iterrows():
        bundle_gmv = row['GMV_Numeric']
        bundle_items = row['Items_Sold_Numeric']
        bundle_orders = row['Orders_Numeric']
        
        summary['bundle']['products'].append({
            'name': row['Product'][:80],
            'gmv': bundle_gmv,
            'items_sold': bundle_items,
            'orders': bundle_orders
        })
        summary['bundle']['total_gmv'] += bundle_gmv
        summary['bundle']['total_items_sold'] += bundle_items
        summary['bundle']['total_orders'] += bundle_orders
        
        # Split bundle: 50% GMV to each brand, full items count to each
        summary['bundle']['as_contribution_gmv'] += bundle_gmv / 2
        summary['bundle']['hy_contribution_gmv'] += bundle_gmv / 2
        summary['bundle']['as_contribution_items'] += bundle_items
        summary['bundle']['hy_contribution_items'] += bundle_items
    
    return summary

def print_gmv_report(summary):
    """Print formatted GMV report"""
    period = summary['period']
    
    print(f"\n{'='*100}")
    print(f"GMV REPORT: {period}")
    print(f"{'='*100}\n")
    
    # A's Brand Summary
    print(f"{'─'*100}")
    print(f"A'S BRAND - Pure Products")
    print(f"{'─'*100}")
    as_total = summary['as_brand']['total_gmv']
    as_items = summary['as_brand']['total_items_sold']
    as_orders = summary['as_brand']['total_orders']
    
    print(f"Total GMV: ₱{as_total:,.2f}")
    print(f"Total Items Sold: {int(as_items):,}")
    print(f"Total Orders: {int(as_orders):,}")
    print(f"\nTop Products:")
    
    # Sort by GMV and show top products
    sorted_products = sorted(summary['as_brand']['products'], key=lambda x: x['gmv'], reverse=True)
    for i, product in enumerate(sorted_products[:10], 1):
        print(f"  {i}. {product['name'][:70]}")
        print(f"     GMV: ₱{product['gmv']:,.2f} | Items: {int(product['items_sold']):,} | Orders: {int(product['orders']):,}")
    
    # Bundle Contribution
    if summary['bundle']['total_gmv'] > 0:
        print(f"\n{'─'*100}")
        print(f"BUNDLE CONTRIBUTION TO A'S BRAND")
        print(f"{'─'*100}")
        bundle_as_gmv = summary['bundle']['as_contribution_gmv']
        bundle_as_items = summary['bundle']['as_contribution_items']
        
        for product in summary['bundle']['products']:
            print(f"  {product['name'][:70]}")
            print(f"     50% GMV Contribution: ₱{product['gmv']/2:,.2f} | Items (Crispy Marshmallows): {int(product['items_sold']):,}")
        
        print(f"\nTotal Bundle Contribution GMV: ₱{bundle_as_gmv:,.2f}")
        print(f"Total Bundle Items (Crispy Marshmallows): {int(bundle_as_items):,}")
    
    # A's Brand Total (including bundle)
    as_grand_total = as_total + summary['bundle']['as_contribution_gmv']
    as_grand_items = as_items + summary['bundle']['as_contribution_items']
    
    print(f"\n{'='*100}")
    print(f"A'S BRAND GRAND TOTAL (Pure + Bundle)")
    print(f"{'='*100}")
    print(f"Total GMV: ₱{as_grand_total:,.2f}")
    print(f"Total Items: {int(as_grand_items):,}")
    print(f"Total Orders: {int(as_orders):,}\n")
    
    # H&Y Brand Summary
    print(f"\n{'─'*100}")
    print(f"H&Y BRAND - Pure Products")
    print(f"{'─'*100}")
    hy_total = summary['hy_brand']['total_gmv']
    hy_items = summary['hy_brand']['total_items_sold']
    hy_orders = summary['hy_brand']['total_orders']
    
    print(f"Total GMV: ₱{hy_total:,.2f}")
    print(f"Total Items Sold: {int(hy_items):,}")
    print(f"Total Orders: {int(hy_orders):,}")
    print(f"Number of SKUs: {len(summary['hy_brand']['products'])}")
    
    # Bundle Contribution
    if summary['bundle']['total_gmv'] > 0:
        print(f"\n{'─'*100}")
        print(f"BUNDLE CONTRIBUTION TO H&Y BRAND")
        print(f"{'─'*100}")
        bundle_hy_gmv = summary['bundle']['hy_contribution_gmv']
        bundle_hy_items = summary['bundle']['hy_contribution_items']
        
        for product in summary['bundle']['products']:
            print(f"  {product['name'][:70]}")
            print(f"     50% GMV Contribution: ₱{product['gmv']/2:,.2f} | Items (Yogurt Fruit Sticks): {int(product['items_sold']):,}")
        
        print(f"\nTotal Bundle Contribution GMV: ₱{bundle_hy_gmv:,.2f}")
        print(f"Total Bundle Items (Yogurt Fruit Sticks): {int(bundle_hy_items):,}")
    
    # H&Y Brand Total (including bundle)
    hy_grand_total = hy_total + summary['bundle']['hy_contribution_gmv']
    hy_grand_items = hy_items + summary['bundle']['hy_contribution_items']
    
    print(f"\n{'='*100}")
    print(f"H&Y BRAND GRAND TOTAL (Pure + Bundle)")
    print(f"{'='*100}")
    print(f"Total GMV: ₱{hy_grand_total:,.2f}")
    print(f"Total Items: {int(hy_grand_items):,}")
    print(f"Total Orders: {int(hy_orders):,}\n")
    
    # Overall Summary
    combined_gmv = as_grand_total + hy_grand_total
    print(f"\n{'='*100}")
    print(f"COMBINED TOTAL (All Brands)")
    print(f"{'='*100}")
    print(f"Total GMV: ₱{combined_gmv:,.2f}")
    print(f"  - A's Brand: ₱{as_grand_total:,.2f} ({as_grand_total/combined_gmv*100:.1f}%)")
    print(f"  - H&Y Brand: ₱{hy_grand_total:,.2f} ({hy_grand_total/combined_gmv*100:.1f}%)")
    print(f"{'='*100}\n")

if __name__ == "__main__":
    # Define file paths
    script_dir = Path(__file__).parent
    accounting_dir = script_dir.parent
    product_lists_dir = accounting_dir / "product_lists"
    reports_output_dir = accounting_dir / "reports"
    
    # Define periods
    periods = [
        ("ProductList_Jul-Aug2025.xlsx", "Jul-Aug 2025"),
        ("ProductList_Sep-Oct2025.xlsx", "Sep-Oct 2025"),
        ("ProductList_Nov-Dec2025.xlsx", "Nov-Dec 2025")
    ]
    
    all_summaries = []
    
    # Process each period
    for filename, period_name in periods:
        file_path = product_lists_dir / filename
        
        if file_path.exists():
            print(f"\nProcessing: {period_name}")
            df_analyzed = analyze_product_list_gmv(file_path, period_name)
            summary = generate_gmv_summary(df_analyzed, period_name)
            print_gmv_report(summary)
            all_summaries.append(summary)
            
            # Save detailed data
            output_file = reports_output_dir / f"GMV_Analysis_{period_name.replace(' ', '_').replace('-', '_')}.xlsx"
            df_analyzed.to_excel(output_file, index=False)
            print(f"✓ Saved detailed analysis to: reports/{output_file.name}")
        else:
            print(f"⚠ File not found: {file_path}")
    
    # Create summary comparison across all periods
    if all_summaries:
        print(f"\n{'='*100}")
        print("PERIOD COMPARISON - A'S BRAND")
        print(f"{'='*100}")
        print(f"{'Period':<20} {'Total GMV':<20} {'Items Sold':<15} {'Orders':<15}")
        print(f"{'─'*100}")
        
        for s in all_summaries:
            total_gmv = s['as_brand']['total_gmv'] + s['bundle']['as_contribution_gmv']
            total_items = s['as_brand']['total_items_sold'] + s['bundle']['as_contribution_items']
            total_orders = s['as_brand']['total_orders']
            print(f"{s['period']:<20} ₱{total_gmv:>17,.2f}  {int(total_items):>13,}  {int(total_orders):>13,}")
        
        print(f"\n{'='*100}")
        print("PERIOD COMPARISON - H&Y BRAND")
        print(f"{'='*100}")
        print(f"{'Period':<20} {'Total GMV':<20} {'Items Sold':<15} {'Orders':<15}")
        print(f"{'─'*100}")
        
        for s in all_summaries:
            total_gmv = s['hy_brand']['total_gmv'] + s['bundle']['hy_contribution_gmv']
            total_items = s['hy_brand']['total_items_sold'] + s['bundle']['hy_contribution_items']
            total_orders = s['hy_brand']['total_orders']
            print(f"{s['period']:<20} ₱{total_gmv:>17,.2f}  {int(total_items):>13,}  {int(total_orders):>13,}")
        
        print(f"{'='*100}\n")
