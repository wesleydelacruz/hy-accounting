"""
Multi-Platform Sales Analysis Script for H&Y Accounting
Analyzes sales across all platforms (TikTok, Shopee, Lazada) with A's vs H&Y brand separation
Now includes Milky Macapuno as A's brand
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

# Define A's brand SKU keywords (NOW INCLUDING MILKY MACAPUNO)
AS_BRAND_KEYWORDS = [
    "A's Crispy",
    "Crispy Marshmallow",
    "Crispy Yogurt Marshmallow",
    "Fruity Chew",
    "Spicy Latiao",
    "Milky Macapuno",
    "Mister Macapuno"
]

# Bundle keyword
BUNDLE_KEYWORD = "Halloween/Christmas Bundle"

def classify_sku_with_macapuno(product_name):
    """Classify a product as 'A's', 'H&Y', or 'BUNDLE' - INCLUDING Milky Macapuno"""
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
    """Convert currency string or number to float"""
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

def analyze_multiplatform_sales(file_path):
    """
    Analyze multi-platform sales report - INCLUDING rows without Product Names
    
    Args:
        file_path (str): Path to the sales report Excel file
        
    Returns:
        pd.DataFrame: Analyzed sales data with brand classifications
    """
    # Read Excel with header in row 0 (the actual column names are in row 0)
    df_raw = pd.read_excel(file_path, header=0)
    
    # The actual headers are in the first row
    # Re-read with header=1 to get the data
    df = pd.read_excel(file_path, header=1)
    
    # DO NOT filter by Product Name - include ALL rows with valid dates
    # This captures January-July data that doesn't have Product Names
    df['Date_Parsed'] = pd.to_datetime(df['Date'], errors='coerce')
    df_clean = df[df['Date_Parsed'].notna()].copy()
    
    print(f"Total records with dates: {len(df_clean)}")
    
    # Apply brand classification (NOW INCLUDING MILKY MACAPUNO)
    # For rows without Product Names, classify as H&Y by default
    df_clean['Product Name'] = df_clean['Product Name'].fillna('Unknown Product')
    df_clean['Brand_Tag'] = df_clean['Product Name'].apply(classify_sku_with_macapuno)
    
    # Parse numeric columns
    df_clean['Valid_Sales'] = df_clean['Valid Product Sales'].apply(parse_currency)
    df_clean['Valid_Orders'] = pd.to_numeric(df_clean['Valid Orders'], errors='coerce').fillna(0)
    df_clean['Valid_Quantity'] = pd.to_numeric(df_clean['Valid Product Sales Quantity'], errors='coerce').fillna(0)
    df_clean['Product_Sales'] = df_clean['Product Sales'].apply(parse_currency)
    df_clean['Product_Quantity'] = pd.to_numeric(df_clean['Product Sales Quantity'], errors='coerce').fillna(0)
    df_clean['Total_Orders'] = pd.to_numeric(df_clean['Total Orders'], errors='coerce').fillna(0)
    
    # Year and Month columns
    df_clean['Year_Month'] = df_clean['Date_Parsed'].dt.to_period('M')
    
    return df_clean

def generate_monthly_summary(df):
    """Generate monthly summary by brand (strictly A's or H&Y)"""
    
    # Process bundle attribution row by row for monthly aggregation
    df_with_split = df.copy()
    
    # Create rows for A's contribution from bundles
    bundles = df[df['Brand_Tag'] == 'BUNDLE'].copy()
    as_rows = bundles.copy()
    as_rows['Brand_Tag'] = "A's"
    # A's gets min(GMV, 199 * Quantity)
    as_rows['Valid_Sales'] = as_rows.apply(lambda r: min(r['Valid_Sales'], 199 * r['Valid_Quantity']), axis=1)
    
    # Create rows for H&Y contribution from bundles (the "remainder")
    hy_rows = bundles.copy()
    hy_rows['Brand_Tag'] = "H&Y"
    # H&Y gets max(0, GMV - 199 * Quantity)
    hy_rows['Valid_Sales'] = hy_rows.apply(lambda r: max(0, r['Valid_Sales'] - 199 * r['Valid_Quantity']), axis=1)
    
    # Combine original non-bundle rows with the split bundle rows
    df_pure = df[df['Brand_Tag'] != 'BUNDLE'].copy()
    df_final = pd.concat([df_pure, as_rows, hy_rows])
    
    # Group by month and brand
    monthly = df_final.groupby(['Year_Month', 'Brand_Tag']).agg({
        'Valid_Sales': 'sum',
        'Valid_Orders': 'sum',
        'Valid_Quantity': 'sum',
        'Product Name': 'count'
    }).reset_index()
    
    monthly.columns = ['Month', 'Brand', 'GMV', 'Orders', 'Items_Sold', 'SKU_Count']
    
    return monthly

def generate_platform_summary(df):
    """Generate summary by platform and brand (strictly A's or H&Y)"""
    
    # Process bundle attribution row by row
    df_pure = df[df['Brand_Tag'] != 'BUNDLE'].copy()
    bundles = df[df['Brand_Tag'] == 'BUNDLE'].copy()
    
    # Split bundles
    as_bundle = bundles.copy()
    as_bundle['Brand_Tag'] = "A's"
    as_bundle['Valid_Sales'] = as_bundle.apply(lambda r: min(r['Valid_Sales'], 199 * r['Valid_Quantity']), axis=1)
    
    hy_bundle = bundles.copy()
    hy_bundle['Brand_Tag'] = "H&Y"
    hy_bundle['Valid_Sales'] = hy_bundle.apply(lambda r: max(0, r['Valid_Sales'] - 199 * r['Valid_Quantity']), axis=1)
    
    df_final = pd.concat([df_pure, as_bundle, hy_bundle])
    
    platform = df_final.groupby(['BigSeller Store Name', 'Brand_Tag']).agg({
        'Valid_Sales': 'sum',
        'Valid_Orders': 'sum',
        'Valid_Quantity': 'sum'
    }).reset_index()
    
    platform.columns = ['Platform', 'Brand', 'GMV', 'Orders', 'Items_Sold']
    
    return platform

def print_comprehensive_report(df, monthly_summary, platform_summary):
    """Print comprehensive sales report (strictly A's or H&Y)"""
    
    print(f"\n{'='*100}")
    print(f"MULTI-PLATFORM SALES REPORT")
    print(f"Date Range: {df['Date_Parsed'].min().strftime('%Y-%m-%d')} to {df['Date_Parsed'].max().strftime('%Y-%m-%d')}")
    print(f"{'='*100}\n")
    
    # Total calculation from the processed summaries
    total_as = monthly_summary[monthly_summary['Brand'] == "A's"]['GMV'].sum()
    total_hy = monthly_summary[monthly_summary['Brand'] == "H&Y"]['GMV'].sum()
    grand_total_gmv = total_as + total_hy
    
    print(f"{'─'*100}")
    print(f"OVERALL SUMMARY (All Platforms, All Periods)")
    print(f"{'─'*100}")
    
    as_mask = monthly_summary['Brand'] == "A's"
    hy_mask = monthly_summary['Brand'] == "H&Y"
    
    print(f"\nA's BRAND:")
    print(f"  Total GMV: ₱{total_as:,.2f} ({total_as/grand_total_gmv*100:.1f}%)")
    print(f"  Total Orders: {int(monthly_summary[as_mask]['Orders'].sum()):,}")
    print(f"  Total Items: {int(monthly_summary[as_mask]['Items_Sold'].sum()):,}")
    
    print(f"\nH&Y BRAND:")
    print(f"  Total GMV: ₱{total_hy:,.2f} ({total_hy/grand_total_gmv*100:.1f}%)")
    print(f"  Total Orders: {int(monthly_summary[hy_mask]['Orders'].sum()):,}")
    print(f"  Total Items: {int(monthly_summary[hy_mask]['Items_Sold'].sum()):,}")
    
    print(f"\nGRAND TOTAL GMV: ₱{grand_total_gmv:,.2f}")
    
    print(f"\n{'='*100}")
    print(f"IMPORTANT NOTE: Pricing & Bundle Methodology")
    print(f"{'='*100}")
    print(f"• GMV values reflect actual customer payment amounts (after platform-funded discounts)")
    print(f"• Bundle attribution: Halloween/Christmas Bundle")
    print(f"  - First ₱199 per unit attributed to A's (Crispy Marshmallows)")
    print(f"  - Remainder (if any) attributed to H&Y (Yogurt Fruit Sticks)")
    print(f"• FUTURE CONSIDERATION: Analysis may need adjustment to reflect original")
    print(f"  pre-discount pricing vs. actual customer payment amounts")
    print(f"{'='*100}\n")
    
    # Platform Breakdown
    print(f"\n{'─'*100}")
    print(f"BREAKDOWN BY PLATFORM")
    print(f"{'─'*100}\n")
    
    for platform in platform_summary['Platform'].unique():
        platform_data = platform_summary[platform_summary['Platform'] == platform]
        platform_total = platform_data['GMV'].sum()
        
        print(f"{platform}:")
        print(f"  Total GMV: ₱{platform_total:,.2f}")
        
        for _, row in platform_data.iterrows():
            print(f"    {row['Brand']}: ₱{row['GMV']:,.2f} ({row['GMV']/platform_total*100:.1f}%) | Orders: {int(row['Orders']):,} | Items: {int(row['Items_Sold']):,}")
        print()
    
    # Monthly Breakdown
    print(f"{'─'*100}")
    print(f"MONTHLY BREAKDOWN")
    print(f"{'─'*100}\n")
    
    # Format monthly data
    monthly_pivot = monthly_summary.pivot(index='Month', columns='Brand', values='GMV').fillna(0)
    
    # Create header with proper formatting
    as_header = "A's GMV"
    hy_header = "H&Y GMV"
    total_header = "Total GMV"
    print(f"{'Month':<15} {as_header:<20} {hy_header:<20} {total_header:<20}")
    print(f"{'─'*100}")
    
    for month in sorted(monthly_pivot.index):
        as_gmv = monthly_pivot.loc[month, "A's"] if "A's" in monthly_pivot.columns else 0
        hy_gmv = monthly_pivot.loc[month, "H&Y"] if "H&Y" in monthly_pivot.columns else 0
        total = as_gmv + hy_gmv
        
        print(f"{str(month):<15} ₱{as_gmv:>17,.2f}  ₱{hy_gmv:>17,.2f}  ₱{total:>17,.2f}")
    
    # Top Products by Brand
    print(f"\n{'─'*100}")
    as_brand_header = "TOP A'S PRODUCTS (All Time)"
    print(f"{as_brand_header}")
    print(f"{'─'*100}\n")
    
    as_products = df[df['Brand_Tag'] == 'A\'s'].groupby('Product Name').agg({
        'Valid_Sales': 'sum',
        'Valid_Quantity': 'sum',
        'Valid_Orders': 'sum'
    }).sort_values('Valid_Sales', ascending=False).head(10)
    
    for i, (product, row) in enumerate(as_products.iterrows(), 1):
        print(f"{i}. {product[:70]}")
        print(f"   GMV: ₱{row['Valid_Sales']:,.2f} | Items: {int(row['Valid_Quantity']):,} | Orders: {int(row['Valid_Orders']):,}\n")
    
    # Bundle Analysis
    if 'BUNDLE' in df['Brand_Tag'].values:
        print(f"{'─'*100}")
        print(f"BUNDLE PRODUCTS")
        print(f"{'─'*100}\n")
        
        bundle_products = df[df['Brand_Tag'] == 'BUNDLE'].groupby('Product Name').agg({
            'Valid_Sales': 'sum',
            'Valid_Quantity': 'sum',
            'Valid_Orders': 'sum'
        }).sort_values('Valid_Sales', ascending=False)
        
        for product, row in bundle_products.iterrows():
            print(f"{product[:70]}")
            print(f"   Total GMV: ₱{row['Valid_Sales']:,.2f} | Items: {int(row['Valid_Quantity']):,} | Orders: {int(row['Valid_Orders']):,}")
            print(f"   → Split: ₱{row['Valid_Sales']/2:,.2f} to A's (Crispy Marshmallows) + ₱{row['Valid_Sales']/2:,.2f} to H&Y (Yogurt Fruit Sticks)\n")
    
    print(f"{'='*100}\n")

if __name__ == "__main__":
    # Define file paths
    script_dir = Path(__file__).parent
    accounting_dir = script_dir.parent
    transactions_dir = accounting_dir / "transactions"
    reports_dir = accounting_dir / "reports"
    
    # Read multi-platform sales report
    sales_file = transactions_dir / "All_Platforms_Sales_Report.xlsx"
    
    if sales_file.exists():
        print("Processing Multi-Platform Sales Report...")
        
        # Analyze data
        df_analyzed = analyze_multiplatform_sales(sales_file)
        
        # Generate summaries
        monthly_summary = generate_monthly_summary(df_analyzed)
        platform_summary = generate_platform_summary(df_analyzed)
        
        # Print comprehensive report
        print_comprehensive_report(df_analyzed, monthly_summary, platform_summary)
        
        # Save detailed analysis
        output_file = reports_dir / "MultiPlatform_Sales_Analysis.xlsx"
        
        with pd.ExcelWriter(output_file) as writer:
            df_analyzed.to_excel(writer, sheet_name='Full_Data', index=False)
            monthly_summary.to_excel(writer, sheet_name='Monthly_Summary', index=False)
            platform_summary.to_excel(writer, sheet_name='Platform_Summary', index=False)
            
            # Top products by brand
            as_products = df_analyzed[df_analyzed['Brand_Tag'] == 'A\'s'].groupby('Product Name').agg({
                'Valid_Sales': 'sum',
                'Valid_Quantity': 'sum',
                'Valid_Orders': 'sum'
            }).sort_values('Valid_Sales', ascending=False).reset_index()
            as_products.to_excel(writer, sheet_name='Top_As_Products', index=False)
            
            hy_products = df_analyzed[df_analyzed['Brand_Tag'] == 'H&Y'].groupby('Product Name').agg({
                'Valid_Sales': 'sum',
                'Valid_Quantity': 'sum',
                'Valid_Orders': 'sum'
            }).sort_values('Valid_Sales', ascending=False).reset_index()
            hy_products.to_excel(writer, sheet_name='Top_HY_Products', index=False)
        
        print(f"✓ Saved detailed analysis to: {output_file.relative_to(accounting_dir)}")
        
    else:
        print(f"⚠ File not found: {sales_file}")
