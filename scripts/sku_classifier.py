"""
Enhanced SKU Classification Script for H&Y Accounting
Handles bundle splitting: Halloween/Christmas Bundle contains both A's and H&Y components
"""

import pandas as pd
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
    """
    Classify a product as 'A's', 'H&Y', or 'BUNDLE'
    
    Args:
        product_name (str): Product name from the product list
        
    Returns:
        str: 'A's', 'H&Y', or 'BUNDLE'
    """
    if pd.isna(product_name):
        return "Unknown"
    
    product_name_str = str(product_name).strip()
    
    # Check if it's the bundle first
    if BUNDLE_KEYWORD.lower() in product_name_str.lower():
        return "BUNDLE"
    
    # Check if any A's brand keyword is in the product name
    for keyword in AS_BRAND_KEYWORDS:
        if keyword.lower() in product_name_str.lower():
            return "A's"
    
    return "H&Y"

def analyze_product_list(file_path):
    """
    Analyze a product list file and classify all SKUs
    
    Args:
        file_path (str): Path to the product list Excel file
        
    Returns:
        pd.DataFrame: DataFrame with products and their classifications
    """
    # Read the Excel file with header in row 1 (0-indexed)
    df = pd.read_excel(file_path, header=1)
    
    # Find the product name column
    if 'Product name' in df.columns:
        product_col = 'Product name'
    elif len(df.columns) > 1:
        product_col = df.columns[1]
    else:
        raise ValueError("Could not identify product name column")
    
    # Apply classification
    df['Brand_Tag'] = df[product_col].apply(classify_sku)
    
    # Add bundle components note
    df['Bundle_Note'] = df['Brand_Tag'].apply(
        lambda x: '1x Crispy Marshmallows (A\'s) + 1x Yogurt Fruit Sticks (H&Y)' if x == 'BUNDLE' else ''
    )
    
    # Filter out header rows and empty rows
    df_clean = df[df[product_col].notna() & (df[product_col] != 'Product')]
    
    return df_clean

def generate_summary_report(df, file_name):
    """
    Generate a summary report of SKU classifications
    
    Args:
        df (pd.DataFrame): Classified product data
        file_name (str): Name of the source file
    """
    print(f"\n{'='*80}")
    print(f"SUMMARY REPORT: {file_name}")
    print(f"{'='*80}\n")
    
    # Count by brand
    brand_counts = df['Brand_Tag'].value_counts()
    print("Classification Distribution:")
    for brand, count in brand_counts.items():
        print(f"  {brand}: {count} SKU(s)")
    
    # Calculate effective sales split
    as_count = brand_counts.get("A's", 0)
    hy_count = brand_counts.get("H&Y", 0)
    bundle_count = brand_counts.get("BUNDLE", 0)
    
    print(f"\nEffective Sales Attribution:")
    print(f"  A's Brand: {as_count} pure SKUs + {bundle_count} from bundles")
    print(f"  H&Y Brand: {hy_count} pure SKUs + {bundle_count} from bundles")
    
    # Show A's products
    print(f"\n{'─'*80}")
    print("A's Brand Products (Pure):")
    print(f"{'─'*80}")
    as_products = df[df['Brand_Tag'] == "A's"]
    if len(as_products) > 0:
        product_col = df.columns[1] if 'Product name' not in df.columns else 'Product name'
        for idx, product in enumerate(as_products[product_col], 1):
            print(f"  {idx}. {product[:100]}{'...' if len(str(product)) > 100 else ''}")
    else:
        print("  (None)")
    
    # Show Bundle products
    print(f"\n{'─'*80}")
    print("Bundle Products (Split Attribution):")
    print(f"{'─'*80}")
    bundle_products = df[df['Brand_Tag'] == "BUNDLE"]
    if len(bundle_products) > 0:
        product_col = df.columns[1] if 'Product name' not in df.columns else 'Product name'
        for idx, product in enumerate(bundle_products[product_col], 1):
            print(f"  {idx}. {product[:80]}{'...' if len(str(product)) > 80 else ''}")
            print(f"      → 1 sale to A's (Crispy Marshmallows)")
            print(f"      → 1 sale to H&Y (Yogurt Fruit Sticks)")
    else:
        print("  (None)")
    
    print("\n" + "="*80 + "\n")

if __name__ == "__main__":
    # Define file paths with new folder structure
    script_dir = Path(__file__).parent
    accounting_dir = script_dir.parent
    
    product_lists_dir = accounting_dir / "product_lists"
    classified_data_dir = accounting_dir / "classified_data"
    
    product_lists = [
        "ProductList_Jul-Aug2025.xlsx",
        "ProductList_Sep-Oct2025.xlsx",
        "ProductList_Nov-Dec2025.xlsx"
    ]
    
    # Ensure output directory exists
    classified_data_dir.mkdir(exist_ok=True)
    
    # Process each product list
    all_classifications = []
    
    for product_list in product_lists:
        file_path = product_lists_dir / product_list
        
        if file_path.exists():
            print(f"\nProcessing: {product_list}")
            df_classified = analyze_product_list(file_path)
            
            # Add source file column
            df_classified['Source_File'] = product_list
            
            # Generate report
            generate_summary_report(df_classified, product_list)
            
            # Save classified data with bundle info
            output_file = classified_data_dir / f"Classified_{product_list}"
            df_classified.to_excel(output_file, index=False)
            print(f"✓ Saved classified data to: classified_data/{output_file.name}")
            
            all_classifications.append(df_classified)
        else:
            print(f"⚠ File not found: {file_path}")
    
    # Combine all classifications
    if all_classifications:
        combined_df = pd.concat(all_classifications, ignore_index=True)
        combined_output = classified_data_dir / "All_SKU_Classifications.xlsx"
        combined_df.to_excel(combined_output, index=False)
        print(f"\n✓ Combined classification saved to: classified_data/{combined_output.name}")
        
        # Overall summary
        print(f"\n{'='*80}")
        print("OVERALL SUMMARY (All Time Periods)")
        print(f"{'='*80}")
        print(f"Total products analyzed: {len(combined_df)}")
        print("\nClassification Distribution:")
        for brand, count in combined_df['Brand_Tag'].value_counts().items():
            print(f"  {brand}: {count} SKU(s)")
        
        # Effective attribution
        total_counts = combined_df['Brand_Tag'].value_counts()
        as_total = total_counts.get("A's", 0)
        hy_total = total_counts.get("H&Y", 0)
        bundle_total = total_counts.get("BUNDLE", 0)
        
        print(f"\nEffective Sales Attribution Across All Periods:")
        print(f"  A's Brand: {as_total} pure + {bundle_total} bundle = contributes to A's")
        print(f"  H&Y Brand: {hy_total} pure + {bundle_total} bundle = contributes to H&Y")
        print(f"{'='*80}\n")
