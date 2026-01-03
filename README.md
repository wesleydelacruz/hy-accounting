# H&Y Accounting - SKU Classification System

## Folder Structure

```
/H&Y/Accounting/
├── product_lists/           # Original product list files by date range
├── classified_data/         # Classified product lists with brand tags
├── transactions/
│   ├── tiktok/             # TikTok transaction files
│   └── shopee/             # Shopee transaction files
├── reports/                 # Monthly and analysis reports
└── scripts/                 # Python processing scripts
```

## SKU Classification

Products are classified into two brands:

### A's Brand
- Crispy Marshmallows (all variants)
- Fruity Chew
- Spicy Latiao

### H&Y Brand
- All other products (127 SKUs)

### Bundle Products
- **Halloween/Christmas Bundle** - Each sale splits into:
  - 1x Crispy Marshmallows → A's
  - 1x Yogurt Fruit Sticks → H&Y

## File Descriptions

### product_lists/
- `ProductList_Jul-Aug2025.xlsx` - Products from July 6 - August 31, 2025
- `ProductList_Sep-Oct2025.xlsx` - Products from September 1 - October 31, 2025
- `ProductList_Nov-Dec2025.xlsx` - Products from November 1 - December 31, 2025

### classified_data/
- `Classified_ProductList_*.xlsx` - Product lists with `Brand_Tag` column (A's, H&Y, or BUNDLE)
- `All_SKU_Classifications.xlsx` - Combined classification across all time periods

### transactions/
- `tiktok/` - Contains TikTok transaction files (Oct, Nov 2025)
- `shopee/` - Placeholder for future Shopee transaction files

### reports/
- Monthly PDF reports (October, November, December 2025)

### scripts/
- `sku_classifier.py` - Python script for SKU classification
  - Reads product lists from `product_lists/`
  - Outputs classified data to `classified_data/`
  - Identifies bundle products for split attribution

## Usage

### Running the Classifier

```bash
cd /Users/Wesley/Documents/Work/Ecomm/H&Y/Accounting
python3 scripts/sku_classifier.py
```

The script will:
1. Process all product lists from `product_lists/`
2. Classify each SKU as A's, H&Y, or BUNDLE
3. Generate summary reports
4. Save classified data to `classified_data/`

## Classification Results

**Overall (All Time Periods):**
- 11 pure A's SKUs
- 127 H&Y SKUs
- 2 bundle instances (split between both brands)

**Effective Attribution:**
- A's Brand: 11 pure + 2 bundle contributions
- H&Y Brand: 127 pure + 2 bundle contributions
