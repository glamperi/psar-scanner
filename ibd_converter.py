#!/usr/bin/env python3
"""
IBD Excel to CSV Converter
Converts IBD Excel exports to CSV files for the PSAR scanner

USAGE:
1. Download Excel files from IBD website
2. Save them in the same folder as this script
3. Run: python3 ibd_converter.py
4. The CSV files will be created automatically!

Supports:
- IBD 50
- IBD Big Cap 20
- IPO Leaders
- Stock Spotlight
- IBD Sector Leaders
"""

import pandas as pd
import os
from datetime import datetime

def extract_tickers_from_ibd_excel(file_path):
    """Extract ticker symbols from IBD Excel format"""
    try:
        # Read without header first
        df = pd.read_excel(file_path, header=None)
        
        # Find the row with 'Symbol' header
        symbol_row = None
        for idx, row in df.iterrows():
            if any('Symbol' in str(val) for val in row if val):
                symbol_row = idx
                break
        
        if symbol_row is None:
            print(f"  ⚠ Could not find 'Symbol' column in {file_path}")
            return []
        
        # Read again with correct header
        df = pd.read_excel(file_path, header=symbol_row)
        
        # Get the Symbol column
        if 'Symbol' in df.columns:
            tickers = df['Symbol'].dropna().tolist()
            # Clean up - remove any non-ticker values
            tickers = [str(t).strip().upper() for t in tickers 
                      if str(t).strip() and len(str(t).strip()) <= 5 
                      and str(t).strip().replace('-', '').isalpha()]
            return tickers
        
        print(f"  ⚠ No 'Symbol' column found in {file_path}")
        return []
        
    except Exception as e:
        print(f"  ⚠ Error reading {file_path}: {e}")
        return []

def convert_ibd_files():
    """Convert all IBD Excel files to CSV format"""
    
    print("="*80)
    print("IBD EXCEL TO CSV CONVERTER")
    print(f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*80)
    print()
    
    # Define file mappings
    file_mappings = {
        'IBD 50': {
            'input_patterns': ['IBD_50*.xlsx', 'ibd_50*.xlsx', 'IBD50*.xlsx', 'IBD 50*.xlsx'],
            'output': 'ibd_50.csv'
        },
        'IBD Big Cap 20': {
            'input_patterns': ['IBD_Big_Cap_20*.xlsx', 'ibd_big_cap*.xlsx', 'BigCap*.xlsx', 'IBD Big Cap 20*.xlsx', 'IBD Big Cap*.xlsx'],
            'output': 'ibd_big_cap_20.csv'
        },
        'IPO Leaders': {
            'input_patterns': ['IPO_Leaders*.xlsx', 'ipo_leaders*.xlsx', 'IPOLeaders*.xlsx', 'IPO Leaders*.xlsx'],
            'output': 'ibd_ipo_leaders.csv'
        },
        'Stock Spotlight': {
            'input_patterns': ['Stock_Spotlight*.xlsx', 'stock_spotlight*.xlsx', 'Stock Spotlight*.xlsx'],
            'output': 'ibd_stock_spotlight.csv'
        },
        'Sector Leaders': {
            'input_patterns': ['IBD_Sector_Leaders*.xlsx', 'sector_leaders*.xlsx', 'IBD Sector Leaders*.xlsx'],
            'output': 'ibd_sector_leaders.csv'
        }
    }
    
    converted_files = []
    
    for list_name, config in file_mappings.items():
        print(f"Looking for {list_name}...")
        
        # Try to find matching file
        found_file = None
        for pattern in config['input_patterns']:
            import glob
            matches = glob.glob(pattern)
            if matches:
                found_file = matches[0]
                break
        
        if found_file:
            print(f"  ✓ Found: {found_file}")
            tickers = extract_tickers_from_ibd_excel(found_file)
            
            if tickers:
                # Create CSV
                df = pd.DataFrame({'Ticker': tickers})
                df.to_csv(config['output'], index=False)
                print(f"  ✓ Created {config['output']} with {len(tickers)} tickers")
                converted_files.append((list_name, config['output'], len(tickers)))
            else:
                print(f"  ⚠ No tickers found in {found_file}")
        else:
            print(f"  - Not found (skipping)")
    
    print()
    print("="*80)
    print("CONVERSION COMPLETE")
    print("="*80)
    
    if converted_files:
        print("\nConverted files:")
        for name, output, count in converted_files:
            print(f"  ✓ {name}: {output} ({count} stocks)")
        
        print()
        print("You can now run the PSAR scanner and it will automatically use these files!")
        print("Command: python3 psar_scanner_final.py")
    else:
        print("\nNo files were converted.")
        print("\nMake sure your IBD Excel files are in the current directory.")
        print("Expected filenames:")
        for list_name, config in file_mappings.items():
            print(f"  - {list_name}: {config['input_patterns'][0]}")
    
    print()

if __name__ == "__main__":
    convert_ibd_files()
