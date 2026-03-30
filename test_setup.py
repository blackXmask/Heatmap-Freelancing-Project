#!/usr/bin/env python3
"""
Test script to verify Lottery Heat Map application setup.
Run this before building the executable to check dependencies.
"""

import sys

def test_imports():
    """Test that all required packages are installed."""
    required = {
        'PyQt6': 'GUI framework',
        'PyQt6.QtWebEngineWidgets': 'Web view for maps',
        'pandas': 'Data processing',
        'numpy': 'Numerical operations',
        'folium': 'Map generation',
        'openpyxl': 'Excel file support',
        'xlrd': 'Legacy Excel support'
    }
    
    missing = []
    for package, purpose in required.items():
        try:
            __import__(package)
            print(f"✓ {package:30} ({purpose})")
        except ImportError:
            print(f"✗ {package:30} MISSING - {purpose}")
            missing.append(package)
    
    return len(missing) == 0

def test_data_files():
    """Test that sample data files exist."""
    import os
    
    files = [
        'data/sample/lottery_draws_sample.csv',
        'data/sample/lottery_draws_multi_sheet.xlsx',
        'data/sample/lottery_alt_format.csv'
    ]
    
    all_exist = True
    for file in files:
        if os.path.exists(file):
            size = os.path.getsize(file)
            print(f"✓ {file:50} ({size:,} bytes)")
        else:
            print(f"✗ {file:50} MISSING")
            all_exist = False
    
    return all_exist

def test_source_code():
    """Test that source code exists and is readable."""
    import os
    
    src_file = 'src/main.py'
    if os.path.exists(src_file):
        with open(src_file, 'r') as f:
            lines = len(f.readlines())
        print(f"✓ {src_file:50} ({lines:,} lines)")
        return True
    else:
        print(f"✗ {src_file:50} MISSING")
        return False

def main():
    print("=" * 60)
    print("Lottery Heat Map - Setup Verification")
    print("=" * 60)
    print()
    
    print("Checking dependencies...")
    imports_ok = test_imports()
    print()
    
    print("Checking data files...")
    data_ok = test_data_files()
    print()
    
    print("Checking source code...")
    src_ok = test_source_code()
    print()
    
    print("=" * 60)
    if imports_ok and data_ok and src_ok:
        print("✓ All checks passed! Ready to build.")
        print()
        print("To build the executable, run:")
        print("  python build.py")
        return 0
    else:
        print("✗ Some checks failed. Please fix the issues above.")
        if not imports_ok:
            print()
            print("To install missing dependencies:")
            print("  pip install -r requirements.txt")
        return 1

if __name__ == "__main__":
    sys.exit(main())