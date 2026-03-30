#!/usr/bin/env python3
import sys
import os
import pandas as pd
import subprocess

def main():
    path = sys.argv[1] if len(sys.argv) > 1 else 'data/uni.xlsm'
    sheet = sys.argv[2] if len(sys.argv) > 2 else 'Master Universe Stars - Macros'
    # Excel range C2:K47 -> usecols 'C:K', header row at 2 (index 1), rows 2..47
    usecols = 'C:K'
    header = 1  # 0-based index: header=1 reads second row as header

    if not os.path.exists(path):
        print('File not found:', path)
        return

    try:
        df = pd.read_excel(path, sheet_name=sheet, usecols=usecols, header=header)
    except Exception as e:
        print('Failed to read range from sheet:', e)
        return

    # Keep only first 46 rows (rows 2..47 inclusive correspond to header + 45 data rows)
    df = df.iloc[:46]

    out_dir = os.path.join(os.path.dirname(__file__), '..', 'data')
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.abspath(os.path.join(out_dir, 'extracted_uni.csv'))
    df.to_csv(out_path, index=False)
    print('Wrote extracted CSV to', out_path)

    # Run verify_results.py on the extracted CSV
    verifier = os.path.join(os.path.dirname(__file__), 'verify_results.py')
    if os.path.exists(verifier):
        subprocess.check_call([sys.executable, verifier, out_path])
    else:
        print('Verifier not found at', verifier)

if __name__ == '__main__':
    main()
