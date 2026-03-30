import sys
import os
import pandas as pd
import numpy as np
import re

def load_file(path):
    xl = pd.ExcelFile(path)
    sheets = xl.sheet_names
    if len(sheets) == 1:
        df = pd.read_excel(path, sheet_name=0)
    else:
        dfs = []
        for s in sheets:
            temp = pd.read_excel(path, sheet_name=s)
            temp['Source_Sheet'] = s
            dfs.append(temp)
        df = pd.concat(dfs, ignore_index=True)
    return df

def main():
    if len(sys.argv) < 2:
        print('Usage: inspect_uni.py <path>')
        return
    path = sys.argv[1]
    if not os.path.exists(path):
        print('File not found:', path)
        return

    df = load_file(path)
    df.columns = [str(c).strip().lower().replace(' ', '_') for c in df.columns]

    print('\nLoaded shape:', df.shape)
    print('\nColumns:', df.columns.tolist())

    # Try to find state column
    state_cols = [c for c in df.columns if c in ['state','states','st','province','region']]
    state_col = state_cols[0] if state_cols else df.columns[0]
    print('\nUsing state column:', state_col)

    # Normalize
    def normalize_state(s):
        if not isinstance(s, str):
            return 'Unknown'
        s2 = s.strip().upper()
        s2 = re.sub(r"\s+", " ", s2)
        return s2

    df['state_raw'] = df[state_col].astype(str)
    df['state_norm'] = df['state_raw'].apply(normalize_state)

    unique = df['state_norm'].value_counts()
    print('\nUnique state values (top 30):')
    print(unique.head(30).to_string())

    print('\nSample rows:')
    print(df[['state_raw','state_norm']].head(20).to_string(index=False))
    # Also print raw first sheet rows (no header) for inspection
    try:
        raw = pd.read_excel(path, sheet_name=0, header=None)
        print('\nRaw first sheet (first 12 rows):')
        with pd.option_context('display.max_rows', 20, 'display.max_columns', 20):
            print(raw.head(12).to_string(index=False, header=False))
    except Exception as e:
        print('Failed to read raw sheet:', e)

    # Attempt to find a dense block of data in the first sheet
    try:
        raw_full = pd.read_excel(path, sheet_name=0, header=None)
        # Count non-null per row
        nn = raw_full.notnull().sum(axis=1)
        # Candidate rows with >=3 non-null cells
        candidates = nn[nn >= 3]
        if not candidates.empty:
            start = candidates.index[0]
            end = candidates.index[-1]
            block = raw_full.iloc[start:end+1, :].head(50)
            print(f"\nDetected dense block rows {start}..{end} (preview up to 50 rows):")
            with pd.option_context('display.max_rows', 50, 'display.max_columns', 20):
                print(block.to_string(index=True, header=False))
        else:
            print('\nNo dense data block detected on first sheet (rows with >=3 non-nulls).')
    except Exception as e:
        print('Failed dense-block detection:', e)

if __name__ == '__main__':
    main()
