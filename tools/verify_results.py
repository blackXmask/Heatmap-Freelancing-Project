import sys
import os
import pandas as pd
import numpy as np
import re
from datetime import datetime

STATE_NAME_MAP = {
    'ALABAMA':'AL','ALASKA':'AK','ARIZONA':'AZ','ARKANSAS':'AR','CALIFORNIA':'CA','COLORADO':'CO',
    'CONNECTICUT':'CT','DELAWARE':'DE','FLORIDA':'FL','GEORGIA':'GA','HAWAII':'HI','IDAHO':'ID',
    'ILLINOIS':'IL','INDIANA':'IN','IOWA':'IA','KANSAS':'KS','KENTUCKY':'KY','LOUISIANA':'LA',
    'MAINE':'ME','MARYLAND':'MD','MASSACHUSETTS':'MA','MICHIGAN':'MI','MINNESOTA':'MN','MISSISSIPPI':'MS',
    'MISSOURI':'MO','MONTANA':'MT','NEBRASKA':'NE','NEVADA':'NV','NEW HAMPSHIRE':'NH','NEW JERSEY':'NJ',
    'NEW MEXICO':'NM','NEW YORK':'NY','NORTH CAROLINA':'NC','NORTH DAKOTA':'ND','OHIO':'OH','OKLAHOMA':'OK',
    'OREGON':'OR','PENNSYLVANIA':'PA','RHODE ISLAND':'RI','SOUTH CAROLINA':'SC','SOUTH DAKOTA':'SD',
    'TENNESSEE':'TN','TEXAS':'TX','UTAH':'UT','VERMONT':'VT','VIRGINIA':'VA','WASHINGTON':'WA',
    'WEST VIRGINIA':'WV','WISCONSIN':'WI','WYOMING':'WY','DISTRICT OF COLUMBIA':'DC','PUERTO RICO':'PR',
    'VIRGIN ISLANDS':'VI','GUAM':'GU','AMERICAN SAMOA':'AS','NORTHERN MARIANA ISLANDS':'MP'
}

def normalize_state(s, state_coords_keys=None):
    if not isinstance(s, str):
        return 'Unknown'
    s2 = s.strip().upper()
    if len(s2) == 2 and state_coords_keys and s2 in state_coords_keys:
        return s2
    if s2 in STATE_NAME_MAP:
        return STATE_NAME_MAP[s2]
    s3 = re.sub(r"[^A-Z ]", "", s2).replace('STATE OF ', '').replace('STATE ', '').strip()
    if s3 in STATE_NAME_MAP:
        return STATE_NAME_MAP[s3]
    return s2

def detect_columns(cols):
    cols = [c.lower() for c in cols]
    state_col = None
    date_col = None
    number_col = None
    payout_col = None
    for c in cols:
        if c in ['state','states','st','province','region'] and not state_col:
            state_col = c
        if c in ['date','draw_date','drawing_date','drawdate','date_drawn','day'] and not date_col:
            date_col = c
        if c in ['number','numbers','draw','drawing','result','results','winning_number','winning_numbers','digit','digits'] and not number_col:
            number_col = c
        if c in ['payout','prize','amount','jackpot','winnings','top_prize'] and not payout_col:
            payout_col = c
    return state_col, date_col, number_col, payout_col

def preprocess(df):
    df = df.copy()
    df.columns = [str(c).strip().lower().replace(' ', '_') for c in df.columns]
    state_col, date_col, number_col, payout_col = detect_columns(df.columns)
    if state_col is None:
        state_col = df.columns[0]
    df['state_orig'] = df[state_col].astype(str)
    df['state'] = df['state_orig'].apply(lambda s: normalize_state(s))

    if number_col is None:
        # fallback to first numeric or first column
        numeric_cols = df.select_dtypes(include=[np.number]).columns
        if len(numeric_cols) > 0:
            df['number'] = df[numeric_cols[0]].astype(str)
        else:
            df['number'] = df.iloc[:,0].astype(str)
    else:
        df['number'] = df[number_col].astype(str)
    df['number'] = df['number'].str.replace(r'[^0-9]', '', regex=True)
    df['number_length'] = df['number'].str.len()

    if date_col is None:
        df['date'] = pd.Timestamp(datetime.now())
    else:
        try:
            df['date'] = pd.to_datetime(df[date_col], errors='coerce')
        except Exception:
            df['date'] = pd.to_datetime(df[date_col].astype(str), errors='coerce')
        df['date'] = df['date'].fillna(pd.Timestamp(datetime.now()))

    if payout_col and payout_col in df.columns:
        try:
            df['payout'] = pd.to_numeric(df[payout_col], errors='coerce')
        except Exception:
            df['payout'] = pd.Series([np.nan]*len(df))
    else:
        df['payout'] = np.nan

    return df

def compute_metrics(df):
    metrics = {}
    today = pd.Timestamp(datetime.now())
    for state in df['state'].unique():
        sd = df[df['state'] == state]
        count = len(sd)
        last = sd['date'].max()
        days_since = (today - last).days if pd.notnull(last) else None
        avg_payout = sd['payout'].mean() if 'payout' in sd else None
        avg_len = sd['number_length'].mean()
        metrics[state] = {'count': int(count), 'last_date': str(last.date()) if pd.notnull(last) else 'N/A', 'days_since': days_since, 'avg_payout': float(avg_payout) if pd.notnull(avg_payout) else None, 'avg_len': float(avg_len) if pd.notnull(avg_len) else None}
    return metrics

def main():
    if len(sys.argv) < 2:
        print('Usage: verify_results.py <data-file>')
        return
    path = sys.argv[1]
    if not os.path.exists(path):
        print('File not found:', path)
        return

    if path.lower().endswith('.csv'):
        df = pd.read_csv(path)
    else:
        # try excel
        try:
            xl = pd.ExcelFile(path)
            # try to find first sheet with meaningful headers
            df = None
            for s in xl.sheet_names:
                temp = pd.read_excel(path, sheet_name=s)
                cols = [str(c).strip().lower().replace(' ', '_') for c in temp.columns]
                if any(c in cols for c in ['state','states','st','date','draw_date','number','numbers']):
                    df = temp
                    break
            if df is None:
                # fallback to first sheet raw
                df = pd.read_excel(path, sheet_name=0, header=None)
        except Exception as e:
            print('Failed to read file:', e)
            return

    dfp = preprocess(df)
    metrics = compute_metrics(dfp)

    print('\nTotal rows after preprocess:', len(dfp))
    print('\nTop 10 states by count:')
    sorted_states = sorted(metrics.items(), key=lambda kv: kv[1]['count'], reverse=True)
    for st, v in sorted_states[:20]:
        print(f"{st}: count={v['count']}, last_date={v['last_date']}, days_since={v['days_since']}, avg_len={v['avg_len']}")

    unmatched = [s for s in dfp['state'].unique() if s not in STATE_NAME_MAP.values() and len(s)!=2]
    print('\nUnrecognized state values (examples):', unmatched[:10])

    print('\nSample processed rows:')
    print(dfp[['state_orig','state','number','number_length','date']].head(10).to_string(index=False))

if __name__ == '__main__':
    main()
