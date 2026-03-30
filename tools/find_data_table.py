import sys
import os
import pandas as pd
import re

KEYWORDS = {
    'state': ['state','states','st','province','region'],
    'date': ['date','draw_date','drawing_date','drawdate','date_drawn','day'],
    'number': ['number','numbers','draw','drawing','result','results','winning_number','winning_numbers','digit','digits']
}

def score_columns(cols):
    cols_l = [str(c).strip().lower() for c in cols]
    score = 0
    for k, variants in KEYWORDS.items():
        if any(v in cols_l for v in variants):
            score += 1
    return score

def try_find(path):
    xl = pd.ExcelFile(path)
    candidates = []
    for sheet in xl.sheet_names:
        try:
            # try headers 0..9
            for h in range(0, 10):
                try:
                    df = pd.read_excel(path, sheet_name=sheet, header=h)
                except Exception:
                    continue
                sc = score_columns(df.columns)
                # also check if any column contains at least some state-like values
                sample = df.head(20).astype(str)
                state_like = sample.apply(lambda col: col.str.match(r'^[A-Z]{2}$').any())
                date_like = sample.apply(lambda col: pd.to_datetime(col, errors='coerce').notnull().any())
                num_like = sample.apply(lambda col: col.str.replace(r'[^0-9]', '', regex=True).str.len().gt(0).any())
                heur = int(state_like.any()) + int(date_like.any()) + int(num_like.any())
                total_score = sc + heur
                candidates.append((sheet, h, total_score, list(df.columns)[:8]))
        except Exception:
            continue
    # sort candidates
    candidates.sort(key=lambda x: x[2], reverse=True)
    return candidates

def main():
    if len(sys.argv) < 2:
        print('Usage: find_data_table.py <excel-file>')
        return
    path = sys.argv[1]
    if not os.path.exists(path):
        print('File not found:', path)
        return
    c = try_find(path)
    if not c:
        print('No candidate sheets found')
        return
    print('Top candidates (sheet, header_row, score, sample columns):')
    for item in c[:10]:
        print(item)

if __name__ == "__main__":
    main()
