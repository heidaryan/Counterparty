import pandas as pd
import numpy as np
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename
from tqdm import tqdm
import itertools
from math import comb

TOLERANCE = 1e-3
MAX_N = 20
MAX_COMBINATIONS = 5000

# -------------------- الگوریتم سریع‌شده 1-1 --------------------
def match_1_1_fast(group):
    group = group.copy()
    group['MatchID'] = None
    group['RelationType'] = None
    d = group[group['DebtorAmount'] > 0]
    c = group[group['CreditorAmount'] > 0]

    for i, d_row in d.iterrows():
        diffs = np.abs(c['CreditorAmount'].values - d_row['DebtorAmount'])
        match_idx = np.argmin(diffs)
        if diffs[match_idx] < TOLERANCE:
            c_index = c.index[match_idx]
            group.at[i, 'MatchID'] = str(group.at[c_index, 'RowID'])
            group.at[c_index, 'MatchID'] = str(d_row['RowID'])
            group.loc[[i, c_index], 'RelationType'] = '1-1'
            break
    return group[group['MatchID'].notnull()], group[group['MatchID'].isnull()]

# -------------------- الگوریتم‌های ترکیبی --------------------
def match_1_n(group, n):
    group = group.copy()
    group['MatchID'] = None
    group['RelationType'] = None

    d = group[group['DebtorAmount'] > 0]
    c = group[group['CreditorAmount'] > 0]
    if len(d) == 1 and len(c) >= n:
        if comb(len(c), n) > MAX_COMBINATIONS:
            return group[[]], group
        for combo in itertools.combinations(c.index, n):
            selected = c.loc[list(combo)]
            if abs(d.iloc[0]['DebtorAmount'] - selected['CreditorAmount'].sum()) < TOLERANCE:
                row_ids = group.loc[list(combo), 'RowID'].astype(str).tolist()
                group.at[d.index[0], 'MatchID'] = '-'.join(row_ids)
                for idx in combo:
                    group.at[idx, 'MatchID'] = str(d.iloc[0]['RowID'])
                group.loc[[d.index[0]] + list(combo), 'RelationType'] = f'1-{n}'
                return group[group['MatchID'].notnull()], group[group['MatchID'].isnull()]
    return group[[]], group

def match_n_1(group, n):
    group = group.copy()
    group['MatchID'] = None
    group['RelationType'] = None

    d = group[group['DebtorAmount'] > 0]
    c = group[group['CreditorAmount'] > 0]
    if len(c) == 1 and len(d) >= n:
        if comb(len(d), n) > MAX_COMBINATIONS:
            return group[[]], group
        for combo in itertools.combinations(d.index, n):
            selected = d.loc[list(combo)]
            if abs(selected['DebtorAmount'].sum() - c.iloc[0]['CreditorAmount']) < TOLERANCE:
                row_ids = group.loc[list(combo), 'RowID'].astype(str).tolist()
                group.at[c.index[0], 'MatchID'] = '-'.join(row_ids)
                for idx in combo:
                    group.at[idx, 'MatchID'] = str(c.iloc[0]['RowID'])
                group.loc[[c.index[0]] + list(combo), 'RelationType'] = f'{n}-1'
                return group[group['MatchID'].notnull()], group[group['MatchID'].isnull()]
    return group[[]], group

# -------------------- پردازش اولیه (1-1) --------------------
def process_initial_matches(df):
    matched_rows = []
    unmatched_df = df.copy()

    for _, group in tqdm(unmatched_df.groupby('VoucherNumber'), desc="🎯 اجرای فاز اول (1-1)"):
        matched, rest = match_1_1_fast(group)
        if not matched.empty:
            matched_rows.append(matched)
            unmatched_df = unmatched_df.drop(matched.index)

    final_matched = pd.concat(matched_rows) if matched_rows else pd.DataFrame(columns=df.columns)
    unmatched_df['RelationType'] = 'چ-چ'
    return final_matched, unmatched_df

# -------------------- پردازش ترکیبی (1-n و n-1) --------------------
def process_deep_matches(unmatched_df):
    final_matches = []
    filtered = unmatched_df[unmatched_df['RelationType'] == 'چ-چ'].copy()
    no_match_rounds = 0

    for n in tqdm(range(3, MAX_N + 1), desc="🔎 بررسی ترکیب‌های 1-n و n-1"):
        temp_matches = []
        for _, group in filtered.groupby('VoucherNumber'):
            matched, rest = match_1_n(group, n)
            if matched.empty:
                matched, rest = match_n_1(group, n)
            if not matched.empty:
                temp_matches.append(matched)
                filtered = filtered.drop(matched.index)

        if temp_matches:
            final_matches.append(pd.concat(temp_matches))
            no_match_rounds = 0
        else:
            no_match_rounds += 1
            if no_match_rounds >= 5:
                break

    if final_matches:
        return pd.concat(final_matches), filtered
    return pd.DataFrame(columns=unmatched_df.columns), unmatched_df

# -------------------- اجرای اصلی --------------------
if __name__ == "__main__":
    Tk().withdraw()
    file_path = askopenfilename(title="📂 انتخاب فایل اکسل", filetypes=[("Excel files", "*.xlsx")])
    if not file_path:
        print("❌ فایلی انتخاب نشد.")
        exit()

    df = pd.read_excel(file_path)
    needed = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow']
    if not all(col in df.columns for col in needed):
        print(f"❌ یکی از ستون‌های لازم پیدا نشد: {needed}")
        exit()

    df = df[needed].copy()
    df['RowID'] = df.index + 1
    df['CreditorAmount'] = df['CreditorAmount'].fillna(0)
    df['DebtorAmount'] = df['DebtorAmount'].fillna(0)

    matched_df, unmatched_df = process_initial_matches(df)
    new_matches, remaining_unmatched = process_deep_matches(unmatched_df)

    total_matched = pd.concat([matched_df, new_matches])
    total_unmatched = remaining_unmatched.copy()

    matched_file = asksaveasfilename(defaultextension=".xlsx", title="📥 ذخیره فایل تطبیق داده‌شده‌ها", filetypes=[("Excel files", "*.xlsx")])
    if matched_file:
        total_matched.to_excel(matched_file, index=False)
        print(f"✅ فایل تطبیق داده‌شده‌ها ذخیره شد: {matched_file}")

    unmatched_file = asksaveasfilename(defaultextension=".xlsx", title="📥 ذخیره فایل بدون تطبیق", filetypes=[("Excel files", "*.xlsx")])
    if unmatched_file:
        total_unmatched.to_excel(unmatched_file, index=False)
        print(f"✅ فایل بدون تطبیق ذخیره شد: {unmatched_file}")
