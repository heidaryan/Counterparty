import pandas as pd
import itertools
from multiprocessing import Pool, cpu_count
from dask import delayed, compute
from tqdm import tqdm
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

TOLERANCE = 1e-3
START_COMB_SIZE = 3
MAX_FINAL_COMB_SIZE = 8  # محدودیت نهایی

@delayed
def process_voucher_basic(group):
    debtors = group[group['DebtorAmount'] > 0].copy()
    creditors = group[group['CreditorAmount'] > 0].copy()

    group = group.copy()
    group['RelationType'] = None
    group['MatchID'] = None

    n_d, n_c = len(debtors), len(creditors)

    if n_d == 1 and n_c == 1:
        relation = "1-1"
        d = debtors.iloc[0]
        c = creditors.iloc[0]
        if abs(d['DebtorAmount'] - c['CreditorAmount']) < TOLERANCE:
            group.loc[group['RowID'] == d['RowID'], 'MatchID'] = c['RowID']
            group.loc[group['RowID'] == c['RowID'], 'MatchID'] = d['RowID']

    elif n_d == 1 and n_c > 1:
        relation = "1-چ"
        d = debtors.iloc[0]
        ids = creditors['RowID'].astype(str).tolist()
        group.loc[group['RowID'] == d['RowID'], 'MatchID'] = '-'.join(ids)
        for _, c in creditors.iterrows():
            group.loc[group['RowID'] == c['RowID'], 'MatchID'] = str(d['RowID'])

    elif n_d > 1 and n_c == 1:
        relation = "چ-1"
        c = creditors.iloc[0]
        ids = debtors['RowID'].astype(str).tolist()
        group.loc[group['RowID'] == c['RowID'], 'MatchID'] = '-'.join(ids)
        for _, d in debtors.iterrows():
            group.loc[group['RowID'] == d['RowID'], 'MatchID'] = str(c['RowID'])

    else:
        relation = "چ-چ"
        matched_d = set()
        matched_c = set()
        for i_d, d in debtors.iterrows():
            if i_d in matched_d:
                continue
            for i_c, c in creditors.iterrows():
                if i_c in matched_c:
                    continue
                if abs(d['DebtorAmount'] - c['CreditorAmount']) < TOLERANCE:
                    group.loc[group['RowID'] == d['RowID'], 'MatchID'] = str(c['RowID'])
                    group.loc[group['RowID'] == c['RowID'], 'MatchID'] = str(d['RowID'])
                    matched_d.add(i_d)
                    matched_c.add(i_c)
                    break

    group['RelationType'] = relation
    return group

def process_voucher_advanced(voucher_df, comb_size):
    debtors = voucher_df[voucher_df['NetAmount'] > 0].copy()
    creditors = voucher_df[voucher_df['NetAmount'] < 0].copy()
    matched_rows = []

    for idx_c, row_c in creditors.iterrows():
        target = abs(row_c['NetAmount'])

        for idx_d, row_d in debtors.iterrows():
            if abs(row_d['NetAmount'] - target) < TOLERANCE:
                matched_rows.extend([row_c.to_dict() | {'RelationType': 'چ-چ', 'MatchID': row_d['RowID']},
                                     row_d.to_dict() | {'RelationType': 'چ-چ', 'MatchID': row_c['RowID']}])
                debtors = debtors.drop(idx_d)
                break
        else:
            for r in range(2, comb_size + 1):
                for combo in itertools.combinations(debtors.iterrows(), r):
                    combo_idxs, combo_rows = zip(*combo)
                    combo_sum = sum(row['NetAmount'] for row in combo_rows)
                    if abs(combo_sum - target) < TOLERANCE:
                        for row_d in combo_rows:
                            matched_rows.append(row_d.to_dict() | {'RelationType': 'چ-چ', 'MatchID': row_c['RowID']})
                        matched_rows.append(row_c.to_dict() | {
                            'RelationType': 'چ-چ',
                            'MatchID': ','.join(str(r['RowID']) for r in combo_rows)
                        })
                        debtors = debtors.drop([r.name for r in combo_rows])
                        break
                else:
                    continue
                break
    return matched_rows

def run_with_progress(func, data_list, comb_size):
    results = []
    args = [(df, comb_size) for df in data_list]
    with Pool(cpu_count()) as pool:
        for result in tqdm(pool.starmap(func, args), total=len(data_list), desc=f"تطبیق پیشرفته ترکیب حداکثر {comb_size}..."):
            results.append(result)
    return results

if __name__ == "__main__":
    Tk().withdraw()
    file_path = askopenfilename(title="انتخاب فایل اکسل ورودی", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not file_path:
        print("❌ هیچ فایلی انتخاب نشد.")
        exit()

    df = pd.read_excel(file_path)
    needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow']
    for col in needed_cols:
        if col not in df.columns:
            print(f"❌ ستون {col} در فایل اکسل وجود ندارد.")
            exit()

    df = df[needed_cols].copy()
    df['RowID'] = df.index + 1
    df['MatchID'] = None
    df['RelationType'] = None

    print("🔹 در حال اجرای تطبیق سریع اولیه...")
    groups = [g for _, g in df.groupby('VoucherNumber')]
    results = [process_voucher_basic(g) for g in groups]
    final_result = compute(*results)
    df = pd.concat(final_result)

    df['DebtorAmount'] = df['DebtorAmount'].fillna(0)
    df['CreditorAmount'] = df['CreditorAmount'].fillna(0)
    df['NetAmount'] = df['DebtorAmount'] - df['CreditorAmount']

    current_comb_size = START_COMB_SIZE
    matched_rows = df[df['MatchID'].notnull()].copy()
    unmatched_df = df[df['MatchID'].isnull()].copy()

    while not unmatched_df.empty and current_comb_size <= MAX_FINAL_COMB_SIZE:
        print(f"\n🔹 در حال اجرای تطبیق پیشرفته با ترکیب حداکثر {current_comb_size} ...")
        groups_unmatched = [g for _, g in unmatched_df.groupby('VoucherNumber') if len(g) >= current_comb_size]

        results = run_with_progress(process_voucher_advanced, groups_unmatched, current_comb_size)
        flat_matched = [item for sublist in results for item in sublist]
        df_new_matches = pd.DataFrame(flat_matched)

        if df_new_matches.empty:
            current_comb_size += 1
            continue

        matched_ids = df_new_matches['RowID'].unique()
        matched_rows = pd.concat([matched_rows, df_new_matches], ignore_index=True)
        unmatched_df = unmatched_df[~unmatched_df['RowID'].isin(matched_ids)]

        print(f"✅ تعداد ردیف‌های تطبیق‌یافته تا کنون: {len(matched_rows)}")

        if current_comb_size * 2 <= MAX_FINAL_COMB_SIZE:
            filter_size = current_comb_size + 1
            unmatched_df = unmatched_df.groupby('VoucherNumber').filter(lambda g: len(g) != filter_size)

        current_comb_size += 1

    df_final = pd.concat([matched_rows, unmatched_df], ignore_index=True)
    df_final = df_final.sort_values(by='RowID').reset_index(drop=True)
    df_final['RowID'] = range(1, len(df_final) + 1)

    output_path = asksaveasfilename(defaultextension=".xlsx", title="ذخیره فایل خروجی", filetypes=[("Excel Files", "*.xlsx")])
    if output_path:
        df_final.to_excel(output_path, index=False)
        print(f"\n✅ فایل خروجی با موفقیت ذخیره شد: {output_path}")
    else:
        print("⚠ ذخیره فایل انجام نشد.")
