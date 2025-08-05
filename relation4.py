import pandas as pd
import itertools
from multiprocessing import Pool, cpu_count
from dask import delayed, compute
from tqdm import tqdm
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

TOLERANCE = 1e-3
MAX_COMB_SIZE = 2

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

def process_voucher_advanced(voucher_df):
    debtors = voucher_df[voucher_df['NetAmount'] > 0].copy()
    creditors = voucher_df[voucher_df['NetAmount'] < 0].copy()
    matched_rows = []

    for idx_c, row_c in creditors.iterrows():
        target = abs(row_c['NetAmount'])

        for idx_d, row_d in debtors.iterrows():
            if abs(row_d['NetAmount'] - target) < TOLERANCE:
                matched_rows.append({
                    'VoucherNumber': row_c['VoucherNumber'],
                    'CreditorAmount': row_c['CreditorAmount'],
                    'DebtorAmount': row_d['DebtorAmount'],
                    'DescriptionRow': row_c['DescriptionRow'],
                    'RowID': row_c['RowID'],
                    'RelationType': 'چ-چ',
                    'MatchID': row_d['RowID']
                })
                matched_rows.append({
                    'VoucherNumber': row_d['VoucherNumber'],
                    'CreditorAmount': row_d['CreditorAmount'],
                    'DebtorAmount': row_d['DebtorAmount'],
                    'DescriptionRow': row_d['DescriptionRow'],
                    'RowID': row_d['RowID'],
                    'RelationType': 'چ-چ',
                    'MatchID': row_c['RowID']
                })
                debtors = debtors.drop(idx_d)
                break
        else:
            for r in range(2, min(MAX_COMB_SIZE + 1, len(debtors) + 1)):
                for combo in itertools.combinations(debtors.iterrows(), r):
                    combo_idxs, combo_rows = zip(*combo)
                    combo_sum = sum(row['NetAmount'] for row in combo_rows)

                    if abs(combo_sum - target) < TOLERANCE:
                        for row_d in combo_rows:
                            matched_rows.append({
                                'VoucherNumber': row_d['VoucherNumber'],
                                'CreditorAmount': row_d['CreditorAmount'],
                                'DebtorAmount': row_d['DebtorAmount'],
                                'DescriptionRow': row_d['DescriptionRow'],
                                'RowID': row_d['RowID'],
                                'RelationType': 'چ-چ',
                                'MatchID': row_c['RowID']
                            })

                        matched_rows.append({
                            'VoucherNumber': row_c['VoucherNumber'],
                            'CreditorAmount': row_c['CreditorAmount'],
                            'DebtorAmount': row_c['DebtorAmount'],
                            'DescriptionRow': row_c['DescriptionRow'],
                            'RowID': row_c['RowID'],
                            'RelationType': 'چ-چ',
                            'MatchID': ','.join(str(r['RowID']) for r in combo_rows)
                        })
                        debtors = debtors.drop([r.name for r in combo_rows])
                        break
                else:
                    continue
                break

    return matched_rows

def run_with_progress(func, data_list):
    results = []
    with Pool(cpu_count()) as pool:
        for result in tqdm(pool.imap_unordered(func, data_list), total=len(data_list), desc="در حال تطبیق پیشرفته..."):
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

    print("🔹 در حال اجرای تطبیق سریع اولیه...")
    groups = [g for _, g in df.groupby('VoucherNumber')]
    results = [process_voucher_basic(g) for g in groups]
    final_result = compute(*results)
    df_basic = pd.concat(final_result)

    df_basic['MatchID'] = df_basic['MatchID'].astype('object')
    df_basic['DebtorAmount'] = df_basic['DebtorAmount'].fillna(0)
    df_basic['CreditorAmount'] = df_basic['CreditorAmount'].fillna(0)
    df_basic['NetAmount'] = df_basic['DebtorAmount'] - df_basic['CreditorAmount']

    df_null_match = df_basic[df_basic['MatchID'].isnull()]

    if not df_null_match.empty:
        print(f"🔹 {len(df_null_match)} ردیف با MatchID خالی پیدا شد، در حال اجرای تطبیق پیشرفته...")
        groups_remaining = [g for _, g in df_null_match.groupby('VoucherNumber')]
        advanced_matches = run_with_progress(process_voucher_advanced, groups_remaining)
        flat_advanced = [item for sublist in advanced_matches for item in sublist]
        df_advanced = pd.DataFrame(flat_advanced)

        df_matched_initial = df_basic[df_basic['MatchID'].notnull()]
        df_final = pd.concat([df_matched_initial, df_advanced], ignore_index=True)

    else:
        print("🔹 همه ردیف‌ها در مرحله اول تطبیق داده شدند.")
        df_final = df_basic.copy()

    # مرتب‌سازی نهایی بر اساس MatchID به صورت صعودی
    # توجه: چون MatchID ممکن است رشته‌های ترکیبی ("1-2") داشته باشد، برای مرتب‌سازی دقیق تبدیل به رشته نهایی شد.
    df_final['MatchID_str'] = df_final['MatchID'].astype(str)
    df_final = df_final.sort_values(by='MatchID_str').drop(columns=['MatchID_str']).reset_index(drop=True)

    output_path = asksaveasfilename(defaultextension=".xlsx", title="ذخیره خروجی", filetypes=[("Excel Files", "*.xlsx")])
    if output_path:
        df_final.to_excel(output_path, index=False)
        print(f"✅ فایل خروجی با موفقیت در مسیر زیر ذخیره شد:\n{output_path}")
    else:
        print("⚠ ذخیره فایل انجام نشد.")
