import pandas as pd
import itertools
from multiprocessing import Pool, cpu_count
from tqdm import tqdm
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

TOLERANCE = 1e-3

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

def process_voucher_advanced(group, max_comb_size):
    group = group.copy()
    group['NetAmount'] = group['DebtorAmount'] - group['CreditorAmount']
    debtors = group[group['NetAmount'] > 0].copy()
    creditors = group[group['NetAmount'] < 0].copy()
    matched_rows = []

    for idx_c, row_c in creditors.iterrows():
        target = abs(row_c['NetAmount'])

        for idx_d, row_d in debtors.iterrows():
            if abs(row_d['NetAmount'] - target) < TOLERANCE:
                matched_rows.extend([
                    {**row_c.to_dict(), 'RelationType': 'چ-چ', 'MatchID': row_d['RowID']},
                    {**row_d.to_dict(), 'RelationType': 'چ-چ', 'MatchID': row_c['RowID']}
                ])
                debtors = debtors.drop(idx_d)
                break
        else:
            for r in range(2, min(max_comb_size + 1, len(debtors) + 1)):
                for combo in itertools.combinations(debtors.iterrows(), r):
                    combo_idxs, combo_rows = zip(*combo)
                    combo_sum = sum(row['NetAmount'] for row in combo_rows)

                    if abs(combo_sum - target) < TOLERANCE:
                        for row_d in combo_rows:
                            matched_rows.append({
                                **row_d.to_dict(),
                                'RelationType': 'چ-چ',
                                'MatchID': row_c['RowID']
                            })

                        matched_rows.append({
                            **row_c.to_dict(),
                            'RelationType': 'چ-چ',
                            'MatchID': ','.join(str(r['RowID']) for r in combo_rows)
                        })
                        debtors = debtors.drop([r.name for r in combo_rows])
                        break
                else:
                    continue
                break
    return matched_rows

def run_with_progress(data_list, func, max_comb_size):
    args = [(group, max_comb_size) for group in data_list]
    with Pool(cpu_count()) as pool:
        results = list(tqdm(pool.starmap(func, args), total=len(data_list), desc=f"ترکیب حداکثر {max_comb_size}"))
    return results

if __name__ == "__main__":
    Tk().withdraw()
    file_path = askopenfilename(title="انتخاب فایل اکسل ورودی", filetypes=[("Excel files", "*.xlsx")])
    if not file_path:
        print("❌ هیچ فایلی انتخاب نشد.")
        exit()

    df = pd.read_excel(file_path)
    needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow']
    if not all(col in df.columns for col in needed_cols):
        print("❌ فایل اکسل باید شامل ستون‌های موردنیاز باشد.")
        exit()

    df = df[needed_cols].copy()
    df['RowID'] = df.index + 1

    # تطبیق اولیه
    grouped = [g for _, g in df.groupby('VoucherNumber')]
    print("🔹 در حال تطبیق اولیه...")
    basic_results = [process_voucher_basic(g) for g in grouped]
    df_basic = pd.concat(basic_results)
    df_basic['MatchID'] = df_basic['MatchID'].astype('object')
    df_basic['NetAmount'] = df_basic['DebtorAmount'] - df_basic['CreditorAmount']

    matched_df = df_basic[df_basic['MatchID'].notnull()].copy()
    unmatched_df = df_basic[df_basic['MatchID'].isnull()].copy()

    print(f"✅ ردیف‌های تطبیق‌یافته اولیه: {len(matched_df)}")
    print(f"❌ ردیف‌های باقی‌مانده: {len(unmatched_df)}")

    max_comb = 2
    max_limit = 8
    while not unmatched_df.empty and max_comb <= max_limit:
        print(f"\n🔹 در حال اجرای تطبیق پیشرفته با ترکیب حداکثر {max_comb} ...")
        groups_to_check = [g for _, g in unmatched_df.groupby('VoucherNumber') if len(g) <= max_comb + 1]

        if not groups_to_check:
            print("⚠ هیچ گروهی برای این ترکیب پیدا نشد.")
            max_comb += 1
            continue

        matched_groups = run_with_progress(groups_to_check, process_voucher_advanced, max_comb)
        flat = [item for sublist in matched_groups for item in sublist]
        df_new_matched = pd.DataFrame(flat)

        if df_new_matched.empty:
            print("❌ در این مرحله تطبیقی انجام نشد.")
            max_comb += 1
            continue

        matched_ids = df_new_matched['RowID'].unique()
        matched_df = pd.concat([matched_df, df_new_matched], ignore_index=True)
        unmatched_df = unmatched_df[~unmatched_df['RowID'].isin(matched_ids)]
        print(f"✅ تعداد ردیف‌های تطبیق‌یافته تا کنون: {len(matched_df)}")
        max_comb += 1

    # مرتب‌سازی و شماره‌دهی نهایی
    matched_df = matched_df.sort_values(by='RowID').reset_index(drop=True)
    matched_df['RowID'] = range(1, len(matched_df) + 1)

    # ذخیره فایل خروجی
    save_path = asksaveasfilename(defaultextension=".xlsx", title="ذخیره فایل نهایی", filetypes=[("Excel files", "*.xlsx")])
    if save_path:
        matched_df.to_excel(save_path, index=False)
        print(f"✅ فایل تطبیق‌یافته ذخیره شد: {save_path}")
    else:
        print("⚠ ذخیره انجام نشد.")

    # ذخیره unmatched
    if not unmatched_df.empty:
        unmatched_path = asksaveasfilename(defaultextension=".xlsx", title="ذخیره ردیف‌های بدون تطبیق", filetypes=[("Excel files", "*.xlsx")])
        if unmatched_path:
            unmatched_df.to_excel(unmatched_path, index=False)
            print(f"❗ فایل ردیف‌های باقی‌مانده ذخیره شد: {unmatched_path}")
