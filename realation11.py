import pandas as pd
import itertools
from multiprocessing import Pool, cpu_count
from dask import delayed, compute
from tqdm import tqdm
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

TOLERANCE = 1e-3
START_COMB_SIZE = 2  # شروع از ترکیبات دوتایی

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
    # اضافه کردن ستون‌های Name و DescriptionRow (اگر وجود داشته باشند)
    if 'Name' in group.columns:
        group['Name'] = group['Name']
    if 'DescriptionRow' in group.columns:
        group['DescriptionRow'] = group['DescriptionRow']

    return group

def match_1_n_or_n_1(groups, comb_size):
    matched_rows = []
    unmatched = []

    for group in groups:
        debtors = group[group['DebtorAmount'] > 0].copy()
        creditors = group[group['CreditorAmount'] > 0].copy()

        n_d, n_c = len(debtors), len(creditors)
        total_rows = len(group)

        zeros_d = total_rows - n_d
        zeros_c = total_rows - n_c

        cond1 = (n_d == comb_size and n_c == 1 and zeros_c == 1) or (n_c == comb_size and n_d == 1 and zeros_d == 1)

        if cond1:
            if n_d == comb_size and n_c == 1:
                # n-1
                c = creditors.iloc[0]
                ids = debtors['RowID'].astype(str).tolist()
                group.loc[group['RowID'] == c['RowID'], 'MatchID'] = '-'.join(ids)
                for _, d in debtors.iterrows():
                    group.loc[group['RowID'] == d['RowID'], 'MatchID'] = str(c['RowID'])
                group['RelationType'] = f"{n_d}-{n_c}"
                matched_rows.append(group)
            elif n_c == comb_size and n_d == 1:
                # 1-n
                d = debtors.iloc[0]
                ids = creditors['RowID'].astype(str).tolist()
                group.loc[group['RowID'] == d['RowID'], 'MatchID'] = '-'.join(ids)
                for _, c in creditors.iterrows():
                    group.loc[group['RowID'] == c['RowID'], 'MatchID'] = str(d['RowID'])
                group['RelationType'] = f"{n_d}-{n_c}"
                matched_rows.append(group)
        else:
            unmatched.append(group)

    if matched_rows:
        df_matched = pd.concat(matched_rows)
    else:
        df_matched = pd.DataFrame(columns=groups[0].columns if groups else [])

    if unmatched:
        df_unmatched = pd.concat(unmatched)
    else:
        df_unmatched = pd.DataFrame(columns=groups[0].columns if groups else [])

    return df_matched, df_unmatched

def process_voucher_advanced(voucher_df, max_comb_size):
    df = voucher_df.copy()
    debtors = df[df['NetAmount'] > 0].copy()
    creditors = df[df['NetAmount'] < 0].copy()

    matched_rows = []
    unmatched_debtors = debtors.copy()
    unmatched_creditors = creditors.copy()

    for idx_c, row_c in unmatched_creditors.iterrows():
        target = abs(row_c['NetAmount'])

        found = False
        for idx_d, row_d in unmatched_debtors.iterrows():
            if abs(row_d['NetAmount'] - target) < TOLERANCE:
                matched_rows.append(row_c.to_dict())
                matched_rows.append(row_d.to_dict())
                unmatched_debtors = unmatched_debtors.drop(idx_d)
                found = True
                break



        if found:
            continue



    for r in range(2, min(max_comb_size + 1, len(unmatched_debtors) + 1)):
        for combo in itertools.combinations(unmatched_debtors.iterrows(), r):
            combo_idxs, combo_rows = zip(*combo)
            combo_sum = sum(row['NetAmount'] for row in combo_rows)
            if abs(combo_sum - target) < TOLERANCE:
                for row_d in combo_rows:
                    matched_rows.append(row_d.to_dict())  # ✅ اینجا اصلاح شده
                    matched_rows.append(row_c.to_dict())
                    unmatched_debtors = unmatched_debtors.drop(list(combo_idxs))  # ✅ تبدیل به list برای جلوگیری از KeyError
                    found = True
                    break




    return matched_rows

# تابع wrapper برای اجرا در multiprocessing
def process_voucher_advanced_wrapper(args):
    return process_voucher_advanced(*args)

def run_with_progress(func, data_list, desc):
    results = []
    with Pool(cpu_count()) as pool:
        for result in tqdm(pool.imap_unordered(func, data_list), total=len(data_list), desc=desc):
            results.append(result)
    return results

def filter_groups_by_comb_size(df, comb_size):
    groups = []
    for vnum, group in df.groupby('VoucherNumber'):
        if len(group) == comb_size + 1:
            groups.append(group)
    return groups

def main():
    Tk().withdraw()
    file_path = askopenfilename(title="انتخاب فایل اکسل ورودی", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not file_path:
        print("❌ هیچ فایلی انتخاب نشد.")
        return

    df = pd.read_excel(file_path)
    needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow', 'Name']
    for col in needed_cols:
        if col not in df.columns:
            print(f"❌ ستون {col} در فایل اکسل وجود ندارد.")
            return

    df = df[needed_cols].copy()
    df['RowID'] = df.index + 1
    df['DebtorAmount'] = df['DebtorAmount'].fillna(0)
    df['CreditorAmount'] = df['CreditorAmount'].fillna(0)
    df['NetAmount'] = df['DebtorAmount'] - df['CreditorAmount']
    df['MatchID'] = None
    df['RelationType'] = None

    print("🔹 در حال اجرای تطبیق اولیه (1-1، 1-n، n-1، n-n)...")
    groups = [g for _, g in df.groupby('VoucherNumber')]
    results = [process_voucher_basic(g) for g in groups]
    final_result = compute(*results)
    df_basic = pd.concat(final_result)
    df_basic['MatchID'] = df_basic['MatchID'].astype('object')

    df_matched = df_basic[df_basic['MatchID'].notnull()].copy()
    df_unmatched = df_basic[df_basic['MatchID'].isnull()].copy()

    max_voucher_count = df_unmatched.groupby('VoucherNumber').size().max() if not df_unmatched.empty else 0
    current_comb_size = START_COMB_SIZE

    while current_comb_size < max_voucher_count and not df_unmatched.empty:
        print(f"🔹 در حال اجرای تطبیق 1-n و n-1 برای ترکیب حداکثر {current_comb_size}...")

        groups_for_quick = filter_groups_by_comb_size(df_unmatched, current_comb_size)
        if groups_for_quick:
            df_matched_quick, df_unmatched_quick = match_1_n_or_n_1(groups_for_quick, current_comb_size)
            df_matched = pd.concat([df_matched, df_matched_quick], ignore_index=True)
            df_unmatched = df_unmatched[df_unmatched['RowID'].isin(df_unmatched_quick['RowID'])]

        if not df_unmatched.empty:
            groups_remaining = [g for _, g in df_unmatched.groupby('VoucherNumber')]
            # ارسال آرگومان به صورت tuple
            args_list = [(g, current_comb_size) for g in groups_remaining]
            advanced_matches_list = run_with_progress(
                process_voucher_advanced_wrapper,
                args_list,
                desc=f"تطبیق پیشرفته ترکیب حداکثر {current_comb_size}..."
            )
            flat_advanced = [item for sublist in advanced_matches_list for item in sublist]
            if flat_advanced:
                df_advanced = pd.DataFrame(flat_advanced)
                for col in ['MatchID', 'RelationType']:
                    if col not in df_advanced.columns:
                        df_advanced[col] = None
                df_matched = pd.concat([df_matched, df_advanced], ignore_index=True)
                matched_ids = df_advanced['RowID'].unique()
                df_unmatched = df_unmatched[~df_unmatched['RowID'].isin(matched_ids)]

        current_comb_size += 1

    df_matched = df_matched.sort_values(by='RowID').reset_index(drop=True)
    df_unmatched = df_unmatched.sort_values(by='RowID').reset_index(drop=True)

    output_path_matched = asksaveasfilename(defaultextension=".xlsx", title="ذخیره خروجی تطبیق خورده‌ها", filetypes=[("Excel Files", "*.xlsx")])
    if output_path_matched:
        df_matched.to_excel(output_path_matched, index=False)
        print(f"✅ فایل خروجی تطبیق خورده‌ها ذخیره شد:\n{output_path_matched}")
    else:
        print("⚠ ذخیره فایل تطبیق خورده‌ها انجام نشد.")

    output_path_unmatched = asksaveasfilename(defaultextension=".xlsx", title="ذخیره خروجی تطبیق‌نشده‌ها", filetypes=[("Excel Files", "*.xlsx")])
    if output_path_unmatched:
        df_unmatched.to_excel(output_path_unmatched, index=False)
        print(f"✅ فایل خروجی تطبیق‌نشده‌ها ذخیره شد:\n{output_path_unmatched}")
    else:
        print("⚠ ذخیره فایل تطبیق‌نشده‌ها انجام نشد.")

if __name__ == "__main__":
    main()
