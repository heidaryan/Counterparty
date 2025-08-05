import pandas as pd
import itertools
from multiprocessing import Pool, cpu_count
from tqdm import tqdm
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

TOLERANCE = 1e-3
MAX_COMB_SIZE_LIMIT = 8  # بیشینه ترکیب
INITIAL_MAX_COMB_SIZE = 2  # شروع از 2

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

def process_voucher_advanced(voucher_df, max_comb_size):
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
            for r in range(2, min(max_comb_size + 1, len(debtors) + 1)):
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

def run_with_progress(func, data_list, max_comb_size):
    results = []
    args = [(g, max_comb_size) for g in data_list]
    with Pool(cpu_count()) as pool:
        for result in tqdm(pool.starmap(func, args), total=len(data_list), desc=f"تطبیق پیشرفته ترکیب حداکثر {max_comb_size}..."):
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

    # داسک را کنار می‌گذاریم چون الان از multiprocessing مستقیم استفاده می‌کنیم
    import dask
    final_result = dask.compute(*results)
    df_basic = pd.concat(final_result)

    df_basic['MatchID'] = df_basic['MatchID'].astype('object')
    df_basic['DebtorAmount'] = df_basic['DebtorAmount'].fillna(0)
    df_basic['CreditorAmount'] = df_basic['CreditorAmount'].fillna(0)
    df_basic['NetAmount'] = df_basic['DebtorAmount'] - df_basic['CreditorAmount']

    # ردیف‌هایی که MatchID ندارند (تطبیق نشده‌اند)
    df_unmatched = df_basic[df_basic['MatchID'].isnull()].copy()
    df_matched = df_basic[df_basic['MatchID'].notnull()].copy()

    max_comb_size = INITIAL_MAX_COMB_SIZE

    while max_comb_size <= MAX_COMB_SIZE_LIMIT and not df_unmatched.empty:
        print(f"\n🔹 در حال اجرای تطبیق پیشرفته با ترکیب حداکثر {max_comb_size} ...")

        # مطمئن شو ستون NetAmount وجود داره
        if 'NetAmount' not in df_unmatched.columns:
            df_unmatched['NetAmount'] = df_unmatched['DebtorAmount'] - df_unmatched['CreditorAmount']

        groups_unmatched = [g for _, g in df_unmatched.groupby('VoucherNumber')]

        advanced_matches = run_with_progress(process_voucher_advanced, groups_unmatched, max_comb_size)
        flat_advanced = [item for sublist in advanced_matches for item in sublist]

        if not flat_advanced:
            print("هیچ تطبیقی در این مرحله پیدا نشد.")
            max_comb_size += 1
            continue

        df_advanced = pd.DataFrame(flat_advanced)

        # حذف ردیف‌های تطبیق یافته از df_unmatched
        matched_ids = set(df_advanced['RowID'])
        df_unmatched = df_unmatched[~df_unmatched['RowID'].isin(matched_ids)].copy()

        # اضافه کردن ردیف‌های تطبیق یافته جدید به df_matched
        df_matched = pd.concat([df_matched, df_advanced], ignore_index=True)

        print(f"✅ تعداد ردیف‌های تطبیق یافته تا کنون: {len(df_matched)}")

        max_comb_size += 1

    # ترکیب نهایی و مرتب‌سازی بر اساس RowID دوباره از 1 شروع شود
    df_final = pd.concat([df_matched, df_unmatched], ignore_index=True)
    df_final = df_final.sort_values(by=['VoucherNumber', 'RowID']).reset_index(drop=True)
    df_final['RowID'] = range(1, len(df_final) + 1)

    output_path = asksaveasfilename(defaultextension=".xlsx", title="ذخیره خروجی", filetypes=[("Excel Files", "*.xlsx")])
    if output_path:
        df_final.to_excel(output_path, index=False)
        print(f"✅ فایل خروجی با موفقیت ذخیره شد:\n{output_path}")
    else:
        print("⚠ ذخیره فایل انجام نشد.")
