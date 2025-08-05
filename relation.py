import pandas as pd
import itertools
from multiprocessing import Pool, cpu_count
from functools import partial
from tqdm import tqdm
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

TOLERANCE = 1e-2
MAX_COMB_SIZE = 2

def process_voucher(voucher_df):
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
        for result in tqdm(pool.imap_unordered(func, data_list), total=len(data_list), desc="در حال تطبیق..."):
            results.append(result)
    return results

# ------------------ اجرا ---------------------
if __name__ == "__main__":
    Tk().withdraw()
    file_path = askopenfilename(title="انتخاب فایل اکسل")
    if not file_path:
        print("❌ هیچ فایلی انتخاب نشد.")
        exit()

    df = pd.read_excel(file_path)

    df['DebtorAmount'] = df['DebtorAmount'].fillna(0)
    df['CreditorAmount'] = df['CreditorAmount'].fillna(0)
    df['NetAmount'] = df['DebtorAmount'] - df['CreditorAmount']
    df = df.reset_index().rename(columns={'index': 'RowID'})

    # اگر اسم ستون شرح چیز دیگه‌ای بود، اینجا اصلاح کن
    if 'شرح' in df.columns:
        df.rename(columns={'شرح': 'DescriptionRow'}, inplace=True)

    # گروه‌بندی بر اساس شماره سند
    groups = [group for _, group in df.groupby('VoucherNumber')]

    # اجرا با نوار پیشرفت
    all_matches = run_with_progress(process_voucher, groups)

    # خروجی نهایی
    flat_results = [item for sublist in all_matches for item in sublist]
    df_result = pd.DataFrame(flat_results)

    output_path = asksaveasfilename(defaultextension=".xlsx", title="ذخیره خروجی", filetypes=[("Excel Files", "*.xlsx")])
    if output_path:
        df_result.to_excel(output_path, index=False)
        print("✅ فایل خروجی با موفقیت ذخیره شد.")
    else:
        print("⚠ ذخیره انجام نشد.")
