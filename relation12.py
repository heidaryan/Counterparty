import pandas as pd
import os
import itertools
from tqdm import tqdm
from multiprocessing import Pool, cpu_count
import tkinter as tk
from tkinter import filedialog

TOLERANCE = 1e-3
MAX_COMB_SIZE = 7  # محدودیت ترکیب برای بهبود سرعت

def process_single_voucher(group):
    group = group.copy()
    debtors = group[group['DebtorAmount'] > 0]
    creditors = group[group['CreditorAmount'] > 0]

    n_d = len(debtors)
    n_c = len(creditors)

    if n_d == 1 and n_c == 1:
        relation = "1-1"
    elif n_d == 1:
        relation = "1-چ"
    elif n_c == 1:
        relation = "چ-1"
    else:
        relation = "چ-چ"

    group['RelationType'] = relation
    group['MatchID'] = None

    matched_rows = set()

    if relation == "1-1":
        d = debtors.iloc[0]
        c = creditors.iloc[0]
        if abs(d.DebtorAmount - c.CreditorAmount) < TOLERANCE:
            group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
            group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
            matched_rows.update([d.RowID, c.RowID])

    elif relation == "1-چ":
        d = debtors.iloc[0]
        matched = False
        for r in range(1, min(MAX_COMB_SIZE, n_c) + 1):
            for combo in itertools.combinations(creditors.itertuples(), r):
                total = sum(c.CreditorAmount for c in combo)
                if abs(total - d.DebtorAmount) < TOLERANCE:
                    group.loc[group['RowID'] == d.RowID, 'MatchID'] = ",".join(str(c.RowID) for c in combo)
                    for c in combo:
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                    matched_rows.update([d.RowID] + [c.RowID for c in combo])
                    matched = True
                    break
            if matched:
                break

    elif relation == "چ-1":
        c = creditors.iloc[0]
        matched = False
        for r in range(1, min(MAX_COMB_SIZE, n_d) + 1):
            for combo in itertools.combinations(debtors.itertuples(), r):
                total = sum(d.DebtorAmount for d in combo)
                if abs(total - c.CreditorAmount) < TOLERANCE:
                    group.loc[group['RowID'] == c.RowID, 'MatchID'] = ",".join(str(d.RowID) for d in combo)
                    for d in combo:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                    matched_rows.update([c.RowID] + [d.RowID for d in combo])
                    matched = True
                    break
            if matched:
                break

    else:  # چ-چ
        debtors_unused_idx = set(debtors.index)
        creditors_unused_idx = set(creditors.index)

        for i_d, d in debtors.iterrows():
            for i_c, c in creditors.iterrows():
                if i_d in debtors_unused_idx and i_c in creditors_unused_idx:
                    if abs(d.DebtorAmount - c.CreditorAmount) < TOLERANCE:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                        matched_rows.update([d.RowID, c.RowID])
                        debtors_unused_idx.remove(i_d)
                        creditors_unused_idx.remove(i_c)
                        break

    return group

def safe_save_path(base_path, filename):
    path = os.path.join(base_path, filename)
    if os.path.exists(path):
        name, ext = os.path.splitext(filename)
        i = 1
        while os.path.exists(path):
            path = os.path.join(base_path, f"{name}_{i}{ext}")
            i += 1
    return path

def main():
    root = tk.Tk()
    root.withdraw()

    print("لطفاً فایل اکسل ورودی را انتخاب کنید...")
    input_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if not input_path:
        print("❌ هیچ فایلی انتخاب نشد.")
        return

    df = pd.read_excel(input_path)

    needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow', 'Name']
    for col in needed_cols:
        if col not in df.columns:
            raise ValueError(f"ستون {col} در فایل ورودی موجود نیست.")

    df = df[needed_cols]
    df = df.reset_index(drop=True)
    df['RowID'] = df.index + 1

    groups = [group for _, group in df.groupby('VoucherNumber')]

    # موازی‌سازی پردازش گروه‌ها با نوار پیشرفت
    with Pool(cpu_count()) as pool:
        results = list(tqdm(pool.imap(process_single_voucher, groups), total=len(groups), desc="در حال پردازش..."))

    result_df = pd.concat(results)

    print("لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
    output_dir = filedialog.askdirectory()
    if not output_dir:
        print("❌ پوشه‌ای انتخاب نشد.")
        return

    matched_df = result_df[result_df['MatchID'].notnull()]
    unmatched_df = result_df[result_df['MatchID'].isnull()]

    matched_path = safe_save_path(output_dir, "matched_rows.xlsx")
    unmatched_path = safe_save_path(output_dir, "unmatched_rows.xlsx")
    full_path = safe_save_path(output_dir, "all_results.xlsx")

    matched_df.to_excel(matched_path, index=False)
    unmatched_df.to_excel(unmatched_path, index=False)
    result_df.to_excel(full_path, index=False)

    print("✅ عملیات با موفقیت انجام شد.")
    print(f"🔹 سطرهای تطبیق داده شده: {matched_path}")
    print(f"🔸 سطرهای بدون تطبیق: {unmatched_path}")
    print(f"📄 فایل کامل: {full_path}")

if __name__ == "__main__":
    main()
