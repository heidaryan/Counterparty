import pandas as pd
import tkinter as tk
from tkinter import filedialog
import os
import itertools
from tqdm import tqdm

TOLERANCE = 1e-3
MAX_COMB_SIZE = 4  # حداکثر تعداد ترکیب در 1-چ و چ-1

# ---------- انتخاب فایل اکسل ----------
root = tk.Tk()
root.withdraw()

print("لطفاً فایل اکسل ورودی را انتخاب کنید...")
input_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
if not input_path:
    print("❌ هیچ فایلی انتخاب نشد.")
    exit()

# ---------- خواندن داده‌ها ----------
df = pd.read_excel(input_path)

# فقط ستون‌های مورد نیاز (اگر ستون توضیحات یا نام فرق دارد، اصلاح کنید)
needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow', 'Name']
for col in needed_cols:
    if col not in df.columns:
        raise ValueError(f"ستون {col} در فایل ورودی موجود نیست.")

df = df[needed_cols]

# افزودن RowID
df = df.reset_index(drop=True)
df['RowID'] = df.index + 1

final_rows = []

voucher_groups = list(df.groupby('VoucherNumber'))
print(f"تعداد اسناد برای پردازش: {len(voucher_groups)}")

# ---------- پردازش گروه به گروه با نوار پیشرفت ----------
for voucher_number, group in tqdm(voucher_groups, desc="در حال پردازش اسناد..."):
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
        debtors_unused = debtors.copy()
        creditors_unused = creditors.copy()

        debtors_used_idx = set()
        creditors_used_idx = set()

        for i_d, d in debtors_unused.iterrows():
            for i_c, c in creditors_unused.iterrows():
                if i_d not in debtors_used_idx and i_c not in creditors_used_idx:
                    if abs(d.DebtorAmount - c.CreditorAmount) < TOLERANCE:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                        matched_rows.update([d.RowID, c.RowID])
                        debtors_used_idx.add(i_d)
                        creditors_used_idx.add(i_c)
                        break

    final_rows.append(group)

# ---------- ترکیب نهایی ----------
result_df = pd.concat(final_rows)

# ---------- انتخاب مسیر ذخیره ----------
print("لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
output_dir = filedialog.askdirectory()
if not output_dir:
    print("❌ پوشه‌ای انتخاب نشد.")
    exit()

# ---------- ذخیره نتایج ----------
matched_df = result_df[result_df['MatchID'].notnull()]
unmatched_df = result_df[result_df['MatchID'].isnull()]

def safe_save_path(base_path, filename):
    path = os.path.join(base_path, filename)
    if os.path.exists(path):
        name, ext = os.path.splitext(filename)
        i = 1
        while os.path.exists(path):
            path = os.path.join(base_path, f"{name}_{i}{ext}")
            i += 1
    return path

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
