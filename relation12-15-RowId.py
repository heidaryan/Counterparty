import pandas as pd
import os
import itertools
from tqdm import tqdm
from multiprocessing import Pool, cpu_count
import tkinter as tk
from tkinter import filedialog, messagebox

TOLERANCE = 1e-3  # ثابت بیرونی

def process_single_voucher(args):
    group, max_comb_size = args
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

    if relation == "1-1":
        d = debtors.iloc[0]
        c = creditors.iloc[0]
        if abs(d.DebtorAmount - c.CreditorAmount) < TOLERANCE:
            group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
            group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID

    elif relation == "1-چ":
        d = debtors.iloc[0]
        for r in range(1, min(max_comb_size, n_c) + 1):
            for combo in itertools.combinations(creditors.itertuples(), r):
                total = sum(c.CreditorAmount for c in combo)
                if abs(total - d.DebtorAmount) < TOLERANCE:
                    group.loc[group['RowID'] == d.RowID, 'MatchID'] = ",".join(str(c.RowID) for c in combo)
                    for c in combo:
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                    return group

    elif relation == "چ-1":
        c = creditors.iloc[0]
        for r in range(1, min(max_comb_size, n_d) + 1):
            for combo in itertools.combinations(debtors.itertuples(), r):
                total = sum(d.DebtorAmount for d in combo)
                if abs(total - c.CreditorAmount) < TOLERANCE:
                    group.loc[group['RowID'] == c.RowID, 'MatchID'] = ",".join(str(d.RowID) for d in combo)
                    for d in combo:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                    return group

    else:  # چ-چ
        debtors_unused_idx = set(debtors.index)
        creditors_unused_idx = set(creditors.index)
        for i_d, d in debtors.iterrows():
            for i_c, c in creditors.iterrows():
                if i_d in debtors_unused_idx and i_c in creditors_unused_idx:
                    if abs(d.DebtorAmount - c.CreditorAmount) < TOLERANCE:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                        debtors_unused_idx.remove(i_d)
                        creditors_unused_idx.remove(i_c)
        return group

    return group

class VoucherMatcher:
    def __init__(self):
        self.original_df = None
        self.updated_df = None
        self.output_dir = None
        self.MAX_COMB_LIMIT = 2

        self.root = tk.Tk()
        self.root.withdraw()

    def ask_max_comb_limit(self):
        # پنجره جدید برای گرفتن عدد از کاربر
        top = tk.Toplevel(self.root)
        top.title("تنظیم تعداد ترکیب")
        top.geometry("320x120")
        top.resizable(False, False)
        top.grab_set()

        tk.Label(top, text="حداکثر تعداد ترکیب را وارد کنید (عدد صحیح ≥ 2):").pack(padx=10, pady=10)

        entry = tk.Entry(top, justify="center")
        entry.insert(0, "5")
        entry.pack(pady=5)

        def on_submit():
            try:
                val = int(entry.get())
                if val < 2:
                    raise ValueError
                self.MAX_COMB_LIMIT = val
                top.destroy()
            except ValueError:
                messagebox.showerror("خطا", "لطفاً عدد صحیح بزرگ‌تر یا مساوی ۲ وارد کنید!")

        btn = tk.Button(top, text="تأیید", command=on_submit)
        btn.pack(pady=10)

        self.root.wait_window(top)  # منتظر بسته شدن پنجره باشد

    def safe_save_path(self, base_path, filename):
        path = os.path.join(base_path, filename)
        if os.path.exists(path):
            name, ext = os.path.splitext(filename)
            i = 1
            while os.path.exists(path):
                path = os.path.join(base_path, f"{name}_{i}{ext}")
                i += 1
        return path

    def save_progress(self, step):
        matched_df = self.updated_df[self.updated_df['MatchID'].notnull()].copy()
        unmatched_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()

        matched_path = os.path.join(self.output_dir, f"matched_rows_step_{step}.xlsx")
        unmatched_path = os.path.join(self.output_dir, f"unmatched_rows_step_{step}.xlsx")

        matched_df.to_excel(matched_path, index=False)
        unmatched_df.to_excel(unmatched_path, index=False)

        print(f"💾 ذخیره پیشرفت مرحله {step} انجام شد.")

    def run(self):
        self.ask_max_comb_limit()

        print("لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
        self.output_dir = filedialog.askdirectory(parent=self.root)
        if not self.output_dir:
            print("❌ پوشه‌ای انتخاب نشد.")
            return

        last_step = 1
        unmatched_path = os.path.join(self.output_dir, f"unmatched_rows_step_{last_step}.xlsx")
        if os.path.exists(unmatched_path):
            print("⏳ فایل مرحله قبل پیدا شد، بارگذاری می‌شود...")
            self.updated_df = pd.read_excel(unmatched_path)
        else:
            print("لطفاً فایل اکسل ورودی را انتخاب کنید...")
            input_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")], parent=self.root)
            if not input_path:
                print("❌ هیچ فایلی انتخاب نشد.")
                return

            df = pd.read_excel(input_path)
            needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow', 'Name', 'RowID']
            for col in needed_cols:
                if col not in df.columns:
                    raise ValueError(f"ستون {col} در فایل ورودی موجود نیست.")

            df = df[needed_cols].copy()
            df['MatchID'] = None
            df['RelationType'] = None
            self.updated_df = df.copy()

        step_counter = 1

        def process_and_update(groups, desc, step_num):
            if not groups:
                print(f"⏭️ هیچ گروهی برای {desc} وجود ندارد.")
                return step_num

            with Pool(cpu_count()) as pool:
                results = list(tqdm(pool.imap(process_single_voucher, groups), total=len(groups), desc=desc))

            updated_result = pd.concat(results, ignore_index=True)
            updates = updated_result[updated_result['MatchID'].notnull()][['RowID', 'MatchID', 'RelationType']]

            new_matches_count = 0
            for idx, row in updates.iterrows():
                row_id = row['RowID']
                if pd.isnull(self.updated_df.loc[self.updated_df['RowID'] == row_id, 'MatchID'].values[0]):
                    self.updated_df.loc[self.updated_df['RowID'] == row_id, ['MatchID', 'RelationType']] = row[['MatchID', 'RelationType']].values
                    new_matches_count += 1

            if new_matches_count > 0:
                self.save_progress(step_num)
                print(f"✅ مرحله {step_num} ({desc}) ذخیره شد.")
                step_num += 1
            else:
                print(f"⚠️ مرحله {step_num} ({desc}) بدون تطابق بود.")

            return step_num

        current_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()
        voucher_groups = list(current_df.groupby('VoucherNumber'))

        one_to_one_precise = [(g, 1) for _, g in voucher_groups if len(g[g['DebtorAmount'] > 0]) == 1 and len(g[g['CreditorAmount'] > 0]) == 1]
        many_to_many = [(g, 1) for _, g in voucher_groups if len(g[g['DebtorAmount'] > 0]) > 1 and len(g[g['CreditorAmount'] > 0]) > 1]

        combined_one_to_one_groups = one_to_one_precise + many_to_many
        step_counter = process_and_update(combined_one_to_one_groups, "روابط 1-1 و 1-1های داخل چ-چ", step_counter)

        one_to_many = [(g, 1) for _, g in voucher_groups if len(g[g['DebtorAmount'] > 0]) == 1 and len(g[g['CreditorAmount'] > 0]) > 1]
        step_counter = process_and_update(one_to_many, "روابط 1-چ", step_counter)

        many_to_one = [(g, 1) for _, g in voucher_groups if len(g[g['CreditorAmount'] > 0]) == 1 and len(g[g['DebtorAmount'] > 0]) > 1]
        step_counter = process_and_update(many_to_one, "روابط چ-1", step_counter)

        for max_comb in range(2, self.MAX_COMB_LIMIT + 1):
            print(f"\n🚀 مرحله ترکیب با MAX_COMB_SIZE = {max_comb}")

            current_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()

            if current_df.empty:
                print("✅ تمامی ردیف‌ها مچ شده‌اند.")
                break

            counts = current_df['VoucherNumber'].value_counts()
            valid_vouchers = counts[counts < max_comb + 2].index
            filtered_df = current_df[current_df['VoucherNumber'].isin(valid_vouchers)].copy()

            if filtered_df.empty:
                print(f"⏭️ هیچ گروهی برای مرحله ترکیب {max_comb} وجود ندارد.")
                continue

            groups = [(group, max_comb) for _, group in filtered_df.groupby('VoucherNumber')]

            with Pool(cpu_count()) as pool:
                results = list(tqdm(pool.imap(process_single_voucher, groups), total=len(groups), desc="در حال پردازش..."))


            updated_result = pd.concat(results, ignore_index=True)
            updates = updated_result[updated_result['MatchID'].notnull()][['RowID', 'MatchID', 'RelationType']]

            new_matches_count = 0
            for idx, row in updates.iterrows():
                row_id = row['RowID']
                if pd.isnull(self.updated_df.loc[self.updated_df['RowID'] == row_id, 'MatchID'].values[0]):
                    self.updated_df.loc[self.updated_df['RowID'] == row_id, ['MatchID', 'RelationType']] = row[['MatchID', 'RelationType']].values
                    new_matches_count += 1

            if new_matches_count > 0:
                self.save_progress(step_counter)
                step_counter += 1
            else:
                print(f"⚠️ مرحله ترکیب {max_comb} بدون تطابق بود.")

        print("\n✅ عملیات به پایان رسید.")
        print(f"📁 خروجی‌ها در پوشه: {self.output_dir}")

        self.root.destroy()

if __name__ == "__main__":
    matcher = VoucherMatcher()
    matcher.run()
